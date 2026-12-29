"""Transcription support for clipgen via faster-whisper (CTranslate2-based Whisper).

The Whisper model is lazy-loaded on first use and cached at module level for the session.
Loads are serialized with a lock so background warm-up and transcription cannot race.

Data types (defined below):
  TranscriptWord    – TypedDict: start (float), end (float), text (str) — one aligned word
  TranscriptSegment – TypedDict: start (float), end (float), text (str),
                      optional words (list[TranscriptWord]; present when
                      config.TRANSCRIBE_WORD_TIMESTAMPS produced per-word timing)
  TranscriptResult  – TypedDict: segments, language, source_file, model
  ManifestSegment   – TypedDict: id (str), start, end, text, optional words —
                      enriched segment for manifest storage

Key functions:
  transcribe_video(path, *, model_name, language, initial_prompt, context_keywords,
                   known_terms)
    → TranscriptResult; context_keywords are appended to the initial prompt and
      known_terms are passed as Whisper hotwords;
      model_name overrides config.TRANSCRIBE_MODEL for one call
  transcribe_source(paths, manifest, *, timeline, **options)
    → TranscriptResult for one video or several parts, with the study's vocabulary;
      the app, the CLI, Workflows and clips all start here
  filter_segments(result, start_sec, end_sec, *, offset_to_zero)
    → TranscriptResult for a clip's time range; offset_to_zero=True shifts to clip-relative times
  write_transcript(result, output_path, *, fmt)
    → writes .md (Markdown), .srt (SRT), or .vtt (WebVTT)
  get_transcript_extension(fmt) → file extension string for a format

Manifest I/O:
  load_transcripts_manifest() → dict with source_transcripts, corrections, marks,
    known_terms and redact_terms keys
  save_transcripts_manifest(source_transcripts, corrections, marks=None,
    known_terms=None, redact_terms=None) → assigns segment IDs, writes JSON

Corrections and vocabulary:
  apply_corrections(segments, corrections) → new segment list with from→to substitutions applied
  get_corrections_keywords(corrections) → unique "to" values for Whisper context_keywords
  get_known_terms(manifest) → study glossary, deduped, for Whisper hotwords
  dictionary_to_csv(corrections, known_terms) → "type,from,to" CSV text
  parse_dictionary_csv(text) → (corrections, known terms) from that CSV

Pipeline integration: clipgen.process_clips() calls _transcribe_segments() which checks the
transcripts manifest for pre-existing source transcripts, then falls back to live Whisper.
Transcript segments are embedded on clip/reel artifact records as a ``transcript`` field.
Standalone transcript file output (type "transcript" artifacts) is opt-in via --transcribe.

Anti-hallucination knobs (``config.TRANSCRIBE_*``) are passed through to faster-whisper:
VAD pre-filter, no-speech / log-probability / compression-ratio thresholds, optional
hallucination silence skip (requires word timestamps when > 0), and condition-on-previous-text.

Timestamp tightening (both on by default):
  config.TRANSCRIBE_WORD_TIMESTAMPS – per-word DTW alignment; segment bounds are
    tightened to the first/last word (Whisper's own segment bounds include the
    VAD pad) and the words ride on each segment as ``words``.
  config.TRANSCRIBE_EDGE_SNAP – ``_build_energy_snapper``: an RMS-envelope pass
    over the already-decoded PCM snaps each segment start to measured speech
    onset and trims the end back from Whisper's silence overshoot.
"""

import copy
import csv
import errno
import functools
import io
import json
import os
import queue
import re
import sys
import threading
import time
import types
import uuid
from collections.abc import Callable, Iterable
from datetime import UTC, datetime
from pathlib import Path
from typing import Any, Literal, NotRequired, TypedDict

import collab
import config
import profiling
import redact
import speakers
import manifest as manifest_io
import utils

# ---------------------------------------------------------------------------
# Data types
# ---------------------------------------------------------------------------


class TranscriptWord(TypedDict):
    start: float  # seconds
    end: float  # seconds
    text: str


class TranscriptSegment(TypedDict):
    start: float  # seconds
    end: float  # seconds
    text: str
    # Present only when TRANSCRIBE_WORD_TIMESTAMPS produced per-word timing.
    words: NotRequired[list[TranscriptWord]]
    # Cluster id "1".."N" from speakers.py; absent until a speaker pass ran.
    speaker: NotRequired[str]
    # PII spans from redact.py, offsets into the text ``pii_crc`` hashes.
    pii: NotRequired[list[dict[str, Any]]]
    pii_crc: NotRequired[int]


class TranscriptResult(TypedDict):
    segments: list[TranscriptSegment]
    language: str
    source_file: str
    model: str
    # User renames by speaker id; formatters fall back to "Speaker N".
    speaker_labels: NotRequired[dict[str, str]]


class ManifestSegment(TypedDict):
    """Segment stored in the transcripts manifest section; carries an ID for provenance."""

    id: str  # e.g. "P01:42"
    start: float
    end: float
    text: str
    words: NotRequired[list[TranscriptWord]]
    speaker: NotRequired[str]
    pii: NotRequired[list[dict[str, Any]]]
    pii_crc: NotRequired[int]


# OpenAI's Whisper weights, converted by Systran; both under MIT.
_WHISPER_LICENSE: dict[str, str] = {
    "license": "MIT License",
    "license_url": "https://github.com/openai/whisper/blob/main/LICENSE",
}

# Known faster-whisper model variants with approximate download sizes.
WHISPER_MODELS: list[dict[str, Any]] = [
    {
        "name": "tiny",
        "size_mb": 40,
        "description": "Fastest, least accurate",
        **_WHISPER_LICENSE,
    },
    {
        "name": "base",
        "size_mb": 140,
        "description": "Fast, good for short segments",
        **_WHISPER_LICENSE,
    },
    {
        "name": "small",
        "size_mb": 500,
        "description": "Balanced speed and accuracy",
        **_WHISPER_LICENSE,
    },
    {
        "name": "medium",
        "size_mb": 1500,
        "description": "Slower, more accurate",
        **_WHISPER_LICENSE,
    },
    {
        "name": "large-v3-turbo",
        "size_mb": 1600,
        "description": "Near large-v3 accuracy, several times faster",
        "repo": "mobiuslabsgmbh/faster-whisper-large-v3-turbo",
        **_WHISPER_LICENSE,
    },
    {
        "name": "distil-large-v3",
        "size_mb": 1500,
        "description": "English only, near large-v3 accuracy, fast",
        "repo": "Systran/faster-distil-whisper-large-v3",
        **_WHISPER_LICENSE,
    },
    {
        "name": "large-v3",
        "size_mb": 2900,
        "description": "Best accuracy, requires significant RAM",
        **_WHISPER_LICENSE,
    },
]


# ---------------------------------------------------------------------------
# Module-level model cache
# ---------------------------------------------------------------------------

_cached_model: Any = None
_cached_model_name: str | None = None
# Full construction signature: device, compute type and threads are user-editable, so name-keying served stale models.
_cached_model_key: tuple[Any, ...] | None = None
_model_load_lock = threading.Lock()
# Lets the model-status endpoint report "warming" for on-demand loads too.
_model_loading = False
# Loads slower than this are reported; a cached model takes about a second.
_SLOW_MODEL_LOAD_SECONDS = 15.0


def is_transcription_model_loading() -> bool:
    """True while a Whisper model is downloading or being built (any trigger)."""
    return _model_loading or _download_state is not None


# ---------------------------------------------------------------------------
# Core transcription
# ---------------------------------------------------------------------------


def _auto_cpu_threads() -> int:
    """Performance cores on Apple Silicon, else every core.

    Efficiency cores stall CTranslate2's thread barriers: on an M4 Pro, 8 threads
    beat 12 by 25-30% with identical text.
    """
    import hardware

    return hardware.profile()["performance_cores"] or os.cpu_count() or 0


# Upper bound for TRANSCRIBE_PARALLEL_JOBS; the worker keeps this many loops.
MAX_PARALLEL_JOBS = 4


# Live TranscriptWorkers; parallel jobs only make sense while one runs.
_workers_running = 0
# CPU threads per job when the GPU decodes; more made no difference.
_GPU_JOB_THREADS = 4


def parallel_jobs() -> int:
    """Transcriptions the worker runs at once; 1 outside the worker (CLI, pipeline).

    Auto picks two on the Mac GPU (base +42%, turbo +15% throughput on an M4
    Pro) and on CPUs with 8+ fast threads (two files at 6 threads each finish
    30-55% sooner than one after the other at 8).
    """
    if not _workers_running:
        return 1
    jobs = config.TRANSCRIBE_PARALLEL_JOBS
    if jobs <= 0:
        device = _resolve_transcribe_device()
        fast = config.TRANSCRIBE_CPU_THREADS or _auto_cpu_threads()
        cuda = device == "cuda" or (device == "auto" and _cuda_available())
        # Two jobs on CUDA can run a large model out of VRAM.
        jobs = 2 if device == "mps" or (fast >= 8 and not cuda) else 1
    return max(1, min(jobs, MAX_PARALLEL_JOBS))


def _threads_per_job(jobs: int) -> int:
    """CPU threads each concurrent transcription gets; 0 lets CTranslate2 pick.

    Two CPU jobs split every core between them: each runs its own thread
    barrier, so efficiency cores no longer stall the other job.
    """
    if config.TRANSCRIBE_CPU_THREADS:
        total = config.TRANSCRIBE_CPU_THREADS
    elif _resolve_transcribe_device() == "mps":
        return _GPU_JOB_THREADS
    elif jobs == 1:
        total = _auto_cpu_threads()
    else:
        total = os.cpu_count() or 0
    return max(1, total // jobs) if total else 0


def _model_load_key(model_name: str) -> tuple[Any, ...]:
    """The full signature ``_do_load`` would construct a WhisperModel from.

    Every element is read at construction time and is user-editable, so any of
    them changing means the cached model is no longer the one the settings
    describe. Resolved rather than raw: ``TRANSCRIBE_DEVICE="auto"`` and
    ``"cpu"`` are the same model in a frozen build, and reloading between them
    would cost ~10s for nothing.
    """
    jobs = parallel_jobs()
    device = _resolve_transcribe_device()
    return (
        model_name,
        device,
        _resolve_compute_type(device),
        _threads_per_job(jobs),
        jobs,
    )


def is_transcription_model_loaded() -> bool:
    """Return True if a usable model for the current settings is warm.

    Keyed on the whole load signature, not just the name: after a device change
    the loaded model no longer matches the settings, and reporting it as loaded
    would hide the reload the next transcription pays for.
    """
    if config.DEBUGGING:
        return True
    return _cached_model is not None and _cached_model_key == _model_load_key(
        config.TRANSCRIBE_MODEL
    )


# Mirrors faster_whisper.utils.download_model without its ~600 ms import; tests/test_transcripts.py pins it.
_WHISPER_REPO_PREFIX = "Systran/faster-whisper-"
_WHISPER_ALLOW_PATTERNS = [
    "config.json",
    "preprocessor_config.json",
    "model.bin",
    "tokenizer.json",
    "vocabulary.*",
]


def whisper_repo(name: str) -> str:
    """Hugging Face repo id faster-whisper downloads *name* from."""
    if "/" in name:
        return name
    for m in WHISPER_MODELS:
        if m["name"] == name and m.get("repo"):
            return str(m["repo"])
    return _WHISPER_REPO_PREFIX + name


def whisper_cache_dirs() -> list[Path]:
    """Hub cache folders of downloaded Whisper models: the catalog plus the configured one."""
    try:
        from huggingface_hub.constants import HF_HUB_CACHE
    except ImportError:
        return []
    names = {str(m["name"]) for m in WHISPER_MODELS} | {config.TRANSCRIBE_MODEL}
    found = []
    for name in sorted(names):
        repo_id = whisper_repo(name)
        path = Path(HF_HUB_CACHE) / ("models--" + repo_id.replace("/", "--"))
        if path.is_dir():
            found.append(path)
    return found


def unload_transcription_model() -> None:
    """Drop the cached Whisper model so its memory is released."""
    global _cached_model, _cached_model_name, _cached_model_key
    with _model_load_lock:
        if _cached_model is None:
            return
        import gc

        _cached_model = None
        _cached_model_name = None
        _cached_model_key = None
        gc.collect()


class WhisperModelError(Exception):
    """A Whisper model is missing or unusable; the text is shown to the user."""


def model_folder(name: str) -> Path | None:
    """The folder *name* points at, or None when it is a model name or repo id."""
    if "/" not in name and "\\" not in name:
        return None
    path = Path(name).expanduser()
    looks_local = name[0] in "~." or "\\" in name or name.count("/") > 1
    return path if path.is_dir() or path.is_absolute() or looks_local else None


def _hub_snapshots(repo_id: str) -> list[Path]:
    """Downloaded revisions of *repo_id*, the current one first; reads files only."""
    try:
        from huggingface_hub.constants import HF_HUB_CACHE
    except ImportError:
        return []
    base = Path(HF_HUB_CACHE) / ("models--" + repo_id.replace("/", "--"))
    try:
        current = (base / "refs" / "main").read_text(encoding="utf-8").strip()
    except OSError:
        current = ""
    try:
        found = [p for p in (base / "snapshots").iterdir() if p.is_dir()]
    except OSError:
        return []
    return sorted(found, key=lambda p: (p.name != current, p.name))


def _has_model_files(folder: Path, name: str) -> bool:
    """True when *name*'s files, tokenizer aside, are in *folder*; broken links are missing."""
    names = ["config.json", "model.bin"]
    # These listen in 128 bands and fail mid-run without the file saying so.
    if "large-v3" in name.replace("\\", "/").rpartition("/")[2]:
        names.append("preprocessor_config.json")
    return all((folder / n).is_file() for n in names) and any(
        p.is_file() for p in folder.glob("vocabulary.*")
    )


def _tokenizer_repo(folder: Path) -> str:
    """The repo faster-whisper borrows a tokenizer from when *folder* has none."""
    vocabulary = next(folder.glob("vocabulary.*"))
    if vocabulary.suffix == ".json":
        size = len(json.loads(vocabulary.read_text(encoding="utf-8")))
    else:
        size = vocabulary.read_bytes().count(b"\n")
    return "openai/whisper-tiny" + ("" if size >= 51865 else ".en")


def _tokenizer_file(folder: Path) -> Path | None:
    """The model's own tokenizer, else the borrowed one if it was downloaded."""
    own = folder / "tokenizer.json"
    if own.is_file():
        return own
    try:
        snapshots = _hub_snapshots(_tokenizer_repo(folder))
    except (OSError, ValueError):
        return None
    files = (p / "tokenizer.json" for p in snapshots)
    return next((p for p in files if p.is_file()), None)


def whisper_model_path(name: str) -> Path | None:
    """Folder of the complete installed copy of *name*, or None. Never goes online."""
    folder = model_folder(name)
    for path in [folder] if folder else _hub_snapshots(whisper_repo(name)):
        if _has_model_files(path, name) and _tokenizer_file(path):
            return path
    return None


def is_whisper_model_cached(model_name: str | None = None) -> bool:
    """Return True if *model_name* is loaded, or completely downloaded.

    Used to gate silent downloads: a non-cached model requires explicit user
    confirmation before transcription pulls it (40 MB-2.9 GB). An interrupted
    download counts as missing.
    """
    if config.DEBUGGING:
        return True
    model_name = model_name or config.TRANSCRIBE_MODEL
    if _cached_model is not None and _cached_model_name == model_name:
        return True
    return whisper_model_path(model_name) is not None


def missing_model_error(name: str | None = None) -> str | None:
    """Why clips and Workflows on the server must stop: only a page may ask to download."""
    name = name or config.TRANSCRIBE_MODEL
    if not _workers_running or utils.ai_blocked("transcription"):
        return None
    if is_whisper_model_cached(name):
        return None
    return (
        missing_folder_error(name)
        or f"Download Whisper model '{name}' on the Transcripts page first."
    )


def missing_folder_error(name: str) -> str | None:
    """Why the model folder *name* cannot load; None for downloadable models."""
    folder = model_folder(name)
    if folder is None or whisper_model_path(name):
        return None
    if not folder.is_dir():
        return f"Whisper model folder not found: {folder}"
    if _has_model_files(folder, name):
        return f"Whisper model folder has no tokenizer.json: {folder}"
    return f"Whisper model folder is incomplete: {folder}"


# ---- Model download: the only code here that goes online ----

_download_lock = threading.Lock()
# {"model", "completed", "total"} in bytes while a download runs.
_download_state: dict[str, Any] | None = None
_download_stop = threading.Event()


def model_download_state() -> dict[str, Any] | None:
    """Progress of the running Whisper download, or None."""
    state = _download_state
    return dict(state) if state else None


def stop_model_download() -> None:
    """End a running download; the next try resumes it."""
    _download_stop.set()


def _fetch_model_files(repo_id: str, name: str, stop: threading.Event) -> None:
    """Fetch *repo_id* into the Hugging Face cache, resuming partial files."""
    from huggingface_hub import hf_hub_download, snapshot_download
    from tqdm import tqdm

    class _Progress(tqdm):
        """Silent bar that reports bytes and ends the download once *stop* is set."""

        monitor_interval = 0  # no refresh thread for a bar nobody sees

        def __init__(self, *args: Any, **kwargs: Any) -> None:
            # Only the byte counter is named; the other bar counts files.
            self._bytes = kwargs.pop("name", None) is not None
            kwargs["disable"] = True
            super().__init__(*args, **kwargs)

        def update(self, n: float | None = 1) -> None:
            if stop.is_set():
                raise InterruptedError("download stopped")
            if self._bytes:
                self.n += n or 0
                state = _download_state
                if state is not None and not stop.is_set():
                    state.update(completed=self.n, total=self.total or 0)

    # Public models need no login; a custom repo may be private.
    token = None if "/" in name else False
    bar: Any = _Progress
    snapshot = snapshot_download(
        repo_id,
        allow_patterns=_WHISPER_ALLOW_PATTERNS,
        tqdm_class=bar,
        token=token,
    )
    folder = Path(snapshot)
    if _has_model_files(folder, name) and _tokenizer_file(folder) is None:
        hf_hub_download(_tokenizer_repo(folder), "tokenizer.json", token=False)


def _download_error(name: str, exc: Exception | None) -> str:
    """User-facing reason a download left no usable model; *exc* is None when none was raised."""
    from huggingface_hub.errors import RepositoryNotFoundError

    if isinstance(exc, RepositoryNotFoundError):
        return f"Whisper model not found on Hugging Face: {name}"
    if isinstance(exc, OSError) and exc.errno in (errno.ENOSPC, errno.EACCES):
        return f"Whisper model '{name}' could not be saved: {exc.strerror}"
    if exc is not None:
        utils.warning_print(f"Whisper download failed: {exc}")
    check = "the name and your connection" if "/" in name else "your connection"
    return f"Could not download Whisper model '{name}'. Check {check}."


def download_whisper_model(
    name: str,
    *,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
) -> Path:
    """Download *name* and return its folder; callers get the user's consent first.

    The transfer runs on its own thread so a cancel, Ctrl-C or the AI switch
    ends the wait at once. *on_progress* gets the finished fraction. Raises
    ``WhisperModelError``, or ``_TranscriptionCancelled`` on a cancel.
    """
    global _download_state

    def _check_cancel() -> None:
        if cancel_flag is not None and cancel_flag():
            raise _TranscriptionCancelled
        if utils.ai_blocked("transcription"):
            raise WhisperModelError(utils.ai_off_message("transcription"))

    while not _download_lock.acquire(timeout=0.2):
        _check_cancel()
    stop = threading.Event()
    try:
        # The caller we waited for may have fetched it.
        path = whisper_model_path(name)
        if path is not None:
            return path
        _download_stop.clear()
        _download_state = {"model": name, "completed": 0, "total": 0}
        failure: list[Exception] = []

        def _run() -> None:
            try:
                _fetch_model_files(whisper_repo(name), name, stop)
            except Exception as exc:
                failure.append(exc)

        thread = threading.Thread(target=_run, daemon=True, name="whisper-download")
        thread.start()
        least = (whisper_size_mb(name) or 0) * 1_000_000
        while thread.is_alive():
            thread.join(0.2)
            _check_cancel()
            if _download_stop.is_set():
                raise WhisperModelError(f"Whisper model '{name}' download stopped.")
            if on_progress is not None:
                # The total grows as file sizes arrive; the catalog size bounds it.
                total = max(_download_state["total"], least)
                done = _download_state["completed"]
                on_progress(min(done / total, 1.0) if total else 0.0)
    finally:
        stop.set()
        _download_state = None
        _download_lock.release()
    # Offline, the library can return a partial folder without raising.
    path = whisper_model_path(name)
    if path is not None:
        return path
    raise WhisperModelError(_download_error(name, failure[0] if failure else None))


def warmup_transcription_model() -> bool:
    """Ensure the Whisper model is loaded into the module cache.

    Returns True when a model is available for transcription (including DEBUGGING
    stub mode). Returns False if loading failed (e.g. missing faster-whisper).
    """
    if utils.ai_blocked("transcription"):
        return False
    if config.DEBUGGING:
        return True
    try:
        return _load_model() is not None
    except WhisperModelError as exc:
        utils.warning_print(str(exc))
        return False


def _stdin_is_interactive() -> bool:
    """True when there is a terminal on stdin to prompt against.

    A closed stdin has no ``isatty``, and pytest's capture stub answers False —
    both mean the same thing here: do not call ``input()``.
    """
    try:
        return bool(sys.stdin) and sys.stdin.isatty()
    except (AttributeError, ValueError, OSError):
        return False


def whisper_size_mb(name: str) -> int | None:
    """Download size (MB) for a Whisper model name, or None if unknown."""
    return next((m["size_mb"] for m in WHISPER_MODELS if m["name"] == name), None)


def _confirm_model_download(model_name: str) -> bool:
    """Gate a first-time Whisper model download on the terminal.

    The web UI has had an explicit consent dialog and an authoritative
    server-side ``allow_download`` gate since transcription shipped; the CLI had
    neither, so ``--transcribe`` with a large model silently pulled up to 2.9 GB
    behind a "Loading transcription model..." spinner. Returns True to proceed.

    Non-interactive runs announce the download and continue rather than blocking
    on a prompt nobody can answer. That covers ``--no-input`` and every
    server-side call (which forces ``NO_INPUT_MODE`` — and where the browser has
    already asked), but also a piped or closed stdin: ``input()`` raises there,
    so asking would turn a scripted ``--transcribe`` into a crash. Consent is a
    guard against a surprise 2.9 GB download, not a reason to fail the run.
    """
    if is_whisper_model_cached(model_name):
        return True
    size_mb = whisper_size_mb(model_name) or 0
    size = f" (~{size_mb / 1000:.1f} GB)" if size_mb >= 1000 else f" (~{size_mb} MB)"
    if not size_mb:
        size = ""
    if utils.NO_INPUT_MODE or not _stdin_is_interactive():
        utils.info_print(f"Downloading transcription model '{model_name}'{size}...")
        return True
    utils.warning_print(
        f"The '{model_name}' transcription model{size} is not downloaded yet.",
        details=["It will be downloaded once and stored locally."],
    )
    answer = utils.read_user_input("Download it now? [y/n]\n>> ")
    if answer.strip().lower() in ("y", "yes"):
        return True
    utils.info_print(
        "Skipped. Pick a smaller model with TRANSCRIBE_MODEL (see --settings)."
    )
    return False


def _ensure_av_stub() -> None:
    """Make ``import faster_whisper`` work without PyAV installed.

    ``faster_whisper/audio.py`` does ``import av`` at module scope but only
    *calls* it inside ``decode_audio()``, which clipgen never reaches: every
    ``transcribe()`` call gets a 16 kHz float32 ndarray decoded by the ffmpeg
    CLI (``video.decode_audio_pcm``). PyAV is overridden out of the dependency
    tree in ``pyproject.toml`` because its wheel bundles a second ~40 MB FFmpeg
    clipgen has no use for, so an empty module satisfies the import. Guarded by
    a smoke test in tests/test_transcripts.py so a faster-whisper bump that
    starts *using* ``av`` at import time fails loudly there, not here.
    """
    sys.modules.setdefault("av", types.ModuleType("av"))


@functools.lru_cache(maxsize=1)
def _mps_available() -> bool:
    """True on Apple Silicon when CTranslate2 was built with its Metal backend (4.9+)."""
    import platform

    if sys.platform != "darwin" or platform.machine() != "arm64":
        return False
    try:
        import ctranslate2

        return bool(ctranslate2.get_supported_compute_types("mps"))
    except Exception:
        return False


@functools.lru_cache(maxsize=1)
def _cuda_available() -> bool:
    """True when CTranslate2 sees an NVIDIA GPU, which "auto" then picks itself."""
    if sys.platform == "darwin":
        return False
    try:
        import ctranslate2

        return ctranslate2.get_cuda_device_count() > 0
    except Exception:
        return False


def _resolve_transcribe_device() -> str:
    """Return the device string to hand ``WhisperModel``.

    "auto" means the Mac GPU (CTranslate2's Metal backend, "mps") where it
    exists: on an M4 Pro, an 81-minute session took 86 s with base and 225 s
    with large-v3-turbo, against 112 s and 598 s on the CPU, at the same WER.

    Elsewhere "auto" resolves to CPU when frozen. CTranslate2 picks CUDA itself
    on any NVIDIA machine, but the bundle ships no cuBLAS/cuDNN, so the frozen
    app died at the first inference. Explicit "cpu"/"cuda"/"mps" pass through:
    a user who installed the CUDA runtime is entitled to ask for it.
    """
    device = (config.TRANSCRIBE_DEVICE or "auto").strip().lower()
    if device not in ("auto", "cpu", "cuda", "mps"):
        utils.warning_print(
            f"Unknown TRANSCRIBE_DEVICE {config.TRANSCRIBE_DEVICE!r}; using auto."
        )
        device = "auto"
    if device == "auto" and _mps_available():
        return "mps"
    if device == "auto" and getattr(sys, "frozen", False):
        return "cpu"
    return device


def _resolve_compute_type(device: str) -> str:
    """The Mac GPU runs float16; CTranslate2 resolves int8 to it there anyway, with a warning."""
    compute_type = config.TRANSCRIBE_COMPUTE_TYPE
    if device == "mps" and compute_type.startswith("int8"):
        return "float16"
    return compute_type


# (model name, reason) of the last failed load; None after a good one.
_model_error: tuple[str, str] | None = None


def transcription_model_error() -> str | None:
    """Why the selected model cannot load, or None."""
    if _model_error is not None and _model_error[0] == config.TRANSCRIBE_MODEL:
        return _model_error[1]
    return missing_folder_error(config.TRANSCRIBE_MODEL)


def _find_or_download(
    model_name: str,
    on_progress: Callable[[float], None] | None,
    cancel_flag: Callable[[], bool] | None,
) -> Path | None:
    """Folder to load *model_name* from; None when the user declined the download."""
    path = whisper_model_path(model_name)
    if path is not None:
        return path
    if error := missing_folder_error(model_name):
        raise WhisperModelError(error)
    if not _confirm_model_download(model_name):
        return None
    label = f"Downloading transcription model '{model_name}'"
    with utils.progress_scope(label, total=100) as scope:

        def _relay(done: float) -> None:
            scope.update(completed=done * 100)
            if on_progress is not None:
                on_progress(done)

        return download_whisper_model(
            model_name, on_progress=_relay, cancel_flag=cancel_flag
        )


def _load_model(
    model_name: str | None = None,
    *,
    on_download: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
) -> Any:
    """``_load_model_files``, remembering why it failed for the status endpoint."""
    global _model_error
    try:
        model = _load_model_files(model_name, on_download, cancel_flag)
    except _TranscriptionCancelled:
        raise
    except Exception as exc:
        _model_error = (model_name or config.TRANSCRIBE_MODEL, str(exc))
        raise
    _model_error = None
    return model


def _load_model_files(
    model_name: str | None,
    on_download: Callable[[float], None] | None,
    cancel_flag: Callable[[], bool] | None,
) -> Any:
    """Lazy-load the WhisperModel, caching it for reuse (thread-safe).

    When *model_name* is None, uses ``config.TRANSCRIBE_MODEL``. Passing a
    different name swaps the cached model — as does changing any other setting
    the construction reads (device, compute type, thread count); see
    :func:`_model_load_key`.

    ``WhisperModel`` always gets a folder: given a name, it asks Hugging Face
    for a newer revision on every load, installed or not.
    """
    global _cached_model, _cached_model_name, _cached_model_key

    if utils.ai_blocked("transcription"):
        utils.warning_print(utils.ai_off_message("transcription"))
        return None
    model_name = model_name or config.TRANSCRIBE_MODEL
    load_key = _model_load_key(model_name)
    if _cached_model is not None and _cached_model_key == load_key:
        profiling.count("transcribe.model_cache.hit")
        return _cached_model

    # Outside the load lock, so a cancelled task never waits for a download.
    folder = _find_or_download(model_name, on_download, cancel_flag)
    if folder is None:
        return None

    # Lock-wait n counts fast-path misses; a high n means settings churn is thrashing the cache.
    _t_lock = time.perf_counter() if config.PROFILING else 0.0
    with _model_load_lock:
        if _t_lock:
            profiling.add("transcribe.model_lock_wait", time.perf_counter() - _t_lock)
        if _cached_model is not None and _cached_model_key == load_key:
            # Another thread loaded it while we waited: still a hit.
            profiling.count("transcribe.model_cache.hit")
            return _cached_model
        profiling.count("transcribe.model_cache.miss")

        try:
            # Its voice detection imports onnxruntime later, on its own.
            config.load_onnxruntime()
            _ensure_av_stub()
            import faster_whisper  # noqa: F401
        except ImportError:
            utils.error_print(
                "faster-whisper is not installed.",
                details=["Install it with: uv add faster-whisper"],
            )
            return None

        def _do_load() -> Any:
            # Read load_key, not config: the cache key must match what was built.
            _name, device, compute_type, threads, jobs = load_key
            load_kwargs: dict[str, Any] = {
                "compute_type": compute_type,
                "device": device,
            }
            if threads > 0:
                load_kwargs["cpu_threads"] = threads
            # One replica per concurrent job; weights are shared, each adds ~250 MB.
            if jobs > 1:
                load_kwargs["num_workers"] = jobs
            with profiling.span("transcribe.model_load"):
                try:
                    return _build_model(folder, load_kwargs)
                except Exception as exc:
                    if device != "mps":
                        raise
                    # The Metal backend is experimental; the CPU always works.
                    utils.warning_print(f"GPU transcription failed ({exc}); using CPU.")
                    load_kwargs.update(device="cpu", compute_type="int8")
                    load_kwargs["cpu_threads"] = _auto_cpu_threads()
                    return _build_model(folder, load_kwargs)

        global _model_loading
        _model_loading = True
        try:
            # gc.collect() also prods CUDA/MPS to free the old weights.
            if _cached_model is not None:
                import gc

                _cached_model = None
                _cached_model_name = None
                _cached_model_key = None
                gc.collect()

            where = {"mps": "Mac GPU", "cuda": "GPU"}.get(load_key[1], "CPU")
            utils.info_print(f"Loading transcription model '{model_name}' ({where})...")
            started = time.monotonic()
            try:
                _cached_model = utils.run_with_spinner(
                    "Loading transcription model...", _do_load
                )
            except Exception as exc:
                raise WhisperModelError(
                    f"Could not load Whisper model '{model_name}' ({exc}). "
                    "Reinstall it if this repeats."
                ) from exc
            took = time.monotonic() - started
            if took > _SLOW_MODEL_LOAD_SECONDS:
                # A model loads in a second; name the outlier for diagnosis.
                utils.warning_print(
                    f"Transcription model '{model_name}' took {took:.0f}s to load."
                )
            _cached_model_name = model_name
            _cached_model_key = load_key
            return _cached_model
        finally:
            _model_loading = False


def _build_model(folder: Path, load_kwargs: dict[str, Any]) -> Any:
    """Build a ``WhisperModel`` from *folder* without a network lookup."""
    from faster_whisper import WhisperModel

    if (folder / "tokenizer.json").is_file():
        return WhisperModel(str(folder), local_files_only=True, **load_kwargs)
    # Without its own tokenizer the class would fetch one; hand it ours in memory.
    tokenizer = _tokenizer_file(folder)
    if tokenizer is None:
        raise WhisperModelError(f"Whisper model has no tokenizer: {folder}")
    files = {
        p.name: p.read_bytes()
        for pattern in _WHISPER_ALLOW_PATTERNS
        for p in folder.glob(pattern)
    }
    files["tokenizer.json"] = tokenizer.read_bytes()
    return WhisperModel(str(folder), files=files, **load_kwargs)


def _build_transcribe_kwargs(
    *,
    language: str | None,
    initial_prompt: str,
    hotwords: str | None = None,
) -> dict[str, Any]:
    """Return keyword arguments for ``WhisperModel.transcribe`` from config.

    *hotwords* is the study glossary. Unlike ``initial_prompt``, faster-whisper
    re-prepends it to every 30 s window, so it does not decay as context fills;
    it is truncated at half the prompt budget and ignored when ``prefix`` is set
    (clipgen never sets ``prefix``). Omitted entirely when empty, so a study
    without terms decodes with the exact same arguments as before.
    """
    kwargs: dict[str, Any] = {
        "beam_size": config.TRANSCRIBE_BEAM_SIZE,
        "language": language,
        "initial_prompt": initial_prompt,
        "vad_filter": config.TRANSCRIBE_VAD_THRESHOLD > 0,
        "no_speech_threshold": config.TRANSCRIBE_NO_SPEECH_THRESHOLD,
        "log_prob_threshold": config.TRANSCRIBE_LOG_PROB_THRESHOLD,
        "compression_ratio_threshold": config.TRANSCRIBE_COMPRESSION_RATIO_THRESHOLD,
        "condition_on_previous_text": config.TRANSCRIBE_CONDITION_ON_PREVIOUS_TEXT,
    }
    if hotwords:
        kwargs["hotwords"] = hotwords
    # Recall-safe VAD: low threshold plus padding keeps quiet speech. faster-whisper fills the remaining VadOptions.
    if kwargs["vad_filter"]:
        kwargs["vad_parameters"] = {
            "threshold": config.TRANSCRIBE_VAD_THRESHOLD,
            "speech_pad_ms": config.TRANSCRIBE_VAD_SPEECH_PAD_MS,
            "min_silence_duration_ms": config.TRANSCRIBE_VAD_MIN_SILENCE_MS,
        }
    if config.TRANSCRIBE_WORD_TIMESTAMPS:
        kwargs["word_timestamps"] = True
    hall_silence = config.TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD
    if hall_silence > 0:
        kwargs["hallucination_silence_threshold"] = hall_silence
        # faster-whisper requires word timing for the silence skip, even with TRANSCRIBE_WORD_TIMESTAMPS off.
        kwargs["word_timestamps"] = True
    return kwargs


def _resolve_audio_index(video_path: str, requested: int | None) -> int:
    """Resolve which audio stream to transcribe: explicit index, else auto-detect.

    An explicit *requested* index (including 0) always wins. ``None`` runs
    ``video.pick_speech_audio_track`` over the file's track names, so a session
    whose participant mic landed on track 2 transcribes the mic rather than the
    system audio. The probe is cached by (path, mtime_ns) in video.py, so callers
    that already probed pay a dict lookup, not a second probe.
    """
    if requested is not None:
        return requested
    import video as video_mod

    props = video_mod.probe_video_properties(video_path)
    tracks = (props or {}).get("audio_tracks") or []
    return video_mod.pick_speech_audio_track(tracks)


# ---------------------------------------------------------------------------
# Line mending: whole sentences per line
# ---------------------------------------------------------------------------

# A line ending without a sentence mark (Latin, CJK, Arabic, Hindi) continues.
_SENTENCE_END = re.compile(r"[.?!…。？！．؟।][\"'”’)\]」』）]*$")
# Scripts written without spaces between words: Chinese, Japanese, Thai, Lao, Khmer.
_NO_SPACE = re.compile(
    r"[\u3000-\u30ff\u3400-\u9fff\uf900-\ufaff\uff00-\uffef\u0e00-\u0eff\u1780-\u17ff]"
)


def _join_text(left: str, right: str) -> str:
    """Join two pieces of text, without a space between characters of unspaced scripts."""
    if not left or not right:
        return left or right
    if _NO_SPACE.match(left[-1]) or _NO_SPACE.match(right[0]):
        return left + right
    return f"{left} {right}"


def _words_text(line: TranscriptSegment, first: int, last: int) -> str:
    """Text of words *first* to *last*, sliced so hyphens, CJK and spacing survive."""
    words = line["words"]
    ends, at = [0], 0
    for w in words[:last]:
        found = line["text"].find(w["text"], at)
        if found < 0:
            return functools.reduce(
                _join_text, (w["text"] for w in words[first:last]), ""
            )
        at = found + len(w["text"])
        ends.append(at)
    return line["text"][ends[first] : ends[last]].strip()


_MEND_GAP_S = 1.5  # a longer pause between lines keeps them apart
_MEND_SPLIT_OVER = 30  # merged lines longer than this split at sentence ends
_MEND_MIN_PIECE = 8  # fewest words in a piece of a split line
_MEND_RUN_ON = 60  # a run-on without sentence ends is cut at its widest pause


def _line_mender(
    emit: Callable[[TranscriptSegment], None],
) -> tuple[Callable[[TranscriptSegment], None], Callable[[], None]]:
    """Return ``(feed, flush)`` that rebuild decoded lines into whole sentences.

    Whisper breaks think-aloud speech mid-sentence, and more so on the Mac
    GPU (46% of base's lines on an 81-minute session, against 32% on CPU).
    A line that ends mid-sentence merges with the next when the pause between
    them is short; a long merged line then splits at its sentence ends, timed
    by its words. Lines Whisper ended itself pass through whole, paragraphs
    included. Speaker labels, which run per line, get whole sentences.

    A line is held until the next one arrives, so streaming lags one line;
    *flush* emits the last. Without word timing, lines merge but never split.
    """
    pending: list[TranscriptSegment] = []
    merged = [False]  # whether pending[0] holds more than one decoded line

    def _piece(
        words: list[TranscriptWord], text: str, end: float | None = None
    ) -> None:
        emit(
            TranscriptSegment(
                start=words[0]["start"],
                end=words[-1]["end"] if end is None else end,
                text=text,
                words=words,
            )
        )

    def _release(line: TranscriptSegment) -> None:
        words = line.get("words") or []
        if not merged[0] or len(words) <= _MEND_SPLIT_OVER:
            emit(line)
            return
        pieces: list[list[TranscriptWord]] = [[]]
        for i, w in enumerate(words):
            pieces[-1].append(w)
            if (
                _SENTENCE_END.search(w["text"])
                and len(pieces[-1]) >= _MEND_MIN_PIECE
                and len(words) - i - 1 >= _MEND_MIN_PIECE
            ):
                pieces.append([])
        if not pieces[-1]:
            pieces.pop()
        first = 0
        for n, piece in enumerate(pieces):
            while len(piece) > _MEND_RUN_ON:
                cut = max(
                    range(_MEND_MIN_PIECE, len(piece) - _MEND_MIN_PIECE),
                    key=lambda k, p=piece: p[k]["start"] - p[k - 1]["start"],
                )
                _piece(piece[:cut], _words_text(line, first, first + cut))
                first += cut
                piece = piece[cut:]
            last_end = line["end"] if n == len(pieces) - 1 else None
            _piece(piece, _words_text(line, first, first + len(piece)), last_end)
            first += len(piece)

    def feed(segment: TranscriptSegment) -> None:
        if pending:
            prev = pending[0]
            words_ok = bool(prev.get("words")) == bool(segment.get("words"))
            # Without words a merged line could never split again, so cap it.
            room = bool(segment.get("words")) or (
                len(prev["text"].split()) < _MEND_RUN_ON
                and len(prev["text"]) < _MEND_RUN_ON * 6
            )
            recent = prev.get("words", [])[-_MEND_RUN_ON:]
            run_on = len(recent) == _MEND_RUN_ON and not any(
                _SENTENCE_END.search(w["text"]) for w in recent
            )
            if (
                not _SENTENCE_END.search(prev["text"])
                and segment["start"] - prev["end"] < _MEND_GAP_S
                and words_ok
                and room
                and not run_on
            ):
                prev["text"] = _join_text(prev["text"], segment["text"])
                prev["end"] = segment["end"]
                if segment.get("words"):
                    prev["words"] = [*prev.get("words", []), *segment["words"]]
                merged[0] = True
                return
            _release(pending.pop())
        pending.append(segment)
        merged[0] = False

    def flush() -> None:
        if pending:
            _release(pending.pop())

    return feed, flush


# ---------------------------------------------------------------------------
# Energy edge-snap (TRANSCRIBE_EDGE_SNAP)
# ---------------------------------------------------------------------------

# RMS framing: frames are whole hops, so frame energy is a sum of hop energies.
_SNAP_FRAME_HOPS = 3  # 30 ms frames
_SNAP_HOP_MS = 10
# Bail when speech/noise contrast is below this; snapping would only guess.
_SNAP_MIN_DYNAMIC_RANGE_DB = 12.0
# Per-segment search windows and clamps, in seconds.
_SNAP_START_BACK_S = 0.15  # how far before the nominal start to look for onset
_SNAP_START_FWD_S = 0.35  # how far after it (VAD pad slack lives here)
_SNAP_END_BACK_S = 0.60  # how far back from the nominal end to trim
_SNAP_LEAD_IN_S = 0.03  # breathing room kept before the detected onset
_SNAP_RELEASE_S = 0.06  # room kept after the last speech frame (fricative tails)
_SNAP_MIN_SEGMENT_S = 0.10
_SNAP_ONSET_FRAMES = 3  # sustained frames (30 ms) required to call it speech
_SNAP_OFFSET_FRAMES = 2
_SNAP_WORD_MARGIN_S = 0.05  # never move a segment edge past its edge word


def _build_energy_snapper(
    audio: Any, sample_rate: int = 16000
) -> Callable[[TranscriptSegment, float], None] | None:
    """Build a per-segment edge snapper from the decoded PCM's RMS envelope.

    Returns a ``snap(segment, prev_end)`` callable that mutates the segment's
    ``start``/``end`` in place: the start moves to the measured speech onset
    (within a bounded window, never before *prev_end*), the end is trimmed back
    to the last speech frame — **trim only, never extend**, which keeps the
    snap independent of the not-yet-decoded next segment (streaming-safe) and
    matches the direction Whisper errs in. Returns ``None`` (snap disabled for
    this file) for sub-second audio or low speech/noise contrast.

    Deliberate v1 non-goal: interior word boundaries are not snapped. DTW
    interiors are mutually consistent and the karaoke highlight sweeps to the
    *next* word's start, so interior end-overshoot is invisible — while
    energy-snapping every word risks eating soft onsets (/f/, /s/) for no
    visible gain. Only segment edges (and the edge words' clamps) move.
    """
    import numpy as np

    if audio is None or len(audio) < sample_rate:
        return None
    hop = sample_rate * _SNAP_HOP_MS // 1000
    frame = hop * _SNAP_FRAME_HOPS
    n_hops = len(audio) // hop
    n_frames = n_hops - (_SNAP_FRAME_HOPS - 1)
    if n_frames < _SNAP_ONSET_FRAMES:
        return None
    # Per-hop energy in float64 via einsum, without a float64 copy of the samples.
    blocks = audio[: n_hops * hop].reshape(n_hops, hop)
    hop_energy = np.einsum("ij,ij->i", blocks, blocks, dtype=np.float64)
    frame_energy = hop_energy[:n_frames].copy()
    for k in range(1, _SNAP_FRAME_HOPS):
        frame_energy += hop_energy[k : k + n_frames]
    db = 10.0 * np.log10(frame_energy / frame + 1e-16)
    noise_floor = float(np.percentile(db, 10))
    speech_ref = float(np.percentile(db, 90))
    if speech_ref - noise_floor < _SNAP_MIN_DYNAMIC_RANGE_DB:
        return None
    threshold = max(noise_floor + 6.0, noise_floor + 0.35 * (speech_ref - noise_floor))
    speech = db >= threshold
    hop_s = hop / sample_rate
    frame_s = frame / sample_rate

    def _frame_at(t: float) -> int:
        return min(max(int(t / hop_s), 0), n_frames - 1)

    def snap(segment: TranscriptSegment, prev_end: float) -> None:
        start = segment["start"]
        end = segment["end"]
        words = segment.get("words")

        # Start: first sustained speech run near the nominal start; none → unchanged.
        new_start = start
        lo = _frame_at(max(start - _SNAP_START_BACK_S, prev_end, 0.0))
        hi = _frame_at(min(start + _SNAP_START_FWD_S, end))
        run = 0
        for i in range(lo, hi + 1):
            if speech[i]:
                run += 1
                if run >= _SNAP_ONSET_FRAMES:
                    cand = (i - _SNAP_ONSET_FRAMES + 1) * hop_s - _SNAP_LEAD_IN_S
                    # Ceilings first, floors last: playhead sync assumes non-overlapping segments, so prev_end always wins.
                    if words:
                        cand = min(cand, words[0]["end"] - _SNAP_WORD_MARGIN_S)
                    cand = min(cand, end - _SNAP_MIN_SEGMENT_S)
                    new_start = max(cand, prev_end, 0.0)
                    break
            else:
                run = 0

        # End: last sustained speech run, trim only; none → unchanged (quiet trailing speech survives).
        new_end = end
        floor_t = new_start + _SNAP_MIN_SEGMENT_S
        if words:
            floor_t = max(floor_t, words[-1]["start"] + _SNAP_WORD_MARGIN_S)
        lo = _frame_at(max(end - _SNAP_END_BACK_S, floor_t))
        hi = _frame_at(end)
        run = 0
        for i in range(hi, lo - 1, -1):
            if speech[i]:
                run += 1
                if run >= _SNAP_OFFSET_FRAMES:
                    last = i + _SNAP_OFFSET_FRAMES - 1
                    cand = last * hop_s + frame_s + _SNAP_RELEASE_S
                    new_end = min(end, max(cand, new_start + _SNAP_MIN_SEGMENT_S))
                    break
            else:
                run = 0

        segment["start"] = round(new_start, 3)
        segment["end"] = round(new_end, 3)
        if words:
            # Clamp edge words into the span, then keep word times monotonic.
            words[0]["start"] = max(words[0]["start"], segment["start"])
            words[-1]["end"] = min(words[-1]["end"], segment["end"])
            prev = segment["start"]
            for w in words:
                w["start"] = max(w["start"], prev)
                w["end"] = max(w["end"], w["start"])
                prev = w["end"]

    return snap


def _flush_transcribe_profile(
    name: str,
    *,
    prepare_s: float,
    decode_s: float,
    decode_max: float,
    n_segments: int,
    callback_s: float,
    callback_max: float,
    n_callbacks: int,
    audio_s: float,
    info: Any,
) -> None:
    """Flush one transcription's accumulated timings plus a per-run summary line.

    The realtime factor is computed against ``prepare + decode``, never decode
    alone. VAD shrinks decode and hides its own cost in prepare, so a
    decode-only ratio *improves* whenever VAD is enabled — it would endorse
    VAD (``TRANSCRIBE_VAD_THRESHOLD``) no matter what the setting actually did.

    The numerator is the last segment's ``end``, not ``info.duration``, because
    it stays correct on the cancelled path: a run stopped ten minutes into an
    hour-long file reports a true 10-min/wall ratio, where ``info.duration``
    would report a wildly optimistic 60-min/wall one. ``file=`` is printed
    alongside so a truncated run is visible (``audio`` << ``file``), and
    ``vad=`` gives the VAD win directly as ``vad/file``.
    """
    profiling.add("transcribe.decode", decode_s, n_segments, peak=decode_max)
    profiling.add("transcribe.callback", callback_s, n_callbacks, peak=callback_max)

    file_s = float(getattr(info, "duration", 0.0) or 0.0)
    vad_s = float(getattr(info, "duration_after_vad", 0.0) or 0.0)
    extra = f"audio={audio_s:.1f}s  file={file_s:.1f}s"
    if vad_s:
        extra += f"  vad={vad_s:.1f}s"
    wall = prepare_s + decode_s
    if wall > 0 and audio_s > 0:
        extra += f"  xrt={audio_s / wall:.1f}x"
    profiling.scan_summary(
        name,
        [
            ("prepare", prepare_s, 1),
            ("decode", decode_s, n_segments),
            ("callback", callback_s, n_callbacks),
        ],
        kind="whisper",
        extra=extra,
    )


def transcribe_video(
    video_path: str,
    *,
    model_name: str | None = None,
    language: str | None = None,
    audio_index: int | None = None,
    initial_prompt: str | None = None,
    context_keywords: list[str] | None = None,
    known_terms: list[str] | None = None,
    on_segment: Callable[[float, "TranscriptSegment"], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    start_seconds: float | None = None,
    end_seconds: float | None = None,
) -> TranscriptResult | None:
    """Transcribe a video file and return timestamped segments.

    Args:
        video_path: Path to the video file.
        model_name: Whisper model size override (e.g. "tiny", "large-v3").
            None uses ``config.TRANSCRIBE_MODEL``.
        language: Language code (e.g. "en"). None = auto-detect.
        audio_index: Which audio stream (``0:a:N``) to transcribe. None
            auto-detects a speech-looking track from the stream names.
        start_seconds / end_seconds: Optional window — only this span of the
            file is decoded and transcribed (in/out markers). Returned segment
            times are still on the *file's* timeline: the decode is
            window-relative (input-side ``-ss`` zeroes PTS), so the loop below
            runs in window time and each finished segment is shifted by
            ``start_seconds`` before it is stored or streamed.
        initial_prompt: Override the default initial prompt.
        context_keywords: Extra keywords to append to the prompt.
        known_terms: Study glossary passed to Whisper as hotwords.
        on_segment: Optional callback invoked after each segment with the
            segment's end time (seconds) and the TranscriptSegment.
            Useful for progress tracking and streaming partial results.
        cancel_flag: Optional callable checked at each safe boundary —
            before/after the (slow) model load and between segments. When it
            returns True, transcription aborts with ``_TranscriptionCancelled``
            instead of waiting for the next ``on_segment`` callback. faster-
            whisper exposes no hard abort, so cancellation is cooperative.

    Spans longer than ``TRANSCRIBE_WINDOW_SECONDS`` run as consecutive
    windows (see :func:`_window_cuts`): faster-whisper builds features for the
    whole array it is handed, ~1 MB per audio-second, so a three-hour file
    peaked at 7.8 GB. Each window reuses the in/out-marker path, so times stay
    on the file's timeline; a detected language carries forward. Later
    windows start ``_WINDOW_OVERLAP_SECONDS`` early and keep only segments
    from their cut on: a window that opens without context can skip a whole
    30 s chunk.

    Returns:
        TranscriptResult with segments, or None on failure.
    """
    # Before the DEBUGGING stub, so the switch holds in debug runs too.
    if utils.ai_blocked("transcription"):
        utils.warning_print(utils.ai_off_message("transcription"))
        return None
    span_kwargs: dict[str, Any] = {
        "model_name": model_name,
        "initial_prompt": initial_prompt,
        "context_keywords": context_keywords,
        "known_terms": known_terms,
        "on_segment": on_segment,
        "cancel_flag": cancel_flag,
    }
    window = float(config.TRANSCRIBE_WINDOW_SECONDS or 0)
    begin = max(0.0, start_seconds or 0.0)
    end = end_seconds
    if window > 0 and end is None and not config.DEBUGGING:
        import video as video_mod

        total = video_mod.get_file_duration(str(video_path))
        end = float(total) if total else None
    # A tail under half a window rides with the last one.
    if window <= 0 or end is None or end - begin <= window * 1.5:
        return _transcribe_span(
            video_path,
            language=language,
            audio_index=audio_index,
            start_seconds=start_seconds,
            end_seconds=end_seconds,
            **span_kwargs,
        )
    idx = _resolve_audio_index(video_path, audio_index)
    bounds = [begin, *_window_cuts(video_path, idx, begin, end, window)]
    merged: list[TranscriptSegment] = []
    lang = language
    result: TranscriptResult | None = None
    for i, cut in enumerate(bounds):
        last = i == len(bounds) - 1
        # Warm-up overlap: a context-free window start can skip a 30 s chunk.
        lo = cut if i == 0 else max(begin, cut - _WINDOW_OVERLAP_SECONDS)
        window_kwargs = dict(span_kwargs)
        if on_segment is not None:
            window_kwargs["on_segment"] = _segments_from(cut if i else None, on_segment)
        result = _transcribe_span(
            video_path,
            language=lang,
            # The first window keeps the caller's choice so auto-selection is reported.
            audio_index=audio_index if i == 0 else idx,
            start_seconds=lo or None,
            # The probed duration is whole seconds; the last window reads to EOF.
            end_seconds=end_seconds if last else bounds[i + 1],
            **window_kwargs,
        )
        if result is None:
            return None
        for seg in result["segments"]:
            kept = seg if i == 0 else _clip_to_cut(seg, cut)
            if kept is not None:
                merged.append(kept)
        lang = lang or result["language"]
    assert result is not None
    return TranscriptResult(
        segments=merged,
        language=lang or result["language"],
        source_file=str(video_path),
        model=result["model"],
    )


# Window cuts move to the quietest moment within this many seconds.
_CUT_SEARCH_SECONDS = 15.0
# Each later window starts this early; its segments before the cut are dropped.
_WINDOW_OVERLAP_SECONDS = 60.0


def _clip_to_cut(segment: TranscriptSegment, cut: float) -> TranscriptSegment | None:
    """The part of *segment* from *cut* on; None when nothing is left.

    A straddling segment keeps its words from the cut, or the whole segment
    when it has no words and its midpoint is past the cut.
    """
    if segment["start"] >= cut:
        return segment
    if segment["end"] <= cut:
        return None
    words = segment.get("words")
    if not words:
        return segment if segment["start"] + segment["end"] > 2 * cut else None
    first = next((i for i, w in enumerate(words) if w["start"] >= cut), None)
    if first is None:
        return None
    return {
        **segment,
        "start": words[first]["start"],
        "text": _words_text(segment, first, len(words)),
        "words": words[first:],
    }


def _segments_from(
    cut: float | None, on_segment: Callable[[float, "TranscriptSegment"], None]
) -> Callable[[float, "TranscriptSegment"], None]:
    """Forward the part of each segment from *cut* on (all when None)."""

    def forward(end_time: float, segment: "TranscriptSegment") -> None:
        kept = segment if cut is None else _clip_to_cut(segment, cut)
        if kept is not None:
            on_segment(end_time, kept)

    return forward


def _window_cuts(
    video_path: str, audio_index: int, begin: float, end: float, window: float
) -> list[float]:
    """Cut points every *window* seconds, each moved into the nearest pause.

    A cut mid-word would split it across two windows; snapping to the
    lowest-energy 100 ms within ``±_CUT_SEARCH_SECONDS`` lands it in a pause
    almost always. Only that short span is decoded per cut.
    """
    cuts: list[float] = []
    target = begin + window
    while end - target > window * 0.5:
        cut = _quiet_point(video_path, audio_index, target, _CUT_SEARCH_SECONDS)
        cuts.append(round(max(cut, (cuts[-1] if cuts else begin) + 1.0), 3))
        target = cuts[-1] + window
    return cuts


def _quiet_point(
    video_path: str, audio_index: int, around: float, radius: float
) -> float:
    """The lowest-RMS 100 ms frame within ``around ± radius``; *around* on failure."""
    import numpy as np

    import video as video_mod

    lo = max(0.0, around - radius)
    pcm = video_mod.decode_audio_pcm(
        str(video_path), audio_index, start_seconds=lo, duration_seconds=2 * radius
    )
    hop = 16000 // 10  # decode_audio_pcm is 16 kHz mono
    if pcm is None or len(pcm) < hop:
        return around
    frames = pcm[: len(pcm) // hop * hop].reshape(-1, hop)
    rms = np.sqrt(np.mean(frames.astype(np.float64) ** 2, axis=1))
    return lo + (int(np.argmin(rms)) + 0.5) * 0.1


def _transcribe_span(
    video_path: str,
    *,
    model_name: str | None = None,
    language: str | None = None,
    audio_index: int | None = None,
    initial_prompt: str | None = None,
    context_keywords: list[str] | None = None,
    known_terms: list[str] | None = None,
    on_segment: Callable[[float, "TranscriptSegment"], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    start_seconds: float | None = None,
    end_seconds: float | None = None,
) -> TranscriptResult | None:
    """One faster-whisper pass over a span; :func:`transcribe_video` documents the arguments."""
    resolved_model = model_name or config.TRANSCRIBE_MODEL
    if config.DEBUGGING:
        return TranscriptResult(
            segments=[],
            language=language or "en",
            source_file=str(video_path),
            model=resolved_model,
        )

    def _is_cancelled() -> bool:
        return cancel_flag is not None and cancel_flag()

    if _is_cancelled():
        raise _TranscriptionCancelled

    # No audio stream: faster-whisper would raise an opaque "tuple index out of range".
    import video as video_mod

    props = video_mod.probe_video_properties(video_path)
    tracks: list[dict[str, Any]] = (props or {}).get("audio_tracks") or []
    if props is not None and not tracks:
        utils.warning_print(
            f"No audio stream in {Path(video_path).name} — skipping transcription."
        )
        return None

    idx = _resolve_audio_index(video_path, audio_index)
    if tracks and not 0 <= idx < len(tracks):
        utils.warning_print(
            f"{Path(video_path).name} has {len(tracks)} audio track(s); "
            f"track {idx + 1} was requested — skipping transcription."
        )
        return None
    if audio_index is None and idx > 0:
        utils.verbose_print(
            f"Auto-selected audio track {idx + 1} "
            f"({tracks[idx].get('label') or 'unnamed'}) in {Path(video_path).name}"
        )

    try:
        model = _load_model(resolved_model, cancel_flag=cancel_flag)
    except WhisperModelError as exc:
        utils.error_print(str(exc))
        return None
    if model is None:
        return None
    if _is_cancelled():
        raise _TranscriptionCancelled

    prompt = initial_prompt or config.TRANSCRIBE_INITIAL_PROMPT
    if context_keywords:
        prompt = f"{prompt} Key terms: {', '.join(context_keywords)}."

    lang = language or config.TRANSCRIBE_LANGUAGE

    # Decode via ffmpeg ourselves: PyAV is absent (see _ensure_av_stub) and reads only stream 0.
    win_start = max(0.0, start_seconds or 0.0)
    win_duration = end_seconds - win_start if end_seconds is not None else None
    audio_source = video_mod.decode_audio_pcm(
        str(video_path),
        idx,
        start_seconds=win_start or None,
        duration_seconds=win_duration,
    )
    if audio_source is None:
        # Never fall back to another track: transcribing the wrong audio looks like a clipgen bug.
        utils.warning_print(
            f"Could not decode audio track {idx + 1} from "
            f"{Path(video_path).name} — skipping transcription."
        )
        return None
    if _is_cancelled():
        raise _TranscriptionCancelled

    try:
        snapper = None
        if config.TRANSCRIBE_EDGE_SNAP:
            with profiling.span("transcribe.energy_envelope"):
                snapper = _build_energy_snapper(audio_source)
        transcribe_kwargs = _build_transcribe_kwargs(
            language=lang,
            initial_prompt=prompt,
            hotwords=", ".join(known_terms) if known_terms else None,
        )
        # Not free: VAD, features and language detection run eagerly here, so TRANSCRIBE_VAD_* costs land here.
        with profiling.span("transcribe.prepare"):
            _t_prepare = time.perf_counter()
            segments_iter, info = model.transcribe(audio_source, **transcribe_kwargs)
            _prepare_s = time.perf_counter() - _t_prepare
        if _is_cancelled():
            raise _TranscriptionCancelled
        segments: list[TranscriptSegment] = []
        # Profiling accumulates in locals; the finally flush keeps a cancelled run's numbers (see profiling.py).
        _prof = config.PROFILING
        _dec_s = _dec_max = 0.0
        _n_seg = 0
        _audio_s = 0.0
        _t_last = time.perf_counter() if _prof else 0.0
        _prev_end = [0.0]  # last kept segment's (snapped) end; start-snap floor
        _cb = {"s": 0.0, "max": 0.0, "n": 0}

        def _emit(segment: TranscriptSegment) -> None:
            # Snap before streaming so partials equal the final list.
            if snapper is not None:
                snapper(segment, _prev_end[0])
            # Snapper and _prev_end work in window-relative time; shift to the file timeline afterwards.
            _prev_end[0] = segment["end"]
            if win_start:
                segment = _shift_segment(segment, win_start)
            segments.append(segment)
            if on_segment is not None:
                t_cb = time.perf_counter() if _prof else 0.0
                on_segment(segment["end"], segments[-1])
                if _prof:
                    dt = time.perf_counter() - t_cb
                    _cb["s"] += dt
                    _cb["max"] = max(_cb["max"], dt)
                    _cb["n"] += 1

        feed_line, flush_lines = _line_mender(_emit)
        try:
            for seg in segments_iter:
                if _prof:
                    _t_pull = time.perf_counter()
                    _dt = _t_pull - _t_last
                    _dec_s += _dt
                    _dec_max = max(_dec_max, _dt)
                    _n_seg += 1
                    _audio_s = seg.end  # decode watermark, incl. empty segments
                if _is_cancelled():
                    raise _TranscriptionCancelled
                text = seg.text.strip()
                # Not `if not text: continue`: the re-stamp below must run for empty segments too.
                if text:
                    # Prefer word bounds: segment bounds include the VAD pad, word bounds don't.
                    words = [
                        TranscriptWord(
                            start=round(w.start, 2),
                            end=round(w.end, 2),
                            text=w.word.strip(),
                        )
                        for w in (getattr(seg, "words", None) or [])
                        if w.word.strip()
                    ]
                    segment = TranscriptSegment(
                        start=words[0]["start"] if words else seg.start,
                        end=words[-1]["end"] if words else seg.end,
                        text=text,
                    )
                    if words:
                        segment["words"] = words
                    feed_line(segment)
                if _prof:
                    _t_last = time.perf_counter()
            flush_lines()
        finally:
            if _prof:
                _flush_transcribe_profile(
                    Path(video_path).name,
                    prepare_s=_prepare_s,
                    decode_s=_dec_s,
                    decode_max=_dec_max,
                    n_segments=_n_seg,
                    callback_s=_cb["s"],
                    callback_max=_cb["max"],
                    n_callbacks=_cb["n"],
                    audio_s=_audio_s,
                    info=info,
                )
        detected_lang = (
            info.language if hasattr(info, "language") else (lang or "unknown")
        )
        return TranscriptResult(
            segments=segments,
            language=detected_lang,
            source_file=str(video_path),
            model=resolved_model,
        )
    except _TranscriptionCancelled:
        raise
    except Exception as exc:
        import traceback

        utils.warning_print(
            f"Transcription failed for {Path(video_path).name}: {exc}",
            details=traceback.format_exc().rstrip().splitlines(),
        )
        return None


def _shift_segment(segment: TranscriptSegment, offset: float) -> TranscriptSegment:
    """Return a copy of *segment* with start/end (and any words) shifted by *offset*."""
    shifted: TranscriptSegment = {
        **segment,
        "start": segment["start"] + offset,
        "end": segment["end"] + offset,
    }
    words = segment.get("words")
    if words:
        shifted["words"] = [
            TranscriptWord(
                start=round(w["start"] + offset, 2),
                end=round(w["end"] + offset, 2),
                text=w["text"],
            )
            for w in words
        ]
    return shifted


def transcribe_timeline(
    timeline: list[tuple[str, int, int]],
    *,
    model_name: str | None = None,
    language: str | None = None,
    audio_index: int | None = None,
    context_keywords: list[str] | None = None,
    known_terms: list[str] | None = None,
    on_segment: Callable[[float, "TranscriptSegment"], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    start_seconds: float | None = None,
    end_seconds: float | None = None,
) -> TranscriptResult | None:
    """Transcribe an ordered set of source-video parts as one continuous timeline.

    For a participant whose session spans several files (see
    ``video.build_source_timeline``): each part is transcribed independently,
    then its segment times are shifted by the part's cumulative start so the
    merged result lands on the participant's global timeline (matching clip
    artifact times). Returns ``None`` if any part fails. A single-element
    timeline is just a normal transcription at offset 0.

    ``on_segment``/``cancel_flag`` are forwarded to each part's transcription so
    live progress streaming and cancellation work for multi-part jobs; the
    reported end time and segment times are shifted to the global timeline.

    ``start_seconds``/``end_seconds`` are *global*-timeline bounds (in/out
    markers): each part gets the window intersected against its own span, and a
    part wholly outside the window is skipped — skipped is not failed, so only
    a part that was actually attempted can abort the job.
    """
    merged: list[TranscriptSegment] = []
    out_language = ""
    out_model = ""
    # Resolve the track once from the first part; per-part auto-detect could splice two microphones.
    resolved_audio_index = (
        _resolve_audio_index(timeline[0][0], audio_index) if timeline else 0
    )
    for path, duration, cumulative in timeline:
        # Skip parts wholly outside the global window before any work.
        if start_seconds is not None and start_seconds >= cumulative + duration:
            continue
        if end_seconds is not None and end_seconds <= cumulative:
            continue
        local_start = max(0.0, (start_seconds or 0.0) - cumulative) or None
        local_end: float | None = None
        if end_seconds is not None and end_seconds - cumulative < duration:
            local_end = end_seconds - cumulative
        part_on_segment: Callable[[float, TranscriptSegment], None] | None = None
        if on_segment is not None:
            inner = on_segment

            # Rebase this part's segment times onto the stitched timeline (default-arg captures).
            def part_on_segment(
                end_time: float,
                segment: "TranscriptSegment",
                _cum: int = cumulative,
                _cb: Callable[[float, "TranscriptSegment"], None] = inner,
            ) -> None:
                _cb(end_time + _cum, _shift_segment(segment, _cum))

        result = transcribe_video(
            path,
            model_name=model_name,
            language=language,
            audio_index=resolved_audio_index,
            context_keywords=context_keywords,
            known_terms=known_terms,
            on_segment=part_on_segment,
            cancel_flag=cancel_flag,
            start_seconds=local_start,
            end_seconds=local_end,
        )
        if result is None:
            return None
        for seg in result["segments"]:
            merged.append(_shift_segment(seg, cumulative))
        out_language = out_language or result["language"]
        out_model = out_model or result["model"]
    return {
        "segments": merged,
        "language": out_language,
        "source_file": " + ".join(path for path, _d, _c in timeline),
        "model": out_model,
    }


def transcribe_source(
    paths: list[str],
    manifest: dict[str, Any],
    *,
    timeline: list[tuple[str, int, int]] | None = None,
    **options: Any,
) -> TranscriptResult | None:
    """Transcribe one recording, held in one video or several parts.

    *options* go to :func:`transcribe_video` or :func:`transcribe_timeline`.
    None when a part cannot be read.
    """
    import video as video_mod

    options["context_keywords"] = (
        get_corrections_keywords(manifest.get("corrections", [])) or None
    )
    options["known_terms"] = get_known_terms(manifest) or None
    timeline = timeline or video_mod.timeline_or_none(paths)
    if timeline:
        return transcribe_timeline(timeline, **options)
    if len(paths) >= 2:
        return None
    return transcribe_video(paths[0], **options)


def label_speakers(
    video_paths: list[str],
    segments: list[Any],
    audio_index: int | None,
    *,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
) -> dict[str, Any] | None:
    """Speaker-label *segments* in place; returns the manifest ``speakers`` block or None."""
    import video as video_mod

    if not video_paths or not segments:
        return None
    timeline = video_mod.timeline_or_none(video_paths)
    # A failed probe on a multi-part recording: part one alone would mislabel.
    if timeline is None and len(video_paths) >= 2:
        return None
    resolved = _resolve_audio_index(video_paths[0], audio_index)
    return speakers.diarize_entry(
        video_paths,
        segments,
        resolved,
        timeline,
        max_speakers=config.TRANSCRIBE_SPEAKERS
        or config.TRANSCRIBE_SPEAKER_FALLBACK_MAX,
        cancel_flag=cancel_flag,
        on_progress=on_progress,
    )


def redact_entry(
    segments: list[Any],
    *,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
) -> bool:
    """Tag PII on *segments* in place with the configured settings; False on no-op."""
    if not segments:
        return False
    return redact.redact_entry(
        segments,
        min_score=config.TRANSCRIBE_REDACT_MIN_SCORE,
        org=config.TRANSCRIBE_REDACT_ORG,
        cancel_flag=cancel_flag,
        on_progress=on_progress,
    )


def redact_fresh_entry(entry: dict[str, Any], corrections: list[Any]) -> None:
    """Tag PII on the corrected text, as the server's redact pass does."""
    raw = entry["segments"]
    shown = [dict(s) for s in apply_corrections(raw, corrections)]
    if not redact_entry(shown):
        return
    for seg, tagged in zip(raw, shown, strict=True):
        redact.tag_segment(seg, tagged)
    entry["redaction"] = redact.on_block(entry)


def redaction_error(entry: dict[str, Any], participant: str) -> str | None:
    """Why *entry*'s text must not be passed on yet; None when it may."""
    if not redact.entry_wanted(entry):
        return None
    if segments := entry.get("segments"):
        if redact.is_checked(segments):
            return None
        return (
            f"{participant}'s transcript isn't redacted yet. "
            "Run redaction from the Redact tab in Transcripts."
        )
    if utils.ai_blocked():
        return "Redaction is on and needs AI. Turn on AI in Settings → General."
    if not config.DEBUGGING and not redact.is_redact_model_available():
        return "Redaction is on. Download the Redact model in Settings → Transcription."
    return None


def analysis_input(
    entry: dict[str, Any], participant: str, corrected: list[Any], terms: list[str]
) -> dict[str, Any]:
    """*entry* as the local AI reads it: placeholders wherever redaction applies.

    Covers the lines, a summary saved before, and speaker names. ``hidden`` maps
    names to placeholders. Raises while redaction is on and has not checked the text.
    """
    if error := redaction_error(entry, participant):
        raise RuntimeError(error)
    texts = [seg["text"] for seg in corrected]
    view = redact.entry_view(entry, entry.get("segments") or [], texts, terms)
    hidden = redact.surface_placeholders(view or [])
    seen = {k: entry[k] for k in ("summary", "speakers") if k in entry}
    return {
        **entry,
        **redact.scrub_value(seen, hidden),
        "participant": participant,
        "segments": redact.entry_segments(entry, corrected, terms),
        "hidden": hidden,
    }


def redaction_errors(
    participants: Iterable[str], stored: dict[str, Any], transcribes: bool = False
) -> dict[str, str]:
    """``redaction_error`` for each participant whose text must be left out.

    *transcribes* also counts participants with nothing saved.
    """
    errors: dict[str, str] = {}
    for pid in sorted(set(participants)):
        entry = stored.get(pid) or {}
        has_text = entry.get("segments") or (transcribes and "segments" not in entry)
        if has_text and (error := redaction_error(entry, pid)):
            errors[pid] = error
    return errors


def left_out_note(errors: dict[str, str]) -> str:
    """Whose text was left out and what to do about it; empty without errors."""
    if not errors:
        return ""
    fixes = dict.fromkeys(e.partition(". ")[2] for e in errors.values())
    return f"Transcript text left out for {', '.join(errors)}. {' '.join(fixes)}"


def _quotes(title: str, line: str) -> bool:
    """True when *title* is *line*, its cut-off start, or begins with all of it."""
    named, said = (" ".join(re.findall(r"\w+", t.casefold())) for t in (title, line))
    if not named or not said:
        return False
    cut_off = title.endswith("…") and said.startswith(named)
    return cut_off or f"{named} ".startswith(f"{said} ")


def title_reader(manifest: dict[str, Any]) -> Callable[[str, str], str]:
    """Return ``read(title, participant)``: a clip title as a file may show it.

    Composer cuts and clips of marked lines are named after the line they quote.
    Such a title gets placeholders, or is empty when redaction has not checked it.
    Any other title is one a person typed, and stays.
    """
    lines: dict[str, list[tuple[str, str, str]]] = {}

    def read(title: str, participant: str) -> str:
        entry = (manifest.get("source_transcripts") or {}).get(participant) or {}
        if not title or not redact.entry_wanted(entry):
            return title
        if participant not in lines:
            raw = [seg["text"] for seg in entry.get("segments") or []]
            corrected = apply_corrections(
                entry.get("segments") or [], manifest.get("corrections") or []
            )
            texts = [seg["text"] for seg in corrected]
            shown = redact.entry_texts(entry, texts, manifest.get("redact_terms") or [])
            lines[participant] = list(zip(raw, texts, shown, strict=True))
        for raw_text, text, shown_text in lines[participant]:
            if _quotes(title, raw_text) or _quotes(title, text):
                if redaction_error(entry, participant):
                    return ""
                line = shown_text.strip()
                return line if len(line) <= 80 else line[:77] + "…"
        return title

    return read


def redact_saved_records(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Copies of clip and reel records, holding only text a file may show now.

    A record keeps the text it was cut with, perhaps before redaction was on.
    """
    manifest = load_transcripts_manifest()
    stored = manifest["source_transcripts"]
    hidden: dict[str, dict[str, str]] = {}
    errors: dict[str, str] = {}
    shown: list[dict[str, Any]] = []
    read_title = title_reader(manifest)

    def retitle(part: dict[str, Any]) -> dict[str, Any]:
        # Sheet observations and mark labels are typed, never quoted.
        if (part.get("cellRow") or 0) > 0 or part.get("transcriptLabel"):
            return part
        pid = part.get("participant", "")
        titles = {k: part[k] for k in ("description", "intake_label") if part.get(k)}
        for key, title in titles.items():
            titles[key] = read_title(title, pid)
            if not titles[key]:
                titles[key] = "transcript"
                errors.update(redaction_errors([pid], stored))
        return {**part, **titles}

    for record in records:
        if components := record.get("components"):
            record = {**record, "components": [retitle(c) for c in components]}
        else:
            record = retitle(record)
        text = {k: record[k] for k in ("transcript", "transcriptText") if k in record}
        if not text:
            shown.append(record)
            continue
        pids = {p.get("participant", "") for p in record.get("components") or [record]}
        if left_out := redaction_errors(pids, stored):
            errors.update(left_out)
            shown.append({k: v for k, v in record.items() if k not in text})
            continue
        for pid in pids - hidden.keys():
            entry = stored.get(pid) or {}
            segments = entry.get("segments") or []
            corrected = apply_corrections(segments, manifest["corrections"])
            texts = [seg["text"] for seg in corrected]
            view = redact.entry_view(entry, segments, texts, manifest["redact_terms"])
            hidden[pid] = redact.surface_placeholders(view or [])
        for pid in pids:
            text = redact.scrub_value(text, hidden[pid])
        shown.append({**record, **text})
    if errors:
        utils.warning_print(left_out_note(errors))
    return shown


# ---------------------------------------------------------------------------
# Transcripts manifest (source-video transcripts + corrections dictionary)
# ---------------------------------------------------------------------------


def _empty_transcripts_manifest() -> dict[str, Any]:
    return {
        "source_transcripts": {},
        "corrections": [],
        "marks": [],
        "known_terms": [],
        "redact_terms": [],
    }


def _is_empty_transcripts_manifest(data: dict[str, Any]) -> bool:
    """True when no transcripts, corrections, marks, or terms exist."""
    return not (
        data.get("source_transcripts")
        or data.get("corrections")
        or data.get("marks")
        or data.get("known_terms")
        or data.get("redact_terms")
    )


def load_transcripts_manifest() -> dict[str, Any]:
    """Load the transcripts section of the output-dir manifest.

    Returns a dict with ``source_transcripts``, ``corrections``, and ``marks``
    keys. Every call parses afresh, so callers may mutate the result in place.
    """
    return manifest_io.load_manifest_section(
        "transcripts", default=_empty_transcripts_manifest()
    )


def assign_segment_ids(participant_id: str, segments: list[Any]) -> None:
    """Give id-less segments ``"{participant}:{index}"``; existing ids stay."""
    for idx, seg in enumerate(segments):
        if not seg.get("id"):
            seg["id"] = f"{participant_id}:{idx}"


def save_transcripts_manifest(
    source_transcripts: dict[str, Any],
    corrections: list[dict[str, Any]],
    marks: list[dict[str, Any]] | None = None,
    known_terms: list[str] | None = None,
    redact_terms: list[str] | None = None,
) -> Path | None:
    """Write the transcripts manifest to disk.

    Assigns a segment ID (``"{participant}:{index}"``) when a segment doesn't
    already have one, but never overwrites an existing id — so marks and
    corrections that reference ``seg["id"]`` keep pointing at the same
    segment even when later segments are added, edited, or reordered.
    *marks*, *known_terms* and *redact_terms* default to ``None`` which preserves
    whatever is already on disk (load → merge → save). Pass a list to overwrite.
    Returns the manifest path on success, or ``None`` on failure.
    """
    for participant_id, entry in source_transcripts.items():
        assign_segment_ids(participant_id, entry.get("segments", []))

    # A None list keeps what is already on disk.
    if marks is None or known_terms is None or redact_terms is None:
        # .get: a KeyError here would silently kill the debounce timer thread.
        on_disk = load_transcripts_manifest()
        if marks is None:
            marks = on_disk.get("marks", [])
        if known_terms is None:
            known_terms = on_disk.get("known_terms", [])
        if redact_terms is None:
            redact_terms = on_disk.get("redact_terms", [])

    data = {
        "source_transcripts": source_transcripts,
        "corrections": corrections,
        "marks": marks,
        "known_terms": known_terms,
        "redact_terms": redact_terms,
    }
    if _is_empty_transcripts_manifest(data):
        manifest_io.save_manifest_section("transcripts", None)
        return None
    return manifest_io.save_manifest_section("transcripts", data)


def upsert_marks(
    marks: list[dict[str, Any]],
    segment_ids: list[str],
    category: str | None,
    label: str | None,
    severity: str | None = None,
    created_by: str = "",
) -> tuple[list[dict[str, Any]], int]:
    """Mark each segment once in place; None fields keep old values. Returns (touched, created).

    With *created_by* (an agent), new marks carry the tag and a segment someone
    else marked is left alone and out of ``touched``.
    """
    existing_by_seg = {m.get("segment_id", ""): m for m in marks}
    now = datetime.now(UTC).isoformat()
    touched: list[dict[str, Any]] = []
    created = 0
    for sid in segment_ids:
        m = existing_by_seg.get(sid)
        if m is None:
            m = {
                "id": f"m_{uuid.uuid4().hex[:8]}",
                "segment_id": sid,
                "category": category,
                "label": label,
                "severity": severity,
                "created": now,
            }
            if created_by:
                m["created_by"] = created_by
            else:
                m.update(collab.author_fields())
            marks.append(m)
            existing_by_seg[sid] = m
            created += 1
        elif created_by and m.get("created_by") != created_by:
            continue
        else:
            for key, value in (
                ("category", category),
                ("label", label),
                ("severity", severity),
            ):
                if value is not None:
                    m[key] = value
            if not created_by:
                claim_mark(m)
        touched.append(m)
    return touched, created


def claim_mark(mark: dict[str, Any]) -> None:
    """A person's edit makes an agent's mark theirs, so agents leave it alone."""
    if str(mark.get("created_by", "")).startswith("agent:"):
        mark.pop("created_by")
        mark.update(collab.author_fields())


# ---------------------------------------------------------------------------
# Corrections
# ---------------------------------------------------------------------------


def apply_corrections(
    segments: list[TranscriptSegment],
    corrections: list[dict[str, Any]],
) -> list[TranscriptSegment]:
    """Apply corrections to transcript segments as post-processing.

    Returns a new list of segments with ``from -> to`` substitutions applied.
    Never mutates the input. Case-insensitive, word-boundary matching — a
    ``"the" -> "they"`` correction must not rewrite "there" — with the
    replacement inserted literally (a backslash in *to* is text, not a
    ``re.sub`` template escape). A correction carrying ``segment_id`` (a whole-line
    edit) applies only to the segment with that id.
    """
    if not corrections:
        return list(segments)

    pairs: list[tuple[re.Pattern[str], str, str]] = []
    for c in corrections:
        frm, to = c.get("from"), c.get("to")
        if not frm or not to:
            continue
        # Anchor with \b only at word-character edges; \b never matches beside punctuation.
        pattern = re.escape(frm)
        if frm[0].isalnum() or frm[0] == "_":
            pattern = r"\b" + pattern
        if frm[-1].isalnum() or frm[-1] == "_":
            pattern = pattern + r"\b"
        scope = c.get("segment_id") or ""
        pairs.append((re.compile(pattern, re.IGNORECASE), to, scope))
    if not pairs:
        return list(segments)

    corrected: list[TranscriptSegment] = []
    total_applied = 0
    for seg in segments:
        text = seg["text"]
        seg_applied = 0
        for pattern, to_text, scope in pairs:
            if scope and scope != seg.get("id"):
                continue
            new_text, count = pattern.subn(lambda _m, _to=to_text: _to, text)
            if count > 0:
                text = new_text
                seg_applied += count
        total_applied += seg_applied
        # Word timings stay; the frontend falls back to row-level highlight on corrected rows.
        corrected.append({**seg, "text": text})

    if total_applied > 0:
        utils.verbose_print(
            f"  Auto-applied {total_applied} correction(s) across {len(segments)} segment(s)."
        )
    return corrected


def get_corrections_keywords(corrections: list[dict[str, Any]]) -> list[str]:
    """Extract unique ``to`` values from corrections for use as Whisper context keywords."""
    seen: set[str] = set()
    keywords: list[str] = []
    for c in corrections:
        if c.get("segment_id"):
            continue  # a one-line edit is no study term
        to_val = c.get("to", "").strip()
        if to_val and to_val not in seen:
            seen.add(to_val)
            keywords.append(to_val)
    return keywords


def get_known_terms(manifest: dict[str, Any]) -> list[str]:
    """Study vocabulary from the manifest, for Whisper hotwords.

    Deduped case-insensitively; the first spelling wins so the user's casing
    reaches the decoder.
    """
    seen: set[str] = set()
    terms: list[str] = []
    for raw in manifest.get("known_terms", []):
        term = str(raw).strip()
        if term and term.lower() not in seen:
            seen.add(term.lower())
            terms.append(term)
    return terms


# ---------------------------------------------------------------------------
# Dictionary interchange (corrections + known terms as one CSV)
# ---------------------------------------------------------------------------

# One table for both halves: "correction" rows use both text columns, "term" rows only ``to``.
DICTIONARY_CSV_COLUMNS = ("type", "from", "to")
_CSV_FORMULA_SIGILS = frozenset("=+-@\t\r")


def _defang_csv_text(value: str) -> str:
    """Prefix a spreadsheet formula trigger so Excel stores it as text."""
    return ("'" + value) if value[:1] in _CSV_FORMULA_SIGILS else value


def _undefang_csv_text(value: str) -> str:
    """Undo :func:`_defang_csv_text` on a re-imported cell."""
    return (
        value[1:] if value[:1] == "'" and value[1:2] in _CSV_FORMULA_SIGILS else value
    )


def dictionary_to_csv(corrections: list[dict[str, Any]], known_terms: list[str]) -> str:
    """Serialize corrections + known terms as ``type,from,to`` CSV."""
    import data_export

    rows: list[dict[str, Any]] = [
        {
            "type": "correction",
            "from": _defang_csv_text(str(c.get("from", ""))),
            "to": _defang_csv_text(str(c.get("to", ""))),
        }
        for c in corrections
        if c.get("from") and c.get("to") and not c.get("segment_id")
    ]
    rows += [
        {"type": "term", "from": "", "to": _defang_csv_text(term)}
        for term in known_terms
    ]
    if not rows:
        # to_csv derives columns from the data; an empty export could not be re-imported.
        return ",".join(DICTIONARY_CSV_COLUMNS) + "\r\n"
    return data_export.to_csv(rows, preferred_column_order=DICTIONARY_CSV_COLUMNS)


def parse_dictionary_csv(text: str) -> tuple[list[dict[str, str]], list[str]]:
    """Parse a dictionary CSV into (corrections, known terms).

    Needs the ``type,from,to`` header row. Unknown types and rows missing their
    required text are skipped rather than failing the whole file — a glossary is
    often hand-edited in a spreadsheet. A term may sit in either text column so
    a one-column-per-word sheet still imports.
    """
    corrections: list[dict[str, str]] = []
    terms: list[str] = []
    for row in csv.DictReader(io.StringIO(text.lstrip("\ufeff"))):
        kind = (row.get("type") or "").strip().lower()
        frm = _undefang_csv_text((row.get("from") or "").strip())
        to = _undefang_csv_text((row.get("to") or "").strip())
        if kind == "correction":
            if frm and to:
                corrections.append({"from": frm, "to": to})
        elif kind == "term":
            term = to or frm
            if term:
                terms.append(term)
    return corrections, terms


# ---------------------------------------------------------------------------
# Segment filtering
# ---------------------------------------------------------------------------


def filter_segments(
    result: TranscriptResult,
    start_sec: float,
    end_sec: float,
    *,
    offset_to_zero: bool = False,
) -> TranscriptResult:
    """Return a copy of *result* with only segments overlapping [start_sec, end_sec].

    When *offset_to_zero* is True, segment times are shifted so the clip
    starts at 0:00 (useful for per-clip transcript files).
    """
    filtered: list[TranscriptSegment] = [
        seg
        for seg in result["segments"]
        if seg["end"] > start_sec and seg["start"] < end_sec
    ]
    if offset_to_zero and filtered:
        shifted: list[TranscriptSegment] = []
        for seg in filtered:
            new_seg = _shift_segment(seg, -start_sec)
            new_seg["start"] = max(0.0, new_seg["start"])
            if "words" in new_seg:
                for w in new_seg["words"]:
                    w["start"] = max(0.0, w["start"])
                    w["end"] = max(w["start"], w["end"])
            shifted.append(new_seg)
        filtered = shifted
    return {**result, "segments": filtered}


# ---------------------------------------------------------------------------
# Formatting helpers
# ---------------------------------------------------------------------------


def _format_timestamp(seconds: float, fmt: Literal["srt", "vtt"]) -> str:
    """Cue timestamp: ``srt`` is HH:MM:SS,mmm; ``vtt`` is [HH:]MM:SS.mmm.

    Markdown display times use :func:`utils.seconds_to_timestamp`.
    """
    # Round: truncating float error turned 12.34 into ,339.
    total, ms = divmod(round(seconds * 1000), 1000)
    h, remainder = divmod(total, 3600)
    m, s = divmod(remainder, 60)
    if fmt == "srt":
        return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"
    if h > 0:
        return f"{h:02d}:{m:02d}:{s:02d}.{ms:03d}"
    return f"{m:02d}:{s:02d}.{ms:03d}"


# ---------------------------------------------------------------------------
# Formatting
# ---------------------------------------------------------------------------


def _spoken_text(seg: TranscriptSegment, result: TranscriptResult) -> str:
    """The segment's text with a ``Name: `` prefix when a speaker id is present."""
    speaker = seg.get("speaker")
    if not speaker:
        return seg["text"]
    name = speakers.speaker_display_name(speaker, result.get("speaker_labels"))
    return f"{name}: {seg['text']}"


def _format_markdown(result: TranscriptResult) -> str:
    source_name = Path(result["source_file"]).name
    lines = [
        f"# Transcript: {source_name}",
        "",
        f"- **Source:** {source_name}",
        f"- **Model:** {result['model']}",
        f"- **Language:** {result['language']}",
        f"- **Generated:** {datetime.now(UTC).strftime('%Y-%m-%d %H:%M:%S UTC')}",
        "",
        "---",
        "",
    ]
    for seg in result["segments"]:
        start = utils.seconds_to_timestamp(seg["start"])
        end = utils.seconds_to_timestamp(seg["end"])
        lines.append(f"**[{start} - {end}]**")
        lines.append(_spoken_text(seg, result))
        lines.append("")
    return "\n".join(lines)


def _format_srt(result: TranscriptResult) -> str:
    blocks: list[str] = []
    for i, seg in enumerate(result["segments"], 1):
        start = _format_timestamp(seg["start"], "srt")
        end = _format_timestamp(seg["end"], "srt")
        blocks.append(f"{i}\n{start} --> {end}\n{_spoken_text(seg, result)}")
    return "\n\n".join(blocks) + "\n" if blocks else ""


def _format_vtt(result: TranscriptResult) -> str:
    lines = ["WEBVTT", ""]
    for seg in result["segments"]:
        start = _format_timestamp(seg["start"], "vtt")
        end = _format_timestamp(seg["end"], "vtt")
        lines.append(f"{start} --> {end}")
        speaker = seg.get("speaker")
        if speaker:
            name = speakers.speaker_display_name(speaker, result.get("speaker_labels"))
            lines.append(f"<v {name}>{seg['text']}")
        else:
            lines.append(seg["text"])
        lines.append("")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Write transcript files
# ---------------------------------------------------------------------------


def get_transcript_extension(fmt: str | None = None) -> str:
    """Return the file extension for the given transcript format."""
    return _FORMATS.get(fmt or config.TRANSCRIBE_FORMAT, _FORMATS["md"])[0]


def format_transcript(result: TranscriptResult, fmt: str) -> str:
    """Render *result* as *fmt* (md, srt or vtt); unknown formats render md."""
    return _FORMATS.get(fmt, _FORMATS["md"])[1](result)


def write_transcript(
    result: TranscriptResult,
    output_path: str,
    *,
    fmt: str | None = None,
) -> bool:
    """Write a formatted transcript file to *output_path*.

    Returns True on success, False on failure.
    """
    try:
        text = format_transcript(result, fmt or config.TRANSCRIBE_FORMAT)
        Path(output_path).write_text(text, encoding="utf-8")
        utils.verbose_print(f"  Transcript written: {Path(output_path).name}")
        return True
    except OSError as exc:
        utils.error_print(f"Failed to write transcript: {exc}")
        return False


# Transcript format to (file extension, writer); md is the default.
_FORMATS: dict[str, tuple[str, Callable[..., str]]] = {
    "md": (".md", _format_markdown),
    "srt": (".srt", _format_srt),
    "vtt": (".vtt", _format_vtt),
}


# ---------------------------------------------------------------------------
# TranscriptWorker — background transcription task queue
# ---------------------------------------------------------------------------

TASK_STATUS_QUEUED = "queued"
TASK_STATUS_RUNNING = "running"
TASK_STATUS_COMPLETED = "completed"
TASK_STATUS_FAILED = "failed"
TASK_STATUS_CANCELLED = "cancelled"

_TRANSCRIPT_SENTINEL = object()


class _TranscriptionCancelled(Exception):
    """Raised inside the on_segment callback to abort a running transcription."""


def _new_task(
    kind: str, prefix: str, participant: str, **fields: Any
) -> dict[str, Any]:
    """Queued task skeleton; *fields* override the defaults."""
    return {
        "id": f"{prefix}_{uuid.uuid4().hex[:8]}",
        "kind": kind,
        "participant": participant,
        "video_paths": [],
        "audio_index": None,
        "model": None,
        "language": None,
        "start_seconds": None,
        "end_seconds": None,
        "status": TASK_STATUS_QUEUED,
        # Running sub-state: "downloading_model", "loading_model", then "transcribing".
        "phase": "queued",
        "progress": 0.0,
        "partial_segments": [],
        "result": None,
        "error": None,
        "created_at": datetime.now(UTC).isoformat(),
        "completed_at": None,
        "_cancelled": False,
        **fields,
    }


def create_transcript_task(
    participant: str,
    video_paths: list[str],
    *,
    model: str | None = None,
    language: str | None = None,
    audio_index: int | None = None,
    start_seconds: float | None = None,
    end_seconds: float | None = None,
    diarize: bool = False,
) -> dict[str, Any]:
    """Create a new transcription task dict ready to enqueue.

    *video_paths* is the participant's ordered source video(s) — one entry for a
    normal participant, several for a multi-video participant whose session spans
    files (transcribed as one continuous timeline). *model*, *language* and
    *audio_index* are optional per-participant overrides; when None, the worker
    falls back to ``config.TRANSCRIBE_MODEL``, whisper auto-detect, and
    speech-track auto-detection respectively. *start_seconds*/*end_seconds*
    bound the transcription to a global-timeline window (in/out markers); None
    means unbounded on that side. *diarize* runs the speaker pass after a
    successful transcription (phase ``diarizing``).
    """
    return _new_task(
        "transcribe",
        "tr",
        participant,
        video_paths=video_paths,
        diarize=diarize,
        model=model,
        language=language,
        audio_index=audio_index,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
    )


def create_speakers_task(
    participant: str,
    video_paths: list[str],
    segments: list[dict[str, Any]],
    *,
    audio_index: int | None = None,
) -> dict[str, Any]:
    """Task that speaker-labels an existing transcript without re-transcribing.

    *segments* is snapshotted; the server merges labels back by segment id so
    edits made while the task ran are never clobbered.
    """
    return _new_task(
        "speakers",
        "sp",
        participant,
        video_paths=video_paths,
        segments=copy.deepcopy(segments),
        audio_index=audio_index,
    )


def create_redact_task(
    participant: str, segments: list[dict[str, Any]]
) -> dict[str, Any]:
    """Task that tags PII on an existing transcript; text only, no audio.

    *segments* is the corrected snapshot the readers show; the server merges
    the spans back by segment id.
    """
    return _new_task("redact", "rd", participant, segments=copy.deepcopy(segments))


def _task_model(task: dict[str, Any]) -> str | None:
    """The Whisper model a task loads; None for speaker and redact passes."""
    if task.get("kind", "transcribe") != "transcribe":
        return None
    return task.get("model") or config.TRANSCRIBE_MODEL


class TranscriptWorker:
    """Background threads that process transcription tasks.

    Up to :func:`parallel_jobs` tasks run at once, never two for the same
    participant, so a participant's tasks still run in enqueue order. No
    pause/resume or event generation, unlike ``ScreenspaceWorker``.
    """

    def __init__(self) -> None:
        self._queue: queue.PriorityQueue[Any] = queue.PriorityQueue()
        self._tasks: dict[str, dict[str, Any]] = {}
        self._lock = threading.Lock()
        self._threads: list[threading.Thread] = []
        # Running task id -> (participant, Whisper model or None); guarded by _lock.
        self._busy: dict[str, tuple[str, str | None]] = {}
        self._running = False
        self.on_task_complete: Callable[[], None] | None = None

    def start(self) -> None:
        """Start the worker threads; parallel_jobs() caps how many work at once."""
        global _workers_running
        _workers_running += 1
        self._running = True
        self._threads = [
            threading.Thread(target=self._run, daemon=True)
            for _ in range(MAX_PARALLEL_JOBS)
        ]
        for thread in self._threads:
            thread.start()

    def stop(self, join_timeout: float = 15) -> None:
        """Signal the worker thread to stop.

        *join_timeout* bounds the wait for the thread: shutdown can afford the
        full default, while an output-folder move passes a short one — the thread is a
        daemon and, once ``_running`` is False and the callbacks are detached,
        it can only finish its current (cancelled) task and exit.
        """
        global _workers_running
        if self._running:
            _workers_running = max(0, _workers_running - 1)
        self._running = False
        for _ in self._threads:
            self._queue.put((0, "", _TRANSCRIPT_SENTINEL))
        # A model load cannot be interrupted; the daemon threads die with the process.
        if _model_loading:
            return
        deadline = time.monotonic() + join_timeout
        for thread in self._threads:
            thread.join(timeout=max(0.0, deadline - time.monotonic()))

    def cancel_all(self) -> None:
        """Cancel every queued or running task (used when the worker is retired)."""
        with self._lock:
            for task in self._tasks.values():
                if task["status"] == TASK_STATUS_QUEUED:
                    task["status"] = TASK_STATUS_CANCELLED
                elif task["status"] == TASK_STATUS_RUNNING:
                    task["_cancelled"] = True

    def enqueue(self, task: dict[str, Any]) -> str:
        """Add a task to the queue. Returns the task ID."""
        task_id = task["id"]
        with self._lock:
            self._tasks[task_id] = task
        profiling.op_open(
            str(task.get("kind", "transcribe")),
            op_id=task_id,
            meta={"participant": task.get("participant", "")},
        )
        # created_at breaks ties, so equal-priority tasks run in enqueue order.
        self._queue.put((100, task["created_at"], task_id))
        return task_id

    def cancel(self, task_id: str) -> bool:
        """Cancel a queued or running task. Returns True if cancelled."""
        with self._lock:
            task = self._tasks.get(task_id)
            if task is None:
                return False
            if task["status"] in (TASK_STATUS_QUEUED, TASK_STATUS_CANCELLED):
                task["status"] = TASK_STATUS_CANCELLED
                return True
            if task["status"] == TASK_STATUS_RUNNING:
                task["_cancelled"] = True
                return True
        return False

    def remove_task(self, task_id: str) -> bool:
        """Cancel (if active) and fully remove a task."""
        with self._lock:
            task = self._tasks.get(task_id)
            if task is None:
                return False
            if task["status"] == TASK_STATUS_RUNNING:
                task["_cancelled"] = True
            self._tasks.pop(task_id, None)
            return True

    def get_task(self, task_id: str) -> dict[str, Any] | None:
        """Return a task dict by ID (thread-safe copy)."""
        with self._lock:
            t = self._tasks.get(task_id)
            return copy.deepcopy(t) if t else None

    def get_all_tasks(self, include_partials: bool = True) -> list[dict[str, Any]]:
        """Return all tasks (thread-safe copies).

        ``include_partials=False`` omits each task's ever-growing
        ``partial_segments`` list (reporting ``partial_count`` instead), so the
        3 s status poll no longer deep-copies the whole segment tail on every
        tick; clients pull new segments via :meth:`get_partial_segments`.
        """
        with self._lock:
            if include_partials:
                return [copy.deepcopy(t) for t in self._tasks.values()]
            slim: list[dict[str, Any]] = []
            for t in self._tasks.values():
                segs = t.get("partial_segments") or []
                light = {
                    k: v
                    for k, v in t.items()
                    if k not in ("partial_segments", "segments")
                }
                copied = copy.deepcopy(light)
                copied["partial_count"] = len(segs)
                slim.append(copied)
            return slim

    def get_partial_segments(
        self, task_id: str, since: int = 0
    ) -> tuple[list[TranscriptSegment], int]:
        """Thread-safe copy of a task's partial-segment tail from index ``since``.

        ``partial_segments`` is append-only during transcription (see
        :meth:`_on_seg`), so a count cursor yields exactly the new segments.
        Returns ``(tail, total)`` where ``total`` is the current segment count.
        """
        with self._lock:
            t = self._tasks.get(task_id)
            segs = (t.get("partial_segments") if t else None) or []
            total = len(segs)
            start = max(since, 0)
            tail = copy.deepcopy(segs[start:]) if start < total else []
            return tail, total

    @property
    def is_alive(self) -> bool:
        """Return whether the worker threads are alive."""
        return bool(self._threads) and all(t.is_alive() for t in self._threads)

    def _claim(self) -> dict[str, Any] | None:
        """Take the first runnable task, or None on an empty queue or stop.

        A task whose participant is already running, or any task while every
        slot is busy, is set aside and put back afterwards, so the queue keeps
        its order and later participants are not blocked behind it.
        """
        held: list[Any] = []
        claimed: dict[str, Any] | None = None
        try:
            while claimed is None:
                try:
                    # Wait only when nothing is held; held items mean the queue was just scanned.
                    item = (
                        self._queue.get(timeout=0.5)
                        if not held
                        else self._queue.get_nowait()
                    )
                except queue.Empty:
                    break
                if item[2] is _TRANSCRIPT_SENTINEL:
                    break
                with self._lock:
                    task = self._tasks.get(item[2])
                    if task is None or task["status"] != TASK_STATUS_QUEUED:
                        continue
                    pid = task.get("participant", "")
                    model = _task_model(task)
                    running = self._busy.values()
                    # One cached model: a job on another model would evict it mid-run.
                    clash = model is not None and any(
                        m is not None and m != model for _p, m in running
                    )
                    if (
                        len(self._busy) >= parallel_jobs()
                        or any(p == pid for p, _m in running)
                        or clash
                    ):
                        held.append(item)
                        continue
                    task["status"] = TASK_STATUS_RUNNING
                    self._busy[item[2]] = (pid, model)
                    claimed = task
        finally:
            for item in held:
                self._queue.put(item)
        if claimed is None and held:
            time.sleep(0.2)  # Every queued task is blocked; don't spin on them.
        return claimed

    def _run(self) -> None:
        """Worker loop: claim and execute tasks until stopped."""
        while self._running:
            task = self._claim()
            if task is None:
                continue
            task_id = task["id"]
            # Nothing restarts this thread, so a death here wedges every later transcribe request.
            with profiling.op_run(task_id, kind=str(task.get("kind", "transcribe"))):
                try:
                    self._execute_task(task)
                except Exception as exc:
                    utils.error_print(f"Transcription task failed: {exc}")
                    with self._lock:
                        if task.get("status") == TASK_STATUS_RUNNING:
                            task["status"] = TASK_STATUS_FAILED
                            task["error"] = str(exc)
                            task.setdefault("partial_segments", [])
                            task["completed_at"] = datetime.now(UTC).isoformat()
                finally:
                    with self._lock:
                        status = str(task.get("status", ""))
                        result = task.get("result") or {}
                    profiling.op_outcome(task_id, status)
                    profiling.op_work(task_id, len(result.get("segments") or []))

            try:
                if self.on_task_complete:
                    self.on_task_complete()
            except Exception as exc:
                utils.warning_print(f"on_task_complete callback failed: {exc}")
            finally:
                # Freed after the merge, so the participant's next task sees its result.
                with self._lock:
                    self._busy.pop(task_id, None)

    def _fail(self, task: dict[str, Any], error: str) -> None:
        with self._lock:
            task["status"] = TASK_STATUS_FAILED
            task["error"] = error
            task["partial_segments"] = []
            task["completed_at"] = datetime.now(UTC).isoformat()

    def _load_task_model(self, task: dict[str, Any]) -> bool:
        """Preload *task*'s model as its own phase; False once the task has ended."""
        # DEBUGGING never touches Whisper (worker tests).
        if config.DEBUGGING or task.get("_cancelled"):
            return True
        with self._lock:
            task["phase"] = "loading_model"

        def _on_download(done: float) -> None:
            with self._lock:
                # A finished download still has the load ahead of it.
                task["phase"] = "downloading_model" if done < 1 else "loading_model"
                task["download_progress"] = done

        # _load_model also raises (CTranslate2 DLL, compute_type); an escape here kills the worker.
        try:
            loaded = _load_model(
                task.get("model"),
                on_download=_on_download,
                cancel_flag=lambda: bool(task.get("_cancelled")),
            )
        except _TranscriptionCancelled:
            self._mark_cancelled(task)
            return False
        except WhisperModelError as exc:
            self._fail(task, str(exc))
            return False
        except Exception as exc:
            self._fail(task, f"Transcription model failed to load: {exc}")
            return False
        if loaded is None:
            self._fail(task, "Transcription model failed to load.")
            return False
        return True

    def _mark_cancelled(self, task: dict[str, Any]) -> None:
        with self._lock:
            task["status"] = TASK_STATUS_CANCELLED
            task["partial_segments"] = []
            task["completed_at"] = datetime.now(UTC).isoformat()

    def _complete(self, task: dict[str, Any], result: dict[str, Any]) -> None:
        with self._lock:
            task["status"] = TASK_STATUS_COMPLETED
            task["progress"] = 1.0
            task["partial_segments"] = []
            task["result"] = result
            task["completed_at"] = datetime.now(UTC).isoformat()

    def _run_diarize_phase(
        self, task: dict[str, Any], segments: list[Any], audio_index: int | None
    ) -> dict[str, Any] | None:
        """Phase ``diarizing``: label *segments* in place; None on failure."""
        with self._lock:
            task["phase"] = "diarizing"
            task["progress"] = 0.0
            task["transcribe_started_at"] = datetime.now(UTC).isoformat()

        def _progress(frac: float) -> None:
            with self._lock:
                task["progress"] = min(frac, 0.99)

        return label_speakers(
            task["video_paths"],
            segments,
            audio_index,
            cancel_flag=lambda: bool(task.get("_cancelled")),
            on_progress=_progress,
        )

    def _diarize_result(
        self, task: dict[str, Any], segments: list[Any], audio_index: int | None
    ) -> dict[str, Any]:
        """Label a private copy, then write the labels back under the lock.

        Other threads deep-copy these dicts (partial-segment polls), so the
        pass never touches them outside ``self._lock``. A stop or a crash in
        the model yields a block carrying ``error``; the transcript survives.
        """
        work = copy.deepcopy(segments)
        error = None
        try:
            block = self._run_diarize_phase(task, work, audio_index)
            if task.get("_cancelled"):
                raise speakers.DiarizationCancelled
            if block is None:
                error = "Speaker detection failed"
        except speakers.DiarizationCancelled:
            error = "Speaker detection stopped"
            block = None
        except Exception as exc:
            utils.warning_print(f"Speaker detection failed: {exc}")
            error = f"Speaker detection failed: {exc}"
            block = None
        if block is None:
            block = speakers.speakers_block(0)
            block["error"] = error
            return block
        with self._lock:
            for seg, labelled in zip(segments, work, strict=True):
                if "speaker" in labelled:
                    seg["speaker"] = labelled["speaker"]
                else:
                    seg.pop("speaker", None)
        return block

    def _execute_speakers_task(self, task: dict[str, Any]) -> None:
        """Speaker-label a private copy of the task's segment snapshot."""
        segments = copy.deepcopy(task.get("segments") or [])
        if not segments:
            self._fail(task, "No transcript to label.")
            return
        if not config.DEBUGGING and not speakers.is_speaker_model_available():
            self._fail(task, "Speaker model is not installed.")
            return
        try:
            audio_index = _resolve_audio_index(
                task["video_paths"][0], task.get("audio_index")
            )
            block = self._run_diarize_phase(task, segments, audio_index)
            # A cancel that landed after the last segment must not complete.
            if task.get("_cancelled"):
                raise speakers.DiarizationCancelled
            if block is None:
                self._fail(task, "Speaker detection failed.")
                return
            self._complete(task, {"segments": segments, "speakers": block})
        except speakers.DiarizationCancelled:
            self._mark_cancelled(task)
        except Exception as exc:
            self._fail(task, str(exc))

    def _execute_redact_task(self, task: dict[str, Any]) -> None:
        """Tag PII on a private copy of the task's segment snapshot."""
        segments = copy.deepcopy(task.get("segments") or [])
        if not segments:
            self._fail(task, "No transcript to redact.")
            return
        if not config.DEBUGGING and not redact.is_redact_model_available():
            self._fail(task, "Redact model is not installed.")
            return
        with self._lock:
            task["phase"] = "redacting"
            task["progress"] = 0.0
            task["transcribe_started_at"] = datetime.now(UTC).isoformat()

        def _progress(frac: float) -> None:
            with self._lock:
                task["progress"] = min(frac, 0.99)

        try:
            tagged = redact_entry(
                segments,
                cancel_flag=lambda: bool(task.get("_cancelled")),
                on_progress=_progress,
            )
            if task.get("_cancelled"):
                raise redact.RedactCancelled
            if not tagged:
                self._fail(task, "Redaction failed.")
                return
            pii = [
                {
                    "id": s.get("id"),
                    "pii": s.get("pii", []),
                    "pii_crc": s.get("pii_crc"),
                }
                for s in segments
            ]
            self._complete(task, {"segments": pii})
        except redact.RedactCancelled:
            self._mark_cancelled(task)
        except Exception as exc:
            self._fail(task, str(exc))

    def _execute_task(self, task: dict[str, Any]) -> None:
        """Run a single transcription task."""
        import video as video_mod

        if task.get("kind") == "speakers":
            self._execute_speakers_task(task)
            return
        if task.get("kind") == "redact":
            self._execute_redact_task(task)
            return

        video_paths = task["video_paths"]
        if not video_paths:
            self._fail(task, "No video files — nothing to transcribe.")
            return

        # Multi-video participants form one timeline: transcribe each part, merge with shifted times.
        timeline = video_mod.timeline_or_none(video_paths)
        # None here is a failed probe; part one alone is not the transcript.
        if timeline is None and len(video_paths) >= 2:
            self._fail(task, "Could not read every video part.")
            return

        # Probe the first part for the audio guard; the timeline gives the progress denominator.
        props = video_mod.probe_video_properties(video_paths[0])
        tracks: list[dict[str, Any]] = (props or {}).get("audio_tracks") or []
        if props is not None and not tracks:
            self._fail(
                task, "No audio stream — this video has no audio track to transcribe."
            )
            return

        # Resolve here, not inside transcribe_video, so the task records which track was used.
        audio_index = _resolve_audio_index(video_paths[0], task.get("audio_index"))
        if tracks and not 0 <= audio_index < len(tracks):
            self._fail(
                task,
                f"Audio track {audio_index + 1} does not exist — "
                f"this video has {len(tracks)}.",
            )
            return

        if timeline is not None:
            duration = float(timeline[-1][1] + timeline[-1][2])
        else:
            duration = float(props.get("duration", 0.0)) if props else 0.0

        # Marker window clamped to the duration so ``-ss`` never passes EOF; None end = unbounded.
        win_start = max(0.0, float(task.get("start_seconds") or 0.0))
        win_end: float | None = duration if duration > 0 else None
        if task.get("end_seconds") is not None:
            win_end = float(task["end_seconds"])
        if duration > 0:
            win_start = min(win_start, duration)
            assert win_end is not None  # duration fallback above
            win_end = min(win_end, duration)
        if win_end is not None and win_end - win_start <= 0:
            self._fail(task, "Marker range is outside the video.")
            return
        window_len = win_end - win_start if win_end is not None else 0.0

        manifest = load_transcripts_manifest()

        if not self._load_task_model(task):
            return
        with self._lock:
            task["phase"] = "transcribing"
            # Progress/ETA baseline: excludes queue-wait and the model load.
            task["transcribe_started_at"] = datetime.now(UTC).isoformat()
            # The diarize phase restamps the above; the merge's mark cutoff needs this.
            task["started_at"] = task["transcribe_started_at"]

        def _on_seg(end_time: float, segment: TranscriptSegment) -> None:
            # Check the cancel flag outside the lock; the except handler also takes self._lock.
            if task.get("_cancelled"):
                raise _TranscriptionCancelled
            with self._lock:
                if window_len > 0:
                    # end_time is already global (shifted); rebase onto the window.
                    task["progress"] = min(
                        max(end_time - win_start, 0.0) / window_len, 0.99
                    )
                task["partial_segments"].append(segment)

        try:
            # None for unbounded sides keeps the decode argv identical to the unbounded path.
            dispatch_start = win_start or None
            dispatch_end = win_end
            if win_end is not None and duration > 0 and win_end >= duration:
                dispatch_end = None
            result = transcribe_source(
                video_paths,
                manifest,
                timeline=timeline,
                model_name=task.get("model"),
                language=task.get("language"),
                audio_index=audio_index,
                on_segment=_on_seg,
                cancel_flag=lambda: bool(task.get("_cancelled")),
                start_seconds=dispatch_start,
                end_seconds=dispatch_end,
            )
            if result is None:
                self._fail(task, "Transcription returned None")
                return

            # A failed or stopped speaker pass never fails the transcript.
            speakers_block: dict[str, Any] | None = None
            if task.get("diarize"):
                speakers_block = self._diarize_result(
                    task, result["segments"], audio_index
                )

            done: dict[str, Any] = {
                "segments": result["segments"],
                "language": result["language"],
                "model": result["model"],
                "source_file": result["source_file"],
                # Recorded so an auto-detect deviation can be explained (the pill's "Last run: Track 2" hint).
                "audio_index": audio_index,
                "audio_track_label": (
                    tracks[audio_index].get("label", "")
                    if audio_index < len(tracks)
                    else ""
                ),
                # Always present (None = unbounded) so a later full run's `existing.update(...)` overwrites a stale window.
                "start_seconds": dispatch_start,
                "end_seconds": dispatch_end,
                "transcribed_at": datetime.now(UTC).isoformat(),
            }
            if speakers_block is not None:
                done["speakers"] = speakers_block
            self._complete(task, done)

        except (_TranscriptionCancelled, speakers.DiarizationCancelled):
            self._mark_cancelled(task)

        except Exception as exc:
            self._fail(task, str(exc))
