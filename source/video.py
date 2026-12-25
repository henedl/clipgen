"""Video processing operations for clipgen."""

import concurrent.futures
import contextlib
import hashlib
import math
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import threading
from collections import Counter
from collections.abc import Callable, Generator, Iterable, Iterator
from pathlib import Path
from typing import Any, TYPE_CHECKING

if TYPE_CHECKING:
    import numpy as np

import config
import files
import profiling
import utils
import itertools

INVALID_END_TIMESTAMP = None

# Keyed on (resolved_path, mtime_ns) so a replaced source misses the cache.
_file_duration_cache: dict[tuple[str, int], int] = {}
_video_properties_cache: dict[tuple[str, int], dict[str, Any]] = {}
# Single-flight for probe_video_properties: concurrent routes share one probe per file.
_probe_inflight: dict[tuple[str, int], threading.Lock] = {}
_probe_inflight_guard = threading.Lock()
# Max keyframe gap (s) per file; None means unknown, so no keyframe-only decode.
_keyframe_gap_cache: dict[tuple[str, int], float | None] = {}
_reference_gap_cache: dict[tuple[str, int], float | None] = {}


PROBE_TIMEOUT_SECONDS = 20


# ---- ffmpeg invocation and capability probing ----


def _run_probe(*args: str, check: bool = True) -> tuple[str, str]:
    """Run a read-only ffmpeg probe and return its ``(stdout, log)`` text.

    Split from ``ffmpeg.run`` so a profile report can tell probe I/O from
    encode/extract work. ``_parallel_probe`` was a measured win with no
    label to re-prove it; this is that label.

    ``repeat`` stops ffmpeg folding equal log lines into one. Output is decoded
    by hand because text mode would rewrite a ``\\r`` inside a track title.

    A stalled file (network mount, truncated container) must not pin a
    request thread, so a timeout surfaces as ``CalledProcessError`` like
    any other probe failure. ``check=False`` is for a run without an output,
    which ffmpeg always ends with an error exit.
    """
    cmd = ["ffmpeg", "-hide_banner", "-nostdin", "-nostats"]
    cmd += ["-loglevel", "repeat+info", *args]
    with profiling.span("probe.run"):
        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                check=check,
                timeout=PROBE_TIMEOUT_SECONDS,
                env={**os.environ, "AV_LOG_FORCE_NOCOLOR": "1"},
            )
        except subprocess.TimeoutExpired as exc:
            raise subprocess.CalledProcessError(
                124, cmd, output=exc.output, stderr=exc.stderr
            ) from exc
    return (
        result.stdout.decode("utf-8", "replace"),
        result.stderr.decode("utf-8", "replace"),
    )


def _report_ffmpeg_missing() -> None:
    utils.error_print(
        "ffmpeg is not installed or not found in system PATH.",
        [
            "Please install ffmpeg and ensure it's in your PATH.",
            "Download from: https://www.ffmpeg.org/download.html",
        ],
    )


def _report_ffmpeg_os_error(
    message: str, error: OSError, input_file: str, output_file: str
) -> None:
    utils.error_print(
        message,
        [
            f"Error: {error}",
            f"Working directory: '{os.getcwd()}'",
            f"Input file: '{input_file}'",
            f"Output file: '{output_file}'",
        ],
    )


def ffmpeg_cmd(*args: str) -> list[str]:
    """Standard ffmpeg argv prefix (``-y -loglevel ...``) plus *args.

    A function rather than a constant: ``config.FFMPEG_LOGLEVEL`` must be read
    at call time, not import time.
    """
    return ["ffmpeg", "-y", "-loglevel", config.FFMPEG_LOGLEVEL, *args]


# Argv tail shared by the thumbnail/sprite grabbers: one JPEG frame on stdout.
_MJPEG_PIPE_TAIL: tuple[str, ...] = (
    "-f",
    "image2pipe",
    "-vcodec",
    "mjpeg",
    "-q:v",
    "5",
    "pipe:1",
)


def _ffmpeg_bytes(cmd: list[str], *, timeout: float) -> bytes | None:
    """Run an ffmpeg argv, returning stdout bytes; None on any failure."""
    try:
        with profiling.span("ffmpeg.bytes"):
            result = subprocess.run(
                cmd, capture_output=True, timeout=timeout, check=False
            )
    except (FileNotFoundError, OSError, subprocess.TimeoutExpired):
        return None
    if result.returncode != 0 or not result.stdout:
        return None
    return result.stdout


# Container seekability per file; None means undetermined and callers stay silent.
_container_seekability_cache: dict[tuple[str, int], dict[str, Any] | None] = {}

# Default muxer handler names; treated as unnamed when labelling audio tracks.
_GENERIC_AUDIO_HANDLERS = frozenset(
    {"soundhandler", "core media audio", "isom", "audio"}
)

# Lexical hints for pick_speech_audio_track(); the stream name is the only cheap signal.
_SPEECH_TRACK_HINTS = [
    "participant", "participants", "interview", "interviewee", "interviewer",
    "meeting", "mic", "mics", "microphone", "mikrofon", "voice", "voices",
    "speech", "talk", "moderator", "respondent", "facilitator", "guest", "host",
    "presenter", "narration", "commentary", "headset", "lav", "lavalier",
    "boom", "call", "zoom", "teams", "webex",
    "deltagare", "intervju", "röst", "samtal",
]  # fmt: skip
# "speaker(s)" is NEGATIVE on purpose: an OS "Speakers" track is output capture, not a
# person.
_NON_SPEECH_TRACK_HINTS = [
    "system", "screen", "desktop", "display", "music", "game", "output",
    "loopback", "playback", "monitor", "soundtrack", "background", "ambience",
    "effects", "sfx", "application", "app", "browser", "tab", "share", "shared",
    "speaker", "speakers", "blackhole", "soundflower", "aggregate", "mix",
    "skärm", "skarm", "musik", "dator",
]  # fmt: skip


def _hint_pattern(words: list[str]) -> re.Pattern[str]:
    """Word-boundary alternation over *words* (so "mic" misses "dynamic")."""
    return re.compile(
        r"\b(?:" + "|".join(sorted(words, key=len, reverse=True)) + r")\b"
    )


_SPEECH_TRACK_RE = _hint_pattern(_SPEECH_TRACK_HINTS)
_NON_SPEECH_TRACK_RE = _hint_pattern(_NON_SPEECH_TRACK_HINTS)


def pick_speech_audio_track(audio_tracks: list[dict[str, Any]]) -> int:
    """Index of the track most likely to carry participant speech (0 if unknown).

    Scores each track's title/handler/label against the speech vs. system-audio
    name hints above and returns the argmax, with a lowest-index tiebreak. An
    all-zero field (no track named anything meaningful) yields 0 — which is also
    faster-whisper's own default stream, so an unnamed multitrack file behaves
    exactly as it did before this function existed.

    Takes the track dicts ``probe_video_properties`` already built rather than a
    path: this is *policy*, and baking it into the ``(path, mtime_ns)``-keyed
    probe cache would serve stale picks if the hints ever become tunable.
    """
    best_index = 0
    # None, not 0: all-negative fields must still move off track 0.
    best_score: int | None = None
    for position, track in enumerate(audio_tracks):
        haystack = " ".join(
            str(track.get(key) or "") for key in ("title", "handler", "label")
        ).lower()
        score = 2 * len(set(_SPEECH_TRACK_RE.findall(haystack))) - 3 * len(
            set(_NON_SPEECH_TRACK_RE.findall(haystack))
        )
        if best_score is None or score > best_score:
            best_score = score
            best_index = int(track.get("index", position))
    return best_index


def resolve_normalize_indices(
    props: dict[str, Any], tracks: str | list[int]
) -> list[int] | str:
    """Audio-relative indices to normalize for one probed file, or an error string."""
    count = int(props.get("audio_track_count") or 0)
    if count <= 1:
        return [0]
    # isinstance so ty narrows tracks to list[int]; the route validated the strings.
    if isinstance(tracks, str):
        if tracks == "all":
            return list(range(count))
        return [pick_speech_audio_track(props.get("audio_tracks") or [])]
    # Intersect, not fail: a later multi-part file may have fewer tracks.
    valid = [i for i in tracks if 0 <= i < count]
    if not valid:
        return "None of the selected tracks exist in this file."
    return valid


def _resolved_path_and_mtime(filepath: str) -> tuple[str, int] | None:
    """Return ``(resolved_path_str, mtime_ns)`` or ``None`` if the file is missing.

    Used as a cache-version source: callers key per-file caches on the tuple
    so the cache invalidates automatically when the file changes on disk.
    """
    path = Path(filepath)
    try:
        st = path.stat()
    except OSError:
        return None
    return str(path.resolve()), st.st_mtime_ns


def accurate_seek_pre_post(
    timestamp_seconds: float, *, container_start: float = 0.0
) -> tuple[list[str], list[str]]:
    """Return ``(pre_input, post_input)`` ``-ss`` args for a decoded seek.

    Zero ``container_start`` (typical MP4): one pre-input ``-ss``. Non-zero
    (MPEG-TS): the old two-stage idiom — pre-input to ``target - 2s`` plus
    post-input ``-ss 2``, or post-input only below 2s — which is frame-accurate
    because post-input ``-ss`` counts decoded media, not stream timestamps.
    """
    ts = max(0.0, timestamp_seconds)
    if container_start <= 1e-6:
        return (["-ss", str(ts)] if ts > 0 else [], [])
    if ts > 2.0:
        return (["-ss", f"{ts - 2.0:.6g}"], ["-ss", "2.0"])
    return ([], ["-ss", str(ts)] if ts > 0 else [])


def _container_start_seconds(filepath: str) -> float:
    """Format ``start_time`` from the properties cache, or 0 if unknown."""
    props = probe_video_properties(filepath)
    if not props:
        return 0.0
    try:
        return max(0.0, float(props.get("start_time") or 0.0))
    except (TypeError, ValueError):
        return 0.0


def _ffmpeg_install_guidance_lines() -> list[str]:
    """Return actionable install guidance based on the current platform."""
    return utils.install_guidance_lines(
        brew_command="brew install ffmpeg",
        linux=[
            "Linux (Debian/Ubuntu): sudo apt update && sudo apt install ffmpeg",
            "Linux (Fedora): sudo dnf install ffmpeg",
        ],
        windows=[
            "Windows (winget): winget install Gyan.FFmpeg",
            "Windows (chocolatey): choco install ffmpeg",
        ],
        download_url="https://www.ffmpeg.org/download.html",
        verify_commands=["ffmpeg -version"],
    )


def check_ffmpeg_tools_available() -> bool:
    """Verify ffmpeg is available in PATH at startup."""
    if shutil.which("ffmpeg") is not None:
        return True

    details = ["clipgen needs ffmpeg to cut and inspect videos."]
    if getattr(sys, "frozen", False):
        # Frozen builds bundle ffmpeg; missing here means a damaged bundle.
        details.append("The app is damaged. Reinstall clipgen, or install ffmpeg:")
    details.extend(_ffmpeg_install_guidance_lines())
    if not getattr(sys, "frozen", False):
        # The install script only exists in a source checkout.
        details.append("Or, from this checkout: scripts/install-deps.sh")
    # Not error_print: a windowed launch has no console to show this.
    utils.fatal_startup_error("ffmpeg is missing from PATH.", details)
    return False


def _probe_ffmpeg_listing(listing_arg: str, target_tokens: set[str]) -> bool:
    """Run `ffmpeg -hide_banner <listing_arg>` and report whether any line's
    second whitespace-separated token is in *target_tokens*.

    Used to detect optional ffmpeg features (encoders, filters). Only the
    listing arg matters — `-encoders`, `-filters`, etc. each emit a tabular
    listing whose second column is the encoder/filter name.
    """
    try:
        # check=False module-wide: every call inspects returncode and degrades to
        # warning/None.
        result = subprocess.run(
            ["ffmpeg", "-hide_banner", listing_arg],
            capture_output=True,
            text=True,
            timeout=10,
            check=False,
        )
    except (OSError, subprocess.SubprocessError):
        return False
    for line in (result.stdout or "").splitlines():
        tokens = line.strip().split()
        if len(tokens) >= 2 and tokens[1] in target_tokens:
            return True
    return False


_webp_support_cache: bool | None = None
_drawtext_support_cache: bool | None = None
_vp9_support_cache: bool | None = None
# Encoder-missing errors print once per session, keyed by output format.
_encoder_missing_warned: dict[str, bool] = {}
_videotoolbox_support_cache: bool | None = None
_hw_encoder_warned: bool = False
# Session-sticky: one hardware-encode failure disables it for the run; tests reset it.
_hw_encode_failed: bool = False


def check_webp_support() -> bool:
    """Return True when ffmpeg has a libwebp encoder available.

    Queries `ffmpeg -encoders` (not `-codecs`) — only the encoders listing is
    authoritative for "can ffmpeg write this format". The codecs listing
    includes the webp muxer/decoder even on builds without libwebp. Looks for
    a line starting with `libwebp` or `libwebp_anim`. Result is cached.
    """
    global _webp_support_cache
    if _webp_support_cache is None:
        _webp_support_cache = _probe_ffmpeg_listing(
            "-encoders", {"libwebp", "libwebp_anim"}
        )
    return _webp_support_cache


def check_drawtext_support() -> bool:
    """Return True when ffmpeg has the `drawtext` filter available.

    `drawtext` requires libfreetype, which is omitted from Homebrew's default
    ffmpeg 8.x build. Without it, titlecard encoding fails. Result is cached.
    """
    global _drawtext_support_cache
    if _drawtext_support_cache is None:
        _drawtext_support_cache = _probe_ffmpeg_listing("-filters", {"drawtext"})
    return _drawtext_support_cache


def check_vp9_support() -> bool:
    """Return True when ffmpeg has a libvpx-vp9 encoder available.

    Needed when GIF_FORMAT is ".webm". Same caveat as libwebp — only the
    `-encoders` listing is authoritative. Result is cached.
    """
    global _vp9_support_cache
    if _vp9_support_cache is None:
        _vp9_support_cache = _probe_ffmpeg_listing("-encoders", {"libvpx-vp9"})
    return _vp9_support_cache


def check_videotoolbox_support() -> bool:
    """Return True when ffmpeg can encode H.264 via Apple's VideoToolbox.

    macOS only. Same caveat as libwebp — only the `-encoders` listing is
    authoritative for "can ffmpeg write this"; the codecs listing says nothing
    about whether the hardware encoder was compiled in. Result is cached.
    """
    global _videotoolbox_support_cache
    if _videotoolbox_support_cache is None:
        _videotoolbox_support_cache = (
            sys.platform == "darwin"
            and _probe_ffmpeg_listing("-encoders", {"h264_videotoolbox"})
        )
    return _videotoolbox_support_cache


def resolve_video_encoder() -> str:
    """Return the H.264 encoder to use for this re-encode: hardware or libx264.

    Honors ``config.FFMPEG_VIDEO_ENCODER``: ``"auto"`` prefers VideoToolbox when
    it is available, an explicit ``"h264_videotoolbox"`` warns once and degrades
    if unsupported, and anything else (including ``"libx264"`` and a junk value)
    means libx264. The junk case is real: ``select`` settings are coerced with
    ``str()`` and not validated against their options list
    (``server._coerce_studio_setting``), so an unknown value must degrade quietly
    rather than raise mid-encode.

    A runtime failure (``_hw_encode_failed``) is session-sticky for **both**
    hardware modes, not just ``"auto"``. On hardware that lists the encoder but
    cannot run it, honoring the explicit choice again would spend a doomed
    hardware attempt on every single encode instead of one per session.
    """
    global _hw_encoder_warned
    choice = str(getattr(config, "FFMPEG_VIDEO_ENCODER", "auto")).strip().lower()

    if choice == "h264_videotoolbox":
        if _hw_encode_failed:
            # note_hw_encode_failure already warned when the flag was set.
            return "libx264"
        if check_videotoolbox_support():
            return "h264_videotoolbox"
        if not _hw_encoder_warned:
            _hw_encoder_warned = True
            utils.warning_print(
                "Hardware encoding requested but ffmpeg has no h264_videotoolbox encoder.",
                ["Falling back to libx264 for this session."],
            )
        return "libx264"

    if choice == "auto" and not _hw_encode_failed and check_videotoolbox_support():
        return "h264_videotoolbox"
    return "libx264"


# Software encodes running at once across every clip pool in the process.
_encode_pool_width = 0
_encode_pool_lock = threading.Lock()
# Above 1440p an encoder thread's frame buffers are what fills memory.
_POOL_CAP_MIN_PIXELS = 2560 * 1440


@contextlib.contextmanager
def encode_pool(width: int) -> Generator[None]:
    """Declare that *width* encodes are about to run side by side.

    libx264 starts 1.5 frame threads per core no matter what else is running,
    and each thread holds its own frame buffers. Four 4K re-encodes in the
    clip pool therefore held 8.7 GB between them, on cores they were already
    fighting over. Inside this context :func:`pooled_thread_args` gives a
    large-frame encode its share instead: 5.1 GB for the same four, at 1%
    more wall time. Widths add up across overlapping pools.

    Three encodes take the cap, the ones a pool worker runs in software: the
    clip re-encode (``REENCODING``, :func:`build_ffmpeg_cut_command`), the
    two-pass :func:`compress_to_size`, and the titlecard wrap fallback.
    Hardware encodes ignore it. A reel's concat runs after its pool, alone,
    and keeps every core.
    """
    global _encode_pool_width
    with _encode_pool_lock:
        _encode_pool_width += width
    try:
        yield
    finally:
        with _encode_pool_lock:
            _encode_pool_width -= width


def pooled_thread_args(pixels: int) -> list[str]:
    """``-threads N`` for a large libx264 encode inside :func:`encode_pool`.

    Empty outside a pool, so a lone encode keeps every core, and empty for
    frames of *pixels* up to 1440p: there the buffers are small, and the cap
    cost a pool of short two-pass encodes 9.5% of its wall time for nothing.
    An output option: it caps the encoder, never the decoder.
    """
    width = _encode_pool_width
    if width < 2 or pixels <= _POOL_CAP_MIN_PIXELS:
        return []
    cores = os.cpu_count() or 1
    return ["-threads", str(max(2, math.ceil(cores * 1.5 / width)))]


def pooled_thread_args_for(filepath: str) -> list[str]:
    """:func:`pooled_thread_args` sized to *filepath*; probes only inside a pool."""
    if _encode_pool_width < 2:
        return []
    props = probe_video_properties(filepath) or {}
    return pooled_thread_args(
        int(props.get("width") or 0) * int(props.get("height") or 0)
    )


def video_encoder_args(
    encoder: str, *, crf: int | None = None, preset: str | None = None
) -> list[str]:
    """Return the ffmpeg output args selecting *encoder* at a comparable quality.

    ``crf``/``preset`` are omitted from the libx264 branch when not given, so
    every call site reproduces its existing flags exactly and forcing
    ``FFMPEG_VIDEO_ENCODER="libx264"`` yields byte-identical argv (the sites that
    passed neither were relying on libx264's own defaults, crf 23 / preset
    medium, and still are).

    VideoToolbox has no CRF; ``-q:v`` is its constant-quality control on the
    inverted 0-100 scale, so a CRF is mapped onto roughly the same visual target
    and clamped to a sane band. ``-q:v`` requires Apple Silicon (Intel Macs
    reject it — caught by ``run_ffmpeg_encode``'s runtime fallback), and
    ``-allow_sw 1`` lets the encoder drop to software internally instead of
    hard-failing when the media engine is unavailable or saturated.
    """
    if encoder == "h264_videotoolbox":
        # No CRF given means the site relied on libx264's default of 23.
        quality = max(30, min(80, 100 - 2 * (crf if crf is not None else 23)))
        return [
            "-c:v",
            "h264_videotoolbox",
            "-q:v",
            str(quality),
            "-allow_sw",
            "1",
        ]

    args = ["-c:v", "libx264"]
    if preset is not None:
        args += ["-preset", preset]
    if crf is not None:
        args += ["-crf", str(crf)]
    return args


def note_hw_encode_failure(encoder: str) -> None:
    """Record that *encoder* failed at runtime and warn about it once.

    Makes the fallback one-shot: an encoder that ffmpeg lists but cannot actually
    run (VMs, older Intel Macs) costs one wasted encode per session, not one per
    clip. Callers do the actual libx264 retry.
    """
    global _hw_encode_failed
    if _hw_encode_failed:
        return
    _hw_encode_failed = True
    utils.warning_print(
        f"Hardware encoder '{encoder}' failed; retrying with libx264.",
        [
            "Remaining encodes this session use libx264.",
            "Set FFMPEG_VIDEO_ENCODER to 'libx264' in Settings to skip this attempt.",
        ],
    )


# ---- Encode orchestration: encoder choice, progress, cancellation ----


def run_ffmpeg_encode(
    build_command: Callable[[str], list[str]],
    *,
    encoder: str,
    **kwargs: Any,
) -> subprocess.CompletedProcess[str] | None:
    """Run an encode, retrying once with libx264 if the hardware encoder fails.

    *build_command* takes an encoder name and returns the full argv, so the
    retry re-builds rather than patching args. ``**kwargs`` pass straight through
    to ``run_ffmpeg_process``. A ``None`` result (cancellation or an OS-level
    failure) is returned as-is: a cancel is not an encoder failure and must not
    burn the retry or set the session flag (see ``note_hw_encode_failure``).
    """
    result = run_ffmpeg_process(build_command(encoder), **kwargs)
    if result is None or result.returncode == 0 or encoder == "libx264":
        return result

    note_hw_encode_failure(encoder)
    return run_ffmpeg_process(build_command("libx264"), **kwargs)


_ENCODER_MISSING = {
    "webp": (
        "WebP output requested but ffmpeg has no libwebp encoder.",
        "Install an ffmpeg build with libwebp, or change SCREENSHOT_FORMAT/GIF_FORMAT back to .png/.jpg/.gif.",
        "Skipping all WebP outputs for this run.",
    ),
    "vp9": (
        "WebM output requested but ffmpeg has no libvpx-vp9 encoder.",
        "Install an ffmpeg build with libvpx, or change GIF_FORMAT back to .gif/.webp.",
        "Skipping all WebM outputs for this run.",
    ),
}


def _warn_encoder_missing_once(kind: str, output_file: str) -> None:
    """Print one clear error per session when an encoder is unavailable."""
    if _encoder_missing_warned.get(kind):
        return
    _encoder_missing_warned[kind] = True
    headline, install_hint, skip_note = _ENCODER_MISSING[kind]
    utils.error_print(
        headline, [f"Tried to write: '{output_file}'", install_hint, skip_note]
    )


def run_ffmpeg_process(
    ffmpeg_command: list[str],
    *,
    input_file: str,
    output_file: str,
    os_error_message: str,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
    expected_duration_sec: float | None = None,
    kind: str = "",
) -> subprocess.CompletedProcess[str] | None:
    """Run an ffmpeg subprocess and wrap common OS-level failures.

    When *cancel_flag* is supplied and returns ``True`` during execution,
    the ffmpeg process is terminated and ``None`` is returned.

    When both *on_progress* and *expected_duration_sec* are supplied, ffmpeg
    is invoked with ``-progress pipe:1`` and the callback is fed fractional
    progress (0.0–1.0) as encoding advances. *expected_duration_sec* is the
    **output** (not input) duration in seconds. See screenspace.py
    ``generate_timelapse`` for the canonical pattern.

    *kind* names the caller's job (``cut``, ``card``, ``concat``, ``wrap``,
    ``reel``, ``screenshot``, ``gif``, ``compress``, ``mux``, ``burn``) and becomes the
    ``ffmpeg.run.<kind>`` profile label, so a report can tell which of a
    clip's three subprocesses cost. Bare ``ffmpeg.run`` is the no-kind fallback.
    """
    with profiling.span(f"ffmpeg.run.{kind}" if kind else "ffmpeg.run"):
        return _run_ffmpeg_process(
            ffmpeg_command,
            input_file=input_file,
            output_file=output_file,
            os_error_message=os_error_message,
            cancel_flag=cancel_flag,
            on_progress=on_progress,
            expected_duration_sec=expected_duration_sec,
        )


def _run_ffmpeg_process(
    ffmpeg_command: list[str],
    *,
    input_file: str,
    output_file: str,
    os_error_message: str,
    cancel_flag: Callable[[], bool] | None,
    on_progress: Callable[[float], None] | None,
    expected_duration_sec: float | None,
) -> subprocess.CompletedProcess[str] | None:
    if (
        on_progress is not None
        and expected_duration_sec is not None
        and expected_duration_sec > 0
    ):
        return _run_ffmpeg_with_progress(
            ffmpeg_command,
            input_file=input_file,
            output_file=output_file,
            os_error_message=os_error_message,
            on_progress=on_progress,
            expected_duration_sec=expected_duration_sec,
            cancel_flag=cancel_flag,
        )
    try:
        if cancel_flag is not None:
            proc = subprocess.Popen(
                ffmpeg_command,
                encoding="utf-8",
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
            # Poll with communicate(): reading only after poll() deadlocks on a full 64
            # KB pipe.
            while True:
                if cancel_flag():
                    utils.terminate_subprocess(proc)
                    return None
                try:
                    out, err = proc.communicate(timeout=0.5)
                except subprocess.TimeoutExpired:
                    continue
                return subprocess.CompletedProcess(
                    ffmpeg_command, proc.returncode, out, err
                )
        return subprocess.run(
            ffmpeg_command, encoding="utf-8", capture_output=True, check=False
        )
    except FileNotFoundError:
        _report_ffmpeg_missing()
        return None
    except OSError as error:
        _report_ffmpeg_os_error(os_error_message, error, input_file, output_file)
        return None


def _run_ffmpeg_with_progress(
    ffmpeg_command: list[str],
    *,
    input_file: str,
    output_file: str,
    os_error_message: str,
    on_progress: Callable[[float], None],
    expected_duration_sec: float,
    cancel_flag: Callable[[], bool] | None,
) -> subprocess.CompletedProcess[str] | None:
    """Run ffmpeg with ``-progress pipe:1`` and stream fractional progress.

    stdout carries the progress key/value stream; stderr is drained on a
    background thread so the OS pipe buffer can't deadlock ffmpeg while we
    block reading stdout. Returns a CompletedProcess whose stderr field
    holds the collected ffmpeg stderr output (for error reporting on
    failure), or None on cancellation / OS-level failure.
    """
    cmd = list(ffmpeg_command) + ["-progress", "pipe:1"]
    try:
        proc = subprocess.Popen(
            cmd,
            encoding="utf-8",
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
    except FileNotFoundError:
        _report_ffmpeg_missing()
        return None
    except OSError as error:
        _report_ffmpeg_os_error(os_error_message, error, input_file, output_file)
        return None

    assert proc.stdout is not None  # guaranteed by stdout=PIPE
    assert proc.stderr is not None  # guaranteed by stderr=PIPE

    stderr_chunks: list[str] = []

    def _drain_stderr() -> None:
        # Drain to EOF or a full stderr pipe deadlocks ffmpeg while we read stdout.
        assert proc.stderr is not None
        stderr_chunks.extend(proc.stderr)

    stderr_thread = threading.Thread(target=_drain_stderr, daemon=True)
    stderr_thread.start()

    expected_us = expected_duration_sec * 1_000_000.0
    on_progress(0.0)
    cancelled = False
    try:
        for line in proc.stdout:
            text = line.strip()
            if text.startswith("out_time_us="):
                try:
                    us = int(text.split("=", 1)[1])
                    on_progress(min(us / expected_us, 0.99))
                except (ValueError, ZeroDivisionError):
                    pass
            if cancel_flag is not None and cancel_flag():
                utils.terminate_subprocess(proc)
                cancelled = True
                break
    finally:
        try:
            proc.stdout.close()
        except OSError:
            pass
        proc.wait()
        stderr_thread.join(timeout=1.0)
        try:
            proc.stderr.close()
        except OSError:
            pass

    if cancelled:
        return None

    on_progress(1.0)
    return subprocess.CompletedProcess(
        ffmpeg_command, proc.returncode, "", "".join(stderr_chunks)
    )


def _add_ffmpeg_stderr(
    error_details: list[str], ffmpeg_result: subprocess.CompletedProcess[str]
) -> list[str]:
    """Append trimmed ffmpeg stderr output to an error details list when available."""
    if ffmpeg_result.stderr:
        error_details.append(f"ffmpeg error: {ffmpeg_result.stderr.strip()}")
    return error_details


def verify_output_file(output_file: str, operation_label: str) -> bool:
    """Return True when an ffmpeg output file exists and is non-empty.

    Callers reserve the output path up front via ``files.get_unique_filename()``,
    which pre-creates a zero-byte placeholder. An existence-only check therefore
    always passed once reservations landed — so an ffmpeg run that exited 0 but
    wrote nothing (e.g. a degenerate span) left the empty placeholder on disk,
    counted as a successful artifact and never released. Require a non-empty file
    so callers route the empty-output case into their normal failure path (which
    releases the reservation / unlinks the placeholder).
    """
    try:
        if Path(output_file).stat().st_size > 0:
            return True
    except OSError:
        pass  # missing (FileNotFoundError) or unstattable → treat as failure
    utils.error_print(
        f"{operation_label} completed but produced an empty or missing output "
        f"file: '{output_file}'"
    )
    return False


def _finalize_ffmpeg_output(
    ffmpeg_result: subprocess.CompletedProcess[str] | None,
    output_file: str,
    *,
    error_message: str,
    error_details: list[str],
    verify_label: str,
    success_noun: str | None = None,
    success_extra: str = "",
) -> bool:
    """Shared post-run tail for single-output ffmpeg ops.

    None → OS/cancel failure (already reported). Non-zero rc → report with
    trimmed stderr. Then require a non-empty output. When *success_noun* is
    given, emit the standard success line (with filesize + optional extra).
    """
    if ffmpeg_result is None:
        return False
    if ffmpeg_result.returncode != 0:
        utils.error_print(
            f"{error_message} with exit code {ffmpeg_result.returncode}",
            _add_ffmpeg_stderr(error_details, ffmpeg_result),
        )
        return False
    if not verify_output_file(output_file, verify_label):
        return False
    if success_noun is not None:
        size = utils.format_filesize(Path(output_file).stat().st_size)
        utils.verbose_print(
            f"+ Generated {success_noun} '{output_file}' successfully.\n"
            f" File size: {size}\n{success_extra}"
        )
    return True


# ---- Cut, subtitle mux, and the shared run_ffmpeg entry ----


@contextlib.contextmanager
def _concat_list_file(clip_paths: list[str]) -> Generator[str]:
    """Write an ffmpeg concat-demuxer list file; unlink it on exit.

    Yields the temp path; each clip is a `file '...'` line with single
    quotes escaped. Always cleaned up on block exit (best-effort).
    """
    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".txt", delete=False, encoding="utf-8"
    ) as file_handle:
        concat_list_file = file_handle.name
        for path in clip_paths:
            abs_path = str(Path(path).resolve())
            escaped_path = abs_path.replace("'", "'\\''")
            file_handle.write(f"file '{escaped_path}'\n")
    try:
        yield concat_list_file
    finally:
        concat_path = Path(concat_list_file)
        if concat_path.exists():
            try:
                concat_path.unlink()
            except OSError as e:
                utils.debug_print(
                    f"Could not remove concat list file '{concat_list_file}': {e}"
                )


# EBU R128 single-pass preset: I=target LUFS, TP=true peak dB, LRA=loudness range.
LOUDNORM_FILTER = "loudnorm=I=-16:TP=-1.5:LRA=11"


def build_ffmpeg_cut_command(
    input_file: str,
    output_file: str,
    start_pos: str,
    duration_seconds: float,
    reencode: bool,
    audio_normalize: bool,
    encoder: str | None = None,
    thread_args: list[str] | None = None,
) -> list[str]:
    """Build ffmpeg argv for cutting a clip. Caller runs subprocess.

    Args:
        input_file: Input video path
        output_file: Output video path
        start_pos: Start timestamp
        duration_seconds: Clip duration in seconds
        reencode: If True, re-encode; if False, stream copy
        audio_normalize: If True, apply loudnorm
        encoder: Video encoder for the re-encode branch. ``None`` or
            ``"libx264"`` adds no ``-c:v`` at all, leaving ffmpeg on its default
            (libx264 for mp4) exactly as before hardware encoding existed.
        thread_args: ``pooled_thread_args`` for the software re-encode; a
            hardware encode ignores them.
    Returns:
        argv list for subprocess (e.g. ['ffmpeg', '-y', ...])
    """
    base = ffmpeg_cmd(
        "-ss",
        start_pos,
        "-i",
        input_file,
        "-t",
        str(duration_seconds),
    )
    if not reencode:
        if audio_normalize:
            # -avoid_negative_ts 1: shift timestamps so output starts at 0 (avoids glitches after cut)
            return base + [
                "-c:v",
                "copy",
                "-c:a",
                "aac",
                "-af",
                LOUDNORM_FILTER,
                "-avoid_negative_ts",
                "1",
                output_file,
            ]
        # Stream copy; -avoid_negative_ts 1 fixes timestamp issues when cutting
        return base + ["-c", "copy", "-avoid_negative_ts", "1", output_file]
    encoder_args = (
        video_encoder_args(encoder)
        if encoder is not None and encoder != "libx264"
        else list(thread_args or [])
    )
    if audio_normalize:
        return base + ["-af", LOUDNORM_FILTER] + encoder_args + [output_file]
    return base + encoder_args + [output_file]


def _check_input(input_file: str, skip_noun: str | None = None) -> bool:
    """Print an error and return False when *input_file* is missing."""
    if Path(input_file).is_file():
        return True
    details = [f"Expected location: {Path(input_file).resolve()}"]
    if skip_noun:
        details.append(f"Skipping this {skip_noun}.")
    utils.error_print(f"Input video file not found: '{input_file}'", details)
    return False


def _clamp_to_eof(
    start_s: float,
    duration: float,
    file_duration: float,
    *,
    noun: str,
    start_label: str,
    range_label: str,
    input_file: str,
) -> float | None:
    """Shorten a span running past EOF; None when nothing is left to cut."""
    title = noun[0].upper() + noun[1:]
    details = [f"Video file: '{input_file}'"]
    if start_s >= file_duration:
        utils.error_print(
            f"{title} start timestamp ({start_label}) is beyond video duration "
            f"({file_duration}s). Skipping.",
            details,
        )
        return None
    if start_s + duration <= file_duration:
        return duration
    clamped = int(file_duration - start_s)
    if clamped <= 0:
        utils.error_print(
            f"{title} range ({range_label}) leaves under a second before the end "
            f"of the video ({file_duration}s). Skipping.",
            details,
        )
        return None
    utils.warning_print(
        f"{title} range ({range_label}) extends beyond video duration "
        f"({file_duration}s); shortening the {noun} to {clamped}s.",
        details,
    )
    return clamped


# Containers mux_subtitles writes and their codec; JS gets it as subtitleContainers to
# filter sources.
SUBTITLE_CODEC_BY_CONTAINER = {
    ".mp4": "mov_text",
    ".m4v": "mov_text",
    ".mov": "mov_text",
    ".mkv": "srt",
    ".webm": "webvtt",
}
# ISOBMFF ignores -disposition:s:0 (measured, ffmpeg 9.1); only .mkv/.webm honour it.
SUBTITLE_ALWAYS_DEFAULT_CONTAINERS = frozenset({".mp4", ".m4v", ".mov"})


def mux_subtitles(
    input_video: str,
    srt_path: str,
    output_video: str,
    *,
    track_title: str = "Transcript",
    track_language: str = "und",
    set_default: bool = True,
) -> bool:
    """Stream-copy *input_video* and add *srt_path* as a soft subtitle stream.

    The subtitle codec is chosen from the output container: ``mov_text`` for
    .mp4/.mov/.m4v, ``srt`` (subrip) for .mkv, ``webvtt`` for .webm.
    Video and audio streams are stream-copied (no re-encode). Returns True
    on success, False on any validation or ffmpeg failure.

    *set_default* controls whether the new track carries the ``default``
    disposition (players turn it on without the viewer picking it). The False
    case writes ``0`` rather than omitting the flag, but **only .mkv/.webm
    honour it**: measured on ffmpeg 9.1, the mp4 muxer reports ``default=1``
    for the subtitle track no matter what is passed (an ISOBMFF track is
    enabled or absent — there is no "present but off"), while ``forced`` on the
    same command does take effect, so this is the muxer and not the argument.
    Callers that expose the flag must say so; see the frontend's Embed
    Subtitles dialog.

    *track_language* is normalized to ISO 639-2 here rather than trusted: the
    mp4 muxer stores only three-letter codes and drops anything else *without
    an error*, so Whisper's two-letter output ("en") used to leave every mp4
    subtitle track untagged. See :func:`utils.normalize_track_language`.
    """
    if not _check_input(input_video):
        return False
    if not Path(srt_path).is_file():
        utils.error_print(
            f"Subtitle file not found: '{srt_path}'",
            [f"Expected location: {Path(srt_path).resolve()}"],
        )
        return False

    suffix = Path(output_video).suffix.lower()
    codec = SUBTITLE_CODEC_BY_CONTAINER.get(suffix)
    if codec is None:
        utils.error_print(
            f"Unsupported output container '{suffix}' for subtitle muxing.",
            [
                f"Output: '{output_video}'",
                "Supported: " + ", ".join(sorted(SUBTITLE_CODEC_BY_CONTAINER)),
            ],
        )
        return False

    ffmpeg_command = ffmpeg_cmd(
        "-i",
        input_video,
        "-i",
        srt_path,
        # Never -map 0: an old subtitle track would take index 0. `?` allows silent
        # videos.
        "-map",
        "0:v?",
        "-map",
        "0:a?",
        "-map",
        "1:0",
        "-c",
        "copy",
        "-c:s",
        codec,
        "-metadata:s:s:0",
        f"language={utils.normalize_track_language(track_language)}",
        "-metadata:s:s:0",
        f"title={track_title}",
        "-disposition:s:0",
        "default" if set_default else "0",
        output_video,
    )

    utils.verbose_print(f"Muxing subtitles into {Path(output_video).name} ({codec}).")
    if config.DEBUGGING:
        config.debug_ic(ffmpeg_command)
        return False

    result = run_ffmpeg_process(
        ffmpeg_command,
        input_file=input_video,
        output_file=output_video,
        os_error_message="Failed to mux subtitles into video.",
        kind="mux",
    )
    return _finalize_ffmpeg_output(
        result,
        output_video,
        error_message="ffmpeg subtitle mux failed",
        error_details=[
            f"Input video: '{input_video}'",
            f"Subtitle: '{srt_path}'",
            f"Output: '{output_video}'",
        ],
        verify_label="Subtitle mux",
    )


def run_ffmpeg(
    input_file: str,
    output_file: str,
    start_pos: str,
    end_pos: str,
    reencode: bool,
    *,
    cancel_flag: Callable[[], bool] | None = None,
) -> bool:
    """Calls ffmpeg to cut a video clip. Requires ffmpeg in system PATH.

    Args:
        input_file: Path to input video file
        output_file: Path for output video file
        start_pos: Start timestamp (format: HH:MM:SS or MM:SS)
        end_pos: End timestamp (format: HH:MM:SS or MM:SS)
        reencode: If True, re-encode video; if False, use stream copy
        cancel_flag: Optional callable; when it returns True the in-flight
            ffmpeg subprocess is terminated and the function returns False.

    Returns:
        True if video was generated successfully, False otherwise.
    """
    if config.DEBUGGING:
        config.debug_ic(input_file, output_file, start_pos, end_pos)
    if not _check_input(input_file, "clip"):
        return False

    duration = get_duration(start_pos, end_pos)
    if duration is None:
        # Error already printed by get_duration
        return False

    duration_seconds = get_file_duration(input_file)
    if duration_seconds is None:
        # Error already printed by get_file_duration
        return False

    if duration <= 0:
        utils.error_print(
            "Clip has no length. Skipping.",
            [
                f"Start: {start_pos}, End: {end_pos}, Duration: {duration}s",
                "The end timestamp must be after the start timestamp.",
            ],
        )
        return False
    # Shorten, never drop, a span past EOF (end-of-session timestamps overshoot).
    clamped = _clamp_to_eof(
        _timestamp_seconds(start_pos) or 0.0,
        duration,
        duration_seconds,
        noun="clip",
        start_label=start_pos,
        range_label=f"{start_pos} to {end_pos}",
        input_file=input_file,
    )
    if clamped is None:
        return False
    duration = clamped
    if config.DEBUGGING:
        config.debug_ic(duration, duration_seconds)
    if duration > config.MAX_CLIP_DURATION_SECONDS:
        if utils.NO_INPUT_MODE:
            utils.warning_print(
                f"Generating long clip ({duration}s, > {config.MAX_CLIP_DURATION_SECONDS}s) in non-interactive mode."
            )
        else:
            yn = utils.read_user_input(
                f"The generated video will be {duration}s ({duration // 60}m {duration % 60}s), over 10 minutes long. Generate anyway? [y/n]\n>> "
            )
            if yn.strip().lower() != "y":
                return False

    utils.verbose_print(f"Cutting {input_file} from {start_pos} to {end_pos}.")
    if config.DEBUGGING:
        utils.debug_print(
            f"Debugging enabled, not calling ffmpeg.\n  input_file: {input_file},\n  output_file: {output_file}"
        )
        return False

    thread_args = pooled_thread_args_for(input_file) if reencode else []

    def build_command(encoder: str) -> list[str]:
        return build_ffmpeg_cut_command(
            input_file,
            output_file,
            start_pos,
            duration,
            reencode,
            config.AUDIO_NORMALIZE,
            encoder=encoder if reencode else None,
            thread_args=thread_args,
        )

    # Stream copy has no encoder to fail over; skip the hardware probe.
    encoder = resolve_video_encoder() if reencode else "libx264"
    utils.debug_print(f"ffmpeg_command is '{' '.join(build_command(encoder))}'")
    ffmpeg_result = run_ffmpeg_encode(
        build_command,
        encoder=encoder,
        input_file=input_file,
        output_file=output_file,
        os_error_message="ffmpeg could not successfully run.",
        kind="cut",
        cancel_flag=cancel_flag,
    )
    # No filesize enforcement here: later wraps/concats re-encode. Callers enforce on
    # the final artifact.
    return _finalize_ffmpeg_output(
        ffmpeg_result,
        output_file,
        error_message="ffmpeg failed",
        error_details=[
            f"Input: '{input_file}', Output: '{output_file}'",
            f"Timestamps: {start_pos} to {end_pos}",
        ],
        verify_label="ffmpeg",
        success_noun="video",
        success_extra=f" Expected duration: {duration} s\n",
    )


# ---- Extraction: screenshots, thumbnails, sprites, audio snippets, GIFs ----


def extract_screenshot(
    input_file: str,
    output_file: str,
    timestamp: str,
    *,
    cancel_flag: Callable[[], bool] | None = None,
) -> bool:
    """Extract a single screenshot frame at the given timestamp.

    Args:
        input_file: Path to input video file
        output_file: Path for output screenshot file (.png)
        timestamp: Timestamp to capture (format: HH:MM:SS or MM:SS)
        cancel_flag: Optional callable; when it returns True the in-flight
            ffmpeg subprocess is terminated and the function returns False.

    Returns:
        True if screenshot was generated successfully, False otherwise.
    """
    if config.DEBUGGING:
        config.debug_ic(input_file, output_file, timestamp)
    if output_file.lower().endswith(".webp") and not check_webp_support():
        _warn_encoder_missing_once("webp", output_file)
        return False
    if not _check_input(input_file, "screenshot"):
        return False

    file_duration = get_file_duration(input_file)
    if file_duration is not None:
        start_seconds = _timestamp_seconds(timestamp)
        if start_seconds is not None and start_seconds >= file_duration:
            utils.error_print(
                f"Screenshot timestamp ({timestamp}) is beyond video duration ({file_duration}s). Skipping.",
                [f"Video file: '{input_file}'"],
            )
            return False

    utils.verbose_print(f"Extracting screenshot from {input_file} at {timestamp}.")
    if config.DEBUGGING:
        utils.debug_print(
            f"Debugging enabled, not calling ffmpeg.\n  input_file: {input_file},\n  output_file: {output_file}"
        )
        return False

    ffmpeg_command = ffmpeg_cmd(
        "-ss",
        timestamp,
        "-i",
        input_file,
        "-vframes",
        "1",
        "-q:v",
        config.FFMPEG_SCREENSHOT_QUALITY,
        output_file,
    )
    utils.debug_print(f"ffmpeg screenshot command: {' '.join(ffmpeg_command)}")

    ffmpeg_result = run_ffmpeg_process(
        ffmpeg_command,
        input_file=input_file,
        output_file=output_file,
        os_error_message="ffmpeg could not successfully run for screenshot extraction.",
        kind="screenshot",
        cancel_flag=cancel_flag,
    )
    return _finalize_ffmpeg_output(
        ffmpeg_result,
        output_file,
        error_message="ffmpeg screenshot failed",
        error_details=[
            f"Input: '{input_file}', Output: '{output_file}'",
            f"Timestamp: {timestamp}",
        ],
        verify_label="ffmpeg screenshot",
        success_noun="screenshot",
    )


def extract_thumbnail_bytes(
    input_file: str,
    start_seconds: float,
    *,
    width: int = 200,
) -> bytes | None:
    """Extract a small JPEG thumbnail frame from a video at *start_seconds*.

    Frame-accurate: :func:`accurate_seek_pre_post` chooses a single pre-input
    ``-ss`` on t=0 media, or the two-stage idiom when the container's
    ``start_time`` is non-zero (MPEG-TS). Returns raw JPEG bytes on success
    or ``None`` on any failure.
    """
    if config.DEBUGGING:
        config.debug_ic(input_file, start_seconds, width)
        return None

    if not Path(input_file).is_file():
        return None

    pre, post = accurate_seek_pre_post(
        max(0.0, start_seconds),
        container_start=_container_start_seconds(input_file),
    )
    cmd = ffmpeg_cmd(
        *pre,
        "-i",
        input_file,
        *post,
        "-vframes",
        "1",
        "-vf",
        f"scale={width}:-1",
        *_MJPEG_PIPE_TAIL,
    )
    return _ffmpeg_bytes(cmd, timeout=15)


def extract_sprite_sheet_bytes(
    input_file: str,
    start_seconds: float,
    duration_seconds: float,
    cols: int,
    rows: int,
    *,
    frame_width: int = 160,
    seek_frames: bool = False,
) -> bytes | None:
    """Extract a single tiled JPEG sprite sheet for hover scrubbing.

    Samples ``cols * rows`` frames evenly across ``[start, start + duration]``
    and lays them out left-to-right, top-to-bottom into one image. Frame ``i``
    corresponds to source time ``start + i * (duration / (cols * rows))`` — the
    frontend card scrubber maps cursor position to a frame and shifts
    ``background-position`` accordingly. Returns JPEG bytes or ``None`` on
    failure.

    ``seek_frames=True`` grabs each frame with its own fast input-seek in a
    thread pool and composites the grid with PIL, making the cost
    O(frame_count) instead of O(duration): the default single-pass ``fps``
    filter decodes the *entire* span to emit its frames, which takes seconds
    on the minutes-long spans Composer's timeline tiles cover. Each seek still
    decodes up to one GOP, so on long-GOP footage the seek path has a floor.
    Measured on 1080p with OBS's 8.3 s keyframes, 5×5 grid: single-pass
    159 ms (10 s span) → 1.09 s (180 s) → 3.5 s (600 s); seek ~1.0 s flat.
    Studio switches at ``STUDIO_SCRUBBER_SEEK_SECONDS``.
    """
    if config.DEBUGGING:
        config.debug_ic(input_file, start_seconds, duration_seconds, cols, rows)
        return None

    if not Path(input_file).is_file():
        return None

    if seek_frames:
        return _extract_sprite_sheet_seek(
            input_file, start_seconds, duration_seconds, cols, rows, frame_width
        )

    frame_count = max(1, cols * rows)
    duration = max(0.1, duration_seconds)
    cmd = ffmpeg_cmd(
        "-ss",
        str(max(0.0, start_seconds)),
        "-t",
        str(duration),
        "-i",
        input_file,
        "-frames:v",
        "1",
        "-vf",
        f"fps={frame_count}/{duration},scale={frame_width}:-1,tile={cols}x{rows}",
        *_MJPEG_PIPE_TAIL,
    )
    return _ffmpeg_bytes(cmd, timeout=20)


def _extract_sprite_sheet_seek(
    input_file: str,
    start_seconds: float,
    duration_seconds: float,
    cols: int,
    rows: int,
    frame_width: int,
) -> bytes | None:
    """Seek-based sprite sheet: one fast ``-ss`` grab per frame, PIL composite.

    Each frame decodes at most one GOP (keyframe seek + roll-forward), so a
    ten-minute span costs the same as a ten-second one. Frame ``i`` samples
    ``start + i * step``, the time the scrubber plays audio from. Frames past EOF (or
    individually failed grabs) reuse the previous frame so the grid stays
    aligned; returns ``None`` only when every grab fails.
    """
    frame_count = max(1, cols * rows)
    duration = max(0.1, duration_seconds)
    step = duration / frame_count
    start = max(0.0, start_seconds)
    times = [start + i * step for i in range(frame_count)]

    def grab(ts: float) -> bytes | None:
        cmd = ffmpeg_cmd(
            "-ss",
            str(ts),
            "-i",
            input_file,
            "-frames:v",
            "1",
            "-vf",
            f"scale={frame_width}:-1",
            *_MJPEG_PIPE_TAIL,
        )
        return _ffmpeg_bytes(cmd, timeout=15)

    workers = min(8, os.cpu_count() or 4, frame_count)
    if frame_count >= 2:
        with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool:
            grabs = list(pool.map(grab, times))
    else:
        grabs = [grab(times[0])]

    # Deferred: keep PIL off the CLI's hot import path (video.py loads at startup).
    from io import BytesIO

    from PIL import Image

    frames: list[Any] = []
    fw = fh = 0
    for data in grabs:
        if data is None:
            frames.append(None)
            continue
        try:
            img = Image.open(BytesIO(data))
            img.load()
        except OSError:
            frames.append(None)
            continue
        frames.append(img)
        fw = max(fw, img.width)
        fh = max(fh, img.height)
    if not fw or not fh:
        return None

    sheet = Image.new("RGB", (cols * fw, rows * fh), (16, 16, 16))
    last = None
    for i in range(frame_count):
        img = frames[i] if frames[i] is not None else last
        if img is None:
            continue
        last = img
        sheet.paste(img, ((i % cols) * fw, (i // cols) * fh))
    out = BytesIO()
    sheet.save(out, format="JPEG", quality=82)
    return out.getvalue()


def extract_audio_segment_bytes(
    input_file: str,
    start_seconds: float,
    duration_seconds: float,
    *,
    sample_rate: int = 22050,
) -> bytes | None:
    """Extract ``[start, start + duration]`` as mono 16-bit PCM WAV bytes.

    Downsampled to *sample_rate* and written to a temp file (not a pipe) so the
    WAV header carries a correct data-chunk size — a non-seekable pipe leaves
    that size unwritten, which some browsers' WebAudio ``decodeAudioData``
    reject. PCM WAV decodes reliably across browsers, unlike compressed audio in
    a video container. Returns WAV bytes or ``None`` on failure.
    """
    if config.DEBUGGING:
        config.debug_ic(input_file, start_seconds, duration_seconds, sample_rate)
        return None

    if not Path(input_file).is_file():
        return None

    duration = max(0.05, duration_seconds)
    tmp_fd, tmp_path = tempfile.mkstemp(suffix=".wav")
    os.close(tmp_fd)
    cmd = ffmpeg_cmd(
        "-ss",
        str(max(0.0, start_seconds)),
        "-t",
        str(duration),
        "-i",
        input_file,
        "-vn",
        "-ac",
        "1",
        "-ar",
        str(sample_rate),
        "-acodec",
        "pcm_s16le",
        "-f",
        "wav",
        tmp_path,
    )

    try:
        result = subprocess.run(cmd, capture_output=True, timeout=20, check=False)
        if result.returncode != 0:
            return None
        data = Path(tmp_path).read_bytes()
        return data or None
    except (FileNotFoundError, OSError, subprocess.TimeoutExpired):
        return None
    finally:
        try:
            os.remove(tmp_path)
        except OSError:
            pass


def extract_gif(
    input_file: str,
    output_file: str,
    timestamp: str,
    duration_seconds: int,
    *,
    cancel_flag: Callable[[], bool] | None = None,
) -> bool:
    """Extract a GIF segment starting at timestamp.

    Args:
        input_file: Path to input video file
        output_file: Path for output GIF file (.gif)
        timestamp: Start timestamp (format: HH:MM:SS or MM:SS)
        duration_seconds: GIF duration in seconds
        cancel_flag: Optional callable; when it returns True the in-flight
            ffmpeg subprocess is terminated and the function returns False.

    Returns:
        True if GIF was generated successfully, False otherwise.
    """
    if config.DEBUGGING:
        config.debug_ic(input_file, output_file, timestamp, duration_seconds)
    if output_file.lower().endswith(".webp") and not check_webp_support():
        _warn_encoder_missing_once("webp", output_file)
        return False
    if output_file.lower().endswith(".webm") and not check_vp9_support():
        _warn_encoder_missing_once("vp9", output_file)
        return False
    if not _check_input(input_file, "GIF"):
        return False
    if duration_seconds <= 0:
        utils.error_print(
            f"Invalid GIF duration: {duration_seconds}",
            ["Duration must be greater than 0 seconds."],
        )
        return False

    file_duration = get_file_duration(input_file)
    start_seconds = _timestamp_seconds(timestamp)
    if file_duration is not None and start_seconds is not None:
        clamped = _clamp_to_eof(
            start_seconds,
            duration_seconds,
            file_duration,
            noun="GIF",
            start_label=timestamp,
            range_label=f"{timestamp} + {duration_seconds}s",
            input_file=input_file,
        )
        if clamped is None:
            return False
        duration_seconds = int(clamped)

    utils.verbose_print(
        f"Extracting GIF from {input_file} at {timestamp} ({duration_seconds}s)."
    )
    if config.DEBUGGING:
        utils.debug_print(
            f"Debugging enabled, not calling ffmpeg.\n  input_file: {input_file},\n  output_file: {output_file}"
        )
        return False

    out_lower = output_file.lower()
    is_webm = out_lower.endswith(".webm")
    is_webp = out_lower.endswith(".webp")

    ffmpeg_command = ffmpeg_cmd(
        "-ss",
        timestamp,
        "-t",
        str(duration_seconds),
        "-i",
        input_file,
        "-vf",
        f"fps={config.GIF_FPS},scale={config.GIF_SCALE_WIDTH}:-1:flags=lanczos",
    )
    if is_webm:
        # Silent VP9; looping is the viewer's <video loop> job, not the container's.
        ffmpeg_command += [
            "-c:v",
            "libvpx-vp9",
            "-b:v",
            "0",
            "-crf",
            "32",
            "-row-mt",
            "1",
            "-an",
        ]
    else:
        ffmpeg_command += ["-loop", "0"]
        if is_webp:
            ffmpeg_command += ["-quality", str(config.WEBP_QUALITY)]
    ffmpeg_command.append(output_file)
    utils.debug_print(f"ffmpeg gif command: {' '.join(ffmpeg_command)}")

    ffmpeg_result = run_ffmpeg_process(
        ffmpeg_command,
        input_file=input_file,
        output_file=output_file,
        os_error_message="ffmpeg could not successfully run for GIF extraction.",
        kind="gif",
        cancel_flag=cancel_flag,
    )
    return _finalize_ffmpeg_output(
        ffmpeg_result,
        output_file,
        error_message="ffmpeg GIF extraction failed",
        error_details=[
            f"Input: '{input_file}', Output: '{output_file}'",
            f"Timestamp: {timestamp}, Duration: {duration_seconds}s",
        ],
        verify_label="ffmpeg GIF extraction",
        success_noun="GIF",
    )


# ---- Probing: durations, properties, multi-part timelines, audio tracks ----


# NTSC rates; ffmpeg's log prints them rounded to two decimals.
_NTSC_RATES = tuple(n * 1000 / 1001 for n in (12, 15, 24, 30, 48, 60, 120))

# Channel layout names that do not spell their count as "5.1".
_NAMED_LAYOUT_CHANNELS = {
    "mono": 1,
    "stereo": 2,
    "downmix": 2,
    "binaural": 2,
    "quad": 4,
    "hexagonal": 6,
    "octagonal": 8,
    "cube": 8,
    "hexadecagonal": 16,
}


def _layout_channels(layout: str) -> int:
    """Channel count of an ffmpeg layout name, 0 if unknown.

    The log names the layout but not the count: ``stereo``,
    ``5.1(side)``, ``6 channels (FL+FR+...)``, ``ambisonic 1+stereo``.
    """
    counted = re.match(r"(\d+) channels", layout)
    if counted:
        return int(counted[1])
    ambisonic = re.match(r"ambisonic (\d+)(?:\+(.+))?$", layout)
    if ambisonic:
        extra = _layout_channels(ambisonic[2]) if ambisonic[2] else 0
        return (int(ambisonic[1]) + 1) ** 2 + extra
    base = layout.partition("(")[0]
    if re.fullmatch(r"\d+(\.\d+)+", base):
        return sum(int(part) for part in base.split("."))
    return _NAMED_LAYOUT_CHANNELS.get(base, 0)


def _snap_frame_rate(printed: float, tick_rate: float) -> float:
    """Undo the log's two-decimal rounding of a frame rate.

    A frame lasts a whole number of time-base ticks when the container can
    express its rate, so a candidate that does is preferred. Matroska's
    1/1000 base cannot express most rates; there the NTSC list and ffmpeg's
    own guess grid of 1/12 fps decide.
    """
    if printed <= 0:
        return 0.0

    def fits(rate: float) -> bool:
        ticks = tick_rate / rate
        return ticks >= 1 and abs(ticks - round(ticks)) < 1e-6

    def prints_alike(rate: float) -> bool:
        return abs(rate - printed) <= 0.0051

    ntsc = next((rate for rate in _NTSC_RATES if prints_alike(rate)), None)
    if ntsc and fits(ntsc):
        return ntsc
    if fits(printed):
        return printed
    twelfth = round(printed * 12) / 12
    candidates = [ntsc or 0.0, twelfth]
    ticks = round(tick_rate / printed)
    if ticks:
        candidates.append(tick_rate / ticks)
    return next((rate for rate in candidates if rate and prints_alike(rate)), printed)


def _parse_stream_line(kind: str, text: str) -> dict[str, Any]:
    """Fields of one ``Stream #0:N: Video: ...`` log line after its kind.

    Video reads ``h264 (High), yuv420p(tv), 1920x1080 [SAR ..], 30 tbr, 15360
    tbn``; audio reads ``aac (LC), 48000 Hz, stereo, fltp``.
    """
    codec = text.partition(",")[0].partition(" ")[0].strip()
    stream: dict[str, Any] = {"kind": kind, "codec": codec if codec != "none" else None}
    if kind == "Audio":
        audio = re.search(r", (?:(\d+) Hz, )?([^,]+)", text)
        stream["sample_rate"] = int(audio[1] or 0) if audio else 0
        stream["layout"] = audio[2].strip() if audio else ""
        return stream

    def rate(unit: str) -> float:
        match = re.search(rf", ([\d.]+)(k?) {unit}\b", text)
        return float(match[1]) * (1000 if match[2] else 1) if match else 0.0

    picture = re.search(r", (\w+)(?:\([^()]*\))?, (\d+)x(\d+)", text)
    stream["pix_fmt"] = picture[1] if picture and picture[1] != "none" else None
    stream["width"] = int(picture[2]) if picture else 0
    stream["height"] = int(picture[3]) if picture else 0
    stream["tbr"], stream["tbn"] = rate("tbr"), rate("tbn")
    return stream


def _parse_probe_log(log: str) -> dict[str, Any]:
    """Read ffmpeg's ``Input #0`` summary: duration, start and streams.

    Stream lines are indented by two spaces, their tags by six. ffmpeg starts
    every further line of a multi-line tag with 22 spaces and a colon, so a
    title that imitates another line cannot match. ffmpeg never translates its
    log, so the system language does not matter.
    """
    info: dict[str, Any] = {"duration": None, "start": 0.0, "streams": []}
    stream: dict[str, Any] | None = None
    tag = ""
    for raw in log[max(0, log.find("Input #0, ")) :].split("\n"):
        line = raw.removesuffix("\r")
        timing = re.match(
            r"  Duration: (?:(\d+):(\d+):(\d+\.\d+)|N/A)(?:, start: (-?[\d.]+))?", line
        )
        if timing:
            hours, minutes, seconds, start = timing.groups()
            if seconds is not None:
                whole = int(hours) * 3600 + int(minutes) * 60
                info["duration"] = whole + float(seconds)
            info["start"] = float(start or 0)
            continue
        opened = re.match(
            r"  Stream #0:(\d+)(?:\[0x[0-9a-f]+\])?(?:\((.*?)\))?: (\w+): (.*)", line
        )
        if opened:
            index, language, kind, text = opened.groups()
            stream = None
            if kind in ("Video", "Audio"):
                stream = _parse_stream_line(kind, text)
                stream |= {"index": int(index), "language": language or ""}
                info["streams"].append(stream)
            continue
        more = re.match(r" {22}: (.*)", line)
        if more and stream is not None and tag:
            stream[tag] += "\n" + more[1]
            continue
        turned = re.match(r"(?i) {6}display ?matrix: rotation of (-?[\d.]+)", line)
        if turned and stream is not None and stream["kind"] == "Video":
            stream["rotation"] = round(float(turned[1])) % 360
            # ffmpeg turns frames upright on decode, so report the upright size.
            if stream["rotation"] in (90, 270):
                size = stream["width"], stream["height"]
                stream["height"], stream["width"] = size
            continue
        named = re.match(r" {6}(\S+) *: (.*)", line)
        tag = named[1] if named and named[1] in ("title", "handler_name") else ""
        if named and stream is not None and tag:
            stream[tag] = named[2]
    # A container with programs lists its streams by program, not by index.
    info["streams"].sort(key=lambda found: found["index"])
    return info


def _first_packet_seconds(stream: str, *args: str) -> float | None:
    """Timestamp of the first packet of *stream* that ffmpeg copies for *args*."""
    # A frame cap, since ``-t`` would count from zero under ``-copyts``.
    one = ("-map", stream, "-frames", "1", "-c", "copy", "-f", "framecrc", "-")
    try:
        out, _log = _run_probe(*args, *one)
    except (subprocess.CalledProcessError, OSError):
        return None
    return next(iter(_packet_times(out)), (None, False))[0]


def _precise_duration(filepath: str, logged: float, start: float) -> float:
    """Container duration to one time-base tick, or *logged* if unknown.

    The log rounds to 10 ms, which can push a length across a half second and
    move every later part of a multi-part recording by one. ``-sseof`` counts
    back from the real end and shifts timestamps by it; ``-copyts`` keeps them,
    so the difference between the two is that end. *start* is the container's
    start time, which the end includes and the duration does not.
    """
    back = 0.25
    seek = ("-sseof", f"-{back}", "-i", filepath)
    # One track at a time: a copy of both stalls when one ends early.
    for stream in ("0:v:0", "0:a:0"):
        shifted = _first_packet_seconds(stream, *seek)
        if shifted is None:
            continue
        original = _first_packet_seconds(stream, "-copyts", *seek)
        if original is None:
            continue
        precise = round(original - shifted + back - start, 6)
        if abs(precise - logged) <= 0.0061:
            return precise
    return logged


def _packet_times(out: str) -> Iterator[tuple[float, bool]]:
    """Yield ``(pts seconds, is keyframe)`` from ``framecrc`` rows of any stream.

    Rows are ``stream, dts, pts, duration, size, crc[, F=0x..]``. The flags
    field is left out for a plain keyframe; bit 0 marks one otherwise.
    """
    bases: dict[str, float] = {}
    for line in out.splitlines():
        base = re.match(r"#tb (\d+): (\d+)/(\d+)", line)
        if base:
            bases[base[1]] = int(base[2]) / int(base[3])
            continue
        fields = [field.strip() for field in line.split(",")]
        if len(fields) < 6 or fields[0] not in bases:
            continue
        try:
            pts = int(fields[2])
        except ValueError:
            continue
        if pts == -(2**63):
            continue
        flags = next((f[2:] for f in fields[6:] if f.startswith("F=")), "0x1")
        yield pts * bases[fields[0]], bool(int(flags, 16) & 1)


def _read_container(filepath: str) -> dict[str, Any]:
    """Open a file with ffmpeg and return its parsed log summary.

    No output is given on purpose: ffmpeg then prints the summary and stops.
    Even a zero-length copy reads on until every track has a packet, which is
    the whole file when one starts late. Raises like :func:`_run_probe`.
    """
    # Without the zero, ffmpeg names a layout the file never stated.
    source = ("-guess_layout_max", "0", "-i", filepath)
    _out, log = _run_probe(*source, check=False)
    if "Input #0, " not in log:
        raise subprocess.CalledProcessError(1, ["ffmpeg", "-i", filepath], stderr=log)
    info = _parse_probe_log(log)
    logged = info["duration"]
    if logged is not None and round(logged * 100) % 100 == 50:
        info["duration"] = _precise_duration(filepath, logged, info["start"])
    return info


def _probe_container_duration(filepath: str) -> int | None:
    """Duration-only read for fallback paths; emits detailed errors."""
    try:
        duration_seconds = _read_container(filepath)["duration"]
    except FileNotFoundError:
        _report_ffmpeg_missing()
        return None
    except subprocess.CalledProcessError as e:
        utils.error_print(
            f"ffmpeg failed to read video file: '{filepath}'",
            [
                f"ffmpeg exit code: {e.returncode}",
                "The file may be corrupted, not a valid video, or in an unsupported format.",
            ],
        )
        return None
    if duration_seconds is None:
        utils.error_print(
            f"Could not read duration from video file: '{filepath}'",
            ["ffmpeg reported no duration."],
        )
        return None
    return round(duration_seconds)


def get_file_duration(filepath: str) -> int | None:
    """Duration of a video container in whole seconds.

    Reuses ``probe_video_properties`` when possible so one file is not probed
    twice for duration vs stream metadata.

    Args:
        filepath: Path to video file

    Returns:
        The duration in seconds, or None if the file cannot be probed.
    """
    key = _resolved_path_and_mtime(filepath)
    if key is None:
        utils.error_print(
            f"Video file not found: '{filepath}'",
            [
                f"Expected location: {Path(filepath).resolve()}",
                "Please ensure the video file exists in the configured input directory or working directory.",
            ],
        )
        return None
    cached_dur = _file_duration_cache.get(key)
    if cached_dur is not None:
        if config.PROFILING:
            profiling.count("video.duration_cache.hit")
        # -1 caches a failed probe so repeat calls skip the probe chain.
        return cached_dur if cached_dur >= 0 else None
    if config.PROFILING:
        profiling.count("video.duration_cache.miss")

    probed = probe_video_properties(filepath)
    if probed is not None:
        dur_f = float(probed.get("duration") or 0)
        if dur_f > 0:
            rounded = round(dur_f)
            _file_duration_cache[key] = rounded
            return rounded

    dur = _probe_container_duration(filepath)
    _file_duration_cache[key] = dur if dur is not None else -1
    return dur


def _parallel_probe(items: list[str], probe_fn: Callable[[str], Any]) -> list[Any]:
    """Map *probe_fn* over *items* in a small thread pool, preserving input order.

    ffmpeg is a subprocess, so probing is pure I/O wait and releases the GIL —
    a reel's worth of clips probes in roughly the time of the slowest single
    probe instead of the sum. Results land at their original index, which every
    caller relies on (props lists run parallel to their path list).

    No lock is needed here: the probe caches (``_video_properties_cache`` /
    ``_file_duration_cache``) are plain dicts keyed by
    ``(resolved_path, mtime_ns)``, the paths in one call are distinct, and a
    duplicate concurrent probe of the same file is single-flighted inside
    ``probe_video_properties`` itself. Fewer than 2 items skips the pool.

    Every ``probe_fn`` passed here reads container headers (duration, stream
    properties) rather than decoding, so the width is set by how many ffmpeg
    processes can wait on I/O at once, not by core count. Measured on 24 files:
    1 worker 0.97 s, 4 workers 0.25 s, 8 workers 0.14 s, 12 workers 0.13 s — the
    curve is flat past 8, which is where the cap sits. A decoding probe
    (``probe_max_keyframe_gap``) would want a CPU-shaped cap instead; it does not
    come through here.
    """
    if len(items) < 2:
        return [probe_fn(item) for item in items]

    results: list[Any] = [None] * len(items)
    with concurrent.futures.ThreadPoolExecutor(max_workers=min(8, len(items))) as pool:
        future_to_idx = {
            pool.submit(probe_fn, item): idx for idx, item in enumerate(items)
        }
        for future in concurrent.futures.as_completed(future_to_idx):
            results[future_to_idx[future]] = future.result()
    return results


def prewarm_probes(paths: Iterable[str]) -> None:
    """Probe *paths* in parallel so later per-file lookups are cache hits.

    For callers that walk a participant list and probe each entry inside the
    loop: the loop stays sequential and readable, but the probe subprocesses it
    would have serialized are already paid for. Properties are what get probed
    because ``get_file_duration`` reads its answer out of the properties cache,
    so one probe per file warms both.

    Duplicates are collapsed, and probe failures are swallowed here — a file that
    cannot be probed simply stays uncached and its caller re-probes it and
    handles the ``None`` as it always did. Prewarming must never be the thing
    that fails a request.
    """
    unique = list(dict.fromkeys(str(p) for p in paths))
    if len(unique) < 2:
        return

    def _quiet(path: str) -> None:
        try:
            probe_video_properties(path)
        except Exception as exc:
            # Deliberately broad: leave the file uncached and let the caller re-probe,
            # never break the page.
            utils.verbose_print(f"Could not prewarm probe for {path}: {exc}")

    _parallel_probe(unique, _quiet)


def build_source_timeline(paths: list[str]) -> list[tuple[str, int, int]] | None:
    """Build a concatenated-timeline view of multiple source videos.

    Given an ordered list of source-video paths that form one continuous
    recording (a participant whose session spans several files), probe each
    duration and return ``[(path, duration, cumulative_start), ...]`` where
    ``cumulative_start`` is the sum of all preceding durations (the first entry
    starts at 0). A global timestamp is mapped into a sub-video by walking these
    ranges (see ``utils.map_global_to_segment``).

    Durations are probed in parallel (``_parallel_probe``); only the cumulative
    fold is sequential. Returns ``None`` if any file's duration cannot be probed
    — the caller should skip the clip rather than guess offsets. Normally called
    for 2+ paths (``timeline_or_none`` keeps single-video participants from
    probing at all); a single path still takes the sequential path.
    """
    durations = _parallel_probe(paths, get_file_duration)
    if any(duration is None for duration in durations):
        return None

    timeline: list[tuple[str, int, int]] = []
    cumulative = 0
    for path, duration in zip(paths, durations, strict=True):
        timeline.append((path, duration, cumulative))
        cumulative += duration
    return timeline


def timeline_or_none(paths: list[str]) -> list[tuple[str, int, int]] | None:
    """Build a source timeline for 2+ paths, else None (single-video fast path).

    The single guard that preserves the no-extra-probe contract: callers pass a
    participant's ordered paths and only multi-video participants get a probed
    timeline; a single-video participant returns None and keeps the original
    single-file code path.
    """
    return build_source_timeline(paths) if len(paths) >= 2 else None


def first_audio_track(props: dict[str, Any] | None) -> dict[str, Any] | None:
    """First audio stream of a probe result, or None when the file has no audio."""
    tracks = (props or {}).get("audio_tracks") or []
    return tracks[0] if tracks else None


def probe_video_properties(filepath: str) -> dict[str, Any] | None:
    """Probe video file for stream properties (resolution, codecs, timing).

    Returns:
        Dict with 'width' (int), 'height' (int), both as displayed,
        'rotation' (degrees the file asks players to turn it), 'video_codec' (str),
        'audio_tracks' (list of per-audio-stream dicts: index/codec/channels/
        sample_rate/channel_layout/title/language/handler/label),
        'audio_track_count' (int),
        'fps' (float, 0.0 if unknown), 'duration' (float seconds to 10 ms, 0.0 if
        unknown),
        'nb_frames' (int, 0 if unknown),
        'video_timescale' (int ticks per second of the video track, 0 if unknown),
        or None if probe fails.
    """
    if config.DEBUGGING:
        result = {
            "width": 1920,
            "height": 1080,
            "rotation": 0,
            "video_codec": "h264",
            "pix_fmt": "yuv420p",
            "audio_tracks": [
                {
                    "index": 0,
                    "codec": "aac",
                    "channels": 2,
                    "sample_rate": 48000,
                    "channel_layout": "stereo",
                    "title": "",
                    "language": "",
                    "handler": "",
                    "label": "Track 1",
                }
            ],
            "audio_track_count": 1,
            "fps": 30.0,
            "duration": 300.0,
            "nb_frames": 9000,
            "start_time": 0.0,
            "video_timescale": 90000,
        }
        # DEBUGGING files may not exist; a synthetic key keeps the cache working.
        key = _resolved_path_and_mtime(filepath) or (str(Path(filepath).resolve()), 0)
        _video_properties_cache[key] = result
        _file_duration_cache[key] = round(result["duration"])
        return result

    key = _resolved_path_and_mtime(filepath)
    if key is None:
        return None
    if key in _video_properties_cache:
        if config.PROFILING:
            profiling.count("video.props_cache.hit")
        return _video_properties_cache[key]
    with _probe_inflight_guard:
        flight = _probe_inflight.get(key)
        if flight is None:
            flight = _probe_inflight[key] = threading.Lock()
    with flight:
        if key in _video_properties_cache:
            if config.PROFILING:
                profiling.count("video.props_cache.hit")
            return _video_properties_cache[key]
        if config.PROFILING:
            profiling.count("video.props_cache.miss")
        try:
            return _probe_video_properties_uncached(filepath, key)
        finally:
            with _probe_inflight_guard:
                _probe_inflight.pop(key, None)


def _probe_video_properties_uncached(
    filepath: str, key: tuple[str, int]
) -> dict[str, Any] | None:
    """The ffmpeg run behind probe_video_properties; caller holds the key's flight."""
    try:
        info = _read_container(filepath)
    except (subprocess.CalledProcessError, OSError):
        return None

    picture = next((s for s in info["streams"] if s["kind"] == "Video"), None)
    if not picture or not picture["codec"]:
        return None
    if picture["width"] <= 0 or picture["height"] <= 0:
        return None

    # 15360 tbn is a 1/15360 time base; concat-copy needs every input to share it.
    tick_rate = picture["tbn"]
    video_timescale = int(tick_rate) if tick_rate.is_integer() else 0
    fps = _snap_frame_rate(picture["tbr"], tick_rate)
    nb_frames = _mp4_frame_count(filepath)

    audio_tracks: list[dict[str, Any]] = []
    for stream in (s for s in info["streams"] if s["kind"] == "Audio"):
        layout = stream["layout"]
        title = stream.get("title", "").strip()
        language = stream["language"].strip()
        handler = stream.get("handler_name", "").strip()
        # Audio-relative index: ffmpeg's a:N selector for per-track extraction.
        track_index = len(audio_tracks)
        # Label priority: title, non-generic handler name, language, ordinal.
        meaningful_handler = (
            handler
            if handler and handler.lower() not in _GENERIC_AUDIO_HANDLERS
            else ""
        )
        # "und" (undefined) is MP4's default language tag, not a real name.
        lang_label = language.upper() if language and language.lower() != "und" else ""
        label = title or meaningful_handler or lang_label or f"Track {track_index + 1}"
        audio_tracks.append(
            {
                "index": track_index,
                "codec": stream["codec"],
                "channels": _layout_channels(layout),
                "sample_rate": stream["sample_rate"],
                # "2 channels" means the file names no layout.
                "channel_layout": None
                if not layout or re.fullmatch(r"\d+ channels", layout)
                else layout,
                "title": title,
                "language": language,
                "handler": handler,
                "label": label,
            }
        )

    fmt_duration = info["duration"] or 0.0
    # Fallback: compute from frame count and fps
    if fmt_duration <= 0 and nb_frames > 0 and fps > 0:
        fmt_duration = nb_frames / fps

    result = {
        "width": picture["width"],
        "height": picture["height"],
        "rotation": picture.get("rotation", 0),
        "video_codec": picture["codec"],
        "pix_fmt": picture["pix_fmt"],
        "audio_tracks": audio_tracks,
        "audio_track_count": len(audio_tracks),
        "fps": fps,
        "duration": fmt_duration,
        "nb_frames": nb_frames,
        "start_time": max(0.0, info["start"]),
        "video_timescale": video_timescale,
    }
    _video_properties_cache[key] = result
    if fmt_duration > 0:
        _file_duration_cache[key] = round(fmt_duration)
    return result


# Per-(file, index) locks: duplicate requests are routine and two ffmpegs would race on
# one path.
_audio_track_locks: dict[tuple[str, int], threading.Lock] = {}
_audio_track_locks_guard = threading.Lock()


def _prune_stale_audio_tracks(cache_dir: Path, digest: str, keep_mtime_ns: int) -> None:
    """Drop this source's extractions from earlier mtimes.

    Every re-encode of a source yields a fresh ``mtime_ns`` filename, so without
    this the superseded tracks accumulate forever — and the directory does not
    use ``config.TEMP_ARTIFACT_PREFIX``, so the normal temp cleanup never reaps
    it either.
    """
    prefix = f"{digest}_{keep_mtime_ns}_"
    try:
        entries = list(cache_dir.glob(f"{digest}_*"))
    except OSError:
        return
    for entry in entries:
        if not entry.name.startswith(prefix):
            _delete_quietly(entry)


def extract_audio_track(filepath: str, audio_index: int) -> Path | None:
    """Demux one audio stream (``0:a:<audio_index>``) to a standalone, seekable
    ``.m4a`` for the browser's per-track mixer.

    HTML5 ``<video>`` plays only the container's default audio track, so
    independent per-track volume needs each track as its own media source.
    Extraction is demux-only (no video decode): a stream copy when the source is
    already AAC (near-instant), falling back to an AAC re-encode otherwise. The
    result is cached on disk under the OS temp dir keyed by (resolved path,
    mtime_ns, index) so a re-encoded/replaced source re-extracts and range
    requests (seeking) are served from a real file. Returns the path or ``None``.
    """
    key = _resolved_path_and_mtime(filepath)
    if key is None:
        return None
    resolved, mtime_ns = key
    cache_dir = Path(tempfile.gettempdir()) / "clipgen_audio_tracks"
    # The scheme tag (_v2) invalidates caches from before +faststart was added.
    digest = hashlib.sha1(resolved.encode("utf-8")).hexdigest()[:16]
    out_path = cache_dir / f"{digest}_{mtime_ns}_a{audio_index}_v2.m4a"
    if out_path.is_file() and out_path.stat().st_size > 0:
        return out_path
    if config.DEBUGGING:
        return None

    try:
        cache_dir.mkdir(parents=True, exist_ok=True)
    except OSError:
        return None

    with _audio_track_locks_guard:
        track_lock = _audio_track_locks.setdefault(
            (resolved, audio_index), threading.Lock()
        )
    with track_lock:
        # Re-check: another thread may have finished while we waited on the lock.
        if out_path.is_file() and out_path.stat().st_size > 0:
            return out_path
        # Unique per caller; concurrent extractions of other tracks never share it.
        tmp_path = (
            cache_dir
            / f"{out_path.stem}.partial.{os.getpid()}.{threading.get_ident()}.m4a"
        )
        # +faststart puts moov first; a tail moov stalls browser seeks.
        base = [
            "ffmpeg",
            "-y",
            "-i",
            filepath,
            "-map",
            f"0:a:{audio_index}",
            "-vn",
            "-movflags",
            "+faststart",
        ]
        # Stream copy first (instant for AAC); re-encode codecs M4A can't carry (Opus,
        # PCM).
        for codec_args in (["-c:a", "copy"], ["-c:a", "aac", "-b:a", "160k"]):
            try:
                subprocess.run(
                    base + codec_args + [str(tmp_path)],
                    check=True,
                    capture_output=True,
                    # Generous for the re-encode path; bounded so a wedged ffmpeg can't
                    # pin lock waiters.
                    timeout=300,
                )
            except (
                subprocess.CalledProcessError,
                subprocess.TimeoutExpired,
                FileNotFoundError,
                OSError,
            ):
                _delete_quietly(tmp_path)
                continue
            try:
                tmp_path.replace(out_path)
            except OSError:
                _delete_quietly(tmp_path)
                return None
            _prune_stale_audio_tracks(cache_dir, digest, mtime_ns)
            return out_path
        return None


def decode_audio_pcm(
    filepath: str,
    audio_index: int = 0,
    *,
    start_seconds: float | None = None,
    duration_seconds: float | None = None,
) -> "np.ndarray | None":
    """Decode one audio stream to 16 kHz mono float32 PCM for transcription.

    Whisper consumes exactly this shape as an ndarray, which keeps PyAV out of
    the dependency tree: faster-whisper only calls ``av`` to decode *path*
    inputs, and ``-map 0:a:<index>`` selects the stream directly, so a
    non-default track no longer needs a demux-to-temp-file round trip either.
    ``start_seconds``/``duration_seconds`` bound the decode to a window via
    input-side ``-ss`` (which zeroes PTS, so the returned samples are
    window-relative) plus ``-t``. A start past EOF yields zero samples and
    falls into the empty-stream failure path below.
    Returns a writable ``np.ndarray`` (float32), or ``None`` on any failure —
    including an empty stream, since zero samples would only fail later and
    less legibly inside the model. ~4 MB per audio-minute, held once: ffmpeg
    writes a temp file that ``np.fromfile`` reads into the one writable array.
    Piping held the bytes *and* their writable copy, 1.4 GB for three hours,
    which made the speaker pass the transcription peak.
    """
    if config.DEBUGGING:
        return None
    import numpy as np  # deferred: keep video.py cheap for non-transcribe CLI paths

    cmd = ["ffmpeg", "-nostdin", "-v", "error"]
    if start_seconds:
        cmd += ["-ss", f"{start_seconds:.3f}"]
    cmd += [
        "-i",
        filepath,
        "-map",
        f"0:a:{audio_index}",
    ]
    if duration_seconds is not None:
        cmd += ["-t", f"{duration_seconds:.3f}"]
    cmd += [
        "-ac",
        "1",
        "-ar",
        "16000",
        "-f",
        "f32le",
        "-y",
    ]
    fd, tmp_name = tempfile.mkstemp(prefix="clipgen_pcm_", suffix=".f32")
    os.close(fd)
    tmp = Path(tmp_name)
    try:
        with profiling.span("transcribe.decode_audio"):
            result = subprocess.run(
                [*cmd, tmp_name],
                capture_output=True,
                check=False,
                # Loose bound; a wedged ffmpeg must not pin a transcription worker.
                timeout=900,
            )
        if result.returncode != 0 or not tmp.stat().st_size:
            stderr_tail = result.stderr.decode("utf-8", "replace").strip()[-300:]
            utils.verbose_print(
                f"PCM decode failed for {filepath} "
                f"(exit {result.returncode}): {stderr_tail or 'no output'}"
            )
            return None
        return np.fromfile(tmp_name, dtype=np.float32)
    except (subprocess.TimeoutExpired, FileNotFoundError, OSError) as exc:
        utils.verbose_print(f"PCM decode failed for {filepath}: {exc}")
        return None
    finally:
        _delete_quietly(tmp)


def _delete_quietly(path: Path) -> None:
    """Best-effort unlink; ignore a missing file or OS error."""
    try:
        path.unlink()
    except OSError:
        pass


# ---- Container forensics and the faststart remux ----


def probe_max_keyframe_gap(filepath: str) -> float | None:
    """Return the largest gap (seconds) between consecutive keyframes near the start.

    Reads packet flags — no decoding — over the first
    ``config.SCREENSPACE_KEYFRAME_PROBE_SECONDS`` of video and returns the
    **maximum** interval between consecutive keyframes. The max (not the median)
    is the safe measure for gating keyframe-only decode: a single long-GOP
    stretch inside the window is a real coverage hole and must not be masked by
    surrounding short gaps.

    Returns ``None`` when the cadence can't be confirmed: fewer than two keyframes
    in the probe window (GOP longer than the window), probe failure, or a
    missing file. Callers treat ``None`` as "keyframes too sparse — do not enable
    keyframe-only decode". Result is cached per ``(resolved_path, mtime)``.
    """
    if config.DEBUGGING:
        # Synthetic short GOP so DEBUGGING/dev runs don't shell out to ffmpeg;
        # mirrors probe_video_properties' DEBUGGING branch.
        return 1.0

    key = _resolved_path_and_mtime(filepath)
    if key is None:
        return None
    if key in _keyframe_gap_cache:
        if config.PROFILING:
            profiling.count("video.keyframe_cache.hit")
        return _keyframe_gap_cache[key]
    if config.PROFILING:
        profiling.count("video.keyframe_cache.miss")

    window = config.SCREENSPACE_KEYFRAME_PROBE_SECONDS
    result: float | None = None
    # One spare second: ``-t`` counts from the container start, not the first packet.
    copy = ("-map", "0:v:0", "-c", "copy", "-t", str(window + 1))
    try:
        out, _log = _run_probe("-i", filepath, *copy, "-f", "framecrc", "-")
    except (subprocess.CalledProcessError, OSError):
        _keyframe_gap_cache[key] = None
        return None

    keyframe_times: list[float] = []
    window_end: float | None = None
    for pts, is_keyframe in _packet_times(out):
        if window_end is None:
            window_end = pts + window
        if pts >= window_end:
            break
        if is_keyframe:
            keyframe_times.append(pts)

    if len(keyframe_times) >= 2:
        keyframe_times.sort()
        gaps = [b - a for a, b in itertools.pairwise(keyframe_times) if b - a > 0]
        if gaps:
            result = max(gaps)

    _keyframe_gap_cache[key] = result
    return result


# An encoder's B-frame run repeats within seconds; a longer window only costs decode.
_REFERENCE_PROBE_SECONDS = 5.0


def probe_max_reference_gap(filepath: str) -> float | None:
    """Return the largest gap (seconds) between consecutive reference frames.

    A reference frame is one other frames are predicted from; the rest
    (typically B-frames) can be dropped before decode with ``-skip_frame
    noref`` and the frames that remain still decode bit-identically. On a
    1080p60 OBS recording with four B-frames per P-frame that removed 61% of
    a scan's decode CPU. The gap says how far a sample can land from its grid
    point when the scan decodes reference frames only, so the caller gates on
    it against the sampling interval.

    Decodes the first ``_REFERENCE_PROBE_SECONDS`` with the same skip, since
    packet flags do not say which frames are references. Returns ``None``
    when the cadence can't be confirmed (fewer than two frames, probe
    failure, missing file). Cached per ``(resolved_path, mtime)``.
    """
    if config.DEBUGGING:
        return None

    key = _resolved_path_and_mtime(filepath)
    if key is None:
        return None
    if key in _reference_gap_cache:
        return _reference_gap_cache[key]

    result: float | None = None
    # A microsecond encoder clock; the default one rounds times to the frame grid.
    timing = ("-fps_mode", "passthrough", "-enc_time_base", "1:1000000")
    source = ("-noautorotate", "-skip_frame", "noref", "-i", filepath)
    span = ("-map", "0:v:0", "-t", str(_REFERENCE_PROBE_SECONDS))
    sink = ("-c:v", "wrapped_avframe", "-f", "framecrc", "-")
    try:
        out, _log = _run_probe(*source, *span, *timing, *sink)
    except (subprocess.CalledProcessError, OSError):
        _reference_gap_cache[key] = None
        return None

    times = [pts for pts, _is_keyframe in _packet_times(out)]
    times.sort()
    gaps = [b - a for a, b in itertools.pairwise(times) if b - a > 0]
    if gaps:
        result = max(gaps)

    _reference_gap_cache[key] = result
    return result


# Real files find moov within a few boxes; the bound only stops corrupt files looping.
_MAX_TOPLEVEL_BOXES = 64


def _read_mvhd_duration(body: bytes) -> float | None:
    """Return the movie duration (seconds) from an ``mvhd`` box body, or None."""
    if len(body) < 20:
        return None
    version = body[0]
    try:
        if version == 0:
            timescale, duration = struct.unpack(">II", body[12:20])
        else:
            if len(body) < 32:
                return None
            timescale, duration = struct.unpack(">IQ", body[20:32])
    except struct.error:
        return None
    if not timescale:
        return None
    return duration / timescale


def probe_container_seekability(filepath: str) -> dict[str, Any] | None:
    """Report whether a browser can seek this container without downloading it.

    OBS's "fragmented recording" mode writes a fragmented MP4: thousands of
    ``moof``/``mdat`` pairs, an ``mvhd`` duration of 0, and no sample index in
    ``moov``. ffmpeg reads such a file happily because it picks up the ``mfra``
    index box at the tail, so every server-side path (probing, scanning, clip
    cutting, frame extraction) is unaffected. **Browsers do not read ``mfra``.**
    They see a stream of unknown length: ``video.duration`` is ``Infinity``,
    ``seekable`` grows only as bytes arrive, and a seek past the buffered range
    silently lands somewhere else entirely. On a multi-GB recording that makes
    the page unusable until the whole file has been pulled over the wire.

    Detection is a bounded read of box headers — no ffmpeg, no decoding, sub-
    millisecond even on multi-GB files — because ``moov`` always precedes the
    fragments and box bodies are skipped by seeking, never read. Do not try to
    diagnose this class with ffmpeg: it reads ``mfra`` and cannot tell the two
    containers apart.

    Returns ``{"fragmented", "header_duration", "browser_seekable"}``, or
    ``None`` when the shape can't be determined: a non-MP4 container (Matroska,
    WebM, raw QuickTime oddities), a truncated or unreadable file, or a box walk
    that runs off the rails. ``None`` means *unknown*, not *broken* — callers
    must stay silent rather than warn, since every non-MP4 source would
    otherwise be reported as a problem. Cached per ``(resolved_path, mtime)``.
    """
    if config.DEBUGGING:
        # Synthetic answer so DEBUGGING never touches disk; matches the other probes.
        return {"fragmented": False, "header_duration": 300.0, "browser_seekable": True}

    key = _resolved_path_and_mtime(filepath)
    if key is None:
        return None
    if key in _container_seekability_cache:
        if config.PROFILING:
            profiling.count("video.seekability_cache.hit")
        return _container_seekability_cache[key]
    if config.PROFILING:
        profiling.count("video.seekability_cache.miss")

    result = _walk_mp4_for_seekability(filepath)
    _container_seekability_cache[key] = result
    return result


def _mp4_boxes(handle: Any, start: int, end: int) -> Iterator[tuple[bytes, int, int]]:
    """Yield ``(type, body start, body end)`` for the boxes in a byte range."""
    offset = start
    while offset <= end - 8:
        handle.seek(offset)
        header = handle.read(16)
        if len(header) < 8:
            return
        size = struct.unpack(">I", header[0:4])[0]
        header_size = 8
        if size == 1:
            if len(header) < 16:
                return
            size = struct.unpack(">Q", header[8:16])[0]
            header_size = 16
        elif size == 0:
            # Only legal on the final box: "extends to end of file".
            size = end - offset
        if size < header_size:
            return
        yield header[4:8], offset + header_size, offset + size
        offset += size


def _find_moov(handle: Any) -> tuple[int, int] | None:
    """Byte range of the ``moov`` body, or None when the file has none."""
    total = os.fstat(handle.fileno()).st_size
    top = itertools.islice(_mp4_boxes(handle, 0, total), _MAX_TOPLEVEL_BOXES)
    return next(((start, end) for name, start, end in top if name == b"moov"), None)


def _mp4_frame_count(filepath: str) -> int:
    """Sample count of the first MP4/MOV video track, 0 for other containers.

    ffmpeg prints no frame count, so this reads ``stsz`` from the header.
    A fragmented file keeps its samples elsewhere and counts 0.
    """

    def descend(span: tuple[int, int], *path: bytes) -> tuple[int, int] | None:
        for name in path:
            inner = next((b for t, *b in _mp4_boxes(handle, *span) if t == name), None)
            if inner is None:
                return None
            span = (inner[0], inner[1])
        return span

    try:
        with open(filepath, "rb") as handle:
            moov = _find_moov(handle)
            if moov is None:
                return 0
            for name, *trak in _mp4_boxes(handle, *moov):
                if name != b"trak":
                    continue
                hdlr = descend((trak[0], trak[1]), b"mdia", b"hdlr")
                sizes = descend((trak[0], trak[1]), b"mdia", b"minf", b"stbl", b"stsz")
                if hdlr is None or sizes is None:
                    continue
                handle.seek(hdlr[0] + 8)
                if handle.read(4) != b"vide":
                    continue
                handle.seek(sizes[0] + 8)
                return struct.unpack(">I", handle.read(4))[0]
    except (OSError, struct.error):
        pass
    return 0


def _walk_mp4_for_seekability(filepath: str) -> dict[str, Any] | None:
    """Box-walk implementation behind probe_container_seekability()."""
    try:
        with open(filepath, "rb") as handle:
            moov = _find_moov(handle)
            return _scan_moov(handle, *moov) if moov else None
    except (OSError, struct.error):
        return None


def _scan_moov(handle: Any, start: int, end: int) -> dict[str, Any] | None:
    """Scan a ``moov`` box's direct children for ``mvex`` and ``mvhd``."""
    fragmented = False
    header_duration: float | None = None
    for box_type, body, body_end in _mp4_boxes(handle, start, end):
        if box_type == b"mvex":
            # mvex is the spec's fragmentation marker: samples live in later moof boxes.
            fragmented = True
        elif box_type == b"mvhd":
            handle.seek(body)
            header_duration = _read_mvhd_duration(handle.read(min(body_end - body, 32)))
    if not fragmented and header_duration is None:
        # moov without either marker is a shape we can't judge.
        return None
    return {
        "fragmented": fragmented,
        "header_duration": header_duration,
        "browser_seekable": not fragmented and bool(header_duration),
    }


# Suffix goes after .mp4 on purpose: the participant glob (*.mp4) must not see backups.
REMUX_ORIGINAL_SUFFIX = ".orig"

_remux_locks: dict[str, threading.Lock] = {}
_remux_locks_guard = threading.Lock()


def _remux_lock(resolved: str) -> threading.Lock:
    with _remux_locks_guard:
        return _remux_locks.setdefault(resolved, threading.Lock())


def original_backup_path(filepath: str) -> Path:
    """Return where the in-place rewriters (:func:`remux_to_faststart`,
    :func:`normalize_audio_inplace`) park this file's original."""
    return Path(str(filepath) + REMUX_ORIGINAL_SUFFIX)


def remux_to_faststart(
    filepath: str,
    *,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
) -> tuple[bool, str]:
    """Rewrite a fragmented recording into a normal, browser-seekable MP4.

    A stream copy — no re-encode, so the picture and audio are bit-identical and
    the cost is pure I/O (measured ~330 MB/s, i.e. ~11 s for a 3.7 GB capture).
    All it changes is the container: one contiguous ``mdat`` with a real sample
    index, and ``+faststart`` to put ``moov`` at the front. See
    :func:`probe_container_seekability` for why this matters.

    The source is replaced in place and the original parked at
    ``<name>.mp4.orig`` for the user to discard or restore. Replacing in place is
    what keeps participant ids stable — writing ``study_P15.remuxed.mp4`` beside
    the source would make it a second participant.

    Returns ``(ok, message)``. On any failure the source is left exactly as it
    was: the new file is only swapped in after it has been re-probed and matched
    against the original's duration, dimensions and stream count, because a
    silently truncated or half-muxed replacement is far worse than no remux.
    """
    src = Path(filepath)
    backup = original_backup_path(filepath)
    progress = on_progress or (lambda _fraction: None)

    if not src.is_file():
        return False, "Source file is missing."
    if backup.exists():
        return False, (
            f"An earlier original is still kept at '{backup.name}'. "
            "Discard or restore it before remuxing again."
        )

    before = probe_video_properties(str(src))
    if before is None:
        return False, "Could not probe the source file."

    problem = _rewrite_in_place(
        src,
        backup,
        before,
        tag="remux",
        # Every stream: recordings often carry mic + system audio; default keeps one.
        build_command=lambda tmp: ffmpeg_cmd(
            "-i",
            str(src),
            "-map",
            "0",
            "-c",
            "copy",
            "-movflags",
            "+faststart",
            "-f",
            "mp4",
            str(tmp),
        ),
        kind="remux",
        os_error_message="Failed to remux the source video.",
        noun="Remux",
        done="remuxed",
        seekability_required=True,
        debug_skip=False,
        progress=progress,
        cancel_flag=cancel_flag,
    )
    if problem is not None:
        return False, problem
    return True, f"Remuxed. Original kept as '{backup.name}'."


def _rewrite_in_place(
    src: Path,
    backup: Path,
    before: dict[str, Any],
    *,
    tag: str,
    build_command: Callable[[Path], list[str]],
    kind: str,
    os_error_message: str,
    noun: str,
    done: str,
    seekability_required: bool,
    debug_skip: bool,
    progress: Callable[[float], None],
    cancel_flag: Callable[[], bool] | None,
) -> str | None:
    """Write *src* anew via ffmpeg, verify, swap it in; return the failure or None."""
    with _remux_lock(str(src.resolve())):
        # Re-check under the lock: a racing rewrite may have finished the swap.
        if backup.exists():
            return "Another rewrite of this file just completed."
        # Extensionless: glob('*.mp4') matches dotfiles. -f supplies the format.
        tmp = src.parent / f".{src.stem}.{tag}.{os.getpid()}.{threading.get_ident()}"
        command = build_command(tmp)
        if debug_skip and config.DEBUGGING:
            config.debug_ic(command)
            return "Skipped in DEBUGGING mode."
        try:
            result = run_ffmpeg_process(
                command,
                input_file=str(src),
                output_file=str(tmp),
                os_error_message=os_error_message,
                kind=kind,
                on_progress=progress,
                expected_duration_sec=float(before.get("duration") or 0.0) or 1.0,
                cancel_flag=cancel_flag,
            )
            if result is None:
                return f"{noun} was cancelled or ffmpeg could not be started."
            if result.returncode != 0:
                return f"ffmpeg failed: {(result.stderr or '').strip()[:400]}"

            problem = _remux_output_mismatch(
                tmp, before, seekability_required=seekability_required
            )
            if problem is not None:
                return problem

            # Atomic within the directory: both names are on the same filesystem.
            src.rename(backup)
            try:
                tmp.rename(src)
            except OSError as error:
                backup.rename(src)  # put the original back, leave no gap
                return f"Could not swap in the {done} file: {error}"
        finally:
            _delete_quietly(tmp)
    return None


def _remux_output_mismatch(
    tmp: Path, before: dict[str, Any], *, seekability_required: bool = True
) -> str | None:
    """Return why a rewritten output must not be swapped in, or None if it is sound.

    ``seekability_required=False`` (the normalize path, which may write .mkv/.mov)
    treats a ``None`` seekability probe as *unknown* rather than a failure; a
    positive "not browser-seekable" still refuses the swap either way.
    """
    if not tmp.is_file() or tmp.stat().st_size <= 0:
        return "Rewrite produced no output."
    seekability = probe_container_seekability(str(tmp))
    if seekability is None:
        if seekability_required:
            return "The rewritten file is still not browser-seekable; keeping the original."
    elif not seekability["browser_seekable"]:
        return "The rewritten file is still not browser-seekable; keeping the original."
    after = probe_video_properties(str(tmp))
    if after is None:
        return "Could not probe the rewritten file; keeping the original."

    source_duration = float(before.get("duration") or 0.0)
    new_duration = float(after.get("duration") or 0.0)
    if source_duration > 0:
        tolerance = max(1.0, source_duration * 0.01)
        if abs(new_duration - source_duration) > tolerance:
            return (
                f"Rewritten duration ({new_duration:.0f}s) does not match the source "
                f"({source_duration:.0f}s); keeping the original."
            )
    if after.get("audio_track_count") != before.get("audio_track_count"):
        return (
            f"The rewrite kept {after.get('audio_track_count')} audio track(s) but the "
            f"source has {before.get('audio_track_count')}; keeping the original."
        )
    if (after.get("width"), after.get("height")) != (
        before.get("width"),
        before.get("height"),
    ):
        return "Rewritten dimensions do not match the source; keeping the original."
    return None


def restore_remux_original(filepath: str) -> tuple[bool, str]:
    """Put a kept ``.orig`` back, discarding the remuxed file."""
    src = Path(filepath)
    backup = original_backup_path(filepath)
    if not backup.is_file():
        return False, "No kept original to restore."
    with _remux_lock(str(src.resolve())):
        try:
            backup.replace(src)
        except OSError as error:
            return False, f"Could not restore the original: {error}"
    return True, "Original restored."


def discard_remux_original(filepath: str) -> tuple[bool, str]:
    """Delete a kept ``.orig`` once the user is happy with the remux."""
    backup = original_backup_path(filepath)
    if not backup.is_file():
        return False, "No kept original to discard."
    with _remux_lock(str(Path(filepath).resolve())):
        try:
            backup.unlink()
        except OSError as error:
            return False, f"Could not delete the original: {error}"
    return True, "Original deleted."


# Muxer per container for the extensionless scratch file. No .webm: it can't carry AAC.
NORMALIZE_MUXER_BY_EXT = {
    ".mp4": "mp4",
    ".m4v": "mp4",
    ".mov": "mov",
    ".mkv": "matroska",
}
_NORMALIZE_FASTSTART_MUXERS = frozenset({"mp4", "mov"})


# ---- Loudness normalization ----


def build_normalize_audio_command(
    input_file: str,
    output_file: str,
    audio_indices: list[int],
    muxer: str,
    sample_rate: int,
) -> list[str]:
    """Build ffmpeg argv for loudness-normalizing selected audio tracks.

    Every stream is mapped and copied; only the selected audio-relative track
    indices are re-encoded to AAC through :data:`LOUDNORM_FILTER` (per-stream
    ``-filter:a:N`` is only legal on re-encoded streams, which ``-c:a:N aac``
    guarantees). Caller runs subprocess.
    """
    command = ffmpeg_cmd("-i", input_file, "-map", "0", "-c", "copy")
    for index in audio_indices:
        command += [
            f"-c:a:{index}",
            "aac",
            f"-b:a:{index}",
            f"{config.AUDIO_BITRATE_KBPS}k",
            f"-filter:a:{index}",
            LOUDNORM_FILTER,
            # loudnorm upsamples to 192 kHz; without -ar the AAC encoder lands on 96
            # kHz.
            f"-ar:a:{index}",
            str(sample_rate),
        ]
    if muxer in _NORMALIZE_FASTSTART_MUXERS:
        command += ["-movflags", "+faststart"]
    command += ["-f", muxer, output_file]
    return command


def normalize_audio_inplace(
    filepath: str,
    audio_indices: list[int],
    *,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
) -> tuple[bool, str]:
    """Rewrite a source video in place with loudness-normalized audio.

    The picture and any unselected audio track are stream-copied; each selected
    audio-relative track index is re-encoded to AAC through
    :data:`LOUDNORM_FILTER`. The source is replaced in place — same rationale as
    :func:`remux_to_faststart`: a sibling copy would register as a phantom
    participant — and the original parked at ``<name>.orig``. It shares remux's
    backup slot and per-file lock so the two in-place rewriters cannot race each
    other, and a kept original from either tool blocks the other until it is
    discarded or restored.

    Returns ``(ok, message)``. On any failure the source is left exactly as it
    was: the new file is only swapped in after it has been re-probed and matched
    against the original's duration, dimensions and track count.
    """
    src = Path(filepath)
    backup = original_backup_path(filepath)
    progress = on_progress or (lambda _fraction: None)

    if not src.is_file():
        return False, "Source file is missing."
    if backup.exists():
        return False, (
            f"An earlier original is still kept at '{backup.name}'. "
            "Discard or restore it before normalizing."
        )

    muxer = NORMALIZE_MUXER_BY_EXT.get(src.suffix.lower())
    if muxer is None:
        return False, f"Audio can't be normalized in place in '{src.suffix}' files."

    before = probe_video_properties(str(src))
    if before is None:
        return False, "Could not probe the source file."
    track_count = int(before.get("audio_track_count") or 0)
    if track_count == 0:
        return False, "The source file has no audio track."
    indices = sorted({i for i in audio_indices if 0 <= i < track_count})
    if not indices:
        return False, "No matching audio track to normalize."

    sample_rate = int((first_audio_track(before) or {}).get("sample_rate") or 0)
    problem = _rewrite_in_place(
        src,
        backup,
        before,
        tag="loudnorm",
        build_command=lambda tmp: build_normalize_audio_command(
            str(src), str(tmp), indices, muxer, sample_rate or 48000
        ),
        kind="normalize",
        os_error_message="Failed to normalize the source video's audio.",
        noun="Normalization",
        done="normalized",
        # Only the mp4 family is provably seekable; the probe returns None for .mkv.
        seekability_required=muxer == "mp4",
        debug_skip=True,
        progress=progress,
        cancel_flag=cancel_flag,
    )
    if problem is not None:
        return False, problem
    return True, f"Audio normalized. Original kept as '{backup.name}'."


def extract_frame_at_timestamp(
    video_path: str,
    timestamp_seconds: float,
) -> Any | None:
    """Extract a single video frame at the given timestamp via ffmpeg.

    Frame-accurate: :func:`accurate_seek_pre_post` chooses a single pre-input
    ``-ss`` on t=0 media, or the two-stage idiom when the container's
    ``start_time`` is non-zero (MPEG-TS). Returns a BGR numpy array
    (H x W x 3) or None if extraction fails.
    Requires ffmpeg to determine resolution and decode the frame.
    """
    if config.DEBUGGING:
        import numpy as np

        return np.zeros((1080, 1920, 3), dtype=np.uint8)

    props = probe_video_properties(video_path)
    if props is None or props.get("width", 0) <= 0 or props.get("height", 0) <= 0:
        return None

    width, height = props["width"], props["height"]
    pre, post = accurate_seek_pre_post(
        max(0.0, timestamp_seconds),
        container_start=_container_start_seconds(video_path),
    )
    cmd = [
        "ffmpeg",
        *pre,
        "-i",
        video_path,
        *post,
        "-frames:v",
        "1",
        "-pix_fmt",
        "bgr24",
        "-f",
        "rawvideo",
        "-loglevel",
        "error",
        "pipe:1",
    ]
    try:
        with profiling.span("ffmpeg.bytes"):
            result = subprocess.run(
                cmd,
                capture_output=True,
                timeout=10,
                check=False,
            )
    except (subprocess.TimeoutExpired, FileNotFoundError, OSError):
        return None

    frame_size = width * height * 3
    if len(result.stdout) < frame_size:
        return None

    import numpy as np

    # count=, not a slice: slicing bytes would copy the frame a second time.
    return (
        np.frombuffer(result.stdout, dtype=np.uint8, count=frame_size)
        .reshape((height, width, 3))
        .copy()
    )


# ---- Filesize targeting and compression ----


def _timestamp_seconds(ts: str | None) -> float | None:
    """``utils.timestamp_to_seconds`` plus an optional ``.mmm`` fraction for local cuts."""
    whole, _, frac = (ts or "").partition(".")
    seconds = utils.timestamp_to_seconds(whole)
    if seconds is None or (frac and not frac.isdigit()):
        return None
    return seconds + (float("0." + frac) if frac else 0.0)


def get_duration(start_time: str, end_time: str | None) -> float | None:
    """Calculate the duration between two timestamps.

    Args:
        start_time: Start timestamp (format: HH:MM:SS or MM:SS, optional ``.mmm``)
        end_time: End timestamp (format: HH:MM:SS or MM:SS, optional ``.mmm``)

    Returns:
        Duration in seconds (an int for whole-second input), or None if invalid.
    """
    if config.DEBUGGING:
        config.debug_ic(start_time, end_time)
    utils.debug_print(f"start_time is {start_time}, end_time is {end_time}")

    if end_time is INVALID_END_TIMESTAMP:
        utils.error_print(
            f"Invalid end timestamp (derived from start: '{start_time}')",
            ["Could not calculate end time. Check the timestamp format."],
        )
        return None

    # Parse ends separately: formats differ across the hour boundary, and minutes may
    # exceed 59.
    start_seconds = _timestamp_seconds(start_time)
    end_seconds = _timestamp_seconds(end_time)
    if start_seconds is None or end_seconds is None:
        utils.error_print(
            "Timestamp formatting error in get_duration().",
            [
                f"Start time: '{start_time}', End time: '{end_time}'",
                "Accepted formats: HH:MM:SS, MM:SS, or M:SS (e.g., 1:23:45, 12:34, 1:23)",
            ],
        )
        return None

    span = end_seconds - start_seconds
    # Whole seconds stay int, so sheet cuts keep their "-t 22" argv.
    duration = int(span) if span == int(span) else round(span, 3)
    if config.DEBUGGING:
        config.debug_ic(duration)
    return duration


def calculate_target_bitrate(
    target_size_mb: float,
    duration_seconds: int,
    audio_bitrate_kbps: int = config.AUDIO_BITRATE_KBPS,
) -> int:
    """Calculate video bitrate needed to achieve target filesize.

    Args:
        target_size_mb: Target file size in megabytes
        duration_seconds: Video duration in seconds
        audio_bitrate_kbps: Audio bitrate in kbps

    Returns:
        Target video bitrate in kbps, minimum MIN_VIDEO_BITRATE_KBPS
    """
    if duration_seconds <= 0:
        return config.MIN_VIDEO_BITRATE_KBPS

    target_size_bytes = target_size_mb * 1024 * 1024
    total_bitrate_kbps = (target_size_bytes * 8) / duration_seconds / 1000

    video_bitrate_kbps = int(total_bitrate_kbps - audio_bitrate_kbps)
    return max(video_bitrate_kbps, config.MIN_VIDEO_BITRATE_KBPS)


def enforce_filesize_limit(
    path: str, *, cancel_flag: Callable[[], bool] | None = None
) -> None:
    """Compress *path* down to ``config.MAX_FILESIZE_MB`` when the limit is set.

    No-op when the limit is disabled (``0``). Apply this to a *final* clip
    artifact after any titlecard wrap or concat — never to an intermediate cut
    that will be re-encoded downstream (see the note in :func:`run_ffmpeg`).
    """
    if (
        config.MAX_FILESIZE_MB
        and config.MAX_FILESIZE_MB > 0
        and not compress_to_size(path, config.MAX_FILESIZE_MB, cancel_flag=cancel_flag)
    ):
        utils.warning_print(f"Could not compress '{path}' to target size")


def compress_to_size(
    filepath: str,
    target_size_mb: float,
    *,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
) -> bool:
    """Recompress video to fit within target filesize using two-pass encoding.

    Always libx264, deliberately ignoring ``config.FFMPEG_VIDEO_ENCODER``: this is
    the one bitrate-*targeting* path, and hardware encoders have no ``-pass`` and
    much looser ABR. Measured on a 720p clip asking for 105 kbps video,
    h264_videotoolbox delivered 246 kbps (2.3x over) where x264 two-pass
    delivered 127 kbps — so a hardware attempt would overshoot the cap, get
    discarded, and pay for the two-pass anyway.

    Args:
        filepath: Path to the video file to compress
        target_size_mb: Maximum file size in megabytes
        cancel_flag: Optional callable; when it returns True either pass of the
            in-flight ffmpeg subprocess is terminated and the function returns False.

    Returns:
        True if compression succeeded or was unnecessary, False on error
    """
    current_size_bytes = Path(filepath).stat().st_size
    target_size_bytes = target_size_mb * 1024 * 1024
    if current_size_bytes <= target_size_bytes:
        utils.debug_print(
            f"File already within size limit: {utils.format_filesize(current_size_bytes)}"
        )
        return True

    duration = get_file_duration(filepath)
    if duration is None or duration <= 0:
        utils.error_print(
            f"Cannot compress: unable to determine duration of '{filepath}'"
        )
        return False

    target_bitrate = calculate_target_bitrate(
        target_size_mb * config.COMPRESSION_SIZE_FACTOR, duration
    )
    if target_bitrate <= config.MIN_VIDEO_BITRATE_KBPS:
        utils.warning_print(
            f"Target bitrate very low ({target_bitrate} kbps) for {duration}s video.",
            [
                f"Target size: {target_size_mb}MB, Duration: {duration}s",
                "Quality may be significantly reduced.",
            ],
        )

    utils.verbose_print(f"Compressing video to fit within {target_size_mb}MB...")
    utils.verbose_print(f"  Current size: {utils.format_filesize(current_size_bytes)}")
    utils.verbose_print(
        f"  Target bitrate: {target_bitrate} kbps (video) + {config.AUDIO_BITRATE_KBPS} kbps (audio)"
    )

    compressed_temp_path = filepath + ".temp.mp4"
    passlog_base = filepath + ".passlog"

    try:
        null_output = "/dev/null" if os.name != "nt" else "NUL"
        passes = (
            (1, ["-an", "-f", "null", null_output], null_output),
            (
                2,
                [
                    "-c:a",
                    "aac",
                    "-b:a",
                    f"{config.AUDIO_BITRATE_KBPS}k",
                    compressed_temp_path,
                ],
                compressed_temp_path,
            ),
        )
        thread_args = pooled_thread_args_for(filepath)
        for n, tail, output in passes:
            command = ffmpeg_cmd(
                "-i",
                filepath,
                "-c:v",
                "libx264",
                *thread_args,
                "-b:v",
                f"{target_bitrate}k",
                "-pass",
                str(n),
                "-passlogfile",
                passlog_base,
                *tail,
            )
            utils.debug_print(f"Pass {n} command: {' '.join(command)}")
            # Progress splits 50/50 across the two passes for one monotonic fill.
            offset = (n - 1) * 0.5
            pass_progress = (
                (lambda f, o=offset: on_progress(o + f * 0.5))
                if on_progress is not None
                else None
            )
            result = run_ffmpeg_process(
                command,
                input_file=filepath,
                output_file=output,
                os_error_message=f"ffmpeg could not successfully run during compression pass {n}.",
                kind="compress",
                cancel_flag=cancel_flag,
                on_progress=pass_progress,
                expected_duration_sec=float(duration),
            )
            if result is None:
                return False
            if result.returncode != 0:
                utils.error_print(
                    f"Compression pass {n} failed",
                    [result.stderr.strip() if result.stderr else "Unknown error"],
                )
                return False

        if not verify_output_file(compressed_temp_path, "Compression"):
            return False

        new_size = Path(compressed_temp_path).stat().st_size

        os.replace(compressed_temp_path, filepath)

        utils.verbose_print(
            f"  Compressed: {utils.format_filesize(current_size_bytes)} -> {utils.format_filesize(new_size)}"
        )

        if new_size > target_size_bytes:
            utils.warning_print(
                f"Compressed file still exceeds target ({utils.format_filesize(new_size)} > {target_size_mb}MB)",
                ["The video may need a higher size limit or shorter duration."],
            )

        return True

    except OSError as e:
        utils.error_print(f"Compression failed: {e}")
        return False
    finally:
        for ext in ["-0.log", "-0.log.mbtree", ""]:
            log_path = Path(passlog_base + ext)
            if log_path.exists():
                try:
                    log_path.unlink()
                except OSError as e:
                    utils.debug_print(
                        f"Could not remove passlog file '{log_path}': {e}"
                    )
        temp_path = Path(compressed_temp_path)
        if temp_path.exists():
            try:
                temp_path.unlink()
            except OSError as e:
                utils.warning_print(
                    f"Could not remove temp file: {compressed_temp_path}", [str(e)]
                )


# ---- Reel concatenation ----


def _detect_clip_mismatches(
    clip_paths: list[str],
) -> tuple[list[dict[str, Any] | None], bool]:
    """Probe clips and detect property mismatches.

    Returns:
        (properties_list, has_stream_mismatch). properties_list parallels
        clip_paths (None entries for failed probes). Any differing stream
        parameter counts: stream-copy concat cannot join such clips.

    Probing is parallel; the mismatch detection and its warnings stay on the
    calling thread so the output order is stable.
    """
    props_list: list[dict[str, Any] | None] = _parallel_probe(
        clip_paths, probe_video_properties
    )
    probed = [p for p in props_list if p is not None]
    if len(probed) < 2:
        return (props_list, False)

    resolutions = Counter((p["width"], p["height"]) for p in probed)
    video_codecs = Counter(p["video_codec"] for p in probed)
    has_audio = [first_audio_track(p) is not None for p in probed]

    has_resolution_mismatch = len(resolutions) > 1
    has_audio_presence_mismatch = len(set(has_audio)) > 1

    if has_resolution_mismatch:
        detail = ", ".join(
            f"{w}x{h} ({n} clip{'s' if n > 1 else ''})"
            for (w, h), n in resolutions.most_common()
        )
        utils.warning_print(f"Resolution mismatch across reel clips: {detail}.")

    if len(video_codecs) > 1:
        detail = ", ".join(
            f"{c} ({n} clip{'s' if n > 1 else ''})"
            for c, n in video_codecs.most_common()
        )
        utils.warning_print(f"Video codec mismatch across reel clips: {detail}.")

    if has_audio_presence_mismatch:
        utils.warning_print("Audio stream mismatch: some clips have no audio track.")

    def stream_params(p: dict[str, Any]) -> tuple[Any, ...]:
        audio = first_audio_track(p) or {}
        return (
            p["width"],
            p["height"],
            p.get("rotation"),
            p["video_codec"],
            p.get("pix_fmt"),
            round(p.get("fps") or 0.0, 3),
            # The concat demuxer keeps the first file's time base without rescaling.
            p.get("video_timescale"),
            audio.get("codec"),
            audio.get("sample_rate"),
            audio.get("channels"),
        )

    has_stream_mismatch = len({stream_params(p) for p in probed}) > 1
    return (props_list, has_stream_mismatch)


def _pick_target_resolution(
    props_list: list[dict[str, Any] | None],
) -> tuple[int, int]:
    """Choose target resolution from probed properties (most common, ties broken by largest)."""
    resolutions = Counter(
        (p["width"], p["height"]) for p in props_list if p is not None
    )
    max_count = max(resolutions.values())
    candidates = [res for res, cnt in resolutions.items() if cnt == max_count]
    w, h = max(candidates, key=lambda r: r[0] * r[1])
    # libx264 requires even dimensions
    return (w if w % 2 == 0 else w + 1, h if h % 2 == 0 else h + 1)


def _build_filter_complex_concat(
    clip_paths: list[str],
    props_list: list[dict[str, Any] | None],
    target_w: int,
    target_h: int,
) -> tuple[str, bool]:
    """Build a filter_complex string that scales/pads all inputs to target resolution.

    Returns:
        (filter_complex_string, has_any_audio)
    """
    filter_parts: list[str] = []
    has_any_audio = any(first_audio_track(p) is not None for p in props_list)

    for i, props in enumerate(props_list):
        filter_parts.append(
            f"[{i}:v]scale={target_w}:{target_h}"
            f":force_original_aspect_ratio=decrease,"
            f"pad={target_w}:{target_h}:(ow-iw)/2:(oh-ih)/2,"
            f"setsar=1[v{i}]"
        )
        if has_any_audio:
            if first_audio_track(props) is not None:
                filter_parts.append(f"[{i}:a]aresample=44100[a{i}]")
            else:
                # Reuse the duration _detect_clip_mismatches already probed; re-probe
                # only unprobed clips.
                if props is not None and props.get("duration"):
                    dur = props["duration"]
                else:
                    dur = get_file_duration(clip_paths[i]) or 1
                filter_parts.append(
                    f"anullsrc=r=44100:cl=stereo[sil{i}];"
                    f"[sil{i}]atrim=duration={dur}[a{i}]"
                )

    n = len(props_list)
    if has_any_audio:
        concat_inputs = "".join(f"[v{i}][a{i}]" for i in range(n))
        filter_parts.append(f"{concat_inputs}concat=n={n}:v=1:a=1[outv][outa]")
    else:
        concat_inputs = "".join(f"[v{i}]" for i in range(n))
        filter_parts.append(f"{concat_inputs}concat=n={n}:v=1:a=0[outv]")

    return (";".join(filter_parts), has_any_audio)


def concatenate_clips(
    clip_paths: list[str],
    output_file: str,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
) -> bool:
    """Concatenate multiple video clips into a single file.

    Probes all clips for property mismatches. When any stream parameter differs
    (resolution, codec, pixel format, fps, audio presence or format), uses ffmpeg
    filter_complex to re-encode all inputs to one common format.
    Otherwise uses the fast concat demuxer with stream copy, falling back to
    re-encoding if stream copy fails.

    Args:
        clip_paths: List of paths to clip files (order preserved)
        output_file: Path for the concatenated output file

    Returns:
        True if concatenation succeeded, False otherwise.
    """
    if not clip_paths:
        utils.error_print("No clips to concatenate.", ["clip_paths must not be empty."])
        return False

    for path in clip_paths:
        if not Path(path).is_file():
            utils.error_print(
                f"Clip file not found: '{path}'",
                ["Ensure all clips were generated successfully before concatenating."],
            )
            return False

    utils.standard_print(f"Concatenating {len(clip_paths)} clips into {output_file}.")
    if config.DEBUGGING:
        utils.debug_print("Debugging enabled, not calling ffmpeg for concat.")
        return False

    props_list, stream_mismatch = _detect_clip_mismatches(clip_paths)
    total_duration = sum(
        float(p["duration"]) for p in props_list if p is not None and p.get("duration")
    )

    if stream_mismatch:
        utils.warning_print(
            "Re-encoding all clips to produce a compatible reel (this may take longer)."
        )
        return _concatenate_filter_complex(
            clip_paths,
            props_list,
            output_file,
            cancel_flag=cancel_flag,
            on_progress=on_progress,
            expected_duration_sec=total_duration,
        )

    return _concatenate_demuxer(
        clip_paths,
        output_file,
        cancel_flag=cancel_flag,
        on_progress=on_progress,
        expected_duration_sec=total_duration,
    )


def _concatenate_filter_complex(
    clip_paths: list[str],
    props_list: list[dict[str, Any] | None],
    output_file: str,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
    expected_duration_sec: float | None = None,
) -> bool:
    """Concatenate clips using filter_complex (handles resolution/audio mismatches)."""
    target_w, target_h = _pick_target_resolution(props_list)
    filter_str, has_audio = _build_filter_complex_concat(
        clip_paths, props_list, target_w, target_h
    )

    def build_command(encoder: str) -> list[str]:
        ffmpeg_command = ffmpeg_cmd()
        for path in clip_paths:
            ffmpeg_command.extend(["-i", str(Path(path).resolve())])
        ffmpeg_command.extend(["-filter_complex", filter_str])
        ffmpeg_command.extend(["-map", "[outv]"])
        if has_audio:
            ffmpeg_command.extend(["-map", "[outa]"])
        ffmpeg_command.extend(video_encoder_args(encoder))
        ffmpeg_command.extend(["-c:a", "aac", output_file])
        return ffmpeg_command

    encoder = resolve_video_encoder()
    utils.debug_print(
        f"ffmpeg filter_complex concat: {' '.join(build_command(encoder))}"
    )
    try:
        result = run_ffmpeg_encode(
            build_command,
            encoder=encoder,
            input_file=clip_paths[0],
            output_file=output_file,
            os_error_message="Filter-complex concatenation failed.",
            kind="reel",
            cancel_flag=cancel_flag,
            on_progress=on_progress,
            expected_duration_sec=expected_duration_sec,
        )
        if result is None or result.returncode != 0:
            error_details = [
                f"Output: '{output_file}'",
                f"Clips: {len(clip_paths)} files",
                f"Target resolution: {target_w}x{target_h}",
            ]
            if result is not None:
                error_details = _add_ffmpeg_stderr(error_details, result)
            utils.error_print("ffmpeg filter_complex concat failed.", error_details)
            return False

        if not verify_output_file(output_file, "Concat"):
            return False

        utils.standard_print(f"+ Generated reel '{output_file}' successfully.")
        return True
    except OSError as e:
        utils.error_print(f"Concatenation failed: {e}")
        return False


def _concatenate_demuxer(
    clip_paths: list[str],
    output_file: str,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
    expected_duration_sec: float | None = None,
) -> bool:
    """Concatenate clips using concat demuxer (fast path for matching properties)."""
    if not concat_copy(clip_paths, output_file, cancel_flag=cancel_flag):
        if cancel_flag and cancel_flag():
            return False
        utils.warning_print(
            "Stream copy concat failed (e.g. codec mismatch), retrying with re-encoding."
        )
        with _concat_list_file(clip_paths) as concat_list_file:
            try:

                def build_reencode(encoder: str) -> list[str]:
                    return ffmpeg_cmd(
                        "-f",
                        "concat",
                        "-safe",
                        "0",
                        "-i",
                        concat_list_file,
                        *video_encoder_args(encoder),
                        "-c:a",
                        "aac",
                        output_file,
                    )

                ffmpeg_result = run_ffmpeg_encode(
                    build_reencode,
                    encoder=resolve_video_encoder(),
                    input_file=concat_list_file,
                    output_file=output_file,
                    os_error_message="Concatenation failed during re-encoding fallback.",
                    kind="reel",
                    cancel_flag=cancel_flag,
                    on_progress=on_progress,
                    expected_duration_sec=expected_duration_sec,
                )
                if ffmpeg_result is None:
                    return False
                if ffmpeg_result.returncode != 0:
                    error_details = [
                        f"Output: '{output_file}'",
                        f"Clips: {len(clip_paths)} files",
                    ]
                    utils.error_print(
                        "ffmpeg concat failed.",
                        _add_ffmpeg_stderr(error_details, ffmpeg_result),
                    )
                    return False
                if not verify_output_file(output_file, "Concat"):
                    return False
            except OSError as e:
                utils.error_print(f"Concatenation failed: {e}")
                return False

    utils.standard_print(f"+ Generated reel '{output_file}' successfully.")
    return True


def concat_copy(
    clip_paths: list[str],
    output_file: str,
    *,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
    expected_duration_sec: float | None = None,
) -> bool:
    """Concat clips with the demuxer + stream copy (no re-encode), or return False.

    A focused, quiet variant of _concatenate_demuxer for callers that build their
    own copy-safe inputs and own the fallback decision: no re-encode retry and no
    user-facing success message. Returns True only when the copy succeeds and the
    output verifies. Callers MUST guarantee the inputs are stream-copy compatible
    (matching codec/pix_fmt/SAR/timebase and audio params) — a mismatch produces a
    silently corrupt file with a zero return code, which this cannot detect.
    """
    with _concat_list_file(clip_paths) as concat_list_file:
        try:
            ffmpeg_command = ffmpeg_cmd(
                "-f",
                "concat",
                "-safe",
                "0",
                "-i",
                concat_list_file,
                "-c",
                "copy",
                output_file,
            )
            utils.debug_print(f"ffmpeg concat-copy command: {' '.join(ffmpeg_command)}")
            ffmpeg_result = run_ffmpeg_process(
                ffmpeg_command,
                input_file=concat_list_file,
                output_file=output_file,
                os_error_message="Stream-copy concat failed.",
                kind="concat",
                cancel_flag=cancel_flag,
                on_progress=on_progress,
                expected_duration_sec=expected_duration_sec,
            )
            if ffmpeg_result is None or ffmpeg_result.returncode != 0:
                return False
            return verify_output_file(output_file, "Concat")
        except OSError as e:
            utils.debug_print(f"Stream-copy concat failed: {e}")
            return False


# ---- Batch and parallel extraction ----


def _gallery_name(ts: int, ext: str) -> tuple[str, str]:
    """Return ``(ts_str, filename)`` for a gallery capture at *ts* seconds."""
    ts_str = utils.seconds_to_timestamp(ts)
    return ts_str, f"gallery_{ts_str.replace(':', '_')}{ext}"


def _gallery_artifact(
    path: str, ts: float, ts_str: str, kind: str, duration: int | None
) -> dict[str, Any]:
    return {
        "file": Path(path).name,
        "timestamp": float(ts),
        "timestamp_formatted": ts_str,
        "type": kind,
        "duration": duration,
    }


def _batch_extract_screenshots(
    input_file: str,
    timestamps: list[int],
    interval_seconds: int,
    *,
    cancel_flag: Callable[[], bool] | None = None,
) -> list[dict[str, Any]] | None:
    """Extract all gallery screenshots in a single ffmpeg pass.

    Uses fps=1/interval filter to avoid spawning one process per frame.
    Returns artifact list on success, or None to signal fallback.
    """
    ext = config.SCREENSHOT_FORMAT
    if ext.lower() == ".webp" and not check_webp_support():
        _warn_encoder_missing_once("webp", f"frame_*{ext}")
        return None
    tmpdir = tempfile.mkdtemp(prefix="clipgen_gallery_")
    try:
        # fps samples from t=0: seek to the grid start so frame i maps to timestamps[i].
        start_offset = timestamps[0] if timestamps else 0
        seek_args = ["-ss", str(start_offset)] if start_offset > 0 else []
        ffmpeg_command = ffmpeg_cmd(
            *seek_args,
            "-i",
            input_file,
            "-vf",
            # round=up: the default picks the frame half an interval after the label.
            f"fps=1/{interval_seconds}:round=up",
            "-q:v",
            config.FFMPEG_SCREENSHOT_QUALITY,
            "-f",
            "image2",
        )
        if ext.lower() == ".webp":
            ffmpeg_command += ["-c:v", "libwebp", "-quality", str(config.WEBP_QUALITY)]
        ffmpeg_command.append(os.path.join(tmpdir, f"frame_%04d{ext}"))
        utils.debug_print(
            f"ffmpeg batch screenshot command: {' '.join(ffmpeg_command)}"
        )

        ffmpeg_result = run_ffmpeg_process(
            ffmpeg_command,
            input_file=input_file,
            output_file=os.path.join(tmpdir, f"frame_*{ext}"),
            os_error_message="ffmpeg could not run for batch screenshot extraction.",
            kind="screenshot",
            cancel_flag=cancel_flag,
        )
        if ffmpeg_result is None or ffmpeg_result.returncode != 0:
            return None

        artifacts: list[dict[str, Any]] = []
        for i, ts in enumerate(timestamps):
            frame_file = os.path.join(tmpdir, f"frame_{i + 1:04d}{ext}")
            if not os.path.isfile(frame_file):
                continue
            ts_str, filename = _gallery_name(ts, ext)
            output_path = files.get_unique_filename(filename, file_format=ext)
            shutil.move(frame_file, output_path)
            artifacts.append(_gallery_artifact(output_path, ts, ts_str, "screen", None))
        return artifacts if artifacts else None
    except (OSError, ValueError, KeyError) as exc:
        utils.debug_print(f"Batch screenshot extraction failed: {exc}")
        return None
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def _parallel_extract(
    input_file: str,
    timestamps: list[int],
    output_format: str,
    gif_duration_seconds: int,
    duration: int,
    *,
    cancel_flag: Callable[[], bool] | None = None,
) -> list[dict[str, Any]] | None:
    """Extract gallery GIFs or screenshots using parallel ffmpeg processes.

    Each capture is its own fast input-seek, so the cost is O(captures × GOP)
    rather than a decode of the whole file. Returns the artifact list on
    success, or None to signal fallback.
    """
    gif = output_format != "screen"
    ext = config.GIF_FORMAT if gif else config.SCREENSHOT_FORMAT
    tasks: list[tuple[str, str, str, int | None, float]] = []
    for ts in timestamps:
        ts_str, filename = _gallery_name(ts, ext)
        gif_dur = min(gif_duration_seconds, duration - ts) if gif else None
        if gif_dur is not None and gif_dur <= 0:
            break
        output_path = files.get_unique_filename(filename, file_format=ext)
        tasks.append((input_file, output_path, ts_str, gif_dur, float(ts)))

    def capture(task: tuple[str, str, str, int | None, float]) -> bool:
        src, out, ts_str, gif_dur, _ts = task
        if gif_dur is None:
            return extract_screenshot(src, out, ts_str, cancel_flag=cancel_flag)
        return extract_gif(src, out, ts_str, gif_dur, cancel_flag=cancel_flag)

    if not tasks:
        return None

    total = len(tasks)
    artifacts: list[dict[str, Any]] = []
    completed = 0

    try:
        with concurrent.futures.ThreadPoolExecutor(
            max_workers=config.GALLERY_PARALLEL_WORKERS,
        ) as pool:
            future_to_task = {pool.submit(capture, t): t for t in tasks}
            for future in concurrent.futures.as_completed(future_to_task):
                task = future_to_task[future]
                _, output_path, ts_str, gif_dur, ts_float = task
                completed += 1
                try:
                    ok = future.result()
                except (OSError, RuntimeError) as exc:
                    utils.debug_print(f"Gallery capture task failed: {exc}")
                    ok = False
                if ok:
                    artifacts.append(
                        _gallery_artifact(
                            output_path, ts_float, ts_str, output_format, gif_dur
                        )
                    )
                else:
                    files.release_reservation(output_path)
                utils.standard_print(f"  Captured {completed}/{total} at {ts_str}")
    except (OSError, RuntimeError) as exc:
        utils.debug_print(f"Parallel gallery extraction failed: {exc}")
        return None

    artifacts.sort(key=lambda a: a["timestamp"])
    return artifacts if artifacts else None


def generate_interval_captures(
    input_file: str,
    *,
    interval_seconds: int = 10,
    output_format: str = "screen",
    gif_duration_seconds: int = 3,
    timestamps: list[int] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
) -> list[dict[str, Any]]:
    """Generate screenshots or GIFs at regular intervals throughout a video.

    Args:
        input_file: Path to the source video file
        interval_seconds: Seconds between each capture
        output_format: 'screen' for PNG screenshots or 'gif' for animated GIFs
        gif_duration_seconds: Duration of each GIF in seconds (ignored for screenshots)
        timestamps: Explicit (local) capture times in seconds. When omitted,
            defaults to ``range(0, duration, interval_seconds)``. Multi-video
            galleries pass a grid aligned to the global interval so spacing stays
            even across part boundaries; values must still be evenly spaced by
            ``interval_seconds`` (the batch screenshot path relies on it).
        cancel_flag: Optional callable; when it returns True the build stops and
            the in-flight ffmpeg encode is terminated (used by Studio's gallery
            Cancel button).

    Returns:
        List of artifact metadata dicts with file, timestamp, type, etc.
        Returns empty list on failure.
    """
    if not Path(input_file).is_file():
        utils.error_print(
            f"Video file not found: '{input_file}'",
            [f"Expected location: {Path(input_file).resolve()}"],
        )
        return []

    duration = get_file_duration(input_file)
    if duration is None or duration <= 0:
        return []

    if interval_seconds <= 0:
        utils.error_print("Interval must be a positive number of seconds.")
        return []

    ext = config.SCREENSHOT_FORMAT if output_format == "screen" else config.GIF_FORMAT
    if timestamps is None:
        timestamps = list(range(0, duration, interval_seconds))
    total = len(timestamps)
    artifacts: list[dict[str, Any]] = []

    utils.standard_print(
        f"Generating {total} {output_format}{'s' if total != 1 else ''} "
        f"at {interval_seconds}s intervals from '{Path(input_file).name}'."
    )

    if output_format == "screen" and not config.DEBUGGING and total > 1:
        # Seeking costs ~half a GOP per shot; one batch pass decodes every frame.
        gap = probe_max_keyframe_gap(input_file)
        if gap is not None and gap <= 2 * interval_seconds:
            seek_artifacts = _parallel_extract(
                input_file,
                timestamps,
                output_format,
                gif_duration_seconds,
                duration,
                cancel_flag=cancel_flag,
            )
            if seek_artifacts is not None:
                utils.info_print(
                    f"Gallery complete: {len(seek_artifacts)} of {total} captures succeeded."
                )
                return seek_artifacts
        batch_artifacts = _batch_extract_screenshots(
            input_file, timestamps, interval_seconds, cancel_flag=cancel_flag
        )
        if batch_artifacts:
            utils.standard_print(
                f"  Captured {len(batch_artifacts)}/{total} screenshots (batch)"
            )
            utils.info_print(
                f"Gallery complete: {len(batch_artifacts)} of {total} captures succeeded."
            )
            return batch_artifacts

    if output_format != "screen" and not config.DEBUGGING and total > 1:
        parallel_artifacts = _parallel_extract(
            input_file,
            timestamps,
            output_format,
            gif_duration_seconds,
            duration,
            cancel_flag=cancel_flag,
        )
        if parallel_artifacts is not None:
            utils.info_print(
                f"Gallery complete: {len(parallel_artifacts)} of {total} captures succeeded."
            )
            return parallel_artifacts

    for i, ts in enumerate(timestamps):
        if cancel_flag and cancel_flag():
            break
        ts_str, filename = _gallery_name(ts, ext)

        if output_format == "screen":
            output_path = files.get_unique_filename(filename, file_format=ext)
            ok = extract_screenshot(
                input_file, output_path, ts_str, cancel_flag=cancel_flag
            )
            gif_dur = None
        else:
            gif_dur = min(gif_duration_seconds, duration - ts)
            if gif_dur <= 0:
                break
            # Reserve only once the GIF is known to have length.
            output_path = files.get_unique_filename(filename, file_format=ext)
            ok = extract_gif(
                input_file, output_path, ts_str, gif_dur, cancel_flag=cancel_flag
            )

        if ok:
            artifacts.append(
                _gallery_artifact(output_path, ts, ts_str, output_format, gif_dur)
            )
        else:
            files.release_reservation(output_path)
        utils.standard_print(f"  Captured {i + 1}/{total} at {ts_str}")

    utils.info_print(
        f"Gallery complete: {len(artifacts)} of {total} captures succeeded."
    )
    return artifacts
