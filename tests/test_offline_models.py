"""An installed Whisper or Redact model must work without any connection.

The recording guard fails on every connection and name lookup that leaves this
computer. The transcription runs the real faster-whisper, CTranslate2 and voice
detection on a very small random model (``_tiny_whisper.py``).
"""

import hashlib
import os
import shutil
import socket
import subprocess
import sys
import threading
import time
from pathlib import Path
from typing import Any

import numpy as np
import pytest

import config
import redact
import transcripts
import utils
from _tiny_whisper import build_tiny_whisper

SOURCE = Path(__file__).resolve().parents[1] / "source"
_LOOPBACK = ("127.0.0.1", "::1", "localhost")


@pytest.fixture
def outside(monkeypatch):
    """Refuse and record everything that would leave this computer."""
    tried: list[str] = []

    def refuse(host: Any) -> None:
        if str(host) not in _LOOPBACK:
            tried.append(str(host))
            raise OSError(f"test tried to reach {host}")

    real_connect, real_lookup = socket.socket.connect, socket.getaddrinfo

    def connect(self, address):
        if isinstance(address, tuple):
            refuse(address[0])
        return real_connect(self, address)

    def lookup(host, *args, **kwargs):
        refuse(host)
        return real_lookup(host, *args, **kwargs)

    monkeypatch.setattr(socket.socket, "connect", connect)
    monkeypatch.setattr(socket.socket, "connect_ex", connect)
    monkeypatch.setattr(socket, "getaddrinfo", lookup)
    yield tried
    assert tried == []


@pytest.fixture(scope="module")
def tiny(tmp_path_factory) -> Path:
    """The random model, built once."""
    transcripts._ensure_av_stub()
    config.load_onnxruntime()
    folder = tmp_path_factory.mktemp("tiny") / "model"
    build_tiny_whisper(folder)
    return folder


@pytest.fixture
def hub(tmp_path, monkeypatch) -> Path:
    """An empty Hugging Face cache, and no model in memory."""
    from huggingface_hub import constants

    folder = tmp_path / "hub"
    monkeypatch.setattr(constants, "HF_HUB_CACHE", str(folder))
    for name in ("_cached_model", "_cached_model_name", "_cached_model_key"):
        monkeypatch.setattr(transcripts, name, None)
    monkeypatch.setattr(transcripts, "_model_error", None)
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "cpu")
    monkeypatch.setattr(utils, "NO_INPUT_MODE", True)
    return folder


def _revision(hub: Path, repo: str, sha: str = "a" * 40, current: bool = True) -> Path:
    """An empty snapshot folder laid out as the Hugging Face cache does it."""
    base = hub / ("models--" + repo.replace("/", "--"))
    folder = base / "snapshots" / sha
    folder.mkdir(parents=True)
    if current:
        (base / "refs").mkdir(exist_ok=True)
        (base / "refs" / "main").write_text(sha, encoding="utf-8")
    return folder


_FILES = ("config.json", "model.bin", "tokenizer.json", "vocabulary.txt")


def _fake_files(folder: Path, names: tuple[str, ...] = _FILES) -> Path:
    for name in names:
        (folder / name).write_text("x", encoding="utf-8")
    return folder


def _install(tiny: Path, folder: Path) -> Path:
    shutil.copytree(tiny, folder, dirs_exist_ok=True)
    return folder


def _audio(monkeypatch) -> None:
    """Three seconds of noise in place of a video, with every filter let through."""
    import video

    noise = np.random.default_rng(0).normal(0, 0.1, 16000 * 3).astype(np.float32)
    monkeypatch.setattr(
        video, "probe_video_properties", lambda *_a: {"audio_tracks": [{"index": 0}]}
    )
    monkeypatch.setattr(video, "get_file_duration", lambda *_a: 3)
    monkeypatch.setattr(video, "decode_audio_pcm", lambda *_a, **_k: noise)
    monkeypatch.setattr(config, "TRANSCRIBE_VAD_THRESHOLD", 0.0001)
    monkeypatch.setattr(config, "TRANSCRIBE_LOG_PROB_THRESHOLD", -100.0)
    monkeypatch.setattr(config, "TRANSCRIBE_COMPRESSION_RATIO_THRESHOLD", 1000.0)


# ---- Installed models ----


def test_transcription_with_an_installed_model_stays_offline(
    tiny, hub, outside, monkeypatch
):
    """Preload, two transcriptions and a reload, voice detection included."""
    import faster_whisper.transcribe as fw

    _install(tiny, _revision(hub, transcripts.whisper_repo("base")))
    _audio(monkeypatch)
    heard: list[int] = []
    real_vad = fw.get_speech_timestamps

    def spy(audio, *args, **kwargs):
        heard.append(len(audio))
        return real_vad(audio, *args, **kwargs)

    monkeypatch.setattr(fw, "get_speech_timestamps", spy)

    assert transcripts.is_whisper_model_cached("base")
    assert transcripts.warmup_transcription_model()
    for _ in range(2):
        result = transcripts.transcribe_video("/v.mp4", model_name="base")
        assert result is not None
        assert result["segments"]
    assert len(heard) == 2
    # Another thread count rebuilds the model, which is when it used to phone home.
    monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", 1)
    assert transcripts._load_model("base") is not None


def test_model_without_a_tokenizer_uses_the_downloaded_one(tiny, hub, outside):
    """faster-whisper would fetch openai/whisper-tiny's tokenizer on every load."""
    folder = _install(tiny, _revision(hub, "someone/custom-whisper"))
    borrowed = _revision(hub, "openai/whisper-tiny") / "tokenizer.json"
    (folder / "tokenizer.json").rename(borrowed)
    model = transcripts._load_model("someone/custom-whisper")
    assert model.hf_tokenizer.get_vocab_size() == 51865
    borrowed.unlink()
    assert transcripts.whisper_model_path("someone/custom-whisper") is None


def test_model_folder_loads_by_path(tiny, hub, outside):
    assert transcripts._load_model(str(tiny)) is not None


def test_redact_loads_its_files_offline(hub, outside, monkeypatch, tmp_path):
    """Redact reads three local files; a missing one is an error, not a download."""
    monkeypatch.setattr(redact, "models_dir", lambda: tmp_path / "rm")
    monkeypatch.setattr(redact, "_runtime", None)
    assert not redact.is_redact_model_available()
    with pytest.raises(OSError, match=r"redact\.tflite"):
        redact._load_runtime()


# ---- Finding the installed copy ----


@pytest.mark.parametrize("missing", _FILES)
def test_an_interrupted_download_is_not_installed(hub, missing):
    folder = _fake_files(_revision(hub, transcripts.whisper_repo("base")))
    assert transcripts.whisper_model_path("base") == folder
    (folder / missing).unlink()
    assert not transcripts.is_whisper_model_cached("base")


def test_large_v3_needs_its_audio_settings(hub):
    folder = _fake_files(_revision(hub, transcripts.whisper_repo("large-v3")))
    assert transcripts.whisper_model_path("large-v3") is None
    _fake_files(folder, ("preprocessor_config.json",))
    assert transcripts.whisper_model_path("large-v3") == folder


def test_an_older_complete_revision_still_counts(hub):
    """An update cut short leaves the ref on a partial folder; the old copy works."""
    repo = transcripts.whisper_repo("base")
    old = _fake_files(_revision(hub, repo, "b" * 40))
    _fake_files(_revision(hub, repo, "a" * 40), ("config.json",))
    assert transcripts.whisper_model_path("base") == old


def test_a_moved_cache_reads_as_missing(hub):
    _fake_files(_revision(hub, transcripts.whisper_repo("base")))
    hub.rename(hub.with_name("elsewhere"))
    assert not transcripts.is_whisper_model_cached("base")


@pytest.mark.parametrize(
    ("name", "is_folder"),
    [
        ("base", False),
        ("Systran/faster-whisper-base", False),
        ("/models/base", True),
        ("~/models/base", True),
        ("./base", True),
        ("models/whisper/base", True),
    ],
)
def test_folder_names_are_told_from_repo_ids(name, is_folder):
    assert (transcripts.model_folder(name) is not None) == is_folder


def test_a_broken_model_folder_is_an_error_not_a_download(hub, outside, tmp_path):
    folder = tmp_path / "mine"
    with pytest.raises(transcripts.WhisperModelError, match="folder not found"):
        transcripts._load_model(str(folder))
    folder.mkdir()
    with pytest.raises(transcripts.WhisperModelError, match="is incomplete"):
        transcripts._load_model(str(folder))
    _fake_files(folder, ("config.json", "model.bin", "vocabulary.txt"))
    with pytest.raises(transcripts.WhisperModelError, match=r"no tokenizer\.json"):
        transcripts._load_model(str(folder))


def test_a_damaged_download_is_dropped_and_offered_again(
    tiny, hub, outside, monkeypatch
):
    """The cache names model.bin by its hash, so damage is provable."""
    folder = _install(tiny, _revision(hub, transcripts.whisper_repo("base")))
    weights = folder / "model.bin"
    data = weights.read_bytes()
    blob = folder.parents[1] / "blobs" / hashlib.sha256(data).hexdigest()
    blob.parent.mkdir()
    blob.write_bytes(data[: len(data) // 2])
    weights.unlink()
    try:
        weights.symlink_to(blob)
    except OSError:
        pytest.skip("symlinks need extra rights here")
    with pytest.raises(transcripts.WhisperModelError, match="was damaged"):
        transcripts._load_model("base")
    monkeypatch.setattr(config, "TRANSCRIBE_MODEL", "base")
    assert "was damaged" in (transcripts.transcription_model_error() or "")
    assert not transcripts.is_whisper_model_cached("base")


def test_a_load_error_keeps_an_intact_model(tiny, hub, outside, monkeypatch):
    folder = _install(tiny, _revision(hub, transcripts.whisper_repo("base")))

    def _fail(*_a):
        raise RuntimeError("out of memory")

    monkeypatch.setattr(transcripts, "_build_model", _fail)
    with pytest.raises(RuntimeError, match="out of memory"):
        transcripts._load_model("base")
    assert (folder / "model.bin").is_file()


# ---- Downloading ----


@pytest.fixture
def fake_hub(hub, monkeypatch):
    """Stand in for the library's download; ``files`` is what the server holds."""
    import huggingface_hub

    calls: list[dict[str, Any]] = []
    state: dict[str, Any] = {"calls": calls, "files": _FILES, "chunks": 4}

    def snapshot_download(repo_id, **kwargs):
        calls.append({"repo": repo_id, **kwargs})
        if error := state.get("error"):
            raise error
        bar = kwargs["tqdm_class"](desc="", total=0, initial=0, name="bytes")
        bar.total += 2_000_000_000
        folder = hub / ("models--" + repo_id.replace("/", "--")) / "snapshots"
        folder = folder / ("a" * 40)
        folder.mkdir(parents=True, exist_ok=True)
        _fake_files(folder, ("config.json",))
        for _ in range(state["chunks"]):
            time.sleep(state.get("pause", 0))
            bar.update(500_000_000)
        return str(_fake_files(folder, state["files"]))

    monkeypatch.setattr(huggingface_hub, "snapshot_download", snapshot_download)
    return state


def test_download_reports_progress_and_sends_no_login(fake_hub):
    fake_hub["pause"] = 0.15
    seen: list[float] = []
    path = transcripts.download_whisper_model("base", on_progress=seen.append)
    assert path == transcripts.whisper_model_path("base")
    assert seen == sorted(seen)
    assert 0 < seen[-1] <= 1
    assert fake_hub["calls"][0]["token"] is False
    assert transcripts.model_download_state() is None
    transcripts.download_whisper_model("someone/private")
    # A custom repo may need the user's own login.
    assert fake_hub["calls"][1]["token"] is None


def test_cancel_ends_the_download_and_the_next_try_resumes(fake_hub):
    fake_hub.update(chunks=1000, pause=0.01)
    before = time.monotonic()
    with pytest.raises(transcripts._TranscriptionCancelled):
        transcripts.download_whisper_model("base", cancel_flag=lambda: True)
    assert time.monotonic() - before < 2
    for thread in threading.enumerate():
        if thread.name == "whisper-download":
            thread.join(timeout=2)
            assert not thread.is_alive()
    assert not transcripts.is_whisper_model_cached("base")
    fake_hub["chunks"] = 1
    assert transcripts.download_whisper_model("base")


def test_the_ai_switch_and_quitting_stop_a_download(fake_hub, monkeypatch):
    fake_hub.update(chunks=1000, pause=0.01)
    stopper = threading.Timer(0.3, transcripts.stop_model_download)
    stopper.start()
    with pytest.raises(transcripts.WhisperModelError, match="download stopped"):
        transcripts.download_whisper_model("base")
    monkeypatch.setattr(config, "AI_TRANSCRIPTION_ENABLED", False)
    with pytest.raises(transcripts.WhisperModelError):
        transcripts.download_whisper_model("base")


def test_a_second_caller_waits_for_the_first_download(fake_hub):
    fake_hub["pause"] = 0.1
    paths: list[Path] = []
    threads = [
        threading.Thread(
            target=lambda: paths.append(transcripts.download_whisper_model("base"))
        )
        for _ in range(2)
    ]
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join(timeout=10)
    assert len(paths) == 2
    assert len(fake_hub["calls"]) == 1


def test_offline_download_says_so(fake_hub):
    """Offline, the library returns a partial folder instead of raising."""
    fake_hub["files"] = ("config.json",)
    with pytest.raises(transcripts.WhisperModelError, match="Check your connection"):
        transcripts.download_whisper_model("base")
    fake_hub["error"] = OSError("no route")
    with pytest.raises(transcripts.WhisperModelError, match="Check the name"):
        transcripts.download_whisper_model("someone/whisper")


def test_worker_shows_the_download_and_the_reason_it_failed(hub, monkeypatch):
    worker = transcripts.TranscriptWorker()
    task = transcripts.create_transcript_task("P01", ["/v.mp4"], model="base")
    phases: list[str] = []

    def download(name, *, on_progress, cancel_flag):
        on_progress(0.5)
        phases.append(f"{task['phase']} {task['download_progress']}")
        if cancel_flag():
            raise transcripts._TranscriptionCancelled
        raise transcripts.WhisperModelError("Could not download it.")

    monkeypatch.setattr(transcripts, "download_whisper_model", download)
    assert worker._load_task_model(task) is False
    assert phases == ["downloading_model 0.5"]
    assert (task["status"], task["error"]) == ("failed", "Could not download it.")

    def cancel_then_download(name, *, on_progress, cancel_flag):
        task["_cancelled"] = True
        return download(name, on_progress=on_progress, cancel_flag=cancel_flag)

    monkeypatch.setattr(transcripts, "download_whisper_model", cancel_then_download)
    assert worker._load_task_model(task) is False
    assert task["status"] == "cancelled"


def test_command_line_reports_a_failed_download(fake_hub, monkeypatch):
    fake_hub["error"] = OSError("no route")
    _audio(monkeypatch)
    errors: list[str] = []
    monkeypatch.setattr(utils, "error_print", lambda msg, **_k: errors.append(msg))
    assert transcripts.transcribe_video("/v.mp4", model_name="base") is None
    assert errors == ["Could not download Whisper model 'base'. Check your connection."]


# ---- The library itself ----


def test_library_reports_no_usage_and_can_still_download():
    """The offline switch would also block downloads, so clipgen never sets it."""
    code = (
        "import config; from huggingface_hub import constants as c;"
        "assert c.HF_HUB_DISABLE_TELEMETRY and c.HF_HUB_DISABLE_XET;"
        "assert not c.is_offline_mode()"
    )
    env = {k: v for k, v in os.environ.items() if "OFFLINE" not in k}
    subprocess.run([sys.executable, "-c", code], cwd=SOURCE, env=env, check=True)


def test_only_one_function_downloads_from_the_library():
    calls = ("snapshot_download(", "hf_hub_download(", "from_pretrained(")
    for path in SOURCE.glob("*.py"):
        text = path.read_text(encoding="utf-8")
        if path.name == "transcripts.py":
            start = text.index("def _fetch_model_files(")
            end = text.index("\ndef ", start)
            text = text[:start] + text[end:]
        for call in calls:
            assert call not in text, f"{path.name} calls {call}"
