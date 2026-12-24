"""Local LLM transport for clipgen, backed by llama.cpp's ``llama-server``.

A thin HTTP wrapper around llama-server running in router mode
(``--models-dir``): server lifecycle, model-dir scanning, the curated
``SUGGESTED_MODELS`` catalog, GGUF downloads from Hugging Face, generation
over ``/v1/chat/completions``, and model unload.
Every function fails gracefully (returns None / False) and never raises on a
network error; on connection refused, ``generate()`` auto-starts the server
and retries once.

The router registers each ``*.gguf`` in the models dir under its filename
stem and spawns one child process per loaded model. ``model_name()`` maps a
user-facing model value — a Hugging Face ref like ``unsloth/Qwen3.5-9B-GGUF:Q4_K_M``
or a bare stem for a hand-dropped file — onto that id; the same mapping names
the file ``download_model()`` writes, so ref, file, and router id always agree.

Deliberately small — higher-level reasoning lives in
[thinking_agents.py](thinking_agents.py), which routes every call through
``generate()`` here.
"""

import atexit
import hashlib
import http.client
import ipaddress
import itertools
import json
import os
import re
import secrets
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import Counter
from collections.abc import Callable, Generator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

import config
import hardware
import profiling
import start_settings
import utils

_HEALTH_TIMEOUT = 5  # seconds for connectivity check
_GENERATE_TIMEOUT = (
    300  # seconds — generous to allow cold model loading + long transcripts
)
# Bounds total elapsed time; urlopen's timeout covers only connect + first byte.
_GENERATE_DEADLINE = 600  # seconds, plus prompt reading below
# Prompt reading per window token: GPU, then CPU only.
_DEADLINE_PER_TOKEN_GPU = 0.02  # seconds
_DEADLINE_PER_TOKEN_CPU = 0.06  # seconds
# The router answers 503 while a model instance is still loading.
_LOAD_RETRY_WINDOW = 120  # seconds
_LOAD_RETRY_INTERVAL = 2.0  # seconds
_START_POLL_INTERVAL = 0.5  # seconds between health-check polls after starting server
# macOS scans a new build on its first start: 12 s on a busy Mac.
_START_TIMEOUT = 60  # seconds; a server that dies ends the wait at once
_CANCEL_WATCHER_POLL = 1.0  # seconds; bounds abort latency during long quiet stretches
_DOWNLOAD_CHUNK = 1024 * 1024
_DOWNLOAD_TIMEOUT = 120  # seconds; per-socket-read stall, HF is normally fast
# Whole-download backstop; _DOWNLOAD_TIMEOUT is per read. 6 GB at 15 Mbit ≈ 55 min.
_DOWNLOAD_DEADLINE = 5400  # seconds
_HF_API_TIMEOUT = 30  # seconds; the tree listing is a small JSON response
# llama-server's own output, rewritten per start; its tail explains a failed start.
_SERVER_LOG = "llama-server.log"
_SERVER_LOG_TAIL = 12  # lines shown in the terminal when a start fails
# Resident models before LRU eviction: friction on its own model while summary
# stays warm.
_MODELS_MAX = "2"
# Smallest window any model gets; hand-added models stay here.
MIN_CONTEXT = 8192
# Router preset file: per-model context, plus a projector where usable.
_PRESETS_FILE = "llama-presets.ini"
# Shared by every clipgen process of this user; see _api_key.
_API_KEY_FILE = "llama-server.key"
# Token cap per image, whatever its size or shape.
_IMAGE_MAX_TOKENS = 400

# Download catalog. rank: quality order; projector: vision file; context: largest window; kv_kb: KV per token.
SUGGESTED_MODELS: list[dict[str, Any]] = [
    {
        "name": "unsloth/Qwen3.5-2B-GGUF:Q4_K_M",
        "context": 16384,
        "kv_kb": 12,
        "license": "Apache License 2.0",
        "license_url": "https://huggingface.co/Qwen/Qwen3.5-2B/blob/main/LICENSE",
        "projector": "mmproj-F16.gguf",
        "projector_mb": 637,
        "label": "Qwen 3.5 Small (2B)",
        "rank": 1,
        "size_mb": 1222,
        "description": "Fastest, fine for short transcripts",
    },
    {
        "name": "unsloth/Qwen3.5-4B-GGUF:Q4_K_M",
        "context": 32768,
        "kv_kb": 32,
        "license": "Apache License 2.0",
        "license_url": "https://huggingface.co/Qwen/Qwen3.5-4B/blob/main/LICENSE",
        "projector": "mmproj-F16.gguf",
        "projector_mb": 641,
        "label": "Qwen 3.5 Medium (4B)",
        "rank": 2,
        "size_mb": 2614,
        "description": "Fast, good for most sessions",
    },
    {
        "name": "unsloth/Qwen3.5-9B-GGUF:Q4_K_M",
        "context": 32768,
        "kv_kb": 32,
        "license": "Apache License 2.0",
        "license_url": "https://huggingface.co/Qwen/Qwen3.5-9B/blob/main/LICENSE",
        "projector": "mmproj-F16.gguf",
        "projector_mb": 876,
        "label": "Qwen 3.5 Large (9B)",
        "rank": 3,
        "size_mb": 5417,
        "description": "Best quality, needs more RAM",
    },
    {
        "name": "unsloth/gemma-4-E2B-it-GGUF:Q4_K_M",
        "context": 32768,
        "kv_kb": 6,
        "license": "Apache License 2.0",
        "license_url": "https://ai.google.dev/gemma/docs/gemma_4_license",
        "label": "Gemma 4 Compact (2B)",
        "rank": 1,
        "size_mb": 2963,
        "description": "Gemma, compact alternative",
    },
]

# Serializes start_server() so concurrent connection-refused threads spawn one router.
_start_server_lock = threading.Lock()

# Open requests per router model id. An unload holds the lock while it is sent.
_open_requests: Counter[str] = Counter()
_open_requests_lock = threading.Lock()

# Last generation failure, per thread: each agent run owns a daemon thread.
_thread_state = threading.local()

# Router we spawned, terminated at exit. SIGTERM only: SIGKILL orphans its
# per-model children.
_server_proc: subprocess.Popen[bytes] | None = None
# Preset sections our router started with, by model stem; a changed one restarts it.
_started_sections: dict[str, str] = {}


# Runtime buffers over the GGUF's file size (compute graph, mmap slack).
_FIT_WEIGHT_FACTOR = 1.25
# Compute scratch beside the KV cache, whatever the window.
_FIT_SCRATCH_MB = 512
# KV cost guessed for a hand-added model: the old 1024 MB reserve at 8192.
_FIT_KV_KB_DEFAULT = 64
# Windows tried, largest first, until one fits comfortably.
_CONTEXT_STEPS = (32768, 16384, MIN_CONTEXT)
# Largest window without a GPU: prompt reading is slow on CPU.
_CPU_CONTEXT_CAP = 16384
# Tokens kept for the prompt's instructions and the reply.
CONTEXT_RESERVE = 2048
# Characters per token when sizing text: low, so estimates run long.
CHARS_PER_TOKEN = 3
# Kept for the OS and clipgen itself: 3 GB or a quarter, whichever is larger.
_FIT_OS_RESERVE_MIN_MB = 3072
_FIT_OS_RESERVE_FRACTION = 0.25
# "fits" leaves this much of the usable budget free; up to 100% is "tight".
_FIT_COMFORT = 0.8


def _loads_projector(value: str, entry: dict[str, Any]) -> bool:
    """True when the router would load *value*'s projector beside it."""
    if not config.LLM_VISION_ENABLED:
        return False
    return bool(entry.get("projector")) or projector_file(value).is_file()


def model_fit(value: str, size_mb: int, hw: dict[str, Any]) -> dict[str, Any]:
    """Memory fit and window for a model: fits / tight / too_big / unknown.

    Tries each window from the catalog's largest down and keeps the first
    that fits comfortably, else the smallest. No GPU caps the window.
    """
    entry = _catalog_entry(value) or {}
    top = int(entry.get("context") or MIN_CONTEXT)
    if hw.get("gpu") == "none":
        top = min(top, _CPU_CONTEXT_CAP)
    kv_kb = int(entry.get("kv_kb") or _FIT_KV_KB_DEFAULT)
    fixed = size_mb * _FIT_WEIGHT_FACTOR + _FIT_SCRATCH_MB
    if _loads_projector(value, entry):
        fixed += int(entry.get("projector_mb") or 0)
    memory = int(hw.get("memory_mb") or 0)
    reserve = max(_FIT_OS_RESERVE_MIN_MB, int(memory * _FIT_OS_RESERVE_FRACTION))
    usable = max(0, memory - reserve)
    windows = [c for c in _CONTEXT_STEPS if c < top]
    fit: dict[str, Any] = {}
    for context in [top, *windows]:
        need = int(fixed + kv_kb * context / 1024)
        if memory <= 0:
            level = "unknown"
        elif need <= usable * _FIT_COMFORT:
            level = "fits"
        elif need <= usable:
            level = "tight"
        else:
            level = "too_big"
        fit = {
            "level": level,
            "need_mb": need,
            "usable_mb": usable,
            "context": context,
        }
        if level == "fits":
            break
    return fit


def planned_context(value: str) -> int:
    """Window clipgen's router gives *value*'s model on this machine."""
    entry = _catalog_entry(value)
    if not entry:
        return MIN_CONTEXT
    return int(model_fit(value, entry["size_mb"], hardware.profile())["context"])


def context_tokens(value: str) -> int:
    """Window *value*'s model really gets: the plan, capped by the live server.

    Someone else's server, a leftover router or the no-preset fallback may
    give less than the plan; prompts are sized from this.
    """
    planned = planned_context(value)
    live = _router_window(model_name(value))
    return min(planned, live) if live else planned


def recommend_model(hw: dict[str, Any]) -> str | None:
    """Highest-rank catalog model that fits; one rank lower without a GPU."""
    if int(hw.get("memory_mb") or 0) <= 0:
        return None
    fitting = [
        m
        for m in SUGGESTED_MODELS
        if model_fit(m["name"], m["size_mb"], hw)["level"] == "fits"
    ]
    if not fitting:
        return None
    top = max(m["rank"] for m in fitting)
    if hw.get("gpu") == "none":
        lower = [m for m in fitting if m["rank"] < top]
        if lower:
            top = max(m["rank"] for m in lower)
    for m in fitting:
        if m["rank"] == top:
            return str(m["name"])
    return None


def fit_note(hw: dict[str, Any]) -> str:
    """One-line caveat for the recommendation widget; empty when none."""
    if int(hw.get("memory_mb") or 0) <= 0:
        return "Could not read this machine's memory."
    if hw.get("gpu") == "none":
        return "No GPU detected, larger models run slowly."
    return ""


def models_dir() -> Path:
    """Where clipgen keeps its GGUF models, under the per-user config dir."""
    return start_settings.config_dir() / "models"


def model_name(value: str) -> str:
    """Router model id for a settings value (HF ref or bare stem).

    A Hugging Face ref (``user/repo[:QUANT]``) maps to the deterministic stem
    ``download_model()`` writes; anything else is treated as the stem of a
    file already in the models dir, with a tolerated ``.gguf`` suffix.
    """
    value = (value or "").strip()
    if "/" in value:
        return value.replace("/", "--").replace(":", "--")
    return value.removesuffix(".gguf")


def _catalog_entry(value: str) -> dict[str, Any] | None:
    """Curated entry for an HF ref or its on-disk stem, else None."""
    value = (value or "").strip()
    if not value:
        return None
    for m in SUGGESTED_MODELS:
        if value in (m["name"], model_name(m["name"])):
            return m
    return None


def model_label(value: str) -> str:
    """Friendly catalog name for a ref or stem; empty when not curated."""
    entry = _catalog_entry(value)
    return entry["label"] if entry else ""


def model_card_url(value: str) -> str:
    """Hugging Face page for a ref or catalog stem; empty when unknown.

    A stem only resolves through the catalog: repo names contain dashes, so
    the ``--``-joined stem cannot be reversed, and a guessed link is worse
    than none.
    """
    entry = _catalog_entry(value)
    if not entry:
        return ""
    repo, _ = _split_hf_ref(entry["name"])
    return f"https://huggingface.co/{repo}"


def model_license(value: str) -> dict[str, str]:
    """Upstream license name and page for a catalog ref or stem; blank when unknown."""
    entry = _catalog_entry(value) or {}
    return {
        "license": entry.get("license", ""),
        "license_url": entry.get("license_url", ""),
    }


def model_file(value: str) -> Path:
    """Local GGUF path for a settings value."""
    return models_dir() / f"{model_name(value)}.gguf"


def model_path(value: str) -> Path | None:
    """Installed model's file: the models dir, else an ecosystem cache.

    ``list_models()`` also offers Ollama-installed models that have no file in
    the models dir until they are selected, so those resolve to their blob.
    """
    target = model_file(value)
    if target.is_file() or target.is_symlink():
        return target
    return _find_external_gguf(value)


def projectors_dir() -> Path:
    """Where vision projector files live, beside the models dir."""
    return start_settings.config_dir() / "projectors"


def projector_file(value: str) -> Path:
    """Local projector path for a settings value; it may not exist."""
    return projectors_dir() / f"{model_name(value)}.gguf"


def projector_info(value: str) -> dict[str, Any]:
    """``{available, installed, size_mb}`` for a model's vision projector.

    ``available`` means the catalog names a projector to download; a
    hand-placed file counts as installed without it.
    """
    entry = _catalog_entry(value) or {}
    return {
        "available": bool(entry.get("projector")),
        "installed": projector_file(value).is_file(),
        "size_mb": int(entry.get("projector_mb") or 0),
    }


def can_see(value: str) -> bool:
    """True when *value*'s model may be sent images.

    Needs the vision switch on and the model's projector on disk.
    """
    return bool(value) and config.LLM_VISION_ENABLED and projector_file(value).is_file()


def _preset_sections() -> dict[str, str]:
    """Router preset sections by model stem; ``*`` holds the default window.

    A section named like a models-dir model merges into it, and ``[*]``
    covers every other model (both checked on the pinned llama.cpp). The
    router's own flags override every preset, so the window lives here only.
    Models at the default with no projector need no section. A bracket would
    break the INI header, so such a name keeps the default.
    """
    sections = {"*": f"[*]\nctx-size = {MIN_CONTEXT}\n"}
    directory = models_dir()
    paths = sorted(directory.glob("*.gguf")) if directory.is_dir() else []
    for path in paths:
        stem = path.stem
        if "[" in stem or "]" in stem:
            continue
        context = planned_context(stem)
        projector = projectors_dir() / path.name
        sees = config.LLM_VISION_ENABLED and projector.is_file()
        if context == MIN_CONTEXT and not sees:
            continue
        lines = [f"[{stem}]", f"ctx-size = {context}"]
        if sees:
            lines += [
                f"mmproj = {projector}",
                f"image-max-tokens = {_IMAGE_MAX_TOKENS}",
            ]
        sections[stem] = "\n".join(lines) + "\n"
    return sections


def _preset_text(sections: dict[str, str] | None = None) -> str:
    """The ``--models-preset`` INI built from *sections*."""
    if sections is None:
        sections = _preset_sections()
    return "version = 1\n\n" + "\n".join(sections.values())


def _llama_cache_dir() -> Path:
    """llama.cpp's own model cache: LLAMA_CACHE, else the platform default."""
    env = os.environ.get("LLAMA_CACHE")
    if env:
        return Path(env)
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Caches" / "llama.cpp"
    if sys.platform == "win32":
        local = os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local"))
        return Path(local) / "llama.cpp"
    return Path.home() / ".cache" / "llama.cpp"


def _hf_hub_dir() -> Path:
    """The Hugging Face hub cache shared by transformers/hf CLI."""
    env = os.environ.get("HF_HUB_CACHE")
    if env:
        return Path(env)
    home = os.environ.get("HF_HOME")
    if home:
        return Path(home) / "hub"
    return Path.home() / ".cache" / "huggingface" / "hub"


def _normalize_token(text: str) -> str:
    """Lowercase and strip separators so cache-mangled names compare equal."""
    return re.sub(r"[/_\-.]", "", text.lower())


def _quant_in_name(name: str, quant: str) -> bool:
    """True when *quant* is a filename token, not a substring of another."""
    return bool(
        re.search(
            r"(?:^|[-_.])" + re.escape(quant) + r"(?:$|[-_.])",
            name,
            flags=re.IGNORECASE,
        )
    )


def _ollama_models_dir() -> Path:
    """Ollama's model store: OLLAMA_MODELS, else ~/.ollama/models."""
    env = os.environ.get("OLLAMA_MODELS")
    return Path(env) if env else Path.home() / ".ollama" / "models"


def _ollama_manifest_models() -> list[dict[str, Any]]:
    """List Ollama-installed models as ``{stem, path, size_bytes}`` records.

    Ollama stores each model as an OCI-style manifest
    (``manifests/<registry>/<namespace>/<name>/<tag>``) whose
    ``vnd.ollama.image.model`` layer names a GGUF blob in ``blobs/``. The
    stem is ``name-tag`` (namespace prefixed unless ``library``), matching
    clipgen's bare-stem model values. Reuse is opportunistic: blobs are plain
    GGUF, but Ollama's fork sometimes writes metadata upstream llama.cpp
    rejects — such a model fails at load, not at discovery.
    """
    manifests = _ollama_models_dir() / "manifests"
    blobs = _ollama_models_dir() / "blobs"
    if not manifests.is_dir():
        return []
    records = []
    for path in sorted(manifests.rglob("*")):
        if not path.is_file():
            continue
        try:
            manifest = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError, UnicodeDecodeError):
            continue
        if not isinstance(manifest, dict):
            continue
        digest = ""
        for layer in manifest.get("layers", []):
            if isinstance(layer, dict) and layer.get("mediaType", "").endswith(
                "image.model"
            ):
                digest = str(layer.get("digest", ""))
                break
        blob = blobs / digest.replace(":", "-")
        if not digest or not blob.is_file():
            continue
        # manifests/<registry>/<namespace>/<name>/<tag>
        tag = path.name
        name = path.parent.name
        namespace = path.parent.parent.name
        stem = (
            f"{name}-{tag}" if namespace == "library" else f"{namespace}-{name}-{tag}"
        )
        records.append({"stem": stem, "path": blob, "size_bytes": blob.stat().st_size})
    return records


def _find_external_gguf(value: str) -> Path | None:
    """Find *value*'s GGUF in the llama.cpp cache or the HF hub cache.

    Honors the ecosystem's existing downloads before clipgen fetches its own
    copy. An HF ref matches the hub's ``models--org--repo/snapshots/**`` tree
    by quant, and the llama.cpp cache's URL-mangled flat names by repo+quant;
    a bare stem matches an identically named file in the llama.cpp cache.
    Returns the first match, or None.
    """
    value = (value or "").strip()
    if not value:
        return None
    if "/" not in value:
        stem = value.removesuffix(".gguf")
        candidate = _llama_cache_dir() / f"{stem}.gguf"
        if candidate.is_file():
            return candidate
        for record in _ollama_manifest_models():
            if record["stem"] == stem:
                return record["path"]
        return None

    repo, quant = _split_hf_ref(value)
    repo_token = _normalize_token(repo)

    hub_repo = _hf_hub_dir() / f"models--{repo.replace('/', '--')}" / "snapshots"
    if hub_repo.is_dir():
        for path in sorted(hub_repo.rglob("*.gguf")):
            if _quant_in_name(path.stem, quant) and path.is_file():
                return path

    cache = _llama_cache_dir()
    if cache.is_dir():
        for path in sorted(cache.glob("*.gguf")):
            name_token = _normalize_token(path.stem)
            if repo_token in name_token and _quant_in_name(path.stem, quant):
                return path
    return None


def _materialize_external(value: str) -> bool:
    """Symlink an externally cached GGUF into the models dir.

    The router serves exactly one ``--models-dir`` (cache discovery is
    disabled when it is set), so an external model becomes servable by
    linking it in under the deterministic stem. Best-effort: returns False
    when nothing matches or the link cannot be created (e.g. Windows without
    symlink rights), in which case the normal download path takes over.
    """
    found = _find_external_gguf(value)
    if found is None:
        return False
    target = model_file(value)
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        target.symlink_to(found)
    except OSError:
        return False
    utils.info_print(f"Linked cached model {model_name(value)}.")
    return True


def is_available() -> bool:
    """Check whether the llama-server router is reachable.

    Returns True if the server responds to GET /health, False otherwise.
    Does not log on failure — callers decide how to handle unavailability.
    """
    try:
        req = _server_request("/health")
        with urllib.request.urlopen(req, timeout=_HEALTH_TIMEOUT):
            return True
    except (urllib.error.URLError, OSError, ValueError, http.client.HTTPException):
        return False


def list_models() -> list[dict[str, Any]]:
    """List usable GGUF models: the models dir plus Ollama's store.

    A filesystem scan, not a server call, so it answers even while the server
    is stopped. Returns dicts with keys: name (router id / stem), size_bytes.
    Ollama-installed models are offered under their ``name-tag`` stem;
    selecting one links its blob in via ``_materialize_external``. A dangling
    symlink (its target deleted, e.g. by ``ollama rm``) is swept here.
    ``source`` is ``ollama`` for those (link or not: Ollama owns the blob and
    the scan re-offers it after any delete), else ``local``.
    """
    models = []
    seen = set()
    ollama_root = _ollama_models_dir()
    directory = models_dir()
    if directory.is_dir():
        for path in sorted(directory.glob("*.gguf")):
            try:
                size = path.stat().st_size
            except OSError:
                if path.is_symlink():
                    path.unlink(missing_ok=True)
                continue
            source = "local"
            if path.is_symlink() and path.resolve().is_relative_to(
                ollama_root.resolve()
            ):
                source = "ollama"
            models.append({"name": path.stem, "size_bytes": size, "source": source})
            seen.add(path.stem)
    for record in _ollama_manifest_models():
        if record["stem"] not in seen:
            models.append(
                {
                    "name": record["stem"],
                    "size_bytes": record["size_bytes"],
                    "source": "ollama",
                }
            )
    return models


def is_ollama_model(value: str) -> bool:
    """True when *value* names a model Ollama's store provides."""
    stem = model_name(value)
    return any(r["stem"] == stem for r in _ollama_manifest_models())


def is_model_installed(
    model: str, installed: list[dict[str, Any]] | None = None
) -> bool:
    """Return True if *model*'s GGUF file exists in the models dir.

    Pass *installed* (the result of ``list_models()``) to skip the stat when
    the caller already holds the scan.
    """
    if not model:
        return False
    name = model_name(model)
    if installed is not None and any(m["name"] == name for m in installed):
        return True
    if model_file(model).is_file():
        return True
    # An ecosystem cache (llama.cpp, HF hub) may hold it; linking counts as installed.
    return _materialize_external(model)


def unload_model(model: str) -> bool:
    """Ask the router to evict *model*'s instance from memory now.

    Returns True if the request was accepted, False on any failure (including
    the model not being loaded — harmless for the delayed-unload caller).
    """
    body = {"model": model_name(model)}
    req = _server_request("/models/unload", body)
    try:
        with urllib.request.urlopen(req, timeout=_HEALTH_TIMEOUT) as resp:
            resp.read()  # drain
            return True
    except (urllib.error.URLError, OSError, ValueError, http.client.HTTPException):
        return False


def models_in_use() -> set[str]:
    """Router ids of the models with an open request, whoever sent it."""
    with _open_requests_lock:
        return set(_open_requests)


def unload_if_idle(model: str) -> bool:
    """:func:`unload_model` unless a request uses *model*; False when one does.

    A request that starts meanwhile waits, then loads the model again.
    """
    with _open_requests_lock:
        if model_name(model) in _open_requests:
            return False
        unload_model(model)
        return True


@contextmanager
def _open_request(model: str) -> Generator[None]:
    """Count a request on *model* for :func:`unload_if_idle`."""
    name = model_name(model)
    with _open_requests_lock:
        _open_requests[name] += 1
    try:
        yield
    finally:
        with _open_requests_lock:
            _open_requests[name] -= 1
            if not _open_requests[name]:
                del _open_requests[name]


def _is_connection_refused(exc: Exception) -> bool:
    """Check whether an exception indicates connection refused (server not running)."""
    if isinstance(exc, urllib.error.URLError) and isinstance(
        exc.reason, ConnectionRefusedError
    ):
        return True
    return isinstance(exc, ConnectionRefusedError)


def install_guidance_lines() -> list[str]:
    """Return actionable install guidance based on the current platform.

    Public because the guidance has to reach the browser as well as the
    terminal — ``/api/models`` ships it so the Transcripts and Overview pages
    can tell a user *how* to get llama.cpp instead of only that it is missing.
    Frozen builds bundle ``llama-server``, so this only ever shows on
    source-tree runs.
    """
    return utils.install_guidance_lines(
        brew_command="brew install llama.cpp",
        linux=["Linux: download a llama.cpp release and put llama-server on PATH"],
        windows=["Windows: winget install ggml.llamacpp"],
        download_url="https://github.com/ggml-org/llama.cpp/releases",
        verify_commands=["llama-server --version"],
    )


def resolve_server_bin() -> str | None:
    """The ``llama-server`` binary clipgen should run, or None when absent.

    PATH resolution only: frozen builds prepend their bundled ``bin/`` before
    anything calls ``shutil.which``, so the bundled copy is found the same way
    a brew install is.
    """
    return shutil.which("llama-server")


def is_installed() -> bool:
    """Return True when a ``llama-server`` binary is reachable on PATH.

    Deliberately distinct from ``is_available()``, which reports whether the
    *server* answers. The two states need opposite advice — "start it, then
    refresh" is useless to someone who never installed it — so every surface
    that gates on the runtime reads both rather than collapsing them into one
    flag.
    """
    return resolve_server_bin() is not None


def _base_host_port() -> tuple[str, str]:
    """Host and port parsed from ``config.LLM_BASE_URL``."""
    parsed = urllib.parse.urlparse(config.LLM_BASE_URL)
    return parsed.hostname or "127.0.0.1", str(parsed.port or 8790)


def _is_loopback(host: str) -> bool:
    """True when *host* can only mean this computer."""
    try:
        return ipaddress.ip_address(host).is_loopback
    except ValueError:
        return host == "localhost"


def _api_key(create: bool = False) -> str:
    """The key our router asks for, or "" when none was made yet.

    One random key per install, not per start: several clipgen processes can
    share one router, and a new key would lock the others out. *create* makes
    the file, readable by this user only.
    """
    path = start_settings.config_json_path(_API_KEY_FILE)
    try:
        key = path.read_text(encoding="ascii").strip()
    except (OSError, ValueError):
        key = ""
    if key or not create:
        return key
    with utils.file_lock(path):
        # Another process may have made it while we waited.
        key = _api_key()
        if key:
            return key
        key = secrets.token_urlsafe(32)
        path.unlink(missing_ok=True)
        fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
        with os.fdopen(fd, "w", encoding="ascii") as handle:
            handle.write(key)
    return key


def _server_request(
    path: str, body: dict[str, Any] | None = None
) -> urllib.request.Request:
    """A request to the AI server, carrying our key only to this computer."""
    headers = {}
    data = None
    if body is not None:
        data = json.dumps(body).encode("utf-8")
        headers["Content-Type"] = "application/json"
    if _is_loopback(_base_host_port()[0]):
        key = _api_key()
        if key:
            headers["Authorization"] = f"Bearer {key}"
    return urllib.request.Request(
        f"{config.LLM_BASE_URL}{path}", data=data, headers=headers
    )


def _terminate_server() -> None:
    """SIGTERM our router (at exit, or before a rescan restart)."""
    global _server_proc
    proc = _server_proc
    if proc is None or proc.poll() is not None:
        return
    proc.terminate()
    try:
        proc.wait(timeout=5)
    except subprocess.TimeoutExpired:
        proc.kill()
    _server_proc = None


atexit.register(_terminate_server)


def stop_server() -> None:
    """Stop the ``llama-server`` this process started, if any."""
    with _start_server_lock:
        _terminate_server()


def _router_models() -> list[dict[str, Any]] | None:
    """The running server's ``/models`` entries, or None when unreachable."""
    try:
        req = _server_request("/models")
        with urllib.request.urlopen(req, timeout=_HEALTH_TIMEOUT) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
    except (urllib.error.URLError, OSError, ValueError, http.client.HTTPException):
        return None
    data = payload.get("data") if isinstance(payload, dict) else None
    if not isinstance(data, list):
        return None
    return [m for m in data if isinstance(m, dict)]


def _router_model_ids() -> list[str] | None:
    """Model ids the running router can serve, or None when unreachable."""
    models = _router_models()
    return None if models is None else [str(m.get("id", "")) for m in models]


def _router_window(stem: str) -> int | None:
    """The live server's ``--ctx-size`` for *stem*; None when it sets none.

    A router lists each model's child args, loaded or not. A server that
    lists none is not one we can read, so it counts as the smallest window.
    """
    for model in _router_models() or []:
        status = model.get("status")
        args = status.get("args") if isinstance(status, dict) else None
        if not isinstance(args, list):
            return MIN_CONTEXT
        if model.get("id") != stem:
            continue
        for flag, value in itertools.pairwise(args):
            text = str(value)
            if flag in ("-c", "--ctx-size") and text.isdigit():
                # 0 means the model's own maximum, which is above any plan.
                return int(text) or None
        return None
    return None


def _ensure_registered(value: str) -> None:
    """Make sure the router's registry includes *value*'s model.

    The router scans ``--models-dir`` once at startup and has no rescan or
    dynamic-load API (verified empirically), so a GGUF that landed after the
    start — a fresh download, a just-linked external model — is invisible
    until restart. When the file exists but the id is missing and the router
    is clipgen's own child, restart it; a restart aborts any in-flight
    generation on another model (rare: first use of a new model during a
    concurrent run), which the stream-truncation guard reports as a failed
    run rather than committing partial text. An externally started server
    cannot be restarted from here — warn and let the request fail.
    """
    if not model_file(value).is_file():
        return
    ids = _router_model_ids()
    if ids is None:
        return
    # Only this model's own section counts: a restart aborts other threads' runs.
    stem = model_name(value)
    section = _preset_sections().get(stem)
    stale = _server_proc is not None and section != _started_sections.get(stem)
    if stem in ids and not stale:
        return
    if _server_proc is None:
        utils.warning_print("Restart llama-server to pick up new models.")
        return
    utils.info_print("Restarting AI server to pick up new models...")
    with _start_server_lock:
        _terminate_server()
    start_server()


def _fail(message: str, details: list[str] | None = None) -> str:
    """Warn about an AI failure and remember it for the caller.

    The warning used to be the only trace, which put every AI failure in the
    terminal and none of them in the app. *details* stays terminal-only — it is
    multi-line install guidance, not toast material.
    """
    _thread_state.last_error = message
    utils.warning_print(message, details=details)
    return message


def take_last_error() -> str:
    """Pop this thread's last generation failure (``""`` when there is none)."""
    message = getattr(_thread_state, "last_error", "")
    _thread_state.last_error = ""
    return message


# Router load refusals, kept across runs for the picker; Ollama-converted GGUFs
# are typical.
_FAILURES_FILE = "model_failures.json"


def load_failures() -> dict[str, str]:
    """Model name -> why the router last refused to load it."""
    data = start_settings.load_config_json(_FAILURES_FILE, default={})
    if not isinstance(data, dict):
        return {}
    return {str(k): str(v) for k, v in data.items()}


def _record_failure(model: str, reason: str) -> None:
    """Remember that *model* would not load, or forget it when *reason* is empty."""
    name = model_name(model)
    failures = load_failures()
    if reason:
        if failures.get(name) == reason:
            return
        failures[name] = reason
    elif name in failures:
        del failures[name]
    else:
        return
    if failures:
        start_settings.save_config_json(_FAILURES_FILE, failures)
    else:
        start_settings.remove_config_json(_FAILURES_FILE)


def _http_error_detail(exc: urllib.error.HTTPError) -> str:
    """The router's own message for a failed request, else the HTTP reason.

    llama-server answers an unloadable model with 500 and a JSON body naming
    it ("model name=X failed to load"); ``exc.reason`` alone is the useless
    "Internal Server Error". Ollama-sourced GGUFs land here regularly — the
    fork writes metadata upstream llama.cpp rejects, and the model only fails
    at load, never at discovery.
    """
    try:
        payload = json.loads(exc.read().decode("utf-8", "replace"))
    except (OSError, ValueError, AttributeError):
        return str(exc.reason)
    error = payload.get("error") if isinstance(payload, dict) else None
    if isinstance(error, dict) and error.get("message"):
        return str(error["message"])
    if isinstance(error, str) and error:
        return error
    return str(exc.reason)


def ensure_server() -> bool:
    """Return True if the AI server answers, starting it first if it does not.

    ``start_server()`` is idempotent and lock-serialized; this names the intent
    at the call sites that only need the server up, not started specifically.
    """
    if utils.ai_blocked():
        _fail(utils.ai_off_message())
        return False
    return is_available() or start_server()


def start_server() -> bool:
    """Start ``llama-server`` in router mode and wait for it to answer.

    Serialized via ``_start_server_lock`` so concurrent connection-refused
    retries don't both spawn a server process — the first one to acquire the
    lock spawns it, the rest see the already-running server when they re-poll.

    Returns True if the server is responding after startup, False otherwise.
    """
    global _server_proc, _started_sections
    if utils.ai_blocked():
        _fail(utils.ai_off_message())
        return False
    binary = resolve_server_bin()
    if binary is None:
        _fail("llama-server is not installed.", install_guidance_lines())
        return False

    with _start_server_lock:
        # Another thread may have already started the server while we waited.
        if is_available():
            return True
        # A prior start that timed out can leave a live child on the port.
        if _server_proc is not None:
            _terminate_server()

        directory = models_dir()
        try:
            directory.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            _fail(f"Could not create the models dir: {exc}")
            return False

        host, port = _base_host_port()
        if not _is_loopback(host):
            _fail("The LLM server URL is not on this computer.")
            return False
        try:
            key = _api_key(create=True)
        except OSError as exc:
            _fail(f"Could not save the AI server key: {exc}")
            return False
        command = [
            binary,
            "--models-dir",
            str(directory),
            "--host",
            host,
            "--port",
            port,
            "--no-webui",
            # Same-origin only: other sites and local pages get a 403.
            "--cors-origins",
            "localhost",
            "--models-max",
            _MODELS_MAX,
            # Tool calls are parsed by the model's own Jinja chat template.
            "--jinja",
        ]
        sections = _preset_sections()
        presets = _preset_text(sections)
        preset_path = start_settings.config_json_path(_PRESETS_FILE)
        try:
            preset_path.write_text(presets, encoding="utf-8")
        except OSError as exc:
            # Text-only at the smallest window beats no AI server at all.
            utils.warning_print(f"Vision and long context are off: {exc}")
            command += ["--ctx-size", str(MIN_CONTEXT)]
        else:
            command += ["--models-preset", str(preset_path)]
        # Kept even after a failed write, so the staleness check cannot loop restarts.
        _started_sections = sections
        log_path = start_settings.config_json_path(_SERVER_LOG)
        utils.info_print("Starting AI server...")
        utils.verbose_print(f"AI server command: {' '.join(command)}")
        utils.verbose_print(f"AI server log: {log_path}")
        started_at = time.monotonic()
        try:
            with open(log_path, "wb") as log:
                proc = subprocess.Popen(
                    command,
                    stdin=subprocess.DEVNULL,
                    stdout=log,
                    stderr=subprocess.STDOUT,
                    # Not a flag: the process list shows those. Model children inherit it.
                    env={**os.environ, "LLAMA_API_KEY": key},
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
        except OSError as exc:
            _fail(f"Failed to start AI server: {exc}")
            return False

        _server_proc = proc

        deadline = started_at + _START_TIMEOUT
        while True:
            if is_available():
                utils.info_print("AI server started.")
                utils.verbose_print(
                    f"AI server answered after {time.monotonic() - started_at:.1f}s"
                )
                return True
            # An instantly dying router (port held, broken install) must not burn
            # the whole timeout.
            code = proc.poll()
            if code is not None:
                _server_proc = None
                _fail(
                    f"AI server exited immediately (code {code}).",
                    _server_log_tail(log_path),
                )
                return False
            # Checked after a poll, so a stalled thread still gets one last look.
            if time.monotonic() >= deadline:
                break
            time.sleep(_START_POLL_INTERVAL)

        _terminate_server()
        _fail("AI server did not start within timeout.", _server_log_tail(log_path))
        return False


def _server_log_tail(path: Path) -> list[str]:
    """Last lines of llama-server's log plus its path, for the terminal warning."""
    try:
        lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    except OSError:
        lines = []
    tail = [line for line in lines if line.strip()][-_SERVER_LOG_TAIL:]
    if not tail:
        tail = ["llama-server printed nothing."]
    return [*tail, f"Full log: {path}"]


def _shutdown_response_socket(resp: Any) -> None:
    """Force-close the underlying socket of a urllib HTTPResponse.

    Plain ``resp.close()`` does NOT unblock a ``readline()`` blocked on a
    socket from another thread. We have to reach down to the raw socket and
    shut it down so the kernel returns from the syscall on the worker thread.

    We deliberately do not call ``resp.close()`` here — that mutates
    ``resp.fp`` and races with the worker's blocked read, which can surface
    as ``AttributeError`` when the read wakes up. The worker's ``finally``
    block will close the response after the loop returns.
    """
    try:
        sock = resp.fp.raw._sock  # type: ignore[attr-defined]
    except AttributeError:
        sock = None
    if sock is not None:
        try:
            sock.shutdown(socket.SHUT_RDWR)
        except OSError:
            pass


def _delta_piece(
    chunk: dict[str, Any], tool_calls: list[dict[str, Any]] | None = None
) -> tuple[str, bool]:
    """Extract (content piece, finish seen) from one SSE chat chunk.

    Tool-call fragments are folded into *tool_calls* by their ``index``: the
    first fragment carries ``id`` and the function name, later ones append to
    the ``arguments`` string.
    """
    choices = chunk.get("choices")
    if not isinstance(choices, list) or not choices:
        return "", False
    choice = choices[0]
    if not isinstance(choice, dict):
        return "", False
    delta = choice.get("delta")
    if not isinstance(delta, dict):
        return "", choice.get("finish_reason") is not None
    fragments = delta.get("tool_calls")
    if tool_calls is not None and isinstance(fragments, list):
        for fragment in fragments:
            if not isinstance(fragment, dict):
                continue
            index = fragment.get("index")
            index = index if isinstance(index, int) and index >= 0 else len(tool_calls)
            while len(tool_calls) <= index:
                tool_calls.append({"id": "", "name": "", "arguments": ""})
            call = tool_calls[index]
            function = fragment.get("function")
            function = function if isinstance(function, dict) else {}
            call["id"] = call["id"] or str(fragment.get("id") or "")
            call["name"] = call["name"] or str(function.get("name") or "")
            call["arguments"] += str(function.get("arguments") or "")
    return delta.get("content") or "", choice.get("finish_reason") is not None


def _deadline_seconds(model: str) -> int:
    """Total time a request may take: a base, plus reading a full window.

    A 16k prompt on CPU alone can take 15 minutes before the first token.
    """
    per_token = _DEADLINE_PER_TOKEN_GPU
    if hardware.profile().get("gpu") == "none":
        per_token = _DEADLINE_PER_TOKEN_CPU
    return round(_GENERATE_DEADLINE + planned_context(model) * per_token)


@profiling.timed("llm.generate")
def _do_generate(
    body: dict[str, Any],
    cancel_event: threading.Event | None = None,
    on_token: Callable[[str], None] | None = None,
    tool_calls: list[dict[str, Any]] | None = None,
) -> str | None:
    """Execute a single streaming /v1/chat/completions request.

    With *tool_calls* (a list to fill), the model's tool calls are collected
    as ``{id, name, arguments}`` with ``arguments`` still a JSON string, and a
    turn that only calls tools returns ``""`` instead of failing as empty.

    Reads the SSE stream line-by-line, accumulating ``delta.content`` pieces
    until a chunk carries ``finish_reason`` (the completion marker — an EOF
    without one means the stream was truncated, e.g. by a mid-flight unload,
    and the partial text is discarded). When *cancel_event* is set, a watcher
    thread shuts down the underlying socket so the blocked readline()
    unblocks and the function returns ``None`` promptly — freeing the server
    for another run.

    When *on_token* is provided it is called with each content piece as it
    streams in, letting callers surface partial text live. A raising callback
    is swallowed so it can never break the read loop; the accumulated return
    value is unchanged.
    """
    req = _server_request("/v1/chat/completions", body)
    parts: list[str] = []
    if tool_calls is not None:
        # A retried request starts over; drop the failed attempt's fragments.
        del tool_calls[:]
    done_event = threading.Event()
    watcher: threading.Thread | None = None
    limit = _deadline_seconds(str(body.get("model") or ""))
    deadline = time.monotonic() + limit
    deadline_exceeded = False
    saw_finish = False
    recorded_failure = False
    resp: Any = None
    try:
        resp = urllib.request.urlopen(req, timeout=_GENERATE_TIMEOUT)
        if cancel_event is not None:

            def _watch() -> None:
                while not done_event.is_set():
                    if cancel_event.wait(timeout=_CANCEL_WATCHER_POLL):
                        _shutdown_response_socket(resp)
                        return

            watcher = threading.Thread(
                target=_watch, daemon=True, name="llm-cancel-watcher"
            )
            watcher.start()

        if cancel_event is not None and cancel_event.is_set():
            return None
        while True:
            if time.monotonic() >= deadline:
                deadline_exceeded = True
                _shutdown_response_socket(resp)
                break
            try:
                line = resp.readline()
            except (OSError, ValueError, AttributeError, http.client.HTTPException):
                # The watcher or the deadline closed the socket; Python 3.13+ may
                # raise AttributeError here.
                break
            if not line:
                break
            if cancel_event is not None and cancel_event.is_set():
                break
            if time.monotonic() >= deadline:
                deadline_exceeded = True
                _shutdown_response_socket(resp)
                break
            payload = line.strip()
            if not payload.startswith(b"data:"):
                continue  # skip SSE comments / blank keep-alives
            payload = payload[5:].strip()
            if payload == b"[DONE]":
                break
            try:
                chunk = json.loads(payload.decode("utf-8"))
            except (json.JSONDecodeError, UnicodeDecodeError):
                continue  # skip malformed lines, keep reading
            if not isinstance(chunk, dict):
                continue
            error = chunk.get("error")
            if error:
                _fail(f"AI generate failed: {error}")
                recorded_failure = True
                break
            piece, finished = _delta_piece(chunk, tool_calls)
            if piece:
                parts.append(piece)
                if on_token is not None:
                    try:
                        on_token(piece)
                    except Exception as exc:
                        utils.verbose_print(f"LLM on_token callback failed: {exc}")
            if finished:
                saw_finish = True
    finally:
        done_event.set()
        if resp is not None:
            try:
                resp.close()
            except OSError:
                pass  # already-dead socket; nothing to recover
        if watcher is not None:
            watcher.join(timeout=0.5)
        if deadline_exceeded:
            _fail(
                f"AI generate exceeded {limit}s deadline "
                f"(model: {body.get('model')}); aborting."
            )
            recorded_failure = True

    if cancel_event is not None and cancel_event.is_set():
        return None
    if recorded_failure:
        return None
    if not saw_finish:
        # EOF without finish_reason: the text is a truncated prefix, not a finished
        # result.
        _fail(f"AI stream ended before completion (model: {body.get('model')})")
        return None
    text = "".join(parts).strip()
    if not text and not tool_calls:
        _fail(f"AI returned empty response (model: {body.get('model')})")
        return None
    return text


def _generate_with_load_retry(
    body: dict[str, Any],
    cancel_event: threading.Event | None,
    on_token: Callable[[str], None] | None,
    tool_calls: list[dict[str, Any]] | None = None,
) -> str | None:
    """Run ``_do_generate``, absorbing 503s while the model instance loads."""
    retry_deadline = time.monotonic() + _LOAD_RETRY_WINDOW
    while True:
        try:
            return _do_generate(
                body,
                cancel_event=cancel_event,
                on_token=on_token,
                tool_calls=tool_calls,
            )
        except urllib.error.HTTPError as exc:
            if exc.code != 503 or time.monotonic() >= retry_deadline:
                raise
            if cancel_event is not None and cancel_event.is_set():
                return None
            time.sleep(_LOAD_RETRY_INTERVAL)


def _generate_attempt(
    body: dict[str, Any],
    resolved_model: str,
    cancel_event: threading.Event | None,
    on_token: Callable[[str], None] | None,
    *,
    retried: bool = False,
    tool_calls: list[dict[str, Any]] | None = None,
) -> str | None:
    """One generate try; a first-try connection refusal propagates."""
    suffix = " after retry" if retried else ""
    try:
        text = _generate_with_load_retry(body, cancel_event, on_token, tool_calls)
        # Only success clears; None means _do_generate already recorded the reason.
        if text is not None:
            _record_failure(resolved_model, "")  # it works now; forget any mark
            # A load retry can fail then succeed; drop that first reason.
            take_last_error()
        return text
    except urllib.error.HTTPError as exc:
        detail = _http_error_detail(exc)
        # llama.cpp's wording for an unreadable model; other failures must not brand it.
        if "failed to load" in detail.lower():
            _record_failure(resolved_model, detail)
        _fail(f"AI generate failed{suffix}: {detail}")
        return None
    except (urllib.error.URLError, OSError, http.client.HTTPException) as exc:
        if cancel_event is not None and cancel_event.is_set():
            return None
        if retried:
            _fail(f"AI generate failed after retry: {exc}")
            return None
        if _is_connection_refused(exc):
            raise
        _fail(f"AI generate failed (connection): {exc}")
        return None
    except (json.JSONDecodeError, KeyError, ValueError) as exc:
        if cancel_event is not None and cancel_event.is_set():
            return None
        _fail(f"AI generate failed (response): {exc}")
        return None


def generate(
    prompt: str,
    *,
    model: str | None = None,
    system: str | None = None,
    cancel_event: threading.Event | None = None,
    on_token: Callable[[str], None] | None = None,
) -> str | None:
    """Send a prompt to the local LLM and return the generated text.

    Uses ``/v1/chat/completions`` — never the raw ``/completion`` endpoint —
    so the model's own chat template from the GGUF metadata is applied; raw
    completion would feed an instruct model untemplated text and silently
    degrade output quality. On connection refused, automatically attempts to
    start the server and retries the request once.

    Args:
        prompt: The user prompt to send.
        model: Model value (HF ref or stem). Defaults to config.LLM_SUMMARY_MODEL.
        system: Optional system prompt.
        cancel_event: Optional event used to abort the in-flight request. When
            set, the underlying HTTP response is closed and ``None`` is
            returned promptly so the model is freed for another run.
        on_token: Optional callback invoked with each streamed content piece,
            for surfacing partial text live. Errors from it are swallowed.

    Returns the generated text string, or None on any failure or cancellation.
    """
    messages: list[dict[str, Any]] = []
    if system:
        messages.append({"role": "system", "content": system})
    messages.append({"role": "user", "content": prompt})
    return _request(messages, model, cancel_event, on_token)


def chat(
    messages: list[dict[str, Any]],
    *,
    tools: list[dict[str, Any]] | None = None,
    model: str | None = None,
    cancel_event: threading.Event | None = None,
    on_token: Callable[[str], None] | None = None,
    must_call: bool = False,
) -> dict[str, Any] | None:
    """One model turn over a full conversation, with optional tool calling.

    *messages* and *tools* are passed through in the OpenAI chat shape
    (``{"type": "function", "function": {name, description, parameters}}``).
    Returns ``{"content", "tool_calls"}``; each call is ``{id, name,
    arguments}`` with ``arguments`` parsed to a dict, or ``None`` when the
    model wrote JSON that does not parse to an object. *must_call* rules out a
    prose answer. ``None`` on failure or
    cancellation, exactly like :func:`generate`.
    """
    collected: list[dict[str, Any]] = []
    text = _request(
        messages, model, cancel_event, on_token, tools, collected, must_call
    )
    if text is None:
        return None
    for call in collected:
        try:
            parsed = json.loads(call["arguments"] or "{}")
        except ValueError:
            parsed = None
        call["arguments"] = parsed if isinstance(parsed, dict) else None
    return {"content": text, "tool_calls": collected}


def _request(
    messages: list[dict[str, Any]],
    model: str | None,
    cancel_event: threading.Event | None,
    on_token: Callable[[str], None] | None,
    tools: list[dict[str, Any]] | None = None,
    tool_calls: list[dict[str, Any]] | None = None,
    must_call: bool = False,
) -> str | None:
    """The request behind :func:`generate` and :func:`chat`.

    Resolves and registers the model, sends the conversation, and on a
    refused connection starts the server and retries once.
    """
    if utils.ai_blocked():
        _fail(utils.ai_off_message())
        return None
    resolved_model = model or config.LLM_SUMMARY_MODEL
    if not model_file(resolved_model).is_file():
        _materialize_external(resolved_model)
    _ensure_registered(resolved_model)
    body: dict[str, Any] = {
        "model": model_name(resolved_model),
        "messages": messages,
        "stream": True,
        # Honored by think-toggle templates (Qwen); _strip_think() upstream is the
        # backstop.
        "chat_template_kwargs": {"enable_thinking": False},
        # Progress chunks during a long prompt read keep the socket timeout away.
        "return_progress": True,
    }
    if tools:
        body["tools"] = tools
        if must_call:
            # Constrains the reply only; the prompt, and its cache, stay the same.
            body["tool_choice"] = "required"

    # Whatever an earlier call on this thread left is not this call's reason.
    take_last_error()

    with _open_request(resolved_model):
        try:
            return _generate_attempt(
                body, resolved_model, cancel_event, on_token, tool_calls=tool_calls
            )
        except (urllib.error.URLError, OSError, http.client.HTTPException):
            # Connection refused: start the server and retry once.
            if not start_server():
                # start_server records specific reasons; this covers a silent False.
                if not getattr(_thread_state, "last_error", ""):
                    _fail("The AI server is not running and would not start.")
                return None
            return _generate_attempt(
                body,
                resolved_model,
                cancel_event,
                on_token,
                retried=True,
                tool_calls=tool_calls,
            )


def _split_hf_ref(ref: str) -> tuple[str, str]:
    """Split ``user/repo[:QUANT]`` into (repo, quant). Quant defaults to Q4_K_M."""
    if ":" in ref:
        repo, quant = ref.rsplit(":", 1)
        return repo, quant or "Q4_K_M"
    return ref, "Q4_K_M"


def _resolve_hf_file(ref: str, filename: str = "") -> dict[str, Any] | None:
    """Find the single GGUF file for *ref* in its Hugging Face repo.

    Lists the repo tree and matches the requested quant against GGUF
    filenames (case-insensitive), or *filename* exactly when given (a
    projector). Returns ``{path, size, sha256}`` (sha256
    may be empty when the API omits the LFS oid), or None with a warning on
    any failure — repo missing, gated (HTTP 401/403), quant absent, or the
    match being a sharded multi-file model, which clipgen does not support.
    """
    repo, quant = _split_hf_ref(ref)
    url = f"https://huggingface.co/api/models/{repo}/tree/main?recursive=true"
    req = urllib.request.Request(url, headers={"User-Agent": "clipgen"})
    try:
        with urllib.request.urlopen(req, timeout=_HF_API_TIMEOUT) as resp:
            tree = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        if exc.code in (401, 403):
            utils.warning_print(f"Model repo {repo} is gated (HTTP {exc.code}).")
        elif exc.code == 404:
            utils.warning_print(f"Model repo {repo} not found.")
        else:
            utils.warning_print(f"Model lookup failed (HTTP {exc.code}): {repo}")
        return None
    except (
        urllib.error.URLError,
        OSError,
        ValueError,
        http.client.HTTPException,
    ) as exc:
        utils.warning_print(f"Model lookup failed: {exc}")
        return None

    if not isinstance(tree, list):
        utils.warning_print(f"Unexpected model listing for {repo}.")
        return None
    matches = [
        entry
        for entry in tree
        if isinstance(entry, dict)
        and (
            entry.get("path", "") == filename
            if filename
            else entry.get("path", "").lower().endswith(".gguf")
            and _quant_in_name(Path(entry.get("path", "")).stem, quant)
        )
    ]
    if not matches:
        utils.warning_print(f"No {filename or quant + ' GGUF'} found in {repo}.")
        return None
    if len(matches) > 1 or "-of-" in matches[0].get("path", "").lower():
        utils.warning_print(f"{repo}:{quant} is sharded; not supported.")
        return None
    entry = matches[0]
    lfs = entry.get("lfs") or {}
    return {
        "path": entry.get("path", ""),
        "size": int(entry.get("size") or lfs.get("size") or 0),
        "sha256": str(lfs.get("oid") or ""),
    }


def download_model(
    ref: str,
    on_progress: Callable[[dict[str, Any]], None] | None = None,
) -> bool:
    """Download the GGUF for a Hugging Face ref into the models dir.

    Consent lives with the caller — this is only ever reached after the user
    confirms the download dialog. Streams to a temp file beside the target,
    verifying the SHA256 from the repo's LFS metadata incrementally (size-only
    when the API omits it), then renames into place under ``model_file(ref)``.
    Progress dicts are shaped like the transcribe-model download chunks
    (``status``/``completed``/``total``). Never raises; returns False on any
    failure. Idempotent: an already-downloaded model returns True immediately.
    """
    if utils.ai_blocked():
        _fail(utils.ai_off_message())
        return False
    ref = (ref or "").strip()
    if not ref:
        return False
    if "/" not in ref:
        utils.warning_print(f"Not a downloadable model ref: {ref}")
        return False
    target = model_file(ref)
    if target.is_file():
        return True
    if _materialize_external(ref):
        return True

    resolved = _resolve_hf_file(ref)
    if resolved is None:
        return False
    repo, _ = _split_hf_ref(ref)
    url = (
        f"https://huggingface.co/{repo}/resolve/main/"
        f"{urllib.parse.quote(resolved['path'])}"
    )

    if not stream_download(
        url,
        target,
        sha256=resolved["sha256"],
        size=resolved["size"],
        on_progress=on_progress,
    ):
        return False
    utils.info_print(f"Downloaded model {ref}.")
    return True


def download_projector(
    ref: str,
    on_progress: Callable[[dict[str, Any]], None] | None = None,
) -> bool:
    """Download a catalog model's vision projector into the projectors dir.

    Opt-in like :func:`download_model`: reached only from the Models page.
    Never raises; False on any failure or for a model the catalog gives no
    projector. The router picks it up on the next request.
    """
    if utils.ai_blocked():
        _fail(utils.ai_off_message())
        return False
    entry = _catalog_entry(ref)
    if not entry or not entry.get("projector"):
        utils.warning_print(f"No vision download for {ref}.")
        return False
    target = projector_file(entry["name"])
    if target.is_file():
        return True
    resolved = _resolve_hf_file(entry["name"], entry["projector"])
    if resolved is None:
        return False
    repo, _ = _split_hf_ref(entry["name"])
    url = (
        f"https://huggingface.co/{repo}/resolve/main/"
        f"{urllib.parse.quote(resolved['path'])}"
    )
    if not stream_download(
        url,
        target,
        sha256=resolved["sha256"],
        size=resolved["size"],
        on_progress=on_progress,
    ):
        return False
    utils.info_print(f"Downloaded vision for {entry['label']}.")
    return True


def stream_download(
    url: str,
    target: Path,
    *,
    sha256: str,
    size: int,
    on_progress: Callable[[dict[str, Any]], None] | None = None,
) -> bool:
    """Stream *url* into *target* through a ``.part`` file beside it.

    Verifies *sha256* incrementally (size-only when it is empty), then renames
    into place. Progress dicts carry ``status``/``completed``/``total``. Never
    raises; returns False on any failure and leaves no partial file behind.
    Shared by the GGUF downloader and ``redact.download``.
    """
    directory = target.parent
    try:
        directory.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        utils.warning_print(f"Model download failed (create dir): {exc}")
        return False
    _sweep_stale_downloads(directory)

    download_path: Path | None = None
    digest = hashlib.sha256()
    received = 0
    request = urllib.request.Request(url, headers={"User-Agent": "clipgen"})
    deadline = time.monotonic() + _DOWNLOAD_DEADLINE
    try:
        with tempfile.NamedTemporaryFile(
            dir=directory, suffix=".part", delete=False
        ) as tmp:
            download_path = Path(tmp.name)
        with (
            urllib.request.urlopen(request, timeout=_DOWNLOAD_TIMEOUT) as response,
            download_path.open("wb") as out,
        ):
            total = int(response.headers.get("Content-Length") or size)
            while chunk := response.read(_DOWNLOAD_CHUNK):
                # Both callers are AI downloads; a switch flip aborts mid-file.
                if utils.ai_blocked():
                    raise OSError(utils.ai_off_message())
                if time.monotonic() > deadline:
                    raise TimeoutError(
                        f"download exceeded the {_DOWNLOAD_DEADLINE}s deadline "
                        f"after {received} of {total} bytes"
                    )
                digest.update(chunk)
                out.write(chunk)
                received += len(chunk)
                if on_progress is not None:
                    on_progress(
                        {
                            "status": "downloading model",
                            "completed": received,
                            "total": total,
                        }
                    )
    except (urllib.error.URLError, OSError, ValueError) as exc:
        utils.warning_print(f"Model download failed: {exc}")
        if download_path is not None:
            download_path.unlink(missing_ok=True)
        return False

    if sha256 and digest.hexdigest() != sha256:
        utils.warning_print(f"Model download corrupt (SHA256 mismatch): {target.name}")
        download_path.unlink(missing_ok=True)
        return False
    if not sha256 and size and received != size:
        utils.warning_print(f"Model download incomplete: {target.name}")
        download_path.unlink(missing_ok=True)
        return False

    try:
        download_path.replace(target)
    except OSError as exc:
        utils.warning_print(f"Model download failed (rename): {exc}")
        download_path.unlink(missing_ok=True)
        return False
    return True


# Directories already swept this process; the lock spans the sweep itself.
_swept_dirs: set[Path] = set()
_swept_dirs_lock = threading.Lock()


def _sweep_stale_downloads(directory: Path) -> None:
    """Remove partial ``.part`` temp files left by an interrupted download.

    The download runs on a daemon thread, which is killed at interpreter
    shutdown *without* unwinding, so quitting clipgen mid-download leaves the
    partial file behind — at ~6 GB per model that adds up fast. Best-effort
    by design; a sweep failure must not block the download that follows.
    Runs once per directory per process: a later sweep would delete the
    ``.part`` file of a download still in flight.
    """
    with _swept_dirs_lock:
        if directory in _swept_dirs:
            return
        _swept_dirs.add(directory)
        for stale in directory.glob("tmp*.part"):
            try:
                if stale.is_file():
                    stale.unlink()
            except OSError:
                pass
