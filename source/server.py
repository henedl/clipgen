"""Combined Flask server for every clipgen web tool.

Entry point: start_combined_server(worksheet, port, default_page) registers the
Studio, Screenspace, Transcripts, Workflows, Composer, and Overview blueprints on
one app at config.SERVER_PORT (8089).
Module-level state: _worksheet, _sheet_context, _generated_artifacts, _generated_reels
(initialized by _init_studio_state()).

Studio API endpoints (studio_bp, mounted under /studio/):
  Media  GET  /api/thumbnail/<p>/<t>   – JPEG thumbnail frame from participant video
         GET  /api/sprite/<p>          – hover-scrubber sprite sheet for a clip
         GET  /api/clip-audio/<p>      – hover-scrubber audio snippet for a clip
  Sheet  GET  /api/sheet               – spreadsheet grid data (rows, participants, timestamps)
         POST /api/sheet/refresh       – re-fetch spreadsheet data from source (Google/Excel)
         GET  /api/sheet/baseline      – per-participant baseline timestamps for convergence
         GET  /api/mindnode            – active MindNode document for the intake tab
  Build  POST /api/generate            – generate clip/screen/gif artifacts for cells
         POST /api/generate/cancel     – cancel an in-progress clip generation
         POST /api/generate-intake     – generate artifacts from an intake/screenspace manifest
         POST /api/generate-intake/cancel – cancel an in-progress intake generation
         POST /api/highlights-preview  – preview highlights reel selection without generating
         POST /api/reel                – build a reel from specified cells
         POST /api/reel-direct         – build a reel from explicit clip paths
         POST /api/reel/cancel         – cancel an in-progress reel build
         GET  /api/job-status          – poll the status of a background build job
  Export POST /api/viewer              – generate timeline viewer from session artifacts
         POST /api/open-viewer         – open an already-generated viewer HTML
         POST /api/reveal-artifact     – show an artifact in the OS file browser
         POST /api/timeline-viewer     – batch-export all clips and generate timeline viewer
         POST /api/timeline-viewer/cancel – cancel a batch timeline-viewer export
         POST /api/gallery             – generate gallery from a video file
         POST /api/gallery/cancel      – cancel a gallery build
  State  GET  /api/manifest            – read the cumulative artifact manifest
         POST /api/manifest/dismiss    – set or clear the dismissed flag on a cell's artifacts
         GET/POST /api/stashes         – reel stash CRUD
         GET/POST /api/artifact-stashes – artifact stash CRUD
  Config GET/PUT /api/settings         – read or update config settings

Combined app-level routes (registered by start_combined_server, not under /studio/):
  GET/PUT /api/settings         – settings, re-mounted for every page
  GET  /api/titlecards          – list title/end card background options
  GET  /api/titlecards/default/<kind> – default title/end card image
  GET/DELETE /api/titlecards/image/<path:name> – fetch or remove an uploaded card
  POST /api/titlecards/upload   – upload a title/end card background
  GET  /                        – Start overlay / active-tool landing page
  GET  /api/status              – sheet, directories, and version for every page
  GET  /api/export/status, POST /api/export – analysis-ready JSON/CSV export
  GET/POST /api/dirs            – input/output directory picker
  GET  /api/spreadsheets/excel|google – spreadsheet discovery
  POST /api/spreadsheets/google/auth, /api/spreadsheets/open – Google auth + open
"""

import concurrent.futures
import copy
import functools
import hashlib
import json
import os
import queue
import re
import shlex
import signal
import socket
import socketserver
import subprocess
import sys
import threading
import time
import traceback
import uuid
import webbrowser
from collections import Counter
from collections.abc import Generator, Iterator
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from collections.abc import Callable

from flask import (
    Blueprint,
    Flask,
    Response,
    g,
    redirect,
    request,
    send_file,
    send_from_directory,
)
from flask.json.provider import DefaultJSONProvider
from werkzeug.exceptions import HTTPException
from werkzeug.serving import (
    ThreadedWSGIServer,
    WSGIRequestHandler,
)

import collab
import collab_comments
import config
import files
import spreadsheet
import pipeline
import profiling
import redact
import start_settings
import titlecards
import manifest
import native_dialogs
import server_utils
import utils
import video
import viewer
from server_utils import (
    ApiError,
    refused,
    MediaCache,
    clip_media_response,
    err,
    find_by_id,
    json_endpoint,
    mtime_or_zero,
    ndjson_response,
    ok,
    parse_number_arg,
    remove_by_id,
    require_json_body,
)
from datetime import UTC, datetime

FlaskResponse = Response | tuple[Response, int]
_SERVER_POLL_INTERVAL = 0.5

# ---- Module-level state (set once by _init_studio_state) ----

_worksheet: Any = None
_sheet_context: spreadsheet.SheetContext | None = None
_sheet_payload_cache: tuple[Any, dict[str, Any]] | None = None
_sheet_payload_cache_lock = threading.Lock()
# Poll cursor for /api/sheet: bumps with every context swap, never repeats across restarts.
_sheet_version = 0
# Drive listing cache: one picker flow reads it three times. Cleared on re-auth.
_google_sheet_list_cache: tuple[float, list[dict[str, str]]] | None = None
_google_sheet_list_lock = threading.Lock()
_GOOGLE_SHEET_LIST_TTL_SEC = 300.0
# Read by /api/status to pre-select the Start overlay tab. None for CLI-loaded sheets.
_active_sheet_meta: dict[str, str] | None = None
# Independent source, not cleared by sheet swaps; read only by Studio's MindNode Intake tab.
_mindnode_doc: dict[str, Any] | None = None
_mindnode_lock = threading.Lock()
# Last descriptor given to record_project_session; the Start overlay's highlight
# compares against exactly this.
_active_project_source: dict[str, str] | None = None
_generated_artifacts: list[dict[str, Any]] = []
# Keyed (cellRow, cellCol, type); mutated under _generated_output_lock with _generated_artifacts.
_generated_artifacts_index: dict[tuple[int, int, str], list[dict[str, Any]]] = {}
_generated_reels: list[dict[str, Any]] = []
# JPEG bytes, tens of KB each; MediaCache single-flights concurrent misses.
_THUMBNAIL_CACHE_MAX = 256
# Card-scrubber assets. Audio segments are ~1 MB PCM WAV, so cap far lower.
_SPRITE_CACHE_MAX = 256
_AUDIO_CACHE_MAX = 32
# Shared cancel events; a concurrent second call gets 409 instead of clobbering them.
_reel_cancel_event = threading.Event()
_generate_cancel_event = threading.Event()
# Separate event: sheet and intake streams run concurrently, so Cancel posts to both.
_intake_cancel_event = threading.Event()
# Viewer builds run in the request thread; threaded Flask lets /cancel set these mid-build.
_timeline_viewer_cancel_event = threading.Event()
_gallery_cancel_event = threading.Event()
_busy_lock = threading.Lock()
# One cancel event per build, so a second concurrent build (another tab) is rejected.
_busy_slots: dict[str, bool] = {
    "generate": False,
    "reel": False,
    "timeline_viewer": False,
    "gallery": False,
}
# Who started the job in each slot, for the refusal another person sees.
_busy_users: dict[str, str] = {}
# Claim token per slot; a stale release must not drop a successor's claim.
_busy_owners: dict[str, str | None] = dict.fromkeys(_busy_slots)
# Intake runs alongside generate, so it has its own claim, not a busy slot.
_intake_active = 0
# Serializes stash load → mutate → save across concurrent CRUD requests.
_stash_lock = threading.Lock()
# Serializes mutations to in-memory generated lists and quiet manifest saves.
_generated_output_lock = threading.Lock()
# Stale record ids to drop from disk until a save succeeds; lock above guards it.
_manifest_removals: set[str] = set()
# Latest per-job progress for /api/job-status, so Studio can re-attach after navigating away.
_job_state_lock = threading.Lock()
# started_at is a wall-clock epoch so a reattach shows accurate elapsed time.
_reel_job_state: dict[str, Any] = {
    "total_clips": 0,
    "clips_done": 0,
    "concat_progress": 0.0,
    "phase": None,
    "endpoint": None,  # "reel" or "reel-direct"
    "started_at": None,
}
_generate_job_state: dict[str, Any] = {
    "total": 0,
    "done": 0,
    "started_at": None,
}
_intake_job_state: dict[str, Any] = {
    "total": 0,
    "done": 0,
    "started_at": None,
}


# Google Sheets picker auth state; populated lazily by /api/spreadsheets/google/auth.
@dataclass
class _GoogleAuthState:
    client: Any = None
    in_flight: bool = False
    error: str = ""
    # Google rejected the saved sign-in; the next Connect must replace it.
    expired: bool = False
    lock: threading.Lock = field(default_factory=threading.Lock)


_google_auth = _GoogleAuthState()

# Why a `-s` boot loaded no sheet; /api/status surfaces it until a sheet opens.
_startup_notice: dict[str, str] | None = None

# Config defaults before any settings file or CLI flag; deep-copied so dicts aren't aliased.
_settings_defaults: dict[str, Any] = {
    name: copy.deepcopy(config.CLI_PINNED.get(name, getattr(config, name)))
    for name in getattr(config, "STUDIO_SETTINGS", {})
}
# Saved values a CLI flag overrode this run; saves write these back, not the flag.
_pinned_saved: dict[str, Any] = {}
# Saved card uploads the open output folder lacks; saves keep them for their project.
_unresolved_cards: dict[str, str] = {}
# A saved "off" is already applied here; without this the next save drops it.
_settings_defaults.update(config.AI_SWITCH_DEFAULTS)

# Structural validation only; the action catalog lives in assets/web/hotkeys.js, unknown ids never dispatch.
_HOTKEY_ID_RE = re.compile(r"^[a-z][a-zA-Z0-9]*(\.[a-zA-Z0-9]+)+$")
_HOTKEY_COMBO_RE = re.compile(
    r"^((Mod|Ctrl|Alt|Shift)\+)*([\x21-\x7E]|[A-Za-z][A-Za-z0-9]+)$"
)
_HOTKEY_RESERVED_KEYS = ("Escape", "Tab")


def _coerce_hotkey_overrides(value: Any) -> dict[str, str] | None:
    """Validate and normalize a hotkey-overrides payload.

    Keys are dot-namespaced action ids; values are ``""`` (shortcut disabled)
    or whitespace-separated combo tokens like ``Mod+Shift+Z``. Escape and Tab
    are reserved for modal/focus semantics and rejected as final keys.
    Returns the cleaned dict, or None if the payload is structurally invalid.
    """
    if not isinstance(value, dict):
        return None
    cleaned: dict[str, str] = {}
    for raw_key, raw_combo in value.items():
        if not isinstance(raw_key, str) or not _HOTKEY_ID_RE.match(raw_key):
            return None
        if not isinstance(raw_combo, str):
            return None
        combo = raw_combo.strip()
        for token in combo.split():
            if not _HOTKEY_COMBO_RE.match(token):
                return None
            if token.split("+")[-1] in _HOTKEY_RESERVED_KEYS:
                return None
        cleaned[raw_key] = combo
    return cleaned


_thumbnail_cache = MediaCache(_THUMBNAIL_CACHE_MAX)
_sprite_cache = MediaCache(_SPRITE_CACHE_MAX)
_audio_cache = MediaCache(_AUDIO_CACHE_MAX)


def _try_claim_busy(slot: str) -> str | None:
    """Atomically reserve the single-job slot for *slot*.

    Valid slots: the ``_busy_slots`` keys. Returns the claim token on success
    (pass it to ``_release_busy`` when done) or None if another request is
    already holding the slot (or the slot name is unknown).
    """
    with _busy_lock:
        if slot not in _busy_slots or _busy_slots[slot]:
            return None
        _busy_slots[slot] = True
        token = uuid.uuid4().hex
        _busy_owners[slot] = token
        _busy_users[slot] = (collab.actor() or {}).get("name", "")
        return token


def _busy_message(slot: str, message: str) -> str:
    """*message*, naming the collaborator who holds *slot* when one does."""
    name = _busy_users.get(slot, "")
    return f"{message} (started by {name})" if name else message


def _positive_int(raw: Any) -> int | None:
    """Parse *raw* as an int; None unless it is positive."""
    try:
        val = int(raw)
    except (ValueError, TypeError):
        return None
    return val if val > 0 else None


def _parse_titlecard_request(
    data: dict[str, Any],
) -> tuple[bool | None, int | None]:
    """Parse optional titlecard fields from a Studio JSON request body."""
    enabled: bool | None = None
    if data.get("titlecards_enabled") is not None:
        enabled = bool(data["titlecards_enabled"])
    return enabled, _positive_int(data.get("titlecard_duration"))


def _index_artifact(a: dict[str, Any]) -> None:
    """Insert *a* into _generated_artifacts_index. Caller must hold the lock."""
    row = a.get("cellRow")
    col = a.get("cellCol")
    type_ = a.get("type")
    if row is None or col is None or type_ is None:
        return
    _generated_artifacts_index.setdefault((row, col, type_), []).append(a)


def _rebuild_artifact_index() -> None:
    """Clear and repopulate the index from _generated_artifacts. Caller holds lock."""
    _generated_artifacts_index.clear()
    for a in _generated_artifacts:
        _index_artifact(a)


def _extend_generated_artifacts(artifacts: list[dict[str, Any]]) -> None:
    """Upsert *artifacts* by id; a re-cut's old file is unlinked."""
    if not artifacts:
        return
    ids = {a.get("id") for a in artifacts if a.get("id")}
    with _generated_output_lock:
        superseded = [a for a in _generated_artifacts if a.get("id") in ids]
        collab.bump("clips")
        if superseded:
            _generated_artifacts[:] = [
                a for a in _generated_artifacts if a.get("id") not in ids
            ]
        _generated_artifacts.extend(artifacts)
        if superseded:
            _rebuild_artifact_index()
        else:
            for a in artifacts:
                _index_artifact(a)
    new_files = {a.get("file") for a in artifacts}
    _discard_artifact_files([a for a in superseded if a.get("file") not in new_files])


def _extend_generated_reels(reels: list[dict[str, Any]]) -> None:
    if not reels:
        return
    with _generated_output_lock:
        _generated_reels.extend(reels)
    collab.bump("clips")


def _release_busy(slot: str, token: str | None = None) -> None:
    """Release *slot* if *token* still owns it; ``None`` releases unconditionally."""
    with _busy_lock:
        if slot not in _busy_slots:
            return
        if token is not None and _busy_owners[slot] != token:
            return
        _busy_slots[slot] = False
        _busy_owners[slot] = None


def _reset_reel_job_state(endpoint: str) -> None:
    """Clear the reel progress snapshot at the start of a new build."""
    with _job_state_lock:
        _reel_job_state["total_clips"] = 0
        _reel_job_state["clips_done"] = 0
        _reel_job_state["concat_progress"] = 0.0
        _reel_job_state["phase"] = "starting"
        _reel_job_state["endpoint"] = endpoint
        _reel_job_state["started_at"] = time.time()


def _record_reel_event(event: dict[str, Any]) -> None:
    """Mirror a reel progress event into the snapshot so /api/job-status can
    report it. Called from the worker thread alongside event_queue.put."""
    phase = event.get("phase")
    with _job_state_lock:
        if phase:
            _reel_job_state["phase"] = phase
        if phase == "start":
            total = event.get("total_clips")
            if isinstance(total, int) and total >= 0:
                _reel_job_state["total_clips"] = total
                _reel_job_state["clips_done"] = 0
                _reel_job_state["concat_progress"] = 0.0
        elif phase == "clip_done":
            idx = event.get("clip_index")
            if isinstance(idx, int):
                _reel_job_state["clips_done"] = max(
                    _reel_job_state["clips_done"], idx + 1
                )
        elif phase == "concat":
            prog = event.get("progress")
            if isinstance(prog, (int, float)):
                _reel_job_state["concat_progress"] = float(prog)
        elif phase == "done":
            _reel_job_state["concat_progress"] = 1.0


def _reset_job_state(state: dict[str, Any], total: int) -> None:
    """Start a generate or intake progress snapshot; *total* counts artifacts."""
    with _job_state_lock:
        state["total"] = max(0, int(total))
        state["done"] = 0
        state["started_at"] = time.time()


def _bump_job_done(state: dict[str, Any], n: int = 1) -> None:
    """Advance a job's 'done' counter; generate passes a cell's segment count."""
    with _job_state_lock:
        state["done"] += n


def _mark_intake_active(active: bool) -> None:
    """Increment/decrement the in-flight intake-stream counter."""
    global _intake_active
    with _busy_lock:
        _intake_active += 1 if active else -1


def _generation_busy() -> bool:
    """Return True while any clip, reel, timeline-viewer, gallery, or intake
    generation is in flight.

    Consulted before a sheet swap so generated lists/manifest are not rebound
    under an active build (e.g. a timeline-viewer build would otherwise append
    old-sheet artifacts into the new sheet's freshly-rebound list/manifest).
    """
    with _busy_lock:
        return any(_busy_slots.values()) or _intake_active > 0


_TOOL_BUSY_MESSAGE = (
    "Wait for scans, transcripts, workflows and investigations to finish."
)


def _tool_work_busy() -> bool:
    """True while scans, transcript work, workflow runs or an investigation are live."""
    import agent_loop
    import screenspace_server
    import transcripts_server
    import workflows_server

    return (
        screenspace_server.scan_active()
        or transcripts_server.work_active()
        or workflows_server.run_active()
        or bool(agent_loop.running_id())
    )


@contextmanager
def _override_config(**overrides: Any) -> Generator[None]:
    """Temporarily override config attributes, restoring originals on exit."""
    with config.SETTINGS_LOCK:
        saved = {name: getattr(config, name) for name in overrides}
        for name, value in overrides.items():
            setattr(config, name, value)
    try:
        yield
    finally:
        with config.SETTINGS_LOCK:
            for name, value in saved.items():
                setattr(config, name, value)


# ---- Blueprint ----

studio_bp = Blueprint("studio", __name__)

# Resolved per request so /studio/media/ follows POST /api/dirs moving OUTPUT_DIR mid-session.
server_utils.register_static_routes(
    studio_bp,
    "studio.html",
    media_dir_getter=lambda: str(utils.get_effective_output_dir()),
)


# ---- Helpers ----


def _resolve_participant_sources(participant: str) -> list[Path]:
    """Return a participant's ordered source-video paths (one continuous timeline).

    Mirrors the pipeline's resolution (override ``+`` list, else plain file, else
    on-disk numbered parts) but without fuzzy-match prompts (the studio runs
    non-interactively). Returns [] for an unknown participant; otherwise returns
    at least one path (which may not exist on disk — callers check ``is_file``).
    """
    if _sheet_context is None:
        return []
    ctx = _sheet_context
    participants = spreadsheet.get_participant_list(
        ctx.header_row, ctx.id_cell, ctx.num_participants
    )
    if participant not in participants:
        return []
    override = spreadsheet.participant_filename_overrides(ctx).get(participant)
    return files.resolve_source_video_paths(
        ctx.study_name, participant, override, utils.get_effective_input_dir()
    )


# ---- API endpoints ----


@studio_bp.route("/api/thumbnail/<participant>/<start_seconds>")
@json_endpoint
def api_thumbnail(participant: str, start_seconds: str) -> FlaskResponse:
    if _sheet_context is None:
        return err("No spreadsheet loaded", 404)

    # Second-granular: floor fractions and clamp negatives, like the other media routes.
    start_sec = max(0, parse_number_arg(start_seconds, "timestamp", int_only=True))
    resolved = _resolve_clip_media_source(participant, start_sec)
    if resolved is None:
        return err("Source video not found", 404)
    video_path, cut_sec = resolved[0], int(resolved[1])

    # Include mtime so replacing a source file on disk invalidates stale thumbnails.
    cache_key = (str(video_path), cut_sec, mtime_or_zero(video_path))
    jpeg_bytes = _thumbnail_cache.get_or_compute(
        cache_key,
        lambda: video.extract_thumbnail_bytes(
            str(video_path), cut_sec, width=config.STUDIO_THUMBNAIL_WIDTH
        ),
    )
    if jpeg_bytes is None:
        return err("Thumbnail extraction failed", 404)

    return Response(
        jpeg_bytes,
        mimetype="image/jpeg",
        headers={"Cache-Control": "public, max-age=86400"},
    )


def _resolve_clip_media_source(
    participant: str, start_sec: float
) -> tuple[Path, float] | None:
    """Map a participant timestamp to ``(video_path, local_start)``; None when unresolvable."""
    sources = _resolve_participant_sources(participant)
    if not sources or not sources[0].is_file():
        return None
    if len(sources) >= 2:
        timeline = video.build_source_timeline([str(p) for p in sources])
        if timeline is None:
            return None
        mapped = utils.resolve_timeline_segment(timeline, int(start_sec))
        if mapped is None:
            return None
        return Path(mapped[0]), float(mapped[1])
    return sources[0], max(0.0, start_sec)


def _resolve_clip_media_paths(
    participant: str, start_sec: float, duration: float
) -> tuple[str, float, float] | None:
    """clip_media_response-shaped adapter over :func:`_resolve_clip_media_source`."""
    resolved = _resolve_clip_media_source(participant, start_sec)
    if resolved is None:
        return None
    video_path, local_start = resolved
    return str(video_path), local_start, duration


@studio_bp.route("/api/sprite/<participant>")
def api_sprite(participant: str) -> FlaskResponse:
    """Tiled JPEG sprite sheet of a clip for the opt-in hover card scrubber.

    A clip straddling a multi-video boundary maps its *start* into the owning
    sub-video and the sprite samples that file's tail (hover preview only).
    """
    if _sheet_context is None:
        return err("No spreadsheet loaded", 404)
    cols = config.STUDIO_SCRUBBER_SPRITE_COLS
    rows = config.STUDIO_SCRUBBER_SPRITE_ROWS
    return clip_media_response(
        cache=_sprite_cache,
        resolve=lambda start, dur: _resolve_clip_media_paths(participant, start, dur),
        produce=lambda path, local_start, dur: video.extract_sprite_sheet_bytes(
            path,
            local_start,
            dur,
            cols,
            rows,
            seek_frames=dur >= config.STUDIO_SCRUBBER_SEEK_SECONDS,
        ),
        mimetype="image/jpeg",
        kind_label="Sprite",
        key_extras=(cols, rows),
    )


@studio_bp.route("/api/clip-audio/<participant>")
def api_clip_audio(participant: str) -> FlaskResponse:
    """Mono WAV of a clip's audio for the opt-in hover card scrubber.

    PCM WAV (not the source's compressed audio) so the browser's WebAudio
    ``decodeAudioData`` decodes it reliably. Boundary-straddling clips map their
    *start* into the owning sub-video (hover preview only).
    """
    if _sheet_context is None:
        return err("No spreadsheet loaded", 404)
    return clip_media_response(
        cache=_audio_cache,
        resolve=lambda start, dur: _resolve_clip_media_paths(participant, start, dur),
        produce=video.extract_audio_segment_bytes,
        mimetype="audio/wav",
        kind_label="Audio",
    )


def _build_sheet_payload(ctx: spreadsheet.SheetContext) -> dict[str, Any]:
    participants = spreadsheet.get_participant_list(
        ctx.header_row, ctx.id_cell, ctx.num_participants
    )

    rows: list[dict[str, Any]] = []
    cat_col = ctx.category_cell.col - 1
    for row_idx, row_data, observation, severity in spreadsheet.iter_data_rows(ctx):
        category = row_data[cat_col] if cat_col < len(row_data) else ""

        cells: dict[str, dict[str, Any]] = {}
        row_keywords: set[str] = set()
        for p_idx, pid in enumerate(participants):
            col_idx = ctx.id_cell.col + p_idx
            value = row_data[col_idx] if col_idx < len(row_data) else ""
            has_text = bool(value.strip())
            valid = False
            cell_keywords: list[str] = []
            if has_text:
                cleaned, _, cell_annotations = utils.parse_cell_annotations(value)
                parsed = utils.parse_timestamps(cleaned)
                valid = bool(parsed)
                cell_keywords = sorted(cell_annotations)
                row_keywords.update(cell_annotations)
            cells[pid] = {
                "value": value.strip(),
                "valid": valid,
                "hasText": has_text,
                "keywords": cell_keywords,
            }

        rows.append(
            {
                "rowNum": row_idx + 1,
                "observation": observation,
                "category": category,
                "severity": severity,
                "keywords": sorted(row_keywords),
                "cells": cells,
            }
        )

    return {"participants": participants, "rows": rows}


def _get_sheet_payload(ctx: spreadsheet.SheetContext) -> dict[str, Any]:
    global _sheet_payload_cache

    with _sheet_payload_cache_lock:
        if _sheet_payload_cache is not None:
            cached_ctx, cached_payload = _sheet_payload_cache
            if cached_ctx is ctx:
                return cached_payload
        payload = _build_sheet_payload(ctx)
        _sheet_payload_cache = (ctx, payload)
        return payload


def _set_sheet_context(ctx: spreadsheet.SheetContext | None) -> None:
    """Replace the active sheet context and clear derived row payloads atomically."""
    global _sheet_context, _sheet_payload_cache, _sheet_version

    with _sheet_payload_cache_lock:
        _sheet_context = ctx
        _sheet_payload_cache = None
        _sheet_version = max(_sheet_version + 1, time.time_ns() // 1_000_000)
    collab.bump("sheet")


def _sheet_observation_rows() -> list[dict[str, Any]]:
    """One record per sheet cell that applies an observation to a participant.

    Shape: ``{participant, row, category, severity, text, spans}``; ``spans`` are
    baseline-corrected ``(start, end)`` video seconds, empty for text-only cells.
    """
    ctx = _sheet_context
    if ctx is None:
        return []
    payload = _get_sheet_payload(ctx)
    baselines = {
        pid: spreadsheet.participant_baseline(ctx, ctx.id_cell.col + p_idx)
        for p_idx, pid in enumerate(payload["participants"])
    }
    records: list[dict[str, Any]] = []
    for row in payload["rows"]:
        for pid, cell in row["cells"].items():
            if not (cell.get("valid") or cell.get("hasText")):
                continue
            spans: list[tuple[float, float]] = []
            if cell.get("valid"):
                spans = utils.cell_time_spans(cell["value"], baselines.get(pid, ""))
            records.append(
                {
                    "participant": pid,
                    "row": row["rowNum"],
                    "category": row["category"],
                    "severity": row["severity"],
                    "text": row["observation"],
                    "spans": spans,
                }
            )
    return records


def _participant_count() -> int:
    """Count participants across the sheet, the mind map and the videos on disk."""
    ids = {p["id"] for p in files.resolve_participant_videos(_sheet_context)}
    ids.update((_current_mindnode_doc() or {}).get("participants", []))
    return len(ids)


def _sheet_common_fields() -> dict[str, Any]:
    """Payload fields shared by both branches of :func:`api_sheet`."""
    return {
        "version": utils.get_version(),
        # The subheader's cohort size; `participants` lists sheet columns only.
        "participantCount": _participant_count(),
        "highlightsDuration": config.HIGHLIGHTS_REEL_DURATION_SECONDS,
        "titlecardsEnabled": titlecards.cards_enabled(),
        "titlecardDuration": config.TITLECARD_DURATION_SECONDS,
        "cellExpandHover": config.STUDIO_CELL_EXPAND_HOVER,
        "cardScrubberEnabled": config.STUDIO_CARD_SCRUBBER,
        "metadataClusterScreenspace": config.STUDIO_METADATA_CLUSTER_SCREENSPACE,
        "config": utils.get_frontend_config(),
    }


@studio_bp.route("/api/sheet")
def api_sheet() -> FlaskResponse:
    """The sheet payload; ``?sheet_version=N`` skips rows when N is current.

    Cross-page pollers (the Transcripts 30 s cross-reference tick) echo the
    last ``sheet_version`` so an unchanged 200x12 sheet costs ~1 KB instead of
    ~180 KB and no client-side re-parse. The common fields still ride along so
    live settings keep flowing.
    """
    if _sheet_context is None:
        # Consumers pair `participants` with `rows` as sheet columns; a mind-map-only
        # session leaves both empty.
        mn = _current_mindnode_doc() or {}
        return ok(
            sheet_loaded=False,
            study=str(mn.get("study", "")),
            **_sheet_common_fields(),
            participants=[],
            rows=[],
        )

    ctx = _sheet_context
    version = _sheet_version
    if request.args.get("sheet_version") == str(version):
        return ok(
            sheet_loaded=True,
            sheet_unchanged=True,
            sheet_version=version,
            study=ctx.study_name,
            **_sheet_common_fields(),
        )
    sheet_payload = _get_sheet_payload(ctx)

    return ok(
        sheet_loaded=True,
        sheet_version=version,
        study=ctx.study_name,
        **_sheet_common_fields(),
        defaultDuration=config.DEFAULT_DURATION_SECONDS,
        participants=sheet_payload["participants"],
        rows=sheet_payload["rows"],
    )


@studio_bp.route("/api/mindnode")
def api_mindnode() -> FlaskResponse:
    """Return the active MindNode document for the intake tab.

    Response: ``{ok, mindnode_loaded, document}`` where *document* is the
    :func:`mindnode.parse_document` payload (study, participants, notes) or
    ``None`` when no mind map is open. Re-parsed on request rather than cached
    so editing the map in MindNode and hitting Refresh shows the new notes.
    """
    global _mindnode_doc
    with _mindnode_lock:
        doc = _mindnode_doc
    if doc is None:
        return ok(mindnode_loaded=False, document=None)

    import mindnode

    path = str(doc.get("path") or "")
    try:
        fresh = mindnode.parse_document(path)
    except ValueError as exc:
        # Drop this map only if it is still the open one.
        with _mindnode_lock:
            if _mindnode_doc is doc:
                _mindnode_doc = None
        return err(str(exc), 404)
    with _mindnode_lock:
        # Re-check under the lock: a close during the unlocked parse must not be undone here.
        if _mindnode_doc is not doc:
            return ok(mindnode_loaded=_mindnode_doc is not None, document=_mindnode_doc)
        _mindnode_doc = fresh
    return ok(mindnode_loaded=True, document=fresh)


@studio_bp.route("/api/sheet/baseline")
def api_sheet_baseline() -> FlaskResponse:
    """Return each participant's baseline, in the three states prepare_clip sees.

    Response: {"ok": true, "baselines": {"P01": 33120, "P02": null, "P03": false}}

    - seconds (``0`` is a midnight baseline): the column holds clock times,
      parsed via _clock_to_seconds so "22:00" is 22 hours, not 22 minutes.
    - ``null``: the baseline cell is blank, so the column's times are relative.
    - ``false``: the cell has text that is not a clock time. Python drops every
      segment in such a column, and the browser must too.

    Empty baselines dict when no baseline row exists.
    """
    if _sheet_context is None:
        return ok(sheet_loaded=False, baselines={})

    ctx = _sheet_context
    if ctx.baseline_row_idx is None:
        return ok(baselines={})

    participants = spreadsheet.get_participant_list(
        ctx.header_row, ctx.id_cell, ctx.num_participants
    )
    baselines: dict[str, int | bool | None] = {}
    for p_idx, pid in enumerate(participants):
        value = spreadsheet.participant_baseline(ctx, ctx.id_cell.col + p_idx)
        seconds = utils._clock_to_seconds(value)
        baselines[pid] = None if not value else False if seconds is None else seconds

    return ok(baselines=baselines)


@studio_bp.route("/api/sheet/refresh", methods=["POST"])
def api_sheet_refresh() -> FlaskResponse:
    if _worksheet is None:
        return err("No spreadsheet loaded — pick one from the Start panel.")
    import excel_io

    # The adapter caches cells at open; reread so saved edits show up.
    if isinstance(_worksheet, excel_io.ExcelSheetAdapter) and not _worksheet.reload():
        return err("Could not reread the Excel file", 500)
    try:
        new_context = spreadsheet.build_sheet_context(_worksheet)
    except Exception as exc:
        import google_api

        # Not _google_failure: this sheet may hold an older sign-in than the picker.
        return err(google_api.error_text(exc), 500)
    if new_context is None:
        return err("Failed to refresh sheet data", 500)
    _set_sheet_context(new_context)
    # Each sibling pins its own context; without this they keep the old sheet.
    import composer_server
    import screenspace_server
    import transcripts_server
    import workflows_server

    workflows_server.repin_sheet_state(sheet_context=new_context, worksheet=_worksheet)
    composer_server.repin_sheet_state(sheet_context=new_context)
    for module in (screenspace_server, transcripts_server):
        source = module._participant_source
        if source is not None:
            source["sheet_context"] = new_context
    _invalidate_participant_caches()
    return ok()


def _save_manifest_quiet() -> None:
    """Save manifest after generate/reel.

    Also drops the stale records queued in ``_manifest_removals`` from disk.

    Narrow exception handling: filesystem and serialization errors are logged
    (the manifest writer already handles atomicity), but other exceptions
    bubble up so they aren't lost silently — those are real bugs we want to
    see, not transient I/O issues.
    """
    # Snapshot under the lock so a concurrent extend can't save a partial manifest.
    with _generated_output_lock:
        artifacts = list(_generated_artifacts)
        reels = list(_generated_reels)
        removed_ids = set(_manifest_removals)
    if not artifacts and not reels and not removed_ids:
        return
    try:
        study = ""
        if artifacts:
            study = artifacts[0].get("study", "")
        elif reels:
            study = reels[0].get("study", "")
        saved = viewer.save_manifest(
            artifacts,
            new_reels=reels or None,
            removed_ids=removed_ids,
            study=study,
            worksheet_title=getattr(_worksheet, "title", ""),
            is_excel=spreadsheet.is_excel_worksheet(_worksheet)
            if _worksheet
            else False,
            mode="studio",
        )
    except (OSError, TypeError, ValueError) as e:
        utils.warning_print(f"Failed to save manifest: {e}")
        return
    # Forget removals only once written; a failed save retries them next time.
    if saved is not None:
        with _generated_output_lock:
            _manifest_removals.difference_update(removed_ids)


def _resolve_intake_video_paths(participant: str) -> list[str]:
    """Resolve the ordered source-video path(s) for an intake participant.

    Reads the live input directory (and the open sheet, when there is one)
    rather than the Screenspace/Transcripts ``_participants`` caches. Those
    only refresh on ``/api/participants``; ``POST /api/dirs`` and a MindNode-only
    session never hit that route, so a generate would look at the boot-time
    scan and report "No video for P01".
    """
    p = files.find_participant_record(_sheet_context, participant)
    return list(p["video_paths"]) if p is not None and p.get("has_video") else []


def _effective_study() -> str:
    """The study name to stamp on generated artifacts.

    Falls back to the open mind map when there is no spreadsheet — a mind-map
    session has no ``SheetContext``, and an empty study would land every clip
    under a nameless study and break ``{study}_{participant}`` lookups.
    """
    if _sheet_context is not None:
        return _sheet_context.study_name
    return str((_current_mindnode_doc() or {}).get("study") or "")


def _process_intake_item(
    item: dict[str, Any],
    output_format: str,
    study: str,
    index: int = 0,
    *,
    cancel_flag: Any = None,
) -> dict[str, Any]:
    """Process a single intake item; returns one dict with _ok/_error keys.

    *index* is the item's position in the request batch — folded into the
    artifact id so two intake events covering the same participant span do not
    hash to the same id and get collapsed by manifest dedup.

    *cancel_flag* is an optional callable that returns True when the request
    has been cancelled. Checked before ffmpeg is launched and forwarded into
    ``video.run_ffmpeg`` so an in-flight encode can be terminated.
    """
    participant = item.get("participant", "")
    start = float(item.get("start", 0))
    end = float(item.get("end", 0))
    event_type = item.get("event_type", "")
    event_ids = item.get("event_ids", [])
    source = item.get("source", "screenspace")
    mark_ids = item.get("mark_ids", [])
    # A MindNode document may hold several trees, so an item can name its own study.
    study = str(item.get("study") or "") or study

    video_paths = _resolve_intake_video_paths(participant)

    if not video_paths:
        return {"_ok": False, "_error": f"No video for {participant}"}
    timeline = video.timeline_or_none(video_paths)

    span_hash = hashlib.md5(f"{participant}_{start}_{end}".encode()).hexdigest()[:8]
    # Fold source metadata and batch index into the id: distinct events can share a span.
    id_basis = "|".join(
        [
            participant,
            str(start),
            str(end),
            source,
            ",".join(str(e) for e in event_ids),
            ",".join(str(m) for m in mark_ids),
            str(index),
        ]
    )
    id_hash = hashlib.md5(id_basis.encode()).hexdigest()[:8]
    safe_event_type = utils.sanitize_filename(event_type) if event_type else ""
    desc_part = f"{safe_event_type} " if safe_event_type else ""
    extension = {
        "screen": config.SCREENSHOT_FORMAT,
        "gif": config.GIF_FORMAT,
    }.get(output_format, config.FILEFORMAT)
    out_name = (
        f"{study} {participant} {desc_part}intake {span_hash}{extension}"
        if study
        else f"intake_{span_hash}{extension}"
    )
    out_path = files.get_unique_filename(out_name, file_format=extension)

    if cancel_flag and cancel_flag():
        files.release_reservation(out_path)
        return {"_ok": False, "_error": "cancelled", "_cancelled": True}

    # Cut the global span (stitched when multi-video); release the placeholder on any failure.
    try:
        if output_format == "clip":
            source_fields = pipeline.cut_global_range(
                timeline,
                video_paths[0],
                start,
                end,
                out_path,
                reencode=config.REENCODING,
                cancel_flag=cancel_flag,
            )
        else:
            source_fields = pipeline.extract_global_still(
                timeline,
                video_paths[0],
                start,
                end,
                out_path,
                output_format,
                cancel_flag=cancel_flag,
            )
    except Exception:
        files.release_reservation(out_path)
        raise

    if source_fields is None:
        files.release_reservation(out_path)
        return {"_ok": False, "_error": "ffmpeg failed"}

    # Intake has no titlecard wrap, so this is the only size gate. Clips only.
    if output_format == "clip":
        video.enforce_filesize_limit(out_path, cancel_flag=cancel_flag)

    default_desc = {
        "transcript": "Transcript intake",
        "mindnode": "MindNode intake",
    }.get(source, "Screenspace intake")
    item_text = str(item.get("text") or "").strip()
    item_label = str(item.get("label") or "").strip()
    description = event_type or default_desc
    if source == "transcript":
        # Label, then excerpt, then category, so cards aren't all titled "Transcript intake".
        if item_label:
            description = item_label
        elif item_text:
            description = item_text if len(item_text) <= 80 else item_text[:77] + "…"
    # One item's clip, screenshot and GIF must not share an id.
    type_suffix = "" if output_format == "clip" else f"-{output_format}"
    artifact: dict[str, Any] = {
        "id": f"intake_{id_hash}_s0{type_suffix}",
        "type": output_format,
        "file": Path(out_path).name,
        "start": start,
        "end": end,
        "thumbnail": "",
        "study": study,
        "participant": participant,
        # Only mind-map items carry a category (the question branch).
        "category": str(item.get("category") or ""),
        "severity": "",
        "description": description,
        "cellRow": None,
        "cellCol": None,
        "cellA1": "",
        # Mind-map notes pass !key here. Other intake sources stay empty.
        "annotations": (
            [str(a) for a in item["annotations"] if a]
            if isinstance(item.get("annotations"), list)
            else []
        ),
        "source": source,
        "event_ids": event_ids,
        "mark_ids": mark_ids,
        "intake_label": event_type,
        "_ok": True,
        "_error": "",
    }
    # sourceVideo + localStart/localEnd (+ parts) drive regeneration.
    artifact.update(source_fields)
    if source == "transcript":
        import transcripts_server

        version, joined = transcripts_server.intake_transcript(
            participant, [] if item_text else mark_ids
        )
        artifact["transcript_version"] = version
        artifact["transcriptText"] = item_text or joined
        if item_label:
            artifact["transcriptLabel"] = item_label
    return artifact


@profiling.scoped("intake", work_of=lambda items, *a, **k: len(items))
def _generate_intake_clips(
    items: list[dict[str, Any]],
    output_format: str = "clip",
    study: str = "",
    *,
    cancel_flag: Any = None,
) -> list[dict[str, Any]]:
    """Generate clips from intake items (Screenspace or Transcript).

    Each returned dict has an extra ``"_ok"`` key (True on success, False if
    the video was missing or ffmpeg failed) plus an ``"_error"`` string so
    callers can report per-item results without duplicating the loop.

    *cancel_flag* is forwarded to each ``_process_intake_item`` so a cancelled
    timeline-viewer build stops spawning ffmpeg for the remaining items.
    """
    workers = pipeline._resolve_clip_workers()
    if workers < 2 or len(items) < 2:
        return [
            _process_intake_item(
                item, output_format, study, index=idx, cancel_flag=cancel_flag
            )
            for idx, item in enumerate(items)
        ]

    results: list[dict[str, Any]] = [{} for _ in items]
    pipeline._parallel_map_ordered(
        list(enumerate(items)),
        lambda pair: _process_intake_item(
            pair[1], output_format, study, index=pair[0], cancel_flag=cancel_flag
        ),
        workers=workers,
        results=results,
        on_error=lambda _idx, exc: {"_ok": False, "_error": str(exc)},
    )
    return results


def cut_intake_items(
    items: list[dict[str, Any]], output_format: str = "clip", created_by: str = ""
) -> list[dict[str, Any]]:
    """Cut intake items outside a request stream and publish what succeeded.

    Returns one result per item, each with ``_ok`` / ``_error``. Raises
    ``ApiError`` (409) while another intake generation runs.
    """
    global _intake_active
    with _busy_lock:
        if _intake_active > 0:
            raise ApiError("An intake generation is already in progress", 409)
        _intake_active += 1
    try:
        results = _generate_intake_clips(items, output_format, _effective_study())
        made = [r for r in results if r.get("_ok")]
        if created_by:
            _refuse_taken_ids(made, created_by)
            made = [r for r in made if r.get("_ok")]
        for artifact in made:
            artifact.pop("_error", None)
            if created_by:
                artifact["created_by"] = created_by
        # _ok stays on the results for the caller; the manifest drops it.
        _extend_generated_artifacts(
            [{k: v for k, v in a.items() if k != "_ok"} for a in made]
        )
        _save_manifest_quiet()
    finally:
        _mark_intake_active(False)
    return results


def _refuse_taken_ids(made: list[dict[str, Any]], created_by: str) -> None:
    """An agent's cut must not replace a clip someone else made under that id."""
    with _generated_output_lock:
        owners = {a.get("id"): a.get("created_by", "") for a in _generated_artifacts}
    for artifact in made:
        if artifact.get("id") in owners and owners[artifact["id"]] != created_by:
            _discard_artifact_files([artifact])
            artifact.update(_ok=False, _error="Someone else already made this clip")


def artifact_refs(ids: list[str]) -> tuple[list[dict[str, str]], list[str]]:
    """Known artifact and reel ids as ``{id, type}``, plus the unknown ids."""
    with _generated_output_lock:
        types = {
            a.get("id"): str(a.get("type") or "clip") for a in _generated_artifacts
        }
        types.update({r.get("id"): "reel" for r in _generated_reels})
    refs = [{"id": i, "type": types[i]} for i in ids if i in types]
    return refs, [i for i in ids if i not in types]


def _scrub_generated(sub: Callable[[str], str]) -> int:
    """Permanent redaction over the in-memory artifact and reel records."""
    with _generated_output_lock:
        changed = redact.scrub_in_place(_generated_artifacts, sub)
        return changed + redact.scrub_in_place(_generated_reels, sub)


# Reel and artifact stashes share the manifest's "stashes" section.
def _load_stash_list(kind: str) -> list[dict[str, Any]]:
    data = manifest.load_manifest_section("stashes", default={})
    items = data.get(kind) if isinstance(data, dict) else None
    return items if isinstance(items, list) else []


def _stash_for_comment(stash_id: str) -> dict[str, Any] | None:
    """The stash a comment anchors to, and which list holds it; None once deleted."""
    for kind in ("reels", "artifacts"):
        for stash in _load_stash_list(kind):
            if isinstance(stash, dict) and stash.get("id") == stash_id:
                return {"name": stash.get("name", ""), "list": kind}
    return None


def _save_stash_list(kind: str, stashes: list[dict[str, Any]]) -> Path | None:
    data = manifest.load_manifest_section("stashes", default={})
    if not isinstance(data, dict):
        data = {}
    data[kind] = stashes
    if not any(data.values()):
        return manifest.save_manifest_section("stashes", None)
    return manifest.save_manifest_section("stashes", data)


def _load_stashes() -> list[dict[str, Any]]:
    return _load_stash_list("reels")


def _save_stashes(stashes: list[dict[str, Any]]) -> Path | None:
    return _save_stash_list("reels", stashes)


def _load_artifact_stashes() -> list[dict[str, Any]]:
    return _load_stash_list("artifacts")


def _save_artifact_stashes(stashes: list[dict[str, Any]]) -> Path | None:
    return _save_stash_list("artifacts", stashes)


_MAX_SHARED_FOLDERS = 20


def _coerce_folder_list(value: Any) -> list[str] | None:
    """Clean a list of absolute folder paths; None when the shape is wrong."""
    if not isinstance(value, list) or len(value) > _MAX_SHARED_FOLDERS:
        return None
    folders: list[str] = []
    for item in value:
        if not isinstance(item, str):
            return None
        text = item.strip()
        if not text:
            continue
        path = Path(text).expanduser()
        if not path.is_absolute():
            return None
        if str(path) not in folders:
            folders.append(str(path))
    return folders


def _coerce_studio_setting(name: str, value: Any) -> tuple[bool, Any, str | None]:
    """Coerce/validate one studio setting against its STUDIO_SETTINGS meta.

    The single source of truth for the settings type ladder, shared by the load
    path (_load_studio_settings) and the PUT path (_apply_settings_payload) so a
    new setting type is added once, not twice. Returns (ok, coerced, error):

      - ok=True                     -> ``coerced`` is the value to setattr on config.
      - ok=False, error is not None -> hard validation failure (bad mark_categories /
                                       card_picker / prompt / color, out of range, not an
                                       option, bad URL). The PUT path surfaces
                                       ``error``; the load path skips the key (keeps the
                                       default), so a stale/tampered studio_settings.json can
                                       never apply a value the PUT path would reject.
      - ok=False, error is None     -> soft coercion failure (bad int/float cast). Both skip.

    Callers must have already confirmed ``name in config.STUDIO_SETTINGS``.
    """
    meta = config.STUDIO_SETTINGS[name]
    default = _settings_defaults.get(name)
    stype = meta.get("type")

    if stype == "hotkeys":
        cleaned_hotkeys = _coerce_hotkey_overrides(value)
        if cleaned_hotkeys is None:
            return False, None, f"Invalid {name} payload"
        return True, cleaned_hotkeys, None
    if stype == "card_picker":
        cleaned = _coerce_card_image(value, str(meta.get("kind", "title")))
        if cleaned is None:
            return False, None, f"Invalid {name} payload"
        return True, cleaned, None
    if stype == "folder_list":
        folders = _coerce_folder_list(value)
        if folders is None:
            return False, None, f"Invalid {name}: expected absolute folder paths"
        return True, folders, None
    return utils.coerce_setting(name, value, default, meta)


def _load_studio_settings() -> dict[str, Any]:
    """Load studio_settings.json and apply non-default values to config module.

    The file lives in the per-user config dir beside ``start.json``, not in the
    output dir: these are application preferences, so switching projects must
    not switch them.
    """
    data = start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME, default={})

    applied: dict[str, Any] = {}
    with config.SETTINGS_LOCK:
        for name, value in data.items():
            if name not in config.STUDIO_SETTINGS:
                continue
            ok, coerced, _ = _coerce_studio_setting(name, value)
            card = config.STUDIO_SETTINGS[name].get("type") == "card_picker"
            if (
                not ok
                and card
                and _is_card_name(value)
                and name not in config.CLI_PINNED
            ):
                # Another project's upload: use the bundled card until it opens.
                _unresolved_cards[name] = value
                coerced, ok = "", True
            if not ok:
                continue
            if name in config.CLI_PINNED:
                _pinned_saved[name] = coerced
                continue
            setattr(config, name, coerced)
            applied[name] = coerced
    return applied


def _is_card_name(value: Any) -> bool:
    """A bare upload filename, whether or not this output folder holds it."""
    if not isinstance(value, str) or Path(value).name != value:
        return False
    return Path(value).suffix.lower() in _ALLOWED_CARD_EXTS


def _revalidate_cards() -> None:
    """Re-check card picks against the open output folder's uploads."""
    with config.SETTINGS_LOCK:
        for name, meta in config.STUDIO_SETTINGS.items():
            if meta.get("type") != "card_picker" or name in config.CLI_PINNED:
                continue
            wanted = _unresolved_cards.pop(name, getattr(config, name))
            if _coerce_card_image(wanted, str(meta.get("kind", "title"))) is None:
                _unresolved_cards[name] = wanted
                wanted = ""
            setattr(config, name, wanted)


def _settings_snapshot() -> dict[str, Any]:
    """Every setting's value to save; CLI-pinned names keep their saved value."""
    snapshot = {name: getattr(config, name) for name in config.STUDIO_SETTINGS}
    for name in config.CLI_PINNED:
        if name in snapshot:
            snapshot[name] = _pinned_saved.get(name, _settings_defaults.get(name))
    snapshot.update(_unresolved_cards)
    return snapshot


def _release_pin(name: str) -> None:
    """Let a settings change replace a CLI flag's value for the rest of the run."""
    config.CLI_PINNED.pop(name, None)
    _pinned_saved.pop(name, None)


def _revert_unsupported_formats() -> None:
    """Re-run the ffmpeg capability guards against the loaded studio settings.

    ``cli.main`` validates webp/vp9/drawtext support before this module applies
    ``studio_settings.json``, so a persisted format can name an encoder this
    ffmpeg build lacks — or re-enable titlecards the CLI guard just disabled
    for missing drawtext. By now the server is booting, so warn and revert to
    the defaults instead of exiting. The ``video.check_*`` probes are cached,
    so the repeat costs nothing when the CLI already ran them.
    """
    webp_names = [
        name
        for name in ("SCREENSHOT_FORMAT", "GIF_FORMAT")
        if str(getattr(config, name)).lower() == ".webp"
    ]
    if webp_names and not video.check_webp_support():
        with config.SETTINGS_LOCK:
            for name in webp_names:
                setattr(config, name, _settings_defaults[name])
        utils.warning_print(
            f"{', '.join(webp_names)} set to .webp but ffmpeg lacks libwebp; "
            f"reverting to the default format."
        )
    if config.GIF_FORMAT.lower() == ".webm" and not video.check_vp9_support():
        with config.SETTINGS_LOCK:
            config.GIF_FORMAT = _settings_defaults["GIF_FORMAT"]
        utils.warning_print(
            "GIF_FORMAT set to .webm but ffmpeg lacks libvpx-vp9; "
            "reverting to the default format."
        )
    if titlecards.cards_enabled() and not video.check_drawtext_support():
        with config.SETTINGS_LOCK:
            config.TITLECARD_IMAGE = config.CARD_IMAGE_NONE
        utils.warning_print(
            "Titlecards are enabled but ffmpeg lacks the drawtext filter; "
            "disabling titlecards for this run."
        )


def _studio_settings_path() -> Path:
    """Where the settings modal's values are persisted."""
    return start_settings.config_json_path(config.STUDIO_SETTINGS_FILENAME)


def _save_studio_settings(overrides: dict[str, Any]) -> Path | None:
    """Write only non-default settings to the config dir's studio_settings.json."""
    to_save = {}
    for name, value in overrides.items():
        if name in _settings_defaults and value != _settings_defaults[name]:
            to_save[name] = value
    if not to_save:
        start_settings.remove_config_json(config.STUDIO_SETTINGS_FILENAME)
        return None
    return start_settings.save_config_json(config.STUDIO_SETTINGS_FILENAME, to_save)


def _find_existing_artifacts(
    cell_row: int,
    cell_col: int,
    artifact_type: str,
    existence_cache: dict[str, bool] | None = None,
) -> list[dict[str, Any]]:
    """Return cached artifact records for a cell+type whose files still exist on disk.

    *existence_cache* memoizes path → is_file() within a single caller scope
    (e.g. one /api/generate Phase 1 pass), so the same artifact path doesn't
    hit the disk twice. Pass None for one-shot callers.
    """
    with _generated_output_lock:
        matches = list(
            _generated_artifacts_index.get((cell_row, cell_col, artifact_type), [])
        )
    if not matches:
        return []
    results: list[dict[str, Any]] = []
    for a in matches:
        resolved = str(utils.resolve_output_path(a["file"]))
        if existence_cache is not None:
            cached = existence_cache.get(resolved)
            if cached is None:
                cached = Path(resolved).is_file()
                existence_cache[resolved] = cached
            exists = cached
        else:
            exists = Path(resolved).is_file()
        if exists:
            results.append(a)
    return results


def _ndjson_line(obj: Any) -> str:
    return json.dumps(obj) + "\n"


def _stream_reel_job(
    work: Callable[[Callable[[dict[str, Any]], None]], None],
    *,
    slot: str = "reel",
    token: str | None = None,
    on_cleanup: Callable[[], None] | None = None,
) -> Iterator[str]:
    """Run a reel build on a worker thread and stream its events as NDJSON.

    Shared scaffold for the reel-building endpoints (``/api/reel`` and
    ``/api/reel-direct``). *work* receives an ``emit_event`` callback: every
    call mirrors the event into the reel job-status snapshot and enqueues it
    for the NDJSON stream, and *work* reports its terminal result by emitting
    a final ``{"ok": ...}`` line the same way.

    The worker thread owns busy-slot release (in its ``finally``), so a client
    disconnect (e.g. browser navigation) does not abort the encode or orphan
    the reel from the manifest. The generator can die at any point; the worker
    keeps running until ffmpeg completes, then runs *on_cleanup* (if given) and
    frees the slot. *on_cleanup* is for per-request teardown such as purging
    temp files or a titlecard cache.
    """
    event_queue: queue.Queue[dict[str, Any]] = queue.Queue()
    sentinel: dict[str, Any] = {"__sentinel__": True}

    def emit_event(event: dict[str, Any]) -> None:
        _record_reel_event(event)
        event_queue.put(event)

    def worker() -> None:
        try:
            work(emit_event)
        except Exception as exc:
            emit_event({"ok": False, "error": str(exc)})
        finally:
            if on_cleanup is not None:
                on_cleanup()
            event_queue.put(sentinel)
            _release_busy(slot, token)

    try:
        threading.Thread(target=worker, daemon=True).start()
    except BaseException:
        # Worker never ran, so its finally won't release the slot.
        _release_busy(slot, token)
        raise

    while True:
        event = event_queue.get()
        if event is sentinel:
            return
        yield _ndjson_line(event)


def _stream_process_reel(
    clips: list[Any],
    cancel_flag: Any,
    *,
    titlecards_enabled: bool | None = None,
    titlecard_duration_seconds: int | None = None,
    token: str | None = None,
) -> Iterator[str]:
    """Run pipeline.process_reel on a worker thread and yield its progress events
    as NDJSON lines, finishing with a final result/error line."""

    def work(emit_event: Callable[[dict[str, Any]], None]) -> None:
        failures: list[str] = []

        def on_progress(event: dict[str, Any]) -> None:
            if event.get("phase") == "failed":
                failures.extend(event.get("failures") or [])
                return
            emit_event(event)

        generated, reel_records = pipeline.process_reel(
            clips,
            cancel_flag=cancel_flag,
            progress_cb=on_progress,
            titlecards_enabled=titlecards_enabled,
            titlecard_duration_seconds=titlecard_duration_seconds,
        )
        if cancel_flag and cancel_flag():
            emit_event(
                {
                    "ok": False,
                    "cancelled": True,
                    "error": "Reel generation cancelled",
                }
            )
            return
        if not generated:
            # process_reel prints why; the card must not read as built.
            emit_event(
                {
                    "ok": False,
                    "error": f"Reel aborted: {len(failures)} clip(s) failed"
                    if failures
                    else "No reel was generated",
                    "failedSegments": failures,
                }
            )
            return
        _extend_generated_reels(reel_records)
        _save_manifest_quiet()
        emit_event({"ok": True, "generated": generated, "reels": reel_records})

    yield from _stream_reel_job(work, token=token)


def _apply_time_overrides(clips: list[Any], overrides: dict[str, Any]) -> None:
    """Replace a clip's parsed timestamps with frontend-edited in/out points.

    ``overrides`` maps a ``"participant.row"`` cell key to the complete,
    segment-ordered list of ``[start_seconds, end_seconds]`` pairs currently
    shown for that cell in the Studio queue (the user dragged/typed new in/out
    points on the duration badge). Setting ``clip["times"]`` here makes
    ``files.prepare_clip()`` take its pre-parsed fast path and skip the cell
    re-parse, so the edited durations win over the spreadsheet values.

    Must run *before* the caller prepares the clips (``/api/generate`` and
    ``/api/reel`` both prepare in the route so they can count segments), or the
    sheet parse would land first and the overrides would be ignored.
    """
    if not overrides:
        return
    # Case-insensitive (see find_participant_column): client keys on its ref, clip
    # on the resolved header.
    by_key = {str(k).lower(): v for k, v in overrides.items()}
    for clip in clips:
        key = (clip["participant"] + "." + str(clip["cell"].row)).lower()
        seg_times = by_key.get(key)
        if not seg_times:
            continue
        new_times: list[tuple[str, str]] = []
        for pair in seg_times:
            try:
                start_sec = float(pair[0])
                end_sec = float(pair[1])
            except (TypeError, ValueError, IndexError):
                continue
            if end_sec <= start_sec:
                continue
            # Mixed M:SS / H:MM:SS pairs break duration parsing; force hours on both ends.
            needs_hours = start_sec >= 3600 or end_sec >= 3600
            new_times.append(
                (
                    utils.seconds_to_timestamp(
                        round(start_sec), force_hours=needs_hours
                    ),
                    utils.seconds_to_timestamp(round(end_sec), force_hours=needs_hours),
                )
            )
        if new_times:
            clip["times"] = new_times


def _discard_artifact_files(artifacts: list[dict[str, Any]]) -> None:
    """Unlink each artifact's media file, ignoring missing names and OS errors."""
    for art in artifacts:
        name = art.get("file", "")
        if not name:
            continue
        try:
            Path(utils.resolve_output_path(name)).unlink(missing_ok=True)
        except OSError:
            pass


def _titlecards_match(
    record: dict[str, Any], cards: bool, dur: Any, title_img: str, end_img: str
) -> bool:
    """True when a cached record's titlecard state matches the request."""
    return bool(record.get("titlecards", False)) == cards and (
        not cards
        or (
            record.get("titlecardDuration") == dur
            and record.get("titlecardImage", "") == title_img
            and record.get("endcardImage", "") == end_img
        )
    )


@studio_bp.route("/api/generate", methods=["POST"])
def api_generate() -> FlaskResponse:
    if _worksheet is None:
        return err("No spreadsheet loaded — pick one from the Start panel.")

    data = request.get_json(silent=True) or {}
    cell_strings = data.get("cells", [])
    output_format = data.get("format", "clip")
    overrides: dict[str, Any] = data.get("overrides") or {}
    # Folded for the same reason as _apply_time_overrides.
    override_keys = {str(k).lower() for k in overrides}
    titlecards_enabled, titlecard_duration_seconds = _parse_titlecard_request(data)

    if not cell_strings:
        return err("No cells specified")

    if output_format not in ("clip", "screen", "gif"):
        return err(f"Invalid format: {output_format}")

    token = _try_claim_busy("generate")
    if token is None:
        return err(
            _busy_message("generate", "A clip generation is already in progress"), 409
        )
    # Clear before the sheet fetch, so a Cancel during it still counts.
    _generate_cancel_event.clear()

    try:
        cell_input = ", ".join(cell_strings)
        cell_specs = spreadsheet.parse_cell_specifications(cell_input)
        if not cell_specs:
            _release_busy("generate", token)
            return err("Could not parse cell specifications")

        clips = spreadsheet.generate_list(
            _worksheet,
            "cell",
            ctx=_sheet_context,
            cell_specs=cell_specs,
        )
        _apply_time_overrides(clips, overrides)
    except Exception as e:
        _release_busy("generate", token)
        return err(str(e), 500)

    # Count progress per segment, not per cell; the pipeline's later prepare_clip
    # is then a no-op.
    for clip in clips:
        try:
            files.prepare_clip(clip)
        except Exception as exc:
            utils.debug_print(f"prepare_clip failed during progress count: {exc}")
    total_artifacts = sum(len(clip.get("times") or []) for clip in clips)

    def stream() -> Any:
        # Fall back to the cell count so the readout still shows a denominator.
        _reset_job_state(_generate_job_state, total_artifacts or len(cell_strings))
        cancel_flag = _generate_cancel_event.is_set
        clip_cells: set[str] = set()
        req_cards, req_dur = pipeline._resolve_titlecard_options(
            titlecards_enabled, titlecard_duration_seconds
        )
        req_title_img, req_end_img = pipeline._resolve_titlecard_images(req_cards)

        # Pass 1: yield already-existing artifacts, collect clips that need generation
        to_generate: list[tuple[Any, str, list[dict[str, Any]]]] = []
        existence_cache: dict[str, bool] = {}
        for clip in clips:
            cell_str = clip["participant"] + "." + str(clip["cell"].row)
            # Lowercased: the trailing "No clip found" sweep matches case-insensitively.
            clip_cells.add(cell_str.lower())

            existing = _find_existing_artifacts(
                clip["cell"].row,
                clip["cell"].col,
                output_format,
                existence_cache=existence_cache,
            )
            # Reuse only when the cached titlecard state matches; an overridden cell
            # is always stale.
            cell_overridden = cell_str.lower() in override_keys
            fresh: list[dict[str, Any]] = []
            stale: list[dict[str, Any]] = []
            for a in existing:
                matches = not cell_overridden and (
                    output_format != "clip"
                    or _titlecards_match(
                        a, req_cards, req_dur, req_title_img, req_end_img
                    )
                )
                (fresh if matches else stale).append(a)
            # A trim or a failed segment leaves cached spans that differ from this request.
            wanted = Counter(
                (utils.timestamp_to_seconds(s), utils.timestamp_to_seconds(e))
                for s, e in clip.get("times") or []
            )
            if Counter((a.get("start"), a.get("end")) for a in fresh) != wanted:
                stale.extend(fresh)
                fresh = []

            if fresh:
                # Advance by segment count, not len(fresh), to stay in step with the
                # client's queue cards.
                _bump_job_done(_generate_job_state, len(clip.get("times") or []))
                yield _ndjson_line(
                    {
                        "cell": cell_str,
                        "ok": True,
                        "generated": len(fresh),
                        "artifacts": fresh,
                        "skipped": True,
                    }
                )
            else:
                to_generate.append((clip, cell_str, stale))

        # Pass 2: parallel generate. Each worker self-persists, so results survive a
        # client disconnect.
        def _generate_and_persist(
            clip: Any, stale: list[dict[str, Any]]
        ) -> tuple[int, list[dict[str, Any]]]:
            # A cancelled build keeps its old cache; nothing would replace it.
            if cancel_flag():
                return 0, []
            # Drop stale records and files so regeneration reuses the same filename/id.
            if stale:
                pipeline.require_whisper_model([clip])
                stale_ids = {a.get("id") for a in stale}
                with _generated_output_lock:
                    _generated_artifacts[:] = [
                        a for a in _generated_artifacts if a.get("id") not in stale_ids
                    ]
                    _rebuild_artifact_index()
                    _manifest_removals.update(str(i) for i in stale_ids if i)
                _discard_artifact_files(stale)
            generated, artifacts = pipeline.process_clips(
                [clip],
                output_format=output_format,
                cancel_flag=cancel_flag,
                titlecards_enabled=titlecards_enabled,
                titlecard_duration_seconds=titlecard_duration_seconds,
                clear_titlecard_cache=False,
            )
            # Post-cancel results must not be appended; unlink their files so no
            # orphan media remains.
            if cancel_flag():
                _discard_artifact_files(artifacts)
                return 0, []
            if generated > 0:
                _extend_generated_artifacts(artifacts)
            return generated, artifacts

        def _cell_result(clip: Any, cell_str: str, fn: Callable[[], Any]) -> str:
            try:
                generated, artifacts = fn()
                # One flag per segment, so the client greens only the cards that cut.
                produced = Counter((a.get("start"), a.get("end")) for a in artifacts)
                segments: list[bool] = []
                for s, e in clip.get("times") or []:
                    span = (
                        utils.timestamp_to_seconds(s),
                        utils.timestamp_to_seconds(e),
                    )
                    segments.append(produced[span] > 0)
                    produced[span] -= 1
                return _ndjson_line(
                    {
                        "cell": cell_str,
                        "ok": generated > 0 and all(segments),
                        "generated": generated,
                        "artifacts": artifacts,
                        "segments": segments,
                    }
                )
            except Exception as e:
                return _ndjson_line({"cell": cell_str, "ok": False, "error": str(e)})

        if to_generate:
            workers = pipeline._resolve_clip_workers()
            # Same labels as pipeline._parallel_map_ordered: CLIP_PARALLEL_WORKERS
            # drives this pool too.
            _worker = profiling.bind(
                profiling.timed("pipeline.clip")(_generate_and_persist)
            )
            if workers >= 2 and len(to_generate) >= 2:
                with (
                    profiling.span("pipeline.pool_wall"),
                    video.encode_pool(min(workers, len(to_generate))),
                    concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool,
                ):
                    future_to_cell: dict[concurrent.futures.Future, tuple[Any, str]] = {
                        pool.submit(_worker, clip, stale): (clip, cell_str)
                        for clip, cell_str, stale in to_generate
                    }
                    for future in concurrent.futures.as_completed(future_to_cell):
                        if cancel_flag():
                            for f in future_to_cell:
                                f.cancel()
                            break
                        clip, cell_str = future_to_cell[future]
                        _bump_job_done(
                            _generate_job_state, len(clip.get("times") or [])
                        )
                        yield _cell_result(clip, cell_str, future.result)
            else:
                for clip, cell_str, stale in to_generate:
                    if cancel_flag():
                        break
                    _bump_job_done(_generate_job_state, len(clip.get("times") or []))
                    yield _cell_result(
                        clip,
                        cell_str,
                        functools.partial(_generate_and_persist, clip, stale),
                    )

        for cs in cell_strings:
            if str(cs).lower() not in clip_cells:
                # Unresolved refs added no segments to total_artifacts; advancing here
                # would overshoot.
                yield _ndjson_line({"cell": cs, "ok": False, "error": "No clip found"})
        if cancel_flag():
            yield _ndjson_line({"cancelled": True})

    def stream_with_busy_release() -> Any:
        try:
            yield from stream()
        finally:
            # Persist and purge the endcard cache even on disconnect; per-cell
            # process_clips skipped the purge.
            titlecards.clear_endcard_cache()
            _save_manifest_quiet()
            _release_busy("generate", token)

    response = ndjson_response(
        profiling.op_stream(
            stream_with_busy_release(),
            kind="generate",
            work=total_artifacts or len(cell_strings),
        )
    )
    # Covers an unstarted generator; the token makes the double release safe.
    response.call_on_close(lambda: _release_busy("generate", token))
    return response


@studio_bp.route("/api/highlights-preview", methods=["POST"])
def api_highlights_preview() -> FlaskResponse:
    if _worksheet is None:
        return err("No spreadsheet loaded — pick one from the Start panel.")

    data = request.get_json(silent=True) or {}
    highlights_duration = _positive_int(data.get("highlights_duration"))

    overrides: dict[str, Any] = {}
    if highlights_duration:
        overrides["HIGHLIGHTS_REEL_DURATION_SECONDS"] = highlights_duration

    with _override_config(**overrides):
        clips = spreadsheet.generate_list(
            _worksheet,
            "reel",
            ctx=_sheet_context,
            reel_input="highlights, batch",
        )

    if not clips:
        return err("No clips found for highlights selection")

    result = []
    for clip in clips:
        cell = clip.get("cell")
        result.append(
            {
                "participant": clip.get("participant", ""),
                "row": cell.row if cell else 0,
                "desc": clip.get("desc", ""),
                "timestamp": str(cell.value) if cell else "",
            }
        )

    return ok(clips=result)


@studio_bp.route("/api/reel", methods=["POST"])
def api_reel() -> FlaskResponse:
    """Build a reel from spreadsheet cell refs (spreadsheet-only queues).

    Reel panel order and per-segment card removals are ignored: unique cell
    refs are re-resolved from the sheet and sorted by row then column, and
    every timestamp in those cells is included. Intake or mixed queues go
    through ``/api/reel-direct`` instead.
    """
    if _worksheet is None:
        return err("No spreadsheet loaded — pick one from the Start panel.")

    data = request.get_json(silent=True) or {}
    cell_strings = data.get("cells", [])
    highlights_duration = _positive_int(data.get("highlights_duration"))
    reel_overrides: dict[str, Any] = data.get("overrides") or {}
    titlecards_enabled, titlecard_duration_seconds = _parse_titlecard_request(data)

    if not cell_strings:
        return err("No cells specified")

    highlights_overrides: dict[str, Any] = {}
    if highlights_duration:
        highlights_overrides["HIGHLIGHTS_REEL_DURATION_SECONDS"] = highlights_duration

    token = _try_claim_busy("reel")
    if token is None:
        return err(_busy_message("reel", "A reel build is already in progress"), 409)
    # Clear before the sheet fetch, so a Cancel during it still counts.
    _reel_cancel_event.clear()

    # The worker owns the busy slot once started; until then every exit path
    # releases it.
    started = {"worker": False}

    def stream() -> Any:
        try:
            with _override_config(**highlights_overrides):
                reel_input = ", ".join(cell_strings)

                clips = spreadsheet.generate_list(
                    _worksheet,
                    "reel",
                    ctx=_sheet_context,
                    reel_input=reel_input,
                )
                _apply_time_overrides(clips, reel_overrides)

                # Cancelled during the sheet fetch: stop before a stale reel is deleted.
                if _reel_cancel_event.is_set():
                    yield _ndjson_line(
                        {
                            "ok": False,
                            "cancelled": True,
                            "error": "Reel generation cancelled",
                        }
                    )
                    return

                if not clips:
                    yield _ndjson_line(
                        {"ok": False, "error": "No clips found for the specified cells"}
                    )
                    return

                # Dedup check. compute_reel_id hashes only cell/start/end, so
                # sourceVideo can be empty here.
                components: list[dict[str, Any]] = []
                for clip in clips:
                    files.prepare_clip(clip)
                    for start_str, end_str in clip.get("times", []):
                        components.append(
                            viewer.build_reel_component(clip, "", start_str, end_str)
                        )
                req_cards, req_dur = pipeline._resolve_titlecard_options(
                    titlecards_enabled, titlecard_duration_seconds
                )
                req_title_img, req_end_img = pipeline._resolve_titlecard_images(
                    req_cards
                )
                if components:
                    expected_id = pipeline.compute_reel_id(components)
                    with _generated_output_lock:
                        reels_snapshot = list(_generated_reels)
                    for reel in reels_snapshot:
                        if reel.get("id") != expected_id:
                            continue
                        reel_path = Path(utils.resolve_output_path(reel["file"]))
                        if not reel_path.is_file():
                            continue
                        if _titlecards_match(
                            reel, req_cards, req_dur, req_title_img, req_end_img
                        ):
                            yield _ndjson_line(
                                {
                                    "ok": True,
                                    "generated": 1,
                                    "reels": [reel],
                                    "skipped": True,
                                }
                            )
                            return
                        # Stale reel (e.g. titlecards toggled): drop record + file.
                        with _generated_output_lock:
                            stale_id = reel.get("id")
                            _generated_reels[:] = [
                                r for r in _generated_reels if r.get("id") != stale_id
                            ]
                            _manifest_removals.add(str(stale_id))
                        try:
                            reel_path.unlink(missing_ok=True)
                        except OSError:
                            pass
                        # Save now: a cancelled rebuild never saves.
                        _save_manifest_quiet()

                _reset_reel_job_state("reel")
                cancel_flag = _reel_cancel_event.is_set
                started["worker"] = True
                yield from _stream_process_reel(
                    clips,
                    cancel_flag,
                    titlecards_enabled=titlecards_enabled,
                    titlecard_duration_seconds=titlecard_duration_seconds,
                    token=token,
                )
        except Exception as e:
            yield _ndjson_line({"ok": False, "error": str(e)})
        finally:
            if not started["worker"]:
                _release_busy("reel", token)

    response = ndjson_response(stream())
    # An unstarted generator never runs its finally; a running worker keeps the slot.
    response.call_on_close(
        lambda: None if started["worker"] else _release_busy("reel", token)
    )
    return response


@studio_bp.route("/api/viewer", methods=["POST"])
def api_viewer() -> FlaskResponse:
    with _generated_output_lock:
        artifacts = list(_generated_artifacts)
    if not artifacts:
        return err("No artifacts to build viewer from. Generate artifacts first.")

    try:
        study = artifacts[0].get("study", "")
        participant = artifacts[0].get("participant", "")
        ss_events = viewer.load_screenspace_events_for_viewer()
        data = viewer.finalize_timeline_data(
            artifacts,
            study=study,
            participant=participant,
            mode="studio",
            screenspace_events=ss_events or None,
        )
        viewer_path = viewer.generate_timeline_viewer(data)
        if viewer_path:
            return ok(file=str(viewer_path))
        return err("Failed to generate viewer", 500)

    except Exception as e:
        return err(str(e), 500)


@studio_bp.route("/api/timeline-viewer", methods=["POST"])
def api_timeline_viewer() -> FlaskResponse:
    if _worksheet is None:
        return err("No spreadsheet loaded — pick one from the Start panel.")

    if not _try_claim_busy("timeline_viewer"):
        return err(
            _busy_message(
                "timeline_viewer", "A timeline viewer build is already in progress"
            ),
            409,
        )

    try:
        _timeline_viewer_cancel_event.clear()
        req = request.get_json(silent=True) or {}
        include_intake = req.get("include_intake", False)
        intake_items = req.get("intake_items", [])

        clips_list = spreadsheet.generate_list(_worksheet, "batch", ctx=_sheet_context)
        if not clips_list:
            return err("No clips found in sheet")

        # Reuse clips whose spans already exist; re-cutting would unlink files the Log shows.
        reused: list[dict[str, Any]] = []
        to_cut: list[Any] = []
        for clip in clips_list:
            files.prepare_clip(clip)
            existing = _find_existing_artifacts(
                clip["cell"].row, clip["cell"].col, "clip"
            )
            wanted = Counter(
                (utils.timestamp_to_seconds(s), utils.timestamp_to_seconds(e))
                for s, e in clip.get("times") or []
            )
            if existing and Counter((a["start"], a["end"]) for a in existing) == wanted:
                reused.extend(existing)
            else:
                to_cut.append(clip)

        generated, artifacts = (
            pipeline.process_clips(
                to_cut,
                output_format="clip",
                cancel_flag=_timeline_viewer_cancel_event.is_set,
            )
            if to_cut
            else (0, [])
        )
        if _timeline_viewer_cancel_event.is_set():
            _discard_artifact_files(artifacts)
            return refused("cancelled", cancelled=True)
        if not artifacts and not reused:
            return err("No artifacts were generated")

        # Accumulate intake clips unpublished alongside sheet clips so a later cancel
        # discards all.
        intake_artifacts: list[dict[str, Any]] = []
        if include_intake and intake_items:
            raw = _generate_intake_clips(
                intake_items,
                study=_effective_study(),
                cancel_flag=_timeline_viewer_cancel_event.is_set,
            )
            for r in raw:
                if r.pop("_ok", False):
                    r.pop("_error", None)
                    intake_artifacts.append(r)
            artifacts = artifacts + intake_artifacts

        # Cancel gate before publish: nothing is in _generated_artifacts yet, so
        # discard the files.
        if _timeline_viewer_cancel_event.is_set():
            _discard_artifact_files(artifacts)
            return refused("cancelled", cancelled=True)

        _extend_generated_artifacts(artifacts)
        artifacts = reused + artifacts

        study = artifacts[0].get("study", "")
        ss_events = viewer.load_screenspace_events_for_viewer()
        viewer_data = viewer.finalize_timeline_data(
            artifacts,
            study=study,
            worksheet_title=getattr(_worksheet, "title", ""),
            is_excel=spreadsheet.is_excel_worksheet(_worksheet),
            mode="timeline-viewer",
            screenspace_events=ss_events or None,
        )
        viewer_path = viewer.generate_timeline_viewer(
            viewer_data,
            template_name="timeline-viewer.html",
            output_basename="timeline_viewer.html",
        )
        if viewer_path:
            _save_manifest_quiet()
            return ok(
                file=str(viewer_path),
                generated=generated + len(intake_artifacts),
            )
        return err("Failed to generate timeline viewer", 500)

    except Exception as e:
        return err(str(e), 500)
    finally:
        _release_busy("timeline_viewer")


@studio_bp.route("/api/gallery", methods=["POST"])
def api_gallery() -> FlaskResponse:
    if _sheet_context is None:
        return err("No spreadsheet loaded — pick one from the Start panel.")

    data = request.get_json(silent=True) or {}
    participant = data.get("participant", "")
    output_format = data.get("format", "screen")
    interval = data.get("interval", config.GALLERY_INTERVAL_SECONDS)
    bundle = bool(data.get("bundle", config.GALLERY_BUNDLE_ENABLED))

    if not participant:
        return err("No participant specified")

    if output_format not in ("screen", "gif"):
        return err(f"Invalid format: {output_format}")

    if not _try_claim_busy("gallery"):
        return err(
            _busy_message("gallery", "A gallery build is already in progress"), 409
        )

    try:
        interval = _positive_int(interval) or config.GALLERY_INTERVAL_SECONDS

        sources = _resolve_participant_sources(participant)
        if not sources or not sources[0].is_file():
            return err(f"Source video not found for {participant}", 404)

        _gallery_cancel_event.clear()
        # Multi-video: capture each part and shift its timestamps to the global timeline.
        timeline = video.timeline_or_none([str(p) for p in sources])
        if timeline is None:
            artifacts = video.generate_interval_captures(
                str(sources[0]),
                interval_seconds=interval,
                output_format=output_format,
                gif_duration_seconds=config.GALLERY_GIF_DURATION_SECONDS,
                cancel_flag=_gallery_cancel_event.is_set,
            )
            duration = video.get_file_duration(str(sources[0])) or 0
            source_name = sources[0].name
        else:
            artifacts = []
            for part_path, dur, cumulative in timeline:
                if _gallery_cancel_event.is_set():
                    break
                # Align each part's grid to the global interval so spacing stays even
                # across boundaries.
                first = (interval - cumulative % interval) % interval
                local_ts = list(range(first, dur, interval))
                part_artifacts = video.generate_interval_captures(
                    part_path,
                    interval_seconds=interval,
                    output_format=output_format,
                    gif_duration_seconds=config.GALLERY_GIF_DURATION_SECONDS,
                    timestamps=local_ts,
                    cancel_flag=_gallery_cancel_event.is_set,
                )
                for a in part_artifacts:
                    a["timestamp"] = a["timestamp"] + cumulative
                    a["timestamp_formatted"] = utils.seconds_to_timestamp(
                        int(a["timestamp"])
                    )
                    artifacts.append(a)
            duration = timeline[-1][1] + timeline[-1][2]
            source_name = " + ".join(Path(p).name for p, _d, _c in timeline)

        if _gallery_cancel_event.is_set():
            _discard_artifact_files(artifacts)
            return refused("cancelled", cancelled=True)
        if not artifacts:
            return err("No captures generated", 500)

        gallery_data = viewer.finalize_gallery_data(
            artifacts,
            source_video=source_name,
            video_duration=duration,
            output_format=output_format,
            interval=interval,
            bundle=bundle,
        )
        # Last cancel gate: Cancel may land during the duration probe / finalize.
        if _gallery_cancel_event.is_set():
            _discard_artifact_files(artifacts)
            return refused("cancelled", cancelled=True)
        gallery_path = viewer.generate_gallery_viewer(gallery_data)
        if gallery_path:
            return ok(file=str(gallery_path))
        return err("Failed to generate gallery viewer", 500)

    except Exception as e:
        return err(str(e), 500)
    finally:
        _release_busy("gallery")


@studio_bp.route("/api/open-viewer", methods=["POST"])
def api_open_viewer() -> FlaskResponse:
    """Open a generated viewer HTML file in the default browser."""
    data = request.get_json(silent=True) or {}
    file_path = data.get("file", "")
    if not file_path:
        return err("No file specified")

    p = Path(file_path).resolve()
    output_dir = Path(utils.get_effective_output_dir()).resolve()

    if p.suffix != ".html" or not p.is_relative_to(output_dir):
        return err("Invalid file path", 403)

    if not p.is_file():
        return err("File not found", 404)

    webbrowser.open(p.as_uri())
    return ok()


@studio_bp.route("/api/reveal-artifact", methods=["POST"])
def api_reveal_artifact() -> FlaskResponse:
    """Show an output-dir artifact in the OS file browser.

    The Artifact Log's rows carry a basename only; it is resolved against the
    output dir here and must stay inside it. Offered by the desktop app only:
    a browser tab has its own address bar.
    """
    data = request.get_json(silent=True) or {}
    name = data.get("file", "")
    if not name:
        return err("No file specified")

    p = utils.resolve_output_path(name).resolve()
    output_dir = Path(utils.get_effective_output_dir()).resolve()
    if not p.is_relative_to(output_dir):
        return err("Invalid file path", 403)
    if not p.is_file():
        return err("File not found", 404)
    if not native_dialogs.reveal_in_file_manager(p):
        return err("Could not open the folder")
    return ok(path=str(p))


@studio_bp.route("/api/manifest")
def api_manifest() -> FlaskResponse:
    artifacts, reels = viewer.load_manifest_both()
    return ok(artifacts=artifacts, reels=reels)


@studio_bp.route("/api/manifest/dismiss", methods=["POST"])
@json_endpoint
def api_manifest_dismiss() -> FlaskResponse:
    """Mark the artifacts of ``cells`` (``[{participant, row}]``) dismissed.

    The page posts cells as they leave the artifact queue, and again with
    ``dismissed: false`` as they return, so a reload re-queues only what was
    left there. The in-memory records are flagged too: every later manifest
    save rewrites them over the file.
    """
    data = require_json_body()
    cells: set[tuple[str, int]] = set()
    for cell in data.get("cells") or []:
        if not isinstance(cell, dict):
            continue
        participant, row = cell.get("participant"), cell.get("row")
        if isinstance(participant, str) and isinstance(row, int):
            cells.add((participant, row))
    if not cells:
        return err("No cells given")
    dismissed = bool(data.get("dismissed", True))
    with _generated_output_lock:
        viewer.flag_dismissed(_generated_artifacts, cells, dismissed)
    return ok(changed=viewer.dismiss_artifacts(cells, dismissed))


def _handle_stash_crud(load_fn: Any, save_fn: Any, id_prefix: str) -> FlaskResponse:
    """Shared create/update/delete logic for stash endpoints."""
    data = request.get_json(silent=True) or {}
    action = data.get("action", "create")

    # Serialize load → mutate → save so concurrent POSTs don't overwrite each other.
    with _stash_lock:
        stashes = load_fn()

        if action == "create":
            items = data.get("items", [])
            if not items:
                return err("No items to stash")
            name = data.get("name", "")
            total_duration = data.get("totalDuration") or sum(
                item.get("segDuration", 0) for item in items
            )
            stash = {
                "id": f"{id_prefix}_{uuid.uuid4().hex[:8]}",
                "name": name or f"Stash {len(stashes) + 1}",
                "items": items,
                "count": len(items),
                "totalDuration": total_duration,
                "createdAt": datetime.now(UTC).isoformat(),
            }
            stashes.append(stash)
            save_fn(stashes)
            return ok(stash=stash)

        if action == "update":
            stash_id = data.get("id")
            if not stash_id:
                return err("No stash ID")
            stash = find_by_id(stashes, stash_id)
            if stash is None:
                return err("Stash not found", 404)
            name = data.get("name")
            if name is not None:
                stash["name"] = name
            save_fn(stashes)
            return ok(stash=stash)

        if action == "delete":
            stash_id = data.get("id")
            if not stash_id:
                return err("No stash ID")
            if remove_by_id(stashes, stash_id) is None:
                return err("Stash not found", 404)
            save_fn(stashes)
            return ok()

        return err(f"Unknown action: {action}")


@studio_bp.route("/api/stashes", methods=["GET"])
def api_stashes_get() -> FlaskResponse:
    return ok(stashes=_load_stashes())


@studio_bp.route("/api/stashes", methods=["POST"])
def api_stashes_post() -> FlaskResponse:
    return _handle_stash_crud(_load_stashes, _save_stashes, "stash")


@studio_bp.route("/api/artifact-stashes", methods=["GET"])
def api_artifact_stashes_get() -> FlaskResponse:
    return ok(stashes=_load_artifact_stashes())


@studio_bp.route("/api/artifact-stashes", methods=["POST"])
def api_artifact_stashes_post() -> FlaskResponse:
    return _handle_stash_crud(_load_artifact_stashes, _save_artifact_stashes, "astash")


def _settings_records() -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for name, meta in config.STUDIO_SETTINGS.items():
        kind = meta.get("type", "str")
        records.append(
            {
                "name": name,
                "value": getattr(config, name),
                "default": _settings_defaults.get(name),
                "label": meta["label"],
                "description": meta["description"],
                "tab": meta.get("tab", "General"),
                "group": meta.get("group", ""),
                "advanced": bool(meta.get("advanced")),
                "type": kind,
                "options": meta.get("options"),
                "optionLabels": meta.get("option_labels"),
                "min": meta.get("min"),
                "max": meta.get("max"),
                "step": meta.get("step"),
                "provider": meta.get("provider"),
                "kind": meta.get("kind"),
                # Which AI switch greys this row, if any.
                "ai": meta.get("ai"),
                "emptyLabel": meta.get("emptyLabel"),
                "placeholders": meta.get("placeholders"),
                # A guest browser sees these read-only.
                "hostOnly": name not in config.GUEST_SETTINGS,
            }
        )
    return records


def _apply_settings_payload(
    data: dict[str, Any],
) -> tuple[dict[str, Any], str | None, dict[str, Any]]:
    """Apply a settings PUT payload (direct values or a reset directive).

    Returns (applied, error, extra). `error` is None on success; `extra` holds
    response fields: `setting` names a refused key, `skipped` the keys a reset kept.
    """
    reset = data.get("reset")
    if reset is not None:
        if not server_utils.is_local_request():
            message = "Only the host computer can reset settings."
            return {}, message, {"reason": "host_only"}
        if reset == "all":
            target_names = list(config.STUDIO_SETTINGS.keys())
        elif isinstance(reset, str) and reset.startswith("tab:"):
            tab_name = reset[len("tab:") :]
            target_names = [
                name
                for name, meta in config.STUDIO_SETTINGS.items()
                if meta.get("tab", "General") == tab_name
            ]
        else:
            return {}, f"Invalid reset directive: {reset!r}", {}
        # A reset never flips the AI switches, vision, agent access or sharing back.
        kept = ("AI", "Vision", "Agents", "Sharing")
        skipped = [
            name
            for name in target_names
            if config.STUDIO_SETTINGS[name].get("group") in kept
            and config.STUDIO_SETTINGS[name].get("type") != "hidden"
        ]
        target_names = [
            name
            for name in target_names
            if config.STUDIO_SETTINGS[name].get("group") not in kept
        ]

        applied: dict[str, Any] = {}
        with config.SETTINGS_LOCK:
            for name in target_names:
                default = copy.deepcopy(_settings_defaults.get(name))
                setattr(config, name, default)
                applied[name] = default
                _release_pin(name)
                _unresolved_cards.pop(name, None)

        # Snapshot every setting; _save_studio_settings drops defaults, keeping other
        # overrides intact.
        _save_studio_settings(_settings_snapshot())
        return applied, None, {"skipped": skipped}

    settings_data = data.get("settings")
    if not isinstance(settings_data, dict):
        return {}, "Invalid settings payload", {}

    for format_name in ("SCREENSHOT_FORMAT", "GIF_FORMAT"):
        if format_name not in settings_data:
            continue
        new_value = str(settings_data[format_name]).lower()
        current_value = str(getattr(config, format_name, "")).lower()
        # Validate only changed values; a stored value shouldn't block edits to other fields.
        if new_value == current_value:
            continue
        if new_value == ".webp" and not video.check_webp_support():
            return (
                {},
                (
                    f"WebP not available: ffmpeg has no libwebp encoder. "
                    f"Install an ffmpeg build with libwebp to set {format_name} to .webp."
                ),
                {"setting": format_name},
            )
        if new_value == ".webm" and not video.check_vp9_support():
            return (
                {},
                (
                    f"WebM not available: ffmpeg has no libvpx-vp9 encoder. "
                    f"Install an ffmpeg build with libvpx to set {format_name} to .webm."
                ),
                {"setting": format_name},
            )

    if "TITLECARD_IMAGE" in settings_data:
        new_enabled = settings_data["TITLECARD_IMAGE"] != config.CARD_IMAGE_NONE
        if (
            new_enabled
            and not titlecards.cards_enabled()
            and not video.check_drawtext_support()
        ):
            return (
                {},
                (
                    "Titlecards not available: ffmpeg lacks the drawtext filter "
                    "(requires libfreetype). Install an ffmpeg build with libfreetype to enable titlecards."
                ),
                {"setting": "TITLECARD_IMAGE"},
            )

    # Coerce every key before applying any, so one bad value changes nothing.
    remote = not server_utils.is_local_request()
    applied: dict[str, Any] = {}
    for name, value in settings_data.items():
        if name not in config.STUDIO_SETTINGS:
            continue
        ok, coerced, error = _coerce_studio_setting(name, value)
        if not ok:
            if error is not None:
                return {}, error, {"setting": name}
            continue
        if remote and name not in config.GUEST_SETTINGS:
            # The modal sends every key; only a real change is refused.
            if coerced != getattr(config, name):
                return (
                    {},
                    "Only the host computer can change this setting.",
                    {"setting": name, "reason": "host_only"},
                )
            continue
        applied[name] = coerced
    was_blocked = {kind: utils.ai_blocked(kind) for kind in config.AI_OFF_MESSAGES}
    with config.SETTINGS_LOCK:
        for name, coerced in applied.items():
            # The modal sends every key; a real change replaces a flag or another project's card.
            if coerced != getattr(config, name):
                _release_pin(name)
                _unresolved_cards.pop(name, None)
            setattr(config, name, coerced)
    # A switch that just turned off stops its live work.
    for kind, before in was_blocked.items():
        if utils.ai_blocked(kind) and not before:
            import transcripts_server

            transcripts_server.stop_ai_work(kind)

    if "COLLAB_ENABLED" in applied and not collab.active():
        collab.stop()

    if "AGENT_ACCESS_ENABLED" in applied:
        import agent_server

        # Off forgets the token at once; on mints one into the record.
        agent_server.sync_access()

    # Snapshot every setting, not just submitted keys, so a partial PUT keeps other
    # overrides.
    _save_studio_settings(_settings_snapshot())
    return applied, None, {}


@studio_bp.route("/api/settings", methods=["GET"])
def api_settings_get() -> FlaskResponse:
    return ok(
        settings=_settings_records(),
        # The file path names the host's home folder; a guest gets none.
        path=str(_studio_settings_path()) if server_utils.is_local_request() else "",
        # `desktop` gates the reveal button: a native window can't open the path itself.
        desktop=utils.GUI_LAUNCH and server_utils.is_local_request(),
    )


@studio_bp.route("/api/settings", methods=["PUT"])
def api_settings_put() -> FlaskResponse:
    data = request.get_json(silent=True) or {}
    applied, error, extra = _apply_settings_payload(data)
    if error is not None:
        return err(error, 403 if extra.get("reason") == "host_only" else 400, **extra)
    return ok(applied=applied, **extra)


# ── Titlecard / endcard background picker ────────────────────────────────
_ALLOWED_CARD_EXTS: set[str] = {".png", ".jpg", ".jpeg", ".webp"}
_MAX_CARD_UPLOAD_BYTES: int = 10 * 1024 * 1024  # 10 MB
# URL-reserved ASCII that sanitize_filename keeps; '#' would truncate
# /api/titlecards/image/<name>. Replaced with '_' at upload.
_URL_UNSAFE_CARD_CHARS: str = "#%&+=;@$,!*()[]{}^~` "


def _titlecard_images_dir() -> Path:
    """Directory holding user-uploaded card backgrounds (shared by both cards)."""
    return Path(utils.get_effective_output_dir()) / config.TITLECARD_IMAGES_DIRNAME


def _list_uploaded_titlecards() -> list[str]:
    """Return uploaded card filenames (sorted, case-insensitive)."""
    images_dir = _titlecard_images_dir()
    if not images_dir.is_dir():
        return []
    names = [
        p.name
        for p in images_dir.iterdir()
        if p.is_file() and p.suffix.lower() in _ALLOWED_CARD_EXTS
    ]
    return sorted(names, key=str.lower)


def _coerce_card_image(value: Any, kind: str) -> str | None:
    """Validate a card-picker selection against the upload pool.

    Returns the cleaned selection id, or None when the value is invalid. Accepts
    the sentinel ids (empty = bundled default, CARD_IMAGE_COLOR = solid color,
    and CARD_IMAGE_NONE) or the basename of an existing
    uploaded image. Rejects path separators / traversal so a setting can never
    point outside the titlecard_images pool (see titlecards.resolve_card_background).
    """
    if not isinstance(value, str):
        return None
    if value in ("", config.CARD_IMAGE_COLOR):
        return value
    if value == config.CARD_IMAGE_NONE:
        return value
    # Otherwise a bare basename with an allowed extension that exists in the pool.
    if Path(value).name != value:
        return None
    if Path(value).suffix.lower() not in _ALLOWED_CARD_EXTS:
        return None
    if not (_titlecard_images_dir() / value).is_file():
        return None
    return value


def _card_picker_payload(kind: str) -> dict[str, Any]:
    """Build the {selected, items} payload for one card kind ('title' or 'end')."""
    selected = config.TITLECARD_IMAGE if kind == "title" else config.ENDCARD_IMAGE
    items: list[dict[str, Any]] = [
        {
            "id": "",
            "label": "Default",
            "kind": "default",
            "url": f"/api/titlecards/default/{kind}",
            "deletable": False,
        }
    ]
    items.append(
        {
            "id": config.CARD_IMAGE_NONE,
            "label": "None",
            "kind": "none",
            "url": None,
            "deletable": False,
        }
    )
    items.append(
        {
            "id": config.CARD_IMAGE_COLOR,
            "label": "Solid color",
            "kind": "color",
            "url": None,
            "deletable": False,
        }
    )
    for name in _list_uploaded_titlecards():
        items.append(
            {
                "id": name,
                "label": name,
                "kind": "upload",
                "url": f"/api/titlecards/image/{name}",
                "deletable": True,
            }
        )
    return {"selected": selected, "items": items}


def api_titlecards_list() -> FlaskResponse:
    """List background choices (default, color, none, uploads) for both cards."""
    return ok(
        title=_card_picker_payload("title"),
        end=_card_picker_payload("end"),
    )


def api_titlecard_default(kind: str) -> FlaskResponse:
    """Serve the bundled default titlecard/endcard image for previews."""
    if kind not in ("title", "end"):
        return err("Invalid kind")
    asset = "titlecard.png" if kind == "title" else "endcard.png"
    path = utils.get_bundled_assets_root() / "assets" / asset
    if not path.is_file():
        return err("No default image", 404)
    return send_file(str(path))


def api_titlecard_image(name: str) -> FlaskResponse:
    """Serve an uploaded card background by filename (used for previews)."""
    safe = Path(name).name
    if safe != name or Path(safe).suffix.lower() not in _ALLOWED_CARD_EXTS:
        return err("Invalid filename")
    if not (_titlecard_images_dir() / safe).is_file():
        return err("Not found", 404)
    return send_from_directory(str(_titlecard_images_dir()), safe)


def api_titlecard_upload() -> FlaskResponse:
    """Accept a card background image upload (PNG/JPG/WebP) into the upload pool."""
    file = request.files.get("file")
    filename = file.filename if file is not None else None
    if file is None or not filename:
        return err("No file provided")
    ext = Path(filename).suffix.lower()
    if ext not in _ALLOWED_CARD_EXTS:
        return err(f"Unsupported file type '{ext}'. Use PNG, JPG, or WebP.")
    file.seek(0, os.SEEK_END)
    size = file.tell()
    file.seek(0)
    if size > _MAX_CARD_UPLOAD_BYTES:
        return err("File too large (max 10 MB).")

    # sanitize_filename strips extension dots, so clean the stem only; then replace
    # URL-reserved chars.
    stem = utils.sanitize_filename(Path(filename).stem).strip()
    for ch in _URL_UNSAFE_CARD_CHARS:
        stem = stem.replace(ch, "_")
    stem = stem.strip("_") or "titlecard"
    images_dir = _titlecard_images_dir()
    images_dir.mkdir(parents=True, exist_ok=True)
    candidate = f"{stem}{ext}"
    counter = 2
    while (images_dir / candidate).exists():
        candidate = f"{stem}_{counter}{ext}"
        counter += 1
    try:
        file.save(str(images_dir / candidate))
    except OSError as error:
        return err(str(error), 500)
    return ok(
        item={
            "id": candidate,
            "label": candidate,
            "kind": "upload",
            "url": f"/api/titlecards/image/{candidate}",
            "deletable": True,
        },
    )


def api_titlecard_delete(name: str) -> FlaskResponse:
    """Delete an uploaded card background; reset any selection that used it."""
    safe = Path(name).name
    if safe != name:
        return err("Invalid filename")
    target = _titlecard_images_dir() / safe
    if not target.is_file():
        return err("Not found", 404)
    try:
        target.unlink()
    except OSError as error:
        return err(str(error), 500)
    reset: dict[str, str] = {}
    with config.SETTINGS_LOCK:
        for setting in ("TITLECARD_IMAGE", "ENDCARD_IMAGE"):
            if getattr(config, setting, "") == safe:
                setattr(config, setting, "")
                reset[setting] = ""
    if reset:
        _save_studio_settings(_settings_snapshot())
    return ok(reset=reset)


# ---- Screenspace Intake ----


@studio_bp.route("/api/generate-intake", methods=["POST"])
def api_generate_intake() -> FlaskResponse:
    """Generate clips from intake spans (Screenspace or Transcript).

    Streams NDJSON: one ``{"index", "ok", "artifact"|"error"}`` line per item
    so the client can paint each queue card as soon as its ffmpeg call
    finishes, rather than waiting for the whole batch.
    """
    data = request.get_json(silent=True) or {}
    items = data.get("items", [])
    if not items:
        return err("No intake items specified")

    output_format = data.get("format", "clip")
    if output_format not in ("clip", "screen", "gif"):
        return err(f"Invalid format: {output_format}")
    study = _effective_study()

    # One intake stream at a time: a second would clear the shared cancel event.
    global _intake_active
    with _busy_lock:
        if _intake_active > 0:
            return err("An intake generation is already in progress", 409)
        _intake_active += 1
    started = {"stream": False}
    _intake_cancel_event.clear()
    cancel_flag = _intake_cancel_event.is_set

    def _run_item(idx: int, item: dict[str, Any]) -> str:
        # Record in the worker, so a client disconnect never discards finished work.
        result: dict[str, Any]
        try:
            result = _process_intake_item(
                item, output_format, study, index=idx, cancel_flag=cancel_flag
            )
        except Exception as exc:
            result = {"_ok": False, "_error": str(exc)}
        _bump_job_done(_intake_job_state)
        ok = result.pop("_ok", False)
        error = result.pop("_error", "")
        result.pop("_cancelled", None)
        # Results finishing after cancel are dropped and unlinked so no orphan
        # media remains.
        if ok and cancel_flag():
            _discard_artifact_files([result])
            return _ndjson_line({"index": idx, "ok": False, "error": "cancelled"})
        if ok:
            _extend_generated_artifacts([result])
            return _ndjson_line({"index": idx, "ok": True, "artifact": result})
        return _ndjson_line({"index": idx, "ok": False, "error": error})

    def stream() -> Iterator[str]:
        started["stream"] = True
        _reset_job_state(_intake_job_state, len(items))
        try:
            workers = pipeline._resolve_clip_workers()
            # Same labels as pipeline._parallel_map_ordered: CLIP_PARALLEL_WORKERS
            # drives this pool too.
            _worker = profiling.bind(profiling.timed("pipeline.clip")(_run_item))
            if workers >= 2 and len(items) >= 2:
                with (
                    profiling.span("pipeline.pool_wall"),
                    video.encode_pool(min(workers, len(items))),
                    concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool,
                ):
                    futures = [
                        pool.submit(_worker, idx, item)
                        for idx, item in enumerate(items)
                    ]
                    for future in concurrent.futures.as_completed(futures):
                        yield future.result()
                        if cancel_flag():
                            # Cancel pending futures so workers see cancel_flag; stop
                            # yielding once set.
                            for f in futures:
                                f.cancel()
                            break
            else:
                for idx, item in enumerate(items):
                    if cancel_flag():
                        break
                    yield _run_item(idx, item)
            if cancel_flag():
                yield _ndjson_line({"cancelled": True})
        finally:
            # Persist whatever completed even if the client disconnects mid-stream.
            _save_manifest_quiet()
            _mark_intake_active(False)

    response = ndjson_response(
        profiling.op_stream(stream(), kind="intake", work=len(items))
    )
    # An unstarted generator never runs its finally, so release the claim here.
    response.call_on_close(
        lambda: None if started["stream"] else _mark_intake_active(False)
    )
    return response


def _cut_reel_segments(
    segments: list[dict[str, Any]],
    emit_event: Callable[[dict[str, Any]], None],
    cards_enabled: bool,
    card_duration: int,
    temp_clips: list[str],
) -> tuple[list[str], list[str], bool]:
    """Cut each segment to a temp clip; returns paths, failures, all-cards flag."""
    import tempfile

    output_dir = Path(utils.get_effective_output_dir())
    clip_paths: list[str] = []
    failed_segments: list[str] = []
    all_cards_applied = True
    total = len(segments)
    emit_event({"phase": "start", "total_clips": total})
    completed = 0

    def advance(failure_label: str | None = None) -> None:
        nonlocal completed
        if failure_label is not None:
            failed_segments.append(failure_label)
        completed += 1
        emit_event(
            {"phase": "clip_done", "clip_index": completed - 1, "total_clips": total}
        )

    for seg in segments:
        if _reel_cancel_event.is_set():
            break

        participant = seg.get("participant", "")
        start = float(seg.get("start", 0))
        end = float(seg.get("end", 0))
        seg_label = (
            seg.get("event_type") or seg.get("desc") or ""
        ).strip() or f"segment {completed + 1}"
        if end <= start:
            advance(f"{seg_label} — empty time span")
            continue

        video_paths = _resolve_intake_video_paths(participant)
        if not video_paths:
            advance(f"{seg_label} — no video for {participant}")
            continue
        timeline = video.timeline_or_none(video_paths)

        fd, tmp_path = tempfile.mkstemp(
            prefix=config.TEMP_ARTIFACT_PREFIX,
            suffix=config.FILEFORMAT,
            dir=str(output_dir),
        )
        # Track before anything can raise, so the caller deletes it.
        temp_clips.append(tmp_path)
        os.close(fd)

        # Cut the global span, stitching across parts when multi-video.
        ok = (
            pipeline.cut_global_range(
                timeline,
                video_paths[0],
                start,
                end,
                tmp_path,
                reencode=config.REENCODING,
                cancel_flag=_reel_cancel_event.is_set,
            )
            is not None
        )
        if ok and cards_enabled:
            # Wrap at the cut clip's resolution; source parts can differ, and
            # concat needs a match.
            wrap_clip: utils.ClipRecord = {
                "desc": seg.get("event_type") or seg.get("desc") or "",
            }
            ok, seg_cards_applied = titlecards.wrap_clip_with_cards(
                wrap_clip,
                tmp_path,
                cancel_flag=_reel_cancel_event.is_set,
                titlecards_enabled=cards_enabled,
                titlecard_duration_seconds=card_duration,
            )
            if ok and not seg_cards_applied:
                all_cards_applied = False
        if ok:
            clip_paths.append(tmp_path)
        advance(None if ok else seg_label)
    return clip_paths, failed_segments, all_cards_applied


def _join_reel_clips(
    clip_paths: list[str],
    emit_event: Callable[[dict[str, Any]], None],
    reel_carded: bool,
    card_duration: int,
    created_by: str,
) -> dict[str, Any] | None:
    """Concatenate cut clips into the reel and record it; None on failure."""
    reel_study = _effective_study()
    reel_base = f"{reel_study} intake reel" if reel_study else "intake_reel"
    reel_name = files.get_unique_filename(f"{reel_base}{config.FILEFORMAT}")
    # Throttle concat progress emissions to ~5 Hz.
    concat_last_emit = [0.0]

    def on_concat_progress(fraction: float) -> None:
        now = time.monotonic()
        if (
            concat_last_emit[0] != 0.0
            and fraction < 0.99
            and now - concat_last_emit[0] < 0.2
        ):
            return
        concat_last_emit[0] = now
        emit_event({"phase": "concat", "progress": fraction})

    try:
        concat_ok = video.concatenate_clips(
            clip_paths,
            reel_name,
            cancel_flag=_reel_cancel_event.is_set,
            on_progress=on_concat_progress,
        )
    except Exception as exc:
        utils.error_print(f"Concat failed: {exc}")
        concat_ok = False

    if not concat_ok:
        files.release_reservation(reel_name)
        # A cancel mid-concat also returns False; report it as a cancel.
        if _reel_cancel_event.is_set():
            emit_event(
                {"ok": False, "error": "Reel generation cancelled", "cancelled": True}
            )
        else:
            emit_event({"ok": False, "error": "Reel concatenation failed"})
        return None

    title_img, end_img = pipeline._resolve_titlecard_images(reel_carded)
    reel_record: dict[str, Any] = {
        "id": f"reel_intake_{hashlib.md5(reel_name.encode()).hexdigest()[:8]}",
        "file": Path(reel_name).name,
        "source": "intake",
        "description": f"Intake reel ({len(clip_paths)} segments)",
        "titlecards": reel_carded,
        "titlecardDuration": card_duration if reel_carded else 0,
        "titlecardImage": title_img,
        "endcardImage": end_img,
    }
    if created_by:
        reel_record["created_by"] = created_by
    _extend_generated_reels([reel_record])
    _save_manifest_quiet()
    emit_event({"ok": True, "generated": 1, "reels": [reel_record]})
    return reel_record


def build_segment_reel(
    segments: list[dict[str, Any]],
    emit_event: Callable[[dict[str, Any]], None],
    cards_enabled: bool,
    card_duration: int,
    created_by: str = "",
) -> dict[str, Any] | None:
    """Cut *segments* in order and join them into one reel.

    Emits progress and a final ``{"ok": ...}`` event. Returns the reel record,
    or None when the build failed. The caller holds the reel slot.
    """
    temp_clips: list[str] = []
    try:
        clip_paths, failed_segments, all_cards_applied = _cut_reel_segments(
            segments, emit_event, cards_enabled, card_duration, temp_clips
        )
        if _reel_cancel_event.is_set():
            emit_event(
                {"ok": False, "error": "Reel generation cancelled", "cancelled": True}
            )
            return None
        if failed_segments:
            # Abort rather than ship a reel missing marked moments.
            emit_event(
                {
                    "ok": False,
                    "error": (
                        f"Reel aborted: {len(failed_segments)} of {len(segments)} "
                        "segment(s) could not be generated"
                    ),
                    "failedSegments": failed_segments,
                }
            )
            return None
        if not clip_paths:
            emit_event({"ok": False, "error": "No clips could be generated"})
            return None
        # Record the cards that landed, not those requested, or the
        # generate-cache skips this reel forever.
        reel_carded = cards_enabled and all_cards_applied
        return _join_reel_clips(
            clip_paths, emit_event, reel_carded, card_duration, created_by
        )
    finally:
        # Endcard temp files are cached per process; purge so builds don't leak.
        titlecards.clear_endcard_cache()
        for tmp in temp_clips:
            try:
                Path(tmp).unlink(missing_ok=True)
            except OSError:
                pass


def make_segment_reel(
    segments: list[dict[str, Any]],
    titlecards_enabled: bool | None = None,
    created_by: str = "",
) -> dict[str, Any]:
    """Build a reel outside a request stream; ``ApiError`` when it fails."""
    token = _try_claim_busy("reel")
    if token is None:
        raise ApiError(
            _busy_message("reel", "A reel build is already in progress"), 409
        )
    _reel_cancel_event.clear()
    _reset_reel_job_state("reel-direct")
    final: dict[str, Any] = {}

    def emit_event(event: dict[str, Any]) -> None:
        _record_reel_event(event)
        if "ok" in event:
            final.update(event)

    try:
        cards_enabled, card_duration = pipeline._resolve_titlecard_options(
            titlecards_enabled, None
        )
        reel = build_segment_reel(
            segments, emit_event, cards_enabled, card_duration, created_by
        )
    finally:
        _release_busy("reel", token)
    if reel is None:
        raise ApiError(
            final.get("error") or "No reel was generated",
            422,
            failed_segments=final.get("failedSegments") or [],
        )
    return reel


@studio_bp.route("/api/reel-direct", methods=["POST"])
def api_reel_direct() -> FlaskResponse:
    """Build a reel from direct timestamp segments (for intake / mixed queues).

    Concatenates in panel order from explicit start/end pairs. Titlecards take
    each segment's ``desc``; highlights are not applied on this path.
    Spreadsheet-only queues use ``/api/reel``, which resolves cells from the
    sheet instead.
    """
    data = request.get_json(silent=True) or {}
    segments = data.get("segments", [])
    if not segments:
        return err("No segments specified")

    token = _try_claim_busy("reel")
    if token is None:
        return err(_busy_message("reel", "A reel build is already in progress"), 409)

    _reel_cancel_event.clear()
    _reset_reel_job_state("reel-direct")

    titlecards_enabled, titlecard_duration_seconds = _parse_titlecard_request(data)
    cards_enabled, card_duration = pipeline._resolve_titlecard_options(
        titlecards_enabled, titlecard_duration_seconds
    )

    # Once the generator runs, _stream_reel_job's worker owns the slot.
    started = {"stream": False}

    def stream() -> Iterator[str]:
        started["stream"] = True

        def work(emit_event: Callable[[dict[str, Any]], None]) -> None:
            build_segment_reel(segments, emit_event, cards_enabled, card_duration)

        yield from _stream_reel_job(work, token=token)

    response = ndjson_response(stream())
    response.call_on_close(
        lambda: None if started["stream"] else _release_busy("reel", token)
    )
    return response


@studio_bp.route("/api/job-status", methods=["GET"])
def api_job_status() -> FlaskResponse:
    """Snapshot of in-flight generate/reel jobs so Studio can re-attach.

    A user who navigates from /studio/ to /screenspace/ mid-build aborts the
    original streaming fetch but the worker keeps running (see
    _stream_process_reel + /api/reel-direct's worker). On return, Studio polls
    this endpoint to restore the progress bar and Cancel button. Cancel still
    works because /api/reel/cancel and /api/generate/cancel just set their
    shared cancel events, which the workers continue to honor.
    """
    with _busy_lock:
        reel_busy = _busy_slots["reel"]
        generate_busy = _busy_slots["generate"]
        intake_busy = _intake_active > 0
    with _job_state_lock:
        reel_snapshot = dict(_reel_job_state)
        generate_snapshot = dict(_generate_job_state)
        intake_snapshot = dict(_intake_job_state)
    return ok(
        reel={
            "in_progress": reel_busy,
            "cancelling": reel_busy and _reel_cancel_event.is_set(),
            **reel_snapshot,
        },
        generate={
            "in_progress": generate_busy,
            "cancelling": generate_busy and _generate_cancel_event.is_set(),
            **generate_snapshot,
        },
        intake={
            "in_progress": intake_busy,
            "cancelling": intake_busy and _intake_cancel_event.is_set(),
            **intake_snapshot,
        },
    )


@studio_bp.route("/api/reel/cancel", methods=["POST"])
def api_reel_cancel() -> FlaskResponse:
    """Signal cancellation for the in-progress reel build."""
    _reel_cancel_event.set()
    return ok()


@studio_bp.route("/api/generate/cancel", methods=["POST"])
def api_generate_cancel() -> FlaskResponse:
    """Signal cancellation for the in-progress clip generation."""
    _generate_cancel_event.set()
    return ok()


@studio_bp.route("/api/generate-intake/cancel", methods=["POST"])
def api_generate_intake_cancel() -> FlaskResponse:
    """Signal cancellation for the in-progress intake generation.

    Sheet and intake branches run in parallel from a single Studio Generate
    click and have independent streams, so the Cancel button must hit both
    endpoints to stop the full set of in-flight ffmpeg subprocesses.
    """
    _intake_cancel_event.set()
    return ok()


@studio_bp.route("/api/timeline-viewer/cancel", methods=["POST"])
def api_timeline_viewer_cancel() -> FlaskResponse:
    """Signal cancellation for the in-progress timeline-viewer build."""
    _timeline_viewer_cancel_event.set()
    return ok()


@studio_bp.route("/api/gallery/cancel", methods=["POST"])
def api_gallery_cancel() -> FlaskResponse:
    """Signal cancellation for the in-progress gallery build."""
    _gallery_cancel_event.set()
    return ok()


# ---- State initialization ----


def _load_generated_output() -> None:
    """Reload the generated artifact and reel lists from the output dir's manifest."""
    global _generated_artifacts, _generated_reels
    # Rebind under the lock so a streaming append never sees a half-swapped reference.
    with _generated_output_lock:
        _generated_artifacts, _generated_reels = viewer.load_manifest_both()
        _rebuild_artifact_index()
        # Pending removals name the old folder's records.
        _manifest_removals.clear()


def _init_studio_state(worksheet: Any) -> None:
    """Initialize module-level state for Studio routes.

    *worksheet* may be ``None`` — Studio's blueprint still registers and serves
    the HTML, but spreadsheet-dependent routes report ``sheet_loaded: false``
    until a sheet is opened via ``POST /api/spreadsheets/open``.
    """
    global _worksheet

    _load_studio_settings()
    _revert_unsupported_formats()
    # The saved agent switch loads after the socket binds; catch the token up.
    import agent_server

    agent_server.sync_access()
    _worksheet = worksheet
    new_context = None
    if worksheet is not None:
        new_context = spreadsheet.build_sheet_context(worksheet)
        if new_context is None:
            utils.error_print("Could not load spreadsheet data for Studio.")
            # Raise, not exit: a runtime swap must reach its rollback.
            raise ValueError("Could not parse the spreadsheet")
    _set_sheet_context(new_context)
    _load_generated_output()
    _thumbnail_cache.clear()
    _sprite_cache.clear()
    _audio_cache.clear()


# ---- Entry point ----


def _spreadsheet_label() -> str:
    """Human-readable identifier for the currently loaded spreadsheet."""
    if _worksheet is None:
        return ""
    parent = getattr(_worksheet, "spreadsheet", None)
    parent_title = getattr(parent, "title", "") if parent is not None else ""
    sheet_title = getattr(_worksheet, "title", "")
    if parent_title and sheet_title:
        return f"{parent_title} ({sheet_title})"
    return parent_title or sheet_title or ""


def _swap_worksheet(new_worksheet: Any) -> None:
    """Replace the active worksheet and refresh every blueprint's sheet state.

    All five that ``build_combined_app`` initializes, not just the three that
    hold a full init: Workflows and Composer were left holding whatever sheet
    the *process* started with, which on a desktop launch is none — so a
    spreadsheet opened from the Start overlay never reached a workflow run's
    NodeContext or Composer's participant list.

    Those two re-pin through a sheet-only ``repin_sheet_state`` rather than
    their init: re-running the full init would reload their manifests, and
    Workflows' would also reseed the watch-dir baseline and restart the trigger
    daemon on every spreadsheet the user opens.

    Atomic: if any step fails, the prior state is restored so the blueprints
    don't end up pointing at different sheets. Used by
    ``/api/spreadsheets/open`` and ``/api/spreadsheets/close``.
    """
    import composer_server
    import screenspace_server
    import transcripts_server
    import workflows_server

    global _worksheet, _generated_artifacts, _generated_reels
    # Lambdas resolve module attributes at call time, so test monkeypatches apply.
    repins: list[Callable[[Any], None]] = [
        lambda ws: screenspace_server._init_screenspace_state(
            sheet_context=_sheet_context
        ),
        lambda ws: transcripts_server._init_transcripts_state(
            sheet_context=_sheet_context
        ),
        lambda ws: workflows_server.repin_sheet_state(
            sheet_context=_sheet_context, worksheet=ws
        ),
        lambda ws: composer_server.repin_sheet_state(sheet_context=_sheet_context),
    ]
    prev_worksheet = _worksheet
    prev_sheet_context = _sheet_context
    prev_artifacts = _generated_artifacts
    prev_reels = _generated_reels
    # The re-inits reload from disk and drop any delayed save.
    screenspace_server._flush_pending_persist()
    transcripts_server._flush_pending_persist()
    try:
        _init_studio_state(new_worksheet)
        for repin in repins:
            repin(new_worksheet)
    except Exception:
        _worksheet = prev_worksheet
        _set_sheet_context(prev_sheet_context)
        with _generated_output_lock:
            _generated_artifacts = prev_artifacts
            _generated_reels = prev_reels
            _rebuild_artifact_index()
        # Best-effort rollback re-pin; swallow so the original exception surfaces.
        for repin in repins:
            try:
                repin(prev_worksheet)
            except Exception:  # noqa: S110 - deliberate, see the comment above
                pass
        raise


def _cached_spreadsheet_meta(*, force: bool = False) -> list[dict[str, str]]:
    """Return Drive's spreadsheet listing, cached for ``_GOOGLE_SHEET_LIST_TTL_SEC``.

    One "pick a sheet" flow asked Drive for the same ``files.list`` three times
    (picker list, worksheet dropdown, open-by-name), each one retried with 2/4/8s
    backoff on a 429 — so the redundancy cost the most exactly when Drive was
    rate-limiting. ``force=True`` (the picker's Refresh button, or a name missing
    from the cached list) re-lists.

    The lock is deliberately held across the fetch: concurrent misses should queue
    behind one Drive call rather than each spend a round-trip, and a waiter
    re-checks freshness after acquiring. Nothing else takes this lock, so a slow
    listing can only block another listing. Only successful fetches are stored, so
    a rate-limited call never poisons the cache.
    """
    global _google_sheet_list_cache
    import google_api

    with _google_sheet_list_lock:
        cached = _google_sheet_list_cache
        if (
            not force
            and cached is not None
            and time.monotonic() - cached[0] < _GOOGLE_SHEET_LIST_TTL_SEC
        ):
            return list(cached[1])
        metas = google_api.get_all_spreadsheet_meta(_google_auth.client)
        _google_sheet_list_cache = (time.monotonic(), metas)
        # Hand back a copy so a caller can't mutate what the next reader sees.
        return list(metas)


def _google_failure(exc: Exception) -> str:
    """User text for a failed sheet request; drops a sign-in Google rejected."""
    import google_api

    if google_api.sign_in_expired(exc):
        _google_auth.client = None
        _google_auth.expired = True
        _google_auth.error = google_api.SIGN_IN_EXPIRED
    return google_api.error_text(exc)


def _invalidate_spreadsheet_meta() -> None:
    """Drop the cached Drive listing (a different account may have signed in)."""
    global _google_sheet_list_cache

    with _google_sheet_list_lock:
        _google_sheet_list_cache = None


def _spreadsheet_names_for(name: str) -> list[str]:
    """Cached Drive spreadsheet names, re-listed once when ``name`` isn't among them.

    Keeps a spreadsheet created *after* the cache filled openable instead of
    failing for the rest of the TTL. Uses the same fuzzy matcher the open path
    does, so a "did you mean" hit doesn't trigger a needless re-list.
    """
    import google_api

    names = [m["name"] for m in _cached_spreadsheet_meta()]
    if google_api.find_spreadsheet_by_name(name, names) < 0:
        names = [m["name"] for m in _cached_spreadsheet_meta(force=True)]
    return names


def _open_worksheet_for(
    type_: str, id_or_path: str, worksheet: str | None
) -> tuple[Any, str]:
    """Open a worksheet and return ``(worksheet, label)`` without swapping state.

    The read-only half of ``POST /api/spreadsheets/open``: resolves an Excel path
    or a Google spreadsheet (by URL, else by name against the Drive listing) and
    hands back the worksheet plus its display label. Callers decide what to do
    with it — ``/api/spreadsheets/open`` swaps it in via :func:`_swap_worksheet`,
    ``/api/spreadsheets/preview`` only reads from it. Returns ``(None, "")`` when
    the spreadsheet can't be resolved; raises whatever the backing library does.
    Callers verify Google auth first.
    """
    if type_ == "excel":
        import excel_io

        return (
            excel_io.open_excel_workbook(id_or_path, worksheet_name=worksheet),
            Path(id_or_path).name,
        )

    import app as _app

    if id_or_path.startswith(("http://", "https://")):
        new_ws = _app.open_spreadsheet_by_url(
            _google_auth.client, id_or_path, worksheet_name=worksheet
        )
    else:
        doc_list = _spreadsheet_names_for(id_or_path)
        new_ws = _app.open_spreadsheet_by_name(
            _google_auth.client, doc_list, id_or_path, worksheet_name=worksheet
        )
    label = ""
    if new_ws is not None:
        parent = getattr(new_ws, "spreadsheet", None)
        label = getattr(parent, "title", "") or id_or_path
    return new_ws, label


def _current_mindnode_doc() -> dict[str, Any] | None:
    """The open mind map, or None.

    The document is replaced wholesale under ``_mindnode_lock``, so the
    reference taken here stays consistent for the caller. Reads of
    ``_mindnode_doc`` go through this so a re-parse cannot be observed
    half-swapped with a close or a newer open.
    """
    with _mindnode_lock:
        return _mindnode_doc


def _invalidate_participant_caches() -> None:
    """Force the Transcripts / Screenspace participant caches to rebuild.

    Both only rebuild when the input directory's ``st_mtime_ns`` moves (see
    ``server_utils.make_participant_cache``). A filename override changes which
    files the same directory resolves to without touching the directory at all,
    so the mtime gate has to be poked by hand or those two pages keep serving
    the previous paths. ``dir = ""`` is the same force-a-build sentinel their
    initialisers use; it can never equal a real directory string.

    Composer and Remux resolve per request and need nothing here.
    """
    import screenspace_server
    import transcripts_server

    for module in (screenspace_server, transcripts_server):
        source = module._participant_source
        if source is not None:
            source["dir"] = ""


def _seed_filename_overrides(source: dict[str, str] | None) -> None:
    """Point ``config.FILENAME_OVERRIDES`` at the source that is now open.

    The user's per-participant filename overrides are stored per spreadsheet /
    mind map in ``start.json``, but every consumer reads them off ``config`` —
    a ``SheetContext`` carries no spreadsheet identity. So the identity is
    resolved exactly here, whenever the open source changes (open, worksheet
    swap, close, override edit, CLI launch). ``None`` clears the map, which is
    what a session with no identifiable source must run with.
    """
    overrides = (
        start_settings.filename_overrides(
            source.get("type", ""),
            source.get("id_or_path", ""),
            source.get("worksheet", ""),
        )
        if source
        else {}
    )
    with config.SETTINGS_LOCK:
        if overrides == config.FILENAME_OVERRIDES:
            return  # a needless rebuild costs a seekability probe per participant
        config.FILENAME_OVERRIDES = overrides
    _invalidate_participant_caches()


def _preview_source_rows(
    study: str,
    participants: list[str],
    sheet_overrides: dict[str, str | None],
    user_overrides: dict[str, str],
    base_dir: Path,
) -> tuple[list[dict[str, Any]], list[str]]:
    """Build the Start overlay's source-video preview rows for one source.

    One row per participant — the filenames clipgen will look for, whether they
    are all on disk, the sheet's own ``Filename``-row value and the user's own
    override (empty unless they set one here, which is what enables the row's
    Restore button). The user's override wins, the same precedence
    ``spreadsheet.participant_filename_overrides`` applies.

    Also returns the video files in *base_dir* that no participant claims: the
    datalist the override input offers, i.e. exactly the footage that is sitting
    there unused while some participant reads as missing.
    """
    rows: list[dict[str, Any]] = []
    claimed: set[str] = set()
    for pid in participants:
        sheet_value = sheet_overrides.get(pid) or ""
        user_value = user_overrides.get(pid) or ""
        override = user_value or sheet_value or None
        paths = files.resolve_source_video_paths(study, pid, override, base_dir)
        for path in paths:
            claimed.add(path.name.lower())
        rows.append(
            {
                "id": pid,
                "filenames": [p.name for p in paths],
                "found": all(p.is_file() for p in paths),
                "override": bool(override),
                "override_value": user_value,
                "sheet_value": sheet_value,
            }
        )
    unmatched: list[str] = []
    try:
        for path in sorted(base_dir.glob(f"*{config.FILEFORMAT}")):
            if path.is_file() and path.name.lower() not in claimed:
                unmatched.append(path.name)
    except OSError:
        pass  # unreadable folder: no suggestions is fine, an error here is not
    return rows, unmatched


def _mindnode_source() -> dict[str, str] | None:
    """The open mind map as a recent-projects source descriptor, if any."""
    doc = _current_mindnode_doc()
    if doc is None:
        return None
    return {
        "type": "mindnode",
        "id_or_path": str(doc.get("path", "")),
        "label": str(doc.get("name", "")),
        "worksheet": "",
    }


def _open_mindnode(id_or_path: str, project_name: str | None) -> FlaskResponse:
    """Open a ``.mindnode`` document as the session's observation source.

    A mind map is not a worksheet, so this deliberately skips
    :func:`_swap_worksheet` — Studio runs with ``sheet_loaded: false`` and the
    MindNode Intake tab supplies the notes. Any spreadsheet already open is left
    alone; the two sources coexist.
    """
    import mindnode

    global _mindnode_doc, _active_project_source
    try:
        doc = mindnode.parse_document(id_or_path)
    except ValueError as exc:
        return err(str(exc), 400)

    with _mindnode_lock:
        _mindnode_doc = doc
    label = Path(id_or_path).name
    source = {
        "type": "mindnode",
        "id_or_path": id_or_path,
        "label": label,
        "worksheet": "",
    }
    _seed_filename_overrides(source)
    start_settings.record_recent_spreadsheet("mindnode", id_or_path, label, "")
    start_settings.record_project_session(
        str(utils.get_effective_input_dir()),
        str(utils.get_effective_output_dir()),
        source,
        name=project_name,
    )
    _active_project_source = source
    collab.announce_study()
    return ok(
        sheet_loaded=_worksheet is not None,
        mindnode_loaded=True,
        spreadsheet_label=_spreadsheet_label(),
        mindnode_label=label,
        study=doc["study"],
        notes=len(doc["notes"]),
    )


def _profile_request_start() -> None:
    """before_request hook: stamp the start time when profiling is on."""
    if config.PROFILING:
        g._prof_c0 = time.thread_time()
        g._prof_t0 = time.perf_counter()


_STATE_CHANGING_METHODS = frozenset({"POST", "PUT", "PATCH", "DELETE"})


# Mutating routes that act on the host machine: dialogs, file manager, updates, models.
_HOST_ONLY_PATH = re.compile(
    r"/api/(folder-picker|open-viewer|reveal-artifact|settings/reveal"
    r"|update/(check|download|apply|skip|reveal)|start-settings|remote-hosts/.+"
    r"|spreadsheets/google/auth|models/(?!llm/start$).+)$"
)
# Request fields that name a folder or file on the host.
_REMOTE_PATH_FIELDS = ("input", "output", "input_dir", "output_dir", "path")


# /api/dirs reads these unstripped, and an empty one names the working folder.
_RAW_PATH_FIELDS = ("input", "output")


def _remote_paths() -> list[str] | None:
    """Host paths a remote request names, as the routes read them; None if malformed."""
    body = request.get_json(silent=True) if request.is_json else None
    sources: list[Any] = [request.args]
    if isinstance(body, dict):
        sources.append(body)
    paths: list[str] = []
    for source in sources:
        for name in _REMOTE_PATH_FIELDS:
            value = source.get(name)
            if value is None:
                continue
            if not isinstance(value, str):
                return None
            if name in _RAW_PATH_FIELDS:
                paths.append(value)
            elif value.strip():
                paths.append(value.strip())
        filename = source.get("filename")
        if filename is not None:
            if not isinstance(filename, str):
                return None
            # Override parts resolve against the input folder, never the working one.
            base = str(source.get("input_dir") or "").strip()
            base = base or str(utils.get_effective_input_dir())
            for part in filename.split("+"):
                if part.strip():
                    paths.append(str(Path(base).expanduser() / part.strip()))
        target = source.get("id_or_path")
        # A Google id is not a path; everything else names a local file.
        kind = str(source.get("type") or "").strip()
        if kind != "google" and target is not None:
            if not isinstance(target, str):
                return None
            if target.strip():
                paths.append(target.strip())
    return paths


def _open_google_sheet() -> str:
    """The open study's Google sheet name, or "" when none is open."""
    active = _active_project_source or {}
    return str(active.get("id_or_path") or "") if active.get("type") == "google" else ""


def _names_other_google_sheet() -> bool:
    """True when a request names a Google sheet other than the open one."""
    body = request.get_json(silent=True) if request.is_json else None
    for source in (request.args, body if isinstance(body, dict) else {}):
        if str(source.get("type") or "").strip() != "google":
            continue
        target = str(source.get("id_or_path") or "").strip()
        if target and target != _open_google_sheet():
            return True
    return False


def _remote_path_allowed(path: str) -> bool:
    """Shared folders and the open study's own folders are open to remote users."""
    # Relative paths resolve against the working folder, as the routes do.
    target = Path.cwd() / Path(path).expanduser()
    if collab.path_is_shared(target):
        return True
    try:
        resolved = target.resolve()
        for folder in (
            utils.get_effective_input_dir(),
            utils.get_effective_output_dir(),
        ):
            if resolved.is_relative_to(Path(folder).resolve()):
                return True
    except (OSError, RuntimeError):
        return False
    return False


def _gate_remote() -> FlaskResponse | None:
    """before_request hook: limit what a browser on another computer may do.

    Sharing off refuses it outright, which is also how turning the switch off
    takes effect without a restart. Sharing on, it may not drive the host's own
    dialogs, file manager, updater or model store, and it may only name folders
    the host shared.
    """
    if server_utils.is_local_request():
        return None
    if not collab.active():
        return err("Sharing is off on this computer.", 403, reason="collab_off")
    if request.method in _STATE_CHANGING_METHODS and _HOST_ONLY_PATH.search(
        request.path
    ):
        return server_utils.host_only_refusal()
    if request.path.startswith(("/api/dirs", "/api/spreadsheets/")):
        paths = _remote_paths()
        if (
            paths is None
            or not all(_remote_path_allowed(p) for p in paths)
            or _names_other_google_sheet()
        ):
            return err(
                "That folder is not shared with other computers.",
                403,
                reason="not_shared",
            )
    return None


# Routes that change which study is open, or record that it did.
_STUDY_SWITCH_PATHS = ("/api/dirs", "/api/spreadsheets/", "/api/sessions/")


def _name_actor() -> FlaskResponse | None:
    """before_request hook: note who acts; refuse a write aimed at a closed study."""
    if not collab.active():
        return None
    collab.set_actor(
        server_utils.current_user(), request.headers.get("X-Clipgen-Tab", "")
    )
    # A stale tab would save old-study data into the new one; switching is exempt.
    stamp = request.headers.get("X-Clipgen-Study")
    if (
        stamp is not None
        and request.method in _STATE_CHANGING_METHODS
        and stamp != str(collab.study_seq())
        and not request.path.startswith(_STUDY_SWITCH_PATHS)
    ):
        return err("Another study was opened. Reload.", 409, reason="stale_study")
    return None


def _others_refusal(data: dict[str, Any]) -> FlaskResponse | None:
    """409 naming who else is connected, unless the caller confirmed the switch."""
    if not collab.active() or data.get("confirm") is True:
        return None
    names = collab.others(collab.actor())
    if not names:
        return None
    return err("Others are in this study.", 409, reason="others_connected", users=names)


def _forget_actor(_exc: BaseException | None = None) -> None:
    """teardown_request hook: request threads are reused, so clear the actor."""
    collab.set_actor(None)


def _announce_change(response):
    """after_request hook: tell other browsers which topic a write changed.

    Streamed and background work finishes after its response; those sites
    bump for themselves (clips, finished transcriptions, scan events).
    """
    if (
        collab.active()
        and request.method in _STATE_CHANGING_METHODS
        and response.status_code < 400
    ):
        topic = collab.topic_for(request.path)
        if topic:
            collab.bump(topic)
    return response


def _reject_cross_origin() -> FlaskResponse | None:
    """before_request hook: refuse state changes from another origin.

    A page open in any other tab can fire a simple cross-origin POST at this
    server and the browser sends it. Requests without ``Origin``/``Referer``
    (curl, the CLI) pass. A rebound hostname never gets here: the dispatcher
    refuses it, see :func:`_refuse_unknown_host`.
    """
    if request.method not in _STATE_CHANGING_METHODS:
        return None
    source = request.headers.get("Origin") or request.headers.get("Referer")
    if not source:
        return None
    if collab.same_origin(source, request.headers.get("Host", "")):
        return None
    return err("Cross-origin request refused", 403)


def _from_another_site() -> bool:
    """True when the browser says a page outside this server made the request.

    ``none`` is a typed URL, a bookmark or a link from another app. Clients that
    send no such header (curl, the CLI, browsers on a plain-http LAN address)
    count as ours.
    """
    return request.headers.get("Sec-Fetch-Site") in ("cross-site", "same-site")


def _reject_cross_site_read() -> FlaskResponse | None:
    """before_request hook: refuse API reads another site's page triggers.

    An image tag elsewhere could make this server cut thumbnails or hold a
    stream open, though that page never sees the answer. A link that opens in
    a tab still works; a frame or a speculative prefetch is no such link.
    """
    if (
        request.method in _STATE_CHANGING_METHODS
        or "/api/" not in request.path
        or not _from_another_site()
    ):
        return None
    if (
        request.headers.get("Sec-Fetch-Mode") == "navigate"
        and request.headers.get("Sec-Fetch-Dest") == "document"
        and "Sec-Purpose" not in request.headers
    ):
        return None
    return err("Cross-site request refused", 403, reason="cross_site")


def _profile_request_end(response):
    """after_request hook: accumulate per-route wall time under ``route <rule>``.

    Labeling by ``url_rule.rule`` (not path) bounds label cardinality to the
    app's ~200 rules and aggregates poll endpoints instead of spamming one
    line per hit — the totals view is the useful one for polls anyway. The
    response size rides along as ``bytes=`` so a cheap-but-bloated poll shows.
    """
    t0 = getattr(g, "_prof_t0", None)
    if t0 is None or request.url_rule is None:
        return response
    # Inspecting the profile must not show up in it.
    if not request.url_rule.rule.startswith("/api/profile"):
        # content_length is the header only; streamed bodies are counted by stream_span.
        profiling.add(
            f"route {request.url_rule.rule}",
            time.perf_counter() - t0,
            nbytes=response.content_length or 0,
            cpu=time.thread_time() - g._prof_c0,
        )
    return response


def _set_cache_headers(response):
    """after_request hook: apply content-type-aware caching to static assets.

    ``send_from_directory`` stamps a bare ``Cache-Control: no-cache`` by default
    (Werkzeug, when ``max_age`` is unset), which carries no real caching intent —
    normalize it per content type. Deliberate cache headers set by a route
    (thumbnails, SSE streams, video previews) are anything other than a bare
    ``no-cache`` and are preserved untouched.

    HTML/JS/CSS deliberately get ``no-cache`` (= revalidate each request,
    answered with cheap localhost 304s via the ETag/Last-Modified that
    ``send_from_directory`` already sets) rather than a TTL: a max-age on JS
    once let a browser run hour-old page scripts against fresh no-cache HTML
    after an update, which presents as "the fix didn't work" bug reports.
    Only SVG icons keep a real TTL — content-stable, requested in bulk.
    """
    existing = response.headers.get("Cache-Control")
    if existing and existing != "no-cache":
        return response
    ct = response.content_type or ""
    if ct.startswith(
        ("text/html", "text/css", "application/javascript", "text/javascript")
    ):
        response.headers["Cache-Control"] = "no-cache"
    elif ct.startswith("image/svg"):
        response.headers["Cache-Control"] = "public, max-age=86400"
    return response


def _init_combined_state(
    worksheet: Any = None,
    gspread_client: Any = None,
) -> None:
    """Wire every blueprint's process state for a combined-app launch.

    Split out of :func:`build_combined_app` so the state wiring can be re-run on
    its own, without also recompiling the app's ~200 Werkzeug URL rules — that
    compilation is ~90 % of an app build, and the tests reuse one app across a
    module while re-initialising state per test.

    Order matters: ``_init_studio_state`` populates the ``_sheet_context`` /
    ``_worksheet`` globals that every sibling initialiser below reads.
    """
    import composer_server
    import screenspace_server
    import transcripts_server
    import workflows_server

    try:
        _init_studio_state(worksheet)
    except ValueError:
        sys.exit(1)
    # CLI launches seed the meta and recents here; /api/spreadsheets/open does it itself.
    global _active_sheet_meta
    _active_sheet_meta = files.derive_sheet_meta(worksheet)
    # Before the sibling initialisers below, which resolve participants.
    _seed_filename_overrides(_active_sheet_meta)
    if gspread_client is not None:
        _google_auth.client = gspread_client
    if _active_sheet_meta is not None:
        start_settings.record_project_session(
            str(utils.get_effective_input_dir()),
            str(utils.get_effective_output_dir()),
            _active_sheet_meta,
        )
        global _active_project_source
        _active_project_source = _active_sheet_meta

    screenspace_server._init_screenspace_state(
        sheet_context=_sheet_context,
    )
    transcripts_server._init_transcripts_state(
        sheet_context=_sheet_context,
    )
    workflows_server._init_workflows_state(
        sheet_context=_sheet_context,
        worksheet=_worksheet,
    )
    composer_server._init_composer_state(
        sheet_context=_sheet_context,
    )

    # Inject the report agent's sheet/marks getters; import cycles rule out direct
    # imports.
    import thinking_agents

    thinking_agents.configure(
        observation_rows_getter=_sheet_observation_rows,
        participant_marks_getter=transcripts_server.marks_for_participant,
    )
    # Comments read lines, tasks and redaction through the blueprints that own them.
    collab_comments.configure(
        segments=transcripts_server.comment_segments,
        task=screenspace_server.task_for_comment,
        stash=_stash_for_comment,
        cut=composer_server.cut_for_comment,
        node=workflows_server.node_for_comment,
        placeholders=transcripts_server._agent_placeholders,
    )
    # Same seam: a permanent redaction rewrites every blueprint's in-memory copy.
    transcripts_server.configure_scrub(
        hooks=[
            _scrub_generated,
            workflows_server.scrub_strings,
            composer_server.scrub_strings,
            screenspace_server.scrub_strings,
            collab_comments.scrub_strings,
        ],
        busy=workflows_server.run_active,
    )

    # Last: an armed trigger's first poll must not run against half-initialized
    # sibling state.
    workflows_server._start_watch_thread()


# ---- Combined-app routes: Root-level status, profiling, and export routes. ----


def api_profile() -> FlaskResponse:
    """Profiling export for agents (``?reset=1`` brackets a window atomically).

    404 when profiling is off so a plain launch exposes nothing — the
    endpoint mirrors the ``--profile`` opt-in rather than adding its own.
    The payload is :func:`profiling.export`: ``labels`` plus the startup
    marks, peak RSS, dropped-label count, in-flight spans and environment.
    ``peak_rss_mb`` and ``startup`` record once per process; a reset cannot
    clear them.
    """
    if not config.PROFILING:
        return err("profiling is off (launch with --profile)", 404)
    reset = request.args.get("reset") == "1"
    # A link elsewhere may open this page, but never clear the numbers.
    if reset and _from_another_site():
        return err("Cross-site request refused", 403, reason="cross_site")
    return ok(**profiling.export(reset=reset))


def api_profile_deep() -> FlaskResponse:
    """The deep-profiled labels and whether each can be downloaded yet."""
    if not config.PROFILING:
        return err("profiling is off (launch with --profile)", 404)
    return ok(labels=profiling.deep_labels())


def api_profile_deep_file() -> FlaskResponse:
    """Download one label's merged cProfile stats (``?label=``) as a ``.prof``.

    409 while a span with that label is running: reading a profiler another
    thread is inside would stop it. Files land in the config dir's
    ``profiles/`` so the download survives the process.
    """
    if not config.PROFILING:
        return err("profiling is off (launch with --profile)", 404)
    label = request.args.get("label", "")
    entries = {entry["label"]: entry for entry in profiling.deep_labels()}
    if label not in entries:
        return err("Unknown deep-profile label", 404)
    if entries[label]["running"]:
        return err("Label is still running; try again", 409)
    written = profiling.deep_dump(start_settings.config_dir() / "profiles", [label])
    path = next((entry.get("path") for entry in written if entry.get("path")), None)
    if path is None:
        return err("Nothing recorded for that label", 404)
    return send_file(path, as_attachment=True, download_name=Path(path).name)


def api_profile_stacks() -> FlaskResponse:
    """The sampler's collapsed stacks as text (``?kind=cpu`` or ``wall``).

    404 unless the server runs with ``--profile-sample``. Paste the body into
    speedscope, or read it with ``sort -t' ' -k2 -n``.
    """
    if not config.PROFILE_SAMPLE:
        return err("sampling is off (launch with --profile-sample)", 404)
    kind = "wall" if request.args.get("kind") == "wall" else "cpu"
    return Response(profiling.sampler.folded(kind), mimetype="text/plain")


def status() -> Response:
    meta = _active_sheet_meta if _worksheet is not None else None
    mn = _current_mindnode_doc()
    return ok(
        sheet_loaded=_worksheet is not None,
        startup_notice=(_startup_notice or {}).get("message", ""),
        startup_notice_source=(_startup_notice or {}).get("source_type", ""),
        # What record_project_session last stored, so the overlay's
        # current-session key matches its recent-projects key.
        active_source=_active_project_source,
        mindnode_loaded=mn is not None,
        mindnode_label=(mn or {}).get("name", ""),
        mindnode_path=(mn or {}).get("path", ""),
        spreadsheet_label=_spreadsheet_label(),
        spreadsheet_type=(meta or {}).get("type", ""),
        spreadsheet_id_or_path=(meta or {}).get("id_or_path", ""),
        spreadsheet_worksheet=(meta or {}).get("worksheet", ""),
        input_dir=str(utils.get_effective_input_dir()),
        output_dir=str(utils.get_effective_output_dir()),
        videos_in_input=len(utils.discover_participant_videos()),
        version=utils.get_version(),
        # Native window: pages may offer "show on disk" actions.
        desktop=utils.GUI_LAUNCH and server_utils.is_local_request(),
        author=config.AUTHOR,
        license=config.LICENSE,
        repo_url=config.REPO_URL,
    )


def api_export_status() -> Response:
    """Report which exportable manifest sections are present.

    Used by the frontend to gate the Export quick action — if no
    sections exist there is nothing for ``write_export_bundle`` to write.
    """
    present = manifest.manifest_sections()
    screenspace = "screenspace" in present
    transcripts = "transcripts" in present
    return ok(
        screenspace=screenspace,
        transcripts=transcripts,
        any=screenspace or transcripts,
    )


def api_export() -> FlaskResponse:
    """Write the same JSON+CSV bundle the ``--export`` CLI flag produces."""
    import data_export
    import screenspace_server
    import transcripts_server

    # The export reads clipgen.json; write out edits still in the debounce.
    screenspace_server._flush_pending_persist()
    transcripts_server._flush_pending_persist()
    output_dir = Path(utils.get_effective_output_dir())
    try:
        written = data_export.write_export_bundle()
    except Exception as exc:
        return err(str(exc), 500)
    if not written:
        return err(
            f"Nothing to export: no Screenspace or Transcript manifest in {output_dir}. "
            "Run a Screenspace scan or transcribe a video first.",
            404,
        )
    return ok(
        written=[p.name for p in written],
        output_dir=str(output_dir),
    )


# ---- Combined-app routes: Start overlay: directories, spreadsheet picker, sessions, About tab. ----


def api_dirs_get() -> Response:
    s = start_settings.load_start_settings()
    return ok(
        input=str(utils.get_effective_input_dir()),
        output=str(utils.get_effective_output_dir()),
        recent_inputs=s.get("recent_inputs", []),
        recent_outputs=s.get("recent_outputs", []),
    )


def api_dirs_post() -> FlaskResponse:
    import composer_server
    import screenspace_server
    import transcripts_server
    import workflows_server

    data = request.get_json(silent=True) or {}
    new_input = data.get("input")
    new_output = data.get("output")
    errors: dict[str, str] = {}

    if _generation_busy():
        return err("Wait for generation to finish first.", 409)
    moving = new_output is not None and str(utils.get_effective_output_dir()) != str(
        Path(str(new_output)).expanduser()
    )
    input_moving = new_input is not None and str(
        utils.get_effective_input_dir()
    ) != str(Path(str(new_input)).expanduser())
    if moving or input_moving:
        refusal = _others_refusal(data)
        if refusal is not None:
            return refusal
    moved = False
    # Live work would land its results in the wrong folder.
    if moving and _tool_work_busy():
        return err(_TOOL_BUSY_MESSAGE, 409)

    if new_input is not None:
        p = Path(str(new_input)).expanduser()
        if not p.is_dir():
            errors["input"] = f"Input directory does not exist: {p}"
        else:
            input_moved = str(utils.get_effective_input_dir()) != str(p)
            moved = moved or input_moved
            with config.SETTINGS_LOCK:
                config.INPUT_DIR = str(p)
            start_settings.record_recent_input(str(p))
            # The new-video trigger's baseline belongs to the old folder.
            if input_moved:
                workflows_server._seed_watch_seen("new_video")

    if new_output is not None:
        p = Path(str(new_output)).expanduser()
        try:
            p.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            errors["output"] = f"Could not create output directory: {exc}"
        else:
            moved = moved or moving
            if moving:
                # Debounced writes belong to the old folder.
                screenspace_server._flush_pending_persist()
                transcripts_server._flush_pending_persist()
            with config.SETTINGS_LOCK:
                config.OUTPUT_DIR = str(p)
            start_settings.record_recent_output(str(p))
            # Every tool holds the old folder's state; the next save would overwrite.
            if moving:
                _revalidate_cards()
                _load_generated_output()
                screenspace_server._init_screenspace_state(sheet_context=_sheet_context)
                transcripts_server._init_transcripts_state(sheet_context=_sheet_context)
                workflows_server._init_workflows_state(
                    sheet_context=_sheet_context,
                    worksheet=_worksheet,
                    keep_video_watch=True,
                )
                composer_server._init_composer_state(sheet_context=_sheet_context)

    # Announce what actually moved, also when the other folder was refused.
    if moved:
        collab.announce_study()
    if errors:
        return err("Folder error", 400, errors=errors)
    return api_dirs_get()


def api_spreadsheets_excel() -> Response:
    input_dir = Path(utils.get_effective_input_dir())
    files_list: list[dict[str, Any]] = []
    if input_dir.is_dir():
        for p in sorted(input_dir.glob("*.xlsx")):
            if p.name.startswith("~$"):
                continue
            try:
                modified = p.stat().st_mtime
            except OSError:
                modified = 0.0
            files_list.append({"path": str(p), "name": p.name, "modified": modified})
    return ok(input_dir=str(input_dir), files=files_list)


def api_spreadsheets_mindnode() -> Response:
    """List ``.mindnode`` bundles in the input dir for the Start overlay."""
    import mindnode

    input_dir = Path(utils.get_effective_input_dir())
    return ok(input_dir=str(input_dir), files=mindnode.find_documents(input_dir))


def _preview_base_dir(raw: str | None) -> Path:
    """The typed input dir when set, else the effective one."""
    return Path(raw).expanduser() if raw else utils.get_effective_input_dir()


def api_spreadsheets_mindnode_preview() -> FlaskResponse:
    """Summarize a ``.mindnode`` document before it is opened.

    Read-only counterpart to ``/api/spreadsheets/preview``: parses the
    bundle without touching module state so the Start overlay can show what
    the map holds while the user is still choosing. Carries the same
    editable ``sources`` rows and ``unmatched`` datalist as the spreadsheet
    preview — a mind map has no Filename row, so an override set here is the
    *only* way to point a participant at differently-named footage.
    """
    import mindnode

    path = (request.args.get("path") or "").strip()
    input_dir = (request.args.get("input_dir") or "").strip()
    if not path:
        return err("Required: path")
    try:
        doc = mindnode.parse_document(path)
    except ValueError as exc:
        return err(str(exc), 400)
    base_dir = _preview_base_dir(input_dir)
    rows, unmatched = _preview_source_rows(
        doc["study"],
        list(doc["participants"]),
        {},
        start_settings.filename_overrides("mindnode", path, ""),
        base_dir,
    )
    return ok(
        study=doc["study"],
        roots=doc["roots"],
        participants=doc["participants"],
        categories=sorted({n["category"] for n in doc["notes"] if n["category"]}),
        notes=len(doc["notes"]),
        with_times=doc["with_times"],
        without_times=doc["without_times"],
        has_preview=(Path(path) / mindnode.PREVIEW_RELPATH).is_file(),
        sources=rows,
        unmatched=unmatched,
    )


def api_spreadsheets_mindnode_thumb() -> FlaskResponse:
    """Serve a ``.mindnode`` bundle's own QuickLook render of the map."""
    import mindnode

    path = (request.args.get("path") or "").strip()
    thumb = Path(path) / mindnode.PREVIEW_RELPATH if path else None
    if thumb is None or not thumb.is_file():
        return err("No preview in this document", 404)
    return send_file(str(thumb), mimetype="image/jpeg")


def _google_signed_out(remote: bool) -> Response:
    """The picker's signed-out payload, with setup help for the host only."""
    if remote:
        # A guest sees no setup guidance: it names paths on the host.
        return ok(authenticated=False, auth_in_flight=False, auth_error="", sheets=[])
    import cli as _cli

    # Searched paths and setup link ride the unauthenticated response; windowed
    # launches have no stdout.
    return ok(
        authenticated=False,
        auth_in_flight=_google_auth.in_flight,
        auth_error=_google_auth.error,
        sheets=[],
        credentials_filename=_cli.CREDENTIALS_FILENAME,
        credentials_paths=[str(p) for p in _cli.credentials_search_paths()],
        credentials_found=str(_cli.resolve_credentials_path() or ""),
        credentials_guide_url="https://docs.gspread.org/en/latest/oauth2.html",
    )


def api_spreadsheets_google() -> Response:
    """List the account's spreadsheets for the Start overlay picker.

    Served from the ``_cached_spreadsheet_meta`` TTL cache; ``?refresh=true``
    (the picker's Refresh button) re-lists from Drive so a spreadsheet created
    mid-session shows up without waiting out the TTL.
    """
    remote = not server_utils.is_local_request()
    if _google_auth.client is None:
        return _google_signed_out(remote)
    if remote and not _open_google_sheet():
        # A guest may use only the open sheet, so there is nothing to ask Google.
        return ok(authenticated=True, auth_in_flight=False, auth_error="", sheets=[])
    try:
        metas = _cached_spreadsheet_meta(force=request.args.get("refresh") == "true")
    except Exception as exc:
        message = _google_failure(exc)
        if _google_auth.client is None:
            return _google_signed_out(remote)
        return ok(
            authenticated=True,
            auth_in_flight=False,
            auth_error=message,
            sheets=[],
        )
    if remote:
        # A guest may use only the sheet that is open.
        metas = [m for m in metas if m["name"] == _open_google_sheet()]
    # id stays the name for open-by-name; modifiedTime (Drive ISO-8601) feeds the
    # "Edited …" sub-line.
    return ok(
        authenticated=True,
        auth_in_flight=False,
        auth_error="",
        sheets=[
            {
                "name": m["name"],
                "id": m["name"],
                "modifiedTime": m.get("modifiedTime", ""),
            }
            for m in metas
        ],
    )


def api_spreadsheets_worksheets() -> Response:
    """List a spreadsheet's worksheet titles for the Start overlay dropdown.

    Query params: ``type`` ('google'|'excel') and ``id_or_path``. Returns
    ``{worksheets: [titles…], recommended: "<title>"}``. ``recommended`` is
    the priority auto-pick the open path would use when no tab is chosen.
    Fetched once per selection; the client caches by ``type|id_or_path``.
    """
    type_ = (request.args.get("type") or "").strip()
    id_or_path = (request.args.get("id_or_path") or "").strip()
    if type_ not in ("google", "excel") or not id_or_path:
        return err("Required: type ('google'|'excel') and id_or_path")

    titles: list[str] = []
    recommended = ""
    try:
        if type_ == "excel":
            import excel_io

            titles, recommended = excel_io.list_worksheet_titles(id_or_path)
        else:
            if _google_auth.client is None:
                return err("Not authenticated with Google.")
            import app as _app

            # A URL needs no Drive listing (see 35a7a606); only name lookups do.
            doc_list = (
                None
                if id_or_path.startswith(("http://", "https://"))
                else _spreadsheet_names_for(id_or_path)
            )
            titles, recommended = _app.list_worksheet_titles(
                _google_auth.client, id_or_path, doc_list=doc_list
            )
    except Exception as exc:
        return err(_google_failure(exc), 500)
    return ok(worksheets=titles, recommended=recommended)


def api_spreadsheets_preview() -> Response:
    """Preview the source-video filenames a spreadsheet will expect.

    Query params: ``type`` ('google'|'excel'), ``id_or_path``, optional
    ``worksheet``, and optional ``input_dir`` (the Start overlay's *typed*
    folder, which is not yet the server's effective input dir). Returns
    ``{study, worksheet, unmatched, participants: [{id, filenames, found,
    override, override_value, sheet_value}]}`` — the names
    ``files.resolve_source_video_paths`` will look for, and whether they are
    on disk, so a naming mismatch surfaces before the workspace is opened.
    Each row is editable: see ``/api/spreadsheets/preview/override``.

    Read-only: builds a throwaway :class:`SheetContext` and never calls
    ``_swap_worksheet``, so the active sheet is untouched.

    Cost: one spreadsheet read (``get_all_values``) per (sheet, worksheet)
    pair, duplicating the read ``/api/spreadsheets/open`` does moments later.
    That duplication is deliberate — handing the parsed context off to the
    open path would mean threading it through ``_swap_worksheet`` /
    ``_init_studio_state`` (atomic swap, rollback contract) and opening a
    staleness window between preview and open. The client caches per
    ``type|id_or_path|worksheet|input_dir`` and must never poll this route.
    """
    type_ = (request.args.get("type") or "").strip()
    id_or_path = (request.args.get("id_or_path") or "").strip()
    worksheet = (request.args.get("worksheet") or "").strip() or None
    input_dir = (request.args.get("input_dir") or "").strip()
    if type_ not in ("google", "excel") or not id_or_path:
        return err("Required: type ('google'|'excel') and id_or_path")
    if type_ == "google" and _google_auth.client is None:
        return err("Not authenticated with Google.")

    try:
        ws, _label = _open_worksheet_for(type_, id_or_path, worksheet)
        if ws is None:
            return err("Could not open spreadsheet", 404)
        ctx = spreadsheet.build_sheet_context(ws)
    except Exception as exc:
        return err(_google_failure(exc), 500)
    if ctx is None:
        return err(
            "Could not read participants from this worksheet — check that it "
            "has ID, Observation and Category headers and P/G participant "
            "columns."
        )

    participants = spreadsheet.get_participant_list(
        ctx.header_row, ctx.id_cell, ctx.num_participants
    )
    # Sheet Filename row only; user overrides belong to the previewed identity,
    # not config.FILENAME_OVERRIDES.
    sheet_overrides = spreadsheet.participant_filename_overrides(ctx, {})
    loaded_worksheet = getattr(ws, "title", "") or (worksheet or "")
    user_overrides = start_settings.filename_overrides(
        type_, id_or_path, loaded_worksheet
    )
    base_dir = _preview_base_dir(input_dir)
    rows, unmatched = _preview_source_rows(
        ctx.study_name, participants, sheet_overrides, user_overrides, base_dir
    )
    return ok(
        study=ctx.study_name,
        worksheet=loaded_worksheet,
        participants=rows,
        unmatched=unmatched,
    )


def api_spreadsheets_preview_override() -> FlaskResponse:
    """Set (or clear) one participant's source-video filename override.

    Body: ``{type, id_or_path, worksheet, participant, filename, study,
    sheet_value, input_dir}``. An empty *filename* clears the override and
    the participant falls back to *sheet_value* (the sheet's Filename row)
    or ``{study}_{participant}.mp4``.

    Deliberately does not re-read the spreadsheet: the preview it belongs to
    costs a ``get_all_values`` (rate-limited on Google) while re-resolving a
    path is pure disk work, so *study* and *sheet_value* are echoed back
    from the preview payload the client already holds. They only affect what
    this route reports — the authoritative resolution happens against the
    real sheet when the workspace opens.
    """
    data = request.get_json(silent=True) or {}
    type_ = (data.get("type") or "").strip()
    id_or_path = (data.get("id_or_path") or "").strip()
    worksheet = (data.get("worksheet") or "").strip()
    participant = (data.get("participant") or "").strip()
    filename = (data.get("filename") or "").strip()
    study = (data.get("study") or "").strip()
    sheet_value = (data.get("sheet_value") or "").strip()
    input_dir = (data.get("input_dir") or "").strip()
    if type_ not in ("google", "excel", "mindnode") or not id_or_path:
        return err("Required: type ('google'|'excel'|'mindnode') and id_or_path")
    if not participant:
        return err("Required: participant")

    user_overrides = start_settings.set_filename_override(
        type_, id_or_path, worksheet, participant, filename
    )
    # If this source is open, re-seed so the blueprints' cached participant lists
    # pick it up.
    active = _active_project_source
    if (
        active
        and active.get("type") == type_
        and active.get("id_or_path") == id_or_path
        and (active.get("worksheet") or "") == worksheet
    ):
        _seed_filename_overrides(active)

    base_dir = _preview_base_dir(input_dir)
    # Recompute this participant's row only; a one-entry-stale datalist isn't
    # worth a full preview read.
    rows, _unmatched = _preview_source_rows(
        study,
        [participant],
        {participant: sheet_value or None},
        user_overrides,
        base_dir,
    )
    return ok(row=rows[0])


def api_spreadsheets_google_auth() -> FlaskResponse:
    with _google_auth.lock:
        if _google_auth.in_flight:
            return ok(started=False, in_flight=True)
        if _google_auth.client is not None:
            return ok(started=False, authenticated=True)
        _google_auth.in_flight = True
        _google_auth.error = ""

    def _run_auth() -> None:
        try:
            import cli as _cli

            if _google_auth.expired:
                # gspread would reuse the rejected token instead of asking again.
                _cli.forget_google_token()
                _google_auth.expired = False
            client = _cli.authenticate_google()
            if client is None:
                # Missing credentials.json is a setup step, not a broken file; the
                # overlay expands on each.
                _google_auth.error = (
                    "No credentials.json found."
                    if _cli.resolve_credentials_path() is None
                    else "Google sign-in failed — credentials.json was found "
                    "but could not be used."
                )
            else:
                _google_auth.client = client
                # A different account may have signed in; the previous
                # account's spreadsheet listing must not survive.
                _invalidate_spreadsheet_meta()
        except Exception as exc:
            # Daemon-thread exceptions otherwise vanish; surface to logs
            # so a misconfigured credentials.json is debuggable.
            utils.error_print(f"Google auth thread failed: {exc}")
            _google_auth.error = str(exc)
        finally:
            _google_auth.in_flight = False

    threading.Thread(target=_run_auth, daemon=True).start()
    return ok(started=True, in_flight=True), 202


def api_spreadsheets_open() -> FlaskResponse:
    data = request.get_json(silent=True) or {}
    type_ = data.get("type", "")
    id_or_path = (data.get("id_or_path") or "").strip()
    worksheet = (data.get("worksheet") or "").strip() or None
    if type_ not in ("google", "excel", "mindnode") or not id_or_path:
        return err("Required: type ('google'|'excel'|'mindnode') and id_or_path")
    # None keeps any stored name; only the Start overlay sends project_name.
    project_name = data.get("project_name")
    if project_name is not None and not isinstance(project_name, str):
        return err("project_name must be a string")

    if _generation_busy():
        return err(
            "Generation is in progress — wait for it to finish "
            "before switching spreadsheets.",
            409,
        )
    refusal = _others_refusal(data)
    if refusal is not None:
        return refusal
    if type_ == "mindnode":
        return _open_mindnode(id_or_path, project_name)
    # A swap retires the scan and transcript workers.
    if _tool_work_busy():
        return err(_TOOL_BUSY_MESSAGE, 409)
    if type_ == "google" and _google_auth.client is None:
        return err("Not authenticated with Google — click 'Connect Google' first.")

    new_ws: Any = None
    label = ""
    try:
        new_ws, label = _open_worksheet_for(type_, id_or_path, worksheet)
    except Exception as exc:
        return err(_google_failure(exc), 500)

    if new_ws is None:
        return err("Could not open spreadsheet", 404)

    # Record the worksheet actually loaded (after auto-pick) so recents restore
    # the exact tab.
    loaded_worksheet = getattr(new_ws, "title", "") or (worksheet or "")
    source = {
        "type": type_,
        "id_or_path": id_or_path,
        "label": label,
        "worksheet": loaded_worksheet,
    }
    # Seed before the swap: blueprint re-inits resolve participants. Restored if
    # the swap fails.
    prev_overrides = config.FILENAME_OVERRIDES
    _seed_filename_overrides(source)
    try:
        _swap_worksheet(new_ws)
    except Exception as exc:
        with config.SETTINGS_LOCK:
            config.FILENAME_OVERRIDES = prev_overrides
        if isinstance(exc, ValueError):
            return err(str(exc), 500)
        raise
    start_settings.record_recent_spreadsheet(type_, id_or_path, label, loaded_worksheet)
    start_settings.record_project_session(
        str(utils.get_effective_input_dir()),
        str(utils.get_effective_output_dir()),
        source,
        name=project_name,
    )
    global _active_sheet_meta, _active_project_source, _startup_notice
    _active_sheet_meta = dict(source)
    _active_project_source = source
    # A sheet is open now — whatever the boot build failed to open is moot.
    _startup_notice = None
    collab.announce_study()
    return ok(
        sheet_loaded=True,
        spreadsheet_label=_spreadsheet_label(),
    )


def api_spreadsheets_close() -> FlaskResponse:
    global _active_sheet_meta, _mindnode_doc, _active_project_source
    if _generation_busy():
        return err("Generation is in progress — wait for it to finish.", 409)
    data = request.get_json(silent=True) or {}
    refusal = _others_refusal(data)
    if refusal is not None:
        return refusal
    # A mind map is an independent source; close whichever the overlay actually means.
    if data.get("type") == "mindnode":
        with _mindnode_lock:
            _mindnode_doc = None
        # Whatever is still open becomes the session's source again.
        _active_project_source = _active_sheet_meta
        _seed_filename_overrides(_active_project_source)
        collab.announce_study()
        return ok(sheet_loaded=_worksheet is not None, mindnode_loaded=False)
    if _tool_work_busy():
        return err(_TOOL_BUSY_MESSAGE, 409)
    _swap_worksheet(None)
    _active_sheet_meta = None
    _active_project_source = _mindnode_source()
    _seed_filename_overrides(_active_project_source)
    collab.announce_study()
    return ok(sheet_loaded=False, mindnode_loaded=_current_mindnode_doc() is not None)


def api_folder_picker() -> Response:
    """Open the host OS's native folder picker and return the chosen path.

    Called by the Start overlay's Browse buttons. Returns
    ``{ok: True, path: "/…"}`` on confirm, ``{ok: True, path: None}`` when
    the user cancels or the platform has no dialog available.
    """
    data = request.get_json(silent=True) or {}
    initial = (data.get("initial") or "").strip()
    path = native_dialogs.open_native_folder_picker(initial)
    return ok(path=path)


def api_sessions_record() -> FlaskResponse:
    """Record an "Open workspace" session — used by the no-spreadsheet path.

    The Google/Excel paths already record via api_spreadsheets_open after a
    successful sheet open; this endpoint covers the case where the user
    clicks "Open workspace" on the "No spreadsheet" tab.

    An omitted ``name`` leaves any stored project name alone; ``""`` clears
    it. See :func:`start_settings.record_project_session`.
    """
    data = request.get_json(silent=True) or {}
    input_raw = data.get("input")
    output_raw = data.get("output")
    if input_raw is not None and not isinstance(input_raw, str):
        return err("input must be a string")
    if output_raw is not None and not isinstance(output_raw, str):
        return err("output must be a string")
    input_dir = (input_raw or "").strip()
    output_dir = (output_raw or "").strip()

    name_raw = data.get("name")
    if name_raw is not None and not isinstance(name_raw, str):
        return err("name must be a string")

    spreadsheet_payload = data.get("spreadsheet")
    spreadsheet_dict: dict[str, Any] | None = None
    if spreadsheet_payload is not None:
        if not isinstance(spreadsheet_payload, dict):
            return err("spreadsheet must be an object or null")
        ss_type = (spreadsheet_payload.get("type") or "").strip()
        ss_id = (spreadsheet_payload.get("id_or_path") or "").strip()
        ss_label = (spreadsheet_payload.get("label") or "").strip()
        if ss_type not in ("google", "excel"):
            return err("spreadsheet.type must be 'google' or 'excel'")
        if not ss_id:
            return err("spreadsheet.id_or_path is required")
        spreadsheet_dict = {
            "type": ss_type,
            "id_or_path": ss_id,
            "label": ss_label or ss_id,
        }
    start_settings.record_project_session(
        input_dir or str(utils.get_effective_input_dir()),
        output_dir or str(utils.get_effective_output_dir()),
        spreadsheet_dict,
        name=name_raw,
    )
    return ok()


def api_changelog() -> Response:
    import changelog

    return ok(entries=changelog.load_entries())


def api_licenses() -> Response:
    # SUMMARY table only; `--licenses` prints the whole ~100 KB notice.
    import licenses

    return ok(components=licenses.load_components())


def api_start_settings_get() -> Response:
    settings = start_settings.load_start_settings()
    if not server_utils.is_local_request():
        # Recents, saved hosts and overrides name places on the host; a guest gets none.
        settings = {k: settings[k] for k in ("persist_enabled", "remember_window")}
    # `desktop` gates the window-rect toggle: a browser tab has no window to remember.
    return ok(
        settings=settings,
        desktop=utils.GUI_LAUNCH and server_utils.is_local_request(),
        # Drives the overlay's first-run AI question.
        ai={
            "choice_made": config.AI_CHOICE_MADE,
            "enabled": config.AI_ENABLED,
            "transcription": config.AI_TRANSCRIPTION_ENABLED,
        },
    )


def api_start_settings_post() -> FlaskResponse:
    data = request.get_json(silent=True) or {}
    if "persist_enabled" in data:
        start_settings.set_persist_enabled(bool(data["persist_enabled"]))
    if "remember_window" in data:
        start_settings.set_remember_window(bool(data["remember_window"]))
    return ok(settings=start_settings.load_start_settings())


_JOIN_REFUSALS = {
    "unreachable": "Could not reach that host. Check the address and network.",
    "collab_off": "Sharing is off on that host. Ask them to turn it on.",
    "unknown_host": "That host refuses this name. Use its IP address.",
    "not_clipgen": "That address is not a clipgen host.",
    "self": "That is this computer.",
}


def api_remote_hosts_connect() -> FlaskResponse:
    """Check a host shares before the browser joins it; save it on success."""
    data = request.get_json(silent=True) or {}
    url = collab.host_url(str(data.get("host") or ""))
    if url is None:
        return err("Enter a host address.", 400, reason="bad_host")
    info, reason = collab.probe_host(url)
    if info is None:
        return err(_JOIN_REFUSALS[reason], 400, reason=reason)
    # The host saw this request as its own: joining it would not make a guest.
    if info.get("is_host"):
        return err(_JOIN_REFUSALS["self"], 400, reason="self")
    name = str(info.get("name") or "")[:80]
    hosts = start_settings.record_remote_host(url, name)
    return ok(url=url + "/", hosts=hosts)


def api_remote_hosts_forget() -> FlaskResponse:
    data = request.get_json(silent=True) or {}
    return ok(hosts=start_settings.forget_remote_host(str(data.get("url") or "")))


# ---- Combined-app routes: Self-update (frozen desktop app only). ----


def api_update_status() -> Response:
    import updater

    return ok(**updater.status())


def api_update_check() -> FlaskResponse:
    """Refresh from GitHub on a thread; ``force`` bypasses the cooldown."""
    import updater

    if not updater.is_supported():
        return ok(**updater.status())
    data = request.get_json(silent=True) or {}
    force = bool(data.get("force"))
    # The phase flips before the reply so the page's poller sees "checking".
    if updater.start_check(force=force):
        threading.Thread(
            target=updater.finish_check,
            kwargs={"force": force},
            daemon=True,
            name="update-check",
        ).start()
    return ok(**updater.status())


def api_update_download() -> FlaskResponse:
    import updater

    if not updater.start_download():
        return err("No update to download", 409)
    threading.Thread(
        target=updater.finish_download, daemon=True, name="update-download"
    ).start()
    return ok(**updater.status())


def api_update_apply() -> FlaskResponse:
    """Install the downloaded update; the app quits and relaunches."""
    import updater

    if not updater.start_apply():
        return err("No downloaded update to install", 409)
    threading.Thread(
        target=updater.finish_apply, daemon=True, name="update-apply"
    ).start()
    return ok(**updater.status())


def api_update_skip() -> FlaskResponse:
    import updater

    if not updater.skip_version():
        return err("No update to skip", 409)
    return ok(**updater.status())


def api_update_reveal() -> FlaskResponse:
    import updater

    if not updater.reveal_download():
        return err("No downloaded update to show", 404)
    return ok(**updater.status())


# ---- Combined-app routes: Shared settings routes every page needs, re-mounted at root. ----


def combined_settings_reveal() -> FlaskResponse:
    """Show the settings file in the OS file browser.

    Takes no arguments — the path is server-side only. When every setting is
    at its default the file does not exist, so the config dir is revealed
    instead (created first, or there would be nothing to open).
    """
    path = _studio_settings_path()
    if not path.is_file():
        path = path.parent
        try:
            path.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            return err(f"Could not open the folder: {exc}")
    if not native_dialogs.reveal_in_file_manager(path):
        return err("Could not open the folder")
    return ok(path=str(path))


def combined_llm_reveal() -> FlaskResponse:
    """Show a downloaded model's GGUF in the OS file browser.

    Ollama-installed models have no file in the models dir until they are
    selected, so those reveal their blob in Ollama's own store.
    """
    import llm_client

    name = str((request.get_json(silent=True) or {}).get("model", "")).strip()
    if not name:
        return err("Missing model")
    path = llm_client.model_path(name)
    if path is None:
        return err("Model not found", 404)
    if not native_dialogs.reveal_in_file_manager(path):
        return err("Could not open the folder")
    return ok(path=str(path))


def _register_settings_routes(combined: Flask) -> None:
    """Shared settings routes every page needs, re-mounted at root."""
    import transcripts_server

    for rule, endpoint, view, methods in (
        ("/api/settings", "combined_settings_get", api_settings_get, ["GET"]),
        ("/api/settings", "combined_settings_put", api_settings_put, ["PUT"]),
        ("/api/titlecards", "combined_titlecards_list", api_titlecards_list, ["GET"]),
        (
            "/api/titlecards/default/<kind>",
            "combined_titlecard_default",
            api_titlecard_default,
            ["GET"],
        ),
        (
            "/api/titlecards/image/<path:name>",
            "combined_titlecard_image",
            api_titlecard_image,
            ["GET"],
        ),
        (
            "/api/titlecards/upload",
            "combined_titlecard_upload",
            api_titlecard_upload,
            ["POST"],
        ),
        (
            "/api/titlecards/image/<path:name>",
            "combined_titlecard_delete",
            api_titlecard_delete,
            ["DELETE"],
        ),
        (
            "/api/models/llm/<name>",
            "combined_llm_delete",
            transcripts_server.api_llm_delete,
            ["DELETE"],
        ),
        (
            "/api/models/llm/download",
            "combined_llm_download",
            transcripts_server.api_llm_download,
            ["POST"],
        ),
        (
            "/api/models/llm/download-status",
            "combined_llm_download_status",
            transcripts_server.api_llm_download_status,
            ["GET"],
        ),
        (
            "/api/models/llm/projector/download",
            "combined_projector_download",
            transcripts_server.api_projector_download,
            ["POST"],
        ),
        (
            "/api/models/llm/projector/download-status",
            "combined_projector_download_status",
            transcripts_server.api_projector_download_status,
            ["GET"],
        ),
        (
            "/api/models/llm/projector/<name>",
            "combined_projector_delete",
            transcripts_server.api_projector_delete,
            ["DELETE"],
        ),
        (
            "/api/models/redact/download",
            "combined_redact_download",
            transcripts_server.api_redact_download,
            ["POST"],
        ),
        (
            "/api/models/redact/download-status",
            "combined_redact_download_status",
            transcripts_server.api_redact_download_status,
            ["GET"],
        ),
        (
            "/api/models/redact",
            "combined_redact_delete",
            transcripts_server.api_redact_delete,
            ["DELETE"],
        ),
        (
            "/api/models/downloaded",
            "combined_models_downloaded",
            transcripts_server.api_models_downloaded,
            ["GET"],
        ),
        (
            "/api/models/downloaded/<kind>",
            "combined_models_remove",
            transcripts_server.api_models_remove,
            ["DELETE"],
        ),
    ):
        combined.add_url_rule(rule, endpoint, view, methods=methods)


# ---- Combined-app routes: Local LLM model discovery. ----


def api_models() -> Response:
    import hardware
    import llm_client
    import thinking_agents
    import transcripts

    hw = hardware.profile()

    whisper_models = [
        {
            "name": m["name"],
            "size_mb": m["size_mb"],
            "description": m["description"],
            "license": m["license"],
            "license_url": m["license_url"],
            "selected": m["name"] == config.TRANSCRIBE_MODEL,
            "cached": transcripts.is_whisper_model_cached(m["name"]),
        }
        for m in transcripts.WHISPER_MODELS
    ]

    # A filesystem scan, so the catalog answers even with the server down.
    raw = llm_client.list_models()
    # Models the router already refused; an Ollama-converted GGUF looks fine until
    # llama.cpp reads it.
    failures = llm_client.load_failures()
    # Empty outside the catalog: a hand-dropped GGUF has no repo to link.
    llm_models = [
        {
            "name": m["name"],
            "label": llm_client.model_label(m["name"]),
            "model_url": llm_client.model_card_url(m["name"]),
            "size_mb": round(m["size_bytes"] / (1024 * 1024)),
            "unusable": failures.get(m["name"], ""),
            "fit": llm_client.model_fit(
                m["name"], round(m["size_bytes"] / (1024 * 1024)), hw
            ),
            "source": m.get("source", "local"),
            "vision": llm_client.projector_info(m["name"]),
            **llm_client.model_license(m["name"]),
        }
        for m in raw
    ]
    size_by_stem: dict[str, int] = {
        str(m["name"]): round(int(m["size_bytes"]) / (1024 * 1024)) for m in raw
    }
    # Curated downloads; installed flips the settings row to "Downloaded".
    llm_suggested = [
        {
            "name": m["name"],
            "label": m["label"],
            "model_url": llm_client.model_card_url(m["name"]),
            "stem": llm_client.model_name(m["name"]),
            "size_mb": m["size_mb"],
            "rank": m["rank"],
            "description": m["description"],
            "installed": llm_client.is_model_installed(m["name"], raw),
            "unusable": failures.get(llm_client.model_name(m["name"]), ""),
            "fit": llm_client.model_fit(m["name"], m["size_mb"], hw),
            "vision": llm_client.projector_info(m["name"]),
            "license": m["license"],
            "license_url": m["license_url"],
        }
        for m in llm_client.SUGGESTED_MODELS
    ]
    for m in llm_client.SUGGESTED_MODELS:
        size_by_stem.setdefault(llm_client.model_name(m["name"]), int(m["size_mb"]))

    # Per-agent model + install status, so the UI can confirm downloads before running.
    llm_agents = []
    for a in thinking_agents.AGENTS:
        model = thinking_agents.resolve_model(a)
        llm_agents.append(
            {
                "key": a["key"],
                "model": model,
                "label": llm_client.model_label(model),
                "model_url": llm_client.model_card_url(model),
                **llm_client.model_license(model),
                "installed": llm_client.is_model_installed(model, raw),
                "unusable": failures.get(llm_client.model_name(model), ""),
                # Unknown size (a hand-dropped, absent file) reads as unknown fit.
                "fit": llm_client.model_fit(
                    model, size_by_stem[llm_client.model_name(model)], hw
                )
                if llm_client.model_name(model) in size_by_stem
                else {"level": "unknown", "need_mb": 0, "usable_mb": 0},
            }
        )

    return ok(
        whisper={"models": whisper_models},
        redact={
            "installed": redact.is_redact_model_available(),
            "size_mb": redact.MODEL_SIZE_MB,
            "tag": redact.MODEL_TAG,
            "model_url": redact.MODEL_URL,
            "vendor_url": redact.VENDOR_URL,
            "license": redact.LICENSE_NAME,
            "license_url": redact.LICENSE_URL,
        },
        llm={
            "available": llm_client.is_available(),
            # "not installed" and "not running" need opposite advice; `available`
            # alone can't tell them apart.
            "installed": llm_client.is_installed(),
            "install_hint": llm_client.install_guidance_lines(),
            "models": llm_models,
            "suggested": llm_suggested,
            "agents": llm_agents,
            "base_url": config.LLM_BASE_URL,
            "vision_enabled": config.LLM_VISION_ENABLED,
            "hardware": dict(hw, note=llm_client.fit_note(hw)),
            "recommended": llm_client.recommend_model(hw),
        },
    )


def api_agent_status() -> Response:
    """Agent access state and recent tool calls, for the page itself.

    The pages carry no agent token, so this sits outside ``/agent/``. ``since``
    is the activity cursor; ``command`` starts the MCP server for this project.
    """
    import agent_tools

    if getattr(sys, "frozen", False):
        launch = [sys.executable]
    else:
        root = utils.get_bundled_assets_root()
        launch = ["uv", "run", "--project", str(root), str(root / "clipgen.py")]
    launch += ["--mcp", "-i", str(utils.get_effective_input_dir())]
    launch += ["-o", str(utils.get_effective_output_dir())]
    quote = subprocess.list2cmdline if sys.platform == "win32" else shlex.join
    return ok(
        access=utils.agent_access_on(),
        # A --serve run holds access on; the switch cannot turn it off.
        forced=config.AGENT_ACCESS_FORCED,
        # The command holds host paths and only runs on the host.
        command=quote(launch) if server_utils.is_local_request() else "",
        activity=agent_tools.recent_activity(request.args.get("since", 0, type=int)),
        # Below the page's cursor means the server restarted.
        activity_seq=agent_tools.activity_seq(),
    )


def api_collab_info() -> Response:
    """Sharing state for Settings → Collaboration.

    ``urls`` are what a colleague opens. ``pending_restart`` means the switch is
    on but the socket is still bound to loopback: only a launch binds it.
    """
    # The listening port, not the Host header a proxy or test may rewrite.
    port = str(request.environ.get("SERVER_PORT") or "")
    return ok(
        active=collab.active(),
        # A network --host holds sharing on; the switch cannot turn it off.
        forced=config.COLLAB_FORCED,
        shared=collab.shared(),
        pending_restart=collab.active() and not collab.shared(),
        urls=collab.share_urls(int(port)) if port.isdigit() else [],
        is_host=server_utils.is_local_request(),
        # Labels this host in a guest's saved-host list.
        name=socket.gethostname(),
        # Lets a probe tell this server from any other, including itself.
        boot=collab.BOOT,
    )


# Root-level (rule, view, methods); endpoints are the view names.
_ROOT_ROUTES = (
    # Status, profiling, export.
    ("/api/profile", api_profile, ["GET"]),
    ("/api/profile/deep", api_profile_deep, ["GET"]),
    ("/api/profile/deep/file", api_profile_deep_file, ["GET"]),
    ("/api/profile/stacks", api_profile_stacks, ["GET"]),
    ("/api/status", status, ["GET"]),
    ("/api/agent/status", api_agent_status, ["GET"]),
    ("/api/collab/info", api_collab_info, ["GET"]),
    ("/api/export/status", api_export_status, ["GET"]),
    ("/api/export", api_export, ["POST"]),
    # Start overlay.
    ("/api/dirs", api_dirs_get, ["GET"]),
    ("/api/dirs", api_dirs_post, ["POST"]),
    ("/api/spreadsheets/excel", api_spreadsheets_excel, ["GET"]),
    ("/api/spreadsheets/mindnode", api_spreadsheets_mindnode, ["GET"]),
    (
        "/api/spreadsheets/mindnode/preview",
        api_spreadsheets_mindnode_preview,
        ["GET"],
    ),
    ("/api/spreadsheets/mindnode/thumb", api_spreadsheets_mindnode_thumb, ["GET"]),
    ("/api/spreadsheets/google", api_spreadsheets_google, ["GET"]),
    ("/api/spreadsheets/worksheets", api_spreadsheets_worksheets, ["GET"]),
    ("/api/spreadsheets/preview", api_spreadsheets_preview, ["GET"]),
    (
        "/api/spreadsheets/preview/override",
        api_spreadsheets_preview_override,
        ["POST"],
    ),
    ("/api/spreadsheets/google/auth", api_spreadsheets_google_auth, ["POST"]),
    ("/api/spreadsheets/open", api_spreadsheets_open, ["POST"]),
    ("/api/spreadsheets/close", api_spreadsheets_close, ["POST"]),
    ("/api/folder-picker", api_folder_picker, ["POST"]),
    ("/api/sessions/record", api_sessions_record, ["POST"]),
    ("/api/changelog", api_changelog, ["GET"]),
    ("/api/licenses", api_licenses, ["GET"]),
    ("/api/start-settings", api_start_settings_get, ["GET"]),
    ("/api/start-settings", api_start_settings_post, ["POST"]),
    ("/api/remote-hosts/connect", api_remote_hosts_connect, ["POST"]),
    ("/api/remote-hosts/forget", api_remote_hosts_forget, ["POST"]),
    # Self-update (frozen desktop app only).
    ("/api/update/status", api_update_status, ["GET"]),
    ("/api/update/check", api_update_check, ["POST"]),
    ("/api/update/download", api_update_download, ["POST"]),
    ("/api/update/apply", api_update_apply, ["POST"]),
    ("/api/update/skip", api_update_skip, ["POST"]),
    ("/api/update/reveal", api_update_reveal, ["POST"]),
    # Settings reveal and model discovery.
    ("/api/settings/reveal", combined_settings_reveal, ["POST"]),
    ("/api/models/llm/reveal", combined_llm_reveal, ["POST"]),
    ("/api/models", api_models, ["GET"]),
)


def build_combined_app(
    worksheet: Any = None,
    default_page: str = "studio",
    gspread_client: Any = None,
) -> Flask:
    """Build the combined Studio + Screenspace + Transcripts + Workflows Flask app.

    Same setup as :func:`start_combined_server` but stops short of
    ``app.run`` so tests (and any embedding caller) can hold the live
    ``Flask`` instance and exercise routes via ``app.test_client()``.
    """
    import composer_server
    import agent_server
    import collab_server
    import overview
    import screenspace_server
    import transcripts_server
    import workflows_server

    combined = Flask(__name__, static_folder=None)
    # Keep insertion order: drag-to-reorder relies on GET /api/regions echoing
    # manifest order.
    assert isinstance(combined.json, DefaultJSONProvider)  # Flask's stock provider
    combined.json.sort_keys = False

    _init_combined_state(worksheet, gspread_client)

    combined.register_blueprint(studio_bp, url_prefix="/studio")
    combined.register_blueprint(
        screenspace_server.screenspace_bp, url_prefix="/screenspace"
    )
    combined.register_blueprint(
        transcripts_server.transcripts_bp, url_prefix="/transcripts"
    )
    combined.register_blueprint(workflows_server.workflows_bp, url_prefix="/workflows")
    combined.register_blueprint(composer_server.composer_bp, url_prefix="/composer")
    combined.register_blueprint(overview.overview_bp, url_prefix="/overview")
    combined.register_blueprint(agent_server.agent_bp, url_prefix="/agent")
    combined.register_blueprint(collab_server.collab_bp, url_prefix="/collab")
    # Agents parse JSON; give them JSON for 404/405/500 too.
    combined.register_error_handler(HTTPException, agent_server.http_error)

    combined.after_request(_set_cache_headers)
    combined.after_request(_announce_change)
    combined.before_request(_gate_remote)
    combined.before_request(_name_actor)
    combined.teardown_request(_forget_actor)
    combined.before_request(_reject_cross_origin)
    combined.before_request(_reject_cross_site_read)
    combined.before_request(_profile_request_start)
    combined.after_request(_profile_request_end)

    @combined.route("/")
    def root():
        return redirect(f"/{default_page}/")

    for rule, view, methods in _ROOT_ROUTES:
        combined.add_url_rule(rule, view.__name__, view, methods=methods)
    _register_settings_routes(combined)

    return combined


# Polled every 5–10s, so successful GETs skip the access log; errors and VERBOSE
# still log.
_QUIET_POLL_PATHS: frozenset[str] = frozenset(
    {
        "/screenspace/api/tasks",
        "/screenspace/api/events",
        "/screenspace/api/intake-poll",
        "/transcripts/api/intake-poll",
        "/transcripts/api/marks",
        "/transcripts/api/transcribe/status",
        "/transcripts/api/transcribe/model-status",
        "/transcripts/api/participants",
        "/studio/api/job-status",
        "/api/agent/status",
    }
)


class QuietWSGIRequestHandler(WSGIRequestHandler):
    def log_request(self, code: int | str = "-", size: int | str = "-") -> None:
        if config.VERBOSITY < config.VERBOSE:
            try:
                status = int(code)
            except (TypeError, ValueError):
                status = 0
            if (
                self.command == "GET"
                and 200 <= status < 300
                and self.path.split("?", 1)[0] in _QUIET_POLL_PATHS
            ):
                return
        super().log_request(code, size)


class NoLookupServer(ThreadedWSGIServer):
    def server_bind(self) -> None:
        # HTTPServer's version looks up the host name, so macOS asks for local-network access.
        socketserver.TCPServer.server_bind(self)
        self.server_name, self.server_port = self.host, self.server_address[1]


@dataclass
class LiveServer:
    """Handle for a combined server running on a background thread.

    Returned by :func:`serve_combined_app`; must be handed back to
    :func:`stop_combined_app` to shut everything down.
    """

    origin: str  # scheme + host + port, no path
    url: str  # origin plus the landing page's prefix
    port: int
    srv: ThreadedWSGIServer
    thread: threading.Thread
    boot: dict[str, Any]  # dispatcher/build shared state; see serve_combined_app
    ready: threading.Event  # set once the build thread finished (success or not)
    token: str = ""  # agent bearer token; empty while agent access is off


# Boot narration by phase id; the boot page renders `message` verbatim, the
# console echoes it.
_BOOT_MESSAGES = {
    "starting": "Starting clipgen…",
    "vision_libs": "Loading computer-vision libraries…",
    "workspace": "Preparing workspace…",
    "sheet": "Connecting to your spreadsheet…",
    "interface": "Building the interface…",
    "ready": "Ready",
}


def _boot_wsgi_response(
    start_response: Callable,
    status: str,
    content_type: str,
    body: bytes,
) -> list[bytes]:
    """Emit a dispatcher-owned response (the real app's after_request never runs).

    no-store matters: a cached boot page served after the swap would poll and
    reload forever.
    """
    start_response(
        status,
        [
            ("Content-Type", content_type),
            ("Content-Length", str(len(body))),
            ("Cache-Control", "no-store"),
        ],
    )
    return [body]


def _boot_page_html(local: bool = True) -> str:
    """Read the boot page, splicing in the desktop-chrome head when hosted.

    Read per request rather than memoized: the page is served a handful of
    times per launch, ever. utils.DESKTOP_CHROME is set by desktop.py before
    the window exists, so it is already correct on the first GET.
    """
    html = (utils.get_bundled_assets_root() / "assets" / "web" / "boot.html").read_text(
        encoding="utf-8"
    )
    chrome = utils.DESKTOP_CHROME if local else None
    if chrome:
        html = html.replace(
            "<!-- CLIPGEN_BOOT_CHROME -->", server_utils._desktop_chrome_head(chrome)
        )
    return html


_UNKNOWN_HOST = (
    "clipgen refused this name. Use its IP address, or allow it in Settings."
)
# Names already reported on the console, capped so a page cannot flood it.
_reported_hosts: set[str] = set()
_MAX_REPORTED_HOSTS = 10


def _refuse_unknown_host(
    environ: dict[str, Any], start_response: Callable
) -> list[bytes] | None:
    """Refuse a request whose ``Host`` clipgen does not know; None to go on.

    Runs in the dispatcher, ahead of the boot page and the app, so no route,
    static file, stream or error page answers a rebound hostname.
    """
    header = environ.get("HTTP_HOST", "")
    if collab.host_allowed(header):
        return None
    parsed = collab.split_host(header)
    name = parsed[0] if parsed else ""
    if (
        name
        and name not in _reported_hosts
        and len(_reported_hosts) < _MAX_REPORTED_HOSTS
    ):
        _reported_hosts.add(name)
        utils.warning_print(
            f"Refused the unknown name {name[:80]}. "
            "If it is yours, allow it in Settings → Collaboration."
        )
    path = environ.get("PATH_INFO", "")
    if "/api/" in path or path == "/collab/ws":
        kind = "application/json"
        text = json.dumps(
            {"ok": False, "error": _UNKNOWN_HOST, "reason": "unknown_host"}
        )
    else:
        kind, text = "text/plain; charset=utf-8", _UNKNOWN_HOST
    return _boot_wsgi_response(
        start_response, "403 Forbidden", kind, text.encode("utf-8")
    )


# clipgen never frames its own pages, so no page may, which stops clickjacking.
_NO_FRAMING = [
    ("Content-Security-Policy", "frame-ancestors 'none'"),
    # For browsers that predate frame-ancestors; the others ignore it.
    ("X-Frame-Options", "DENY"),
]


def _make_boot_dispatcher(boot_state: dict[str, Any]) -> Callable:
    """WSGI dispatcher that serves a boot page until the real app is built.

    Binding the socket takes milliseconds; building the combined app takes tens
    of seconds on a cold machine (the av/cv2 native libraries alone are ~18s of
    disk I/O). The dispatcher lets the socket go live immediately: while
    ``boot_state["app"]`` is None, page requests get ``assets/web/boot.html``
    (which polls ``/api/boot-status`` and reloads once ready) and API requests
    get a 503 in the standard envelope; afterwards everything is delegated to
    the installed Flask app. ``/api/boot-status`` stays dispatcher-owned
    forever so a poll landing just after the swap cannot 404 against the real
    app. Every answer that leaves here, the app's included, forbids framing.
    """

    def dispatcher(environ: dict[str, Any], respond: Callable) -> Any:
        def start_response(status: str, headers: list, *exc_info: Any) -> Any:
            return respond(status, [*headers, *_NO_FRAMING], *exc_info)

        refusal = _refuse_unknown_host(environ, start_response)
        if refusal is not None:
            return refusal
        path = environ.get("PATH_INFO", "")
        if path == "/api/boot-status":
            if not boot_state.get("first_poll_seen"):
                # First poll proves the boot page painted. One-shot; a race records two
                # marks.
                boot_state["first_poll_seen"] = True
                profiling.mark("startup.boot_page_alive")
            body = json.dumps(
                {
                    "ready": boot_state["ready"],
                    "phase": boot_state["phase"],
                    "message": boot_state["message"],
                    "error": boot_state["error"],
                }
            ).encode("utf-8")
            return _boot_wsgi_response(
                start_response, "200 OK", "application/json", body
            )
        # Single read makes the swap atomic per request.
        app = boot_state["app"]
        if app is not None:
            return app(environ, start_response)
        if "/api/" in path:
            # Stale tabs poll during boot; the standard envelope lets createPoller
            # degrade quietly.
            body = json.dumps({"ok": False, "error": "Server is starting up"}).encode(
                "utf-8"
            )
            return _boot_wsgi_response(
                start_response, "503 Service Unavailable", "application/json", body
            )
        return _boot_wsgi_response(
            start_response,
            "200 OK",
            "text/html; charset=utf-8",
            _boot_page_html(
                collab.is_loopback(environ.get("REMOTE_ADDR") or "127.0.0.1")
            ).encode("utf-8"),
        )

    return dispatcher


def _port_available(port: int) -> bool:
    """Report whether *port* can be bound on the configured address right now.

    Probing first keeps werkzeug's own "Port N is in use" message (and its
    ``sys.exit(1)``) off the console in the ordinary second-instance case.
    """
    host = config.BIND_HOST
    family = socket.AF_INET6 if ":" in host else socket.AF_INET
    with socket.socket(family, socket.SOCK_STREAM) as probe:
        # Match werkzeug's SO_REUSEADDR bind, or a TIME_WAIT port reads as taken.
        probe.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            probe.bind((host, port))
        except OSError:
            return False
    # BSD lets a wildcard bind share a port with a loopback listener: ask it.
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as knock:
        knock.settimeout(0.2)
        if knock.connect_ex(("127.0.0.1", port)) == 0:
            return False
    return True


def serve_combined_app(
    worksheet: Any = None,
    port: int | None = None,
    default_page: str = "studio",
    gspread_client: Any = None,
    gspread_client_factory: Any = None,
    worksheet_factory: Any = None,
    block_until_ready: bool = False,
    start_build: threading.Event | None = None,
) -> LiveServer:
    """Serve the combined app on a background thread and return once listening.

    Unlike :func:`start_combined_server` this does not block and does not open a
    browser, so a desktop host can point a native window at ``LiveServer.url``
    and tear the server down again when the window closes.

    The socket goes live in well under a second serving a boot page; the heavy
    build (av/cv2 preload + blueprint imports, tens of seconds on a cold
    machine) runs on a background thread and is swapped in when done. Pass
    ``block_until_ready=True`` to instead wait for the real app — tests and
    scripted callers want the built app, not the boot shell. The build waits
    for *start_build* when given, so it cannot delay the desktop window.

    *gspread_client* is a client the caller already authenticated;
    *gspread_client_factory* is the deferred form — called on the build thread
    (so the gspread import stays off the caller's window-paint path) and only
    when no ready client was passed. Building the client off the request
    threads is the established pattern here: the runtime "Connect Google"
    route does the same on a daemon thread.

    *worksheet_factory* is the same deferral for a `-s` launch's worksheet:
    ``factory(client) -> (worksheet, notice)``, run on the build thread under
    ``NO_INPUT_MODE`` (prompts degrade to failure). On failure the build
    continues sheetless and *notice* lands in ``_startup_notice`` — the Start
    overlay, not a dead boot-error page, is the recovery surface.
    """
    # No stdin on Flask/daemon threads: pipeline prompts must skip-and-report, never
    # block on input(). Set synchronously.
    utils.NO_INPUT_MODE = True

    # A fresh serve must not inherit a prior notice (tests serve several per process).
    global _startup_notice
    _startup_notice = None

    boot_state: dict[str, Any] = {
        "ready": False,
        "phase": "starting",
        "message": _BOOT_MESSAGES["starting"],
        "error": None,
        "app": None,
    }
    ready = threading.Event()
    dispatcher = _make_boot_dispatcher(boot_state)

    # Not `port or ...`: 0 is a meaningful value here (bind an ephemeral port).
    requested = port if port is not None else config.SERVER_PORT
    if requested and not _port_available(requested):
        # Usually another clipgen instance; fall back to an ephemeral port rather
        # than refusing.
        utils.warning_print(
            f"Port {requested} is already in use — starting on a free port instead."
        )
        requested = 0

    def _bind(port: int) -> NoLookupServer:
        return NoLookupServer(
            config.BIND_HOST, port, dispatcher, QuietWSGIRequestHandler
        )

    try:
        srv = _bind(requested)
    except (OSError, SystemExit):
        # Probe/bind race. werkzeug turns EADDRINUSE into sys.exit(1), so catch
        # SystemExit too.
        if requested == 0:
            raise
        srv = _bind(0)

    # Otherwise server_close() joins every connection thread, and one open SSE
    # stream hangs shutdown forever.
    srv.block_on_close = False

    thread = threading.Thread(
        target=srv.serve_forever,
        kwargs={"poll_interval": _SERVER_POLL_INTERVAL},
        daemon=True,
        name="clipgen-server",
    )
    thread.start()

    utils.info_print(
        "Starting clipgen — the first launch after a restart can take up to a "
        "minute while video libraries load."
    )
    started = time.monotonic()

    def set_phase(phase: str) -> None:
        boot_state["phase"] = phase
        boot_state["message"] = _BOOT_MESSAGES[phase]
        profiling.mark(f"startup.phase_{phase}")
        utils.info_print(_BOOT_MESSAGES[phase])

    def build() -> None:
        if start_build is not None:
            start_build.wait()
        try:
            # Preload before the blueprint imports pull cv2; see
            # preload_vision_libs_quietly for the ordering.
            utils.preload_vision_libs_quietly(
                on_phase=lambda lib: set_phase("vision_libs")
            )
            set_phase("workspace")
            # Must precede the build: it unlinks *.json.tmp regardless of age, and
            # workers atomic-write.
            manifest.sweep_stale_temp_artifacts()
            client = gspread_client
            if client is None and gspread_client_factory is not None:
                client = gspread_client_factory()
                profiling.mark("startup.silent_google_auth")
            ws = worksheet
            if ws is None and worksheet_factory is not None:
                set_phase("sheet")
                ws, notice = worksheet_factory(client)
                if notice:
                    global _startup_notice
                    _startup_notice = notice
                profiling.mark("startup.worksheet_opened")
            set_phase("interface")
            combined = build_combined_app(
                worksheet=ws,
                default_page=default_page,
                gspread_client=client,
            )
            boot_state["app"] = combined
            set_phase("ready")
            boot_state["ready"] = True
            utils.info_print(f"clipgen ready in {time.monotonic() - started:.1f}s")
            if config.PROFILING:
                # A live desktop session shouldn't need to exit to see startup attribution.
                profiling.report_startup()
        except BaseException as exc:
            # BaseException on purpose: _init_studio_state calls sys.exit(1), and a
            # swallowed SystemExit spins the boot page forever.
            boot_state["error"] = f"{type(exc).__name__}: {exc}"
            utils.error_print(
                "clipgen failed to start.",
                details=traceback.format_exc().strip().splitlines(),
            )
        finally:
            ready.set()

    threading.Thread(target=build, daemon=True, name="clipgen-boot-build").start()

    if block_until_ready:
        finished = ready.wait(timeout=300)
        if not finished or boot_state["error"] is not None:
            srv.shutdown()
            srv.server_close()
            raise RuntimeError(boot_state["error"] or "clipgen server build timed out")

    import agent_server

    # Other processes find this server, and its real port, through the record.
    token = agent_server.sync_access(srv.server_port)

    origin = f"http://{collab.local_host()}:{srv.server_port}"
    return LiveServer(
        origin=origin,
        url=f"{origin}/{default_page}/",
        port=srv.server_port,
        srv=srv,
        thread=thread,
        boot=boot_state,
        ready=ready,
        token=token,
    )


def stop_combined_app(live: LiveServer) -> None:
    """Close the socket, then stop every thread ``build_combined_app`` started.

    The Screenspace and Transcripts workers and the Workflows watch-dir thread
    are *module* globals rather than app-scoped, so without this they outlive
    the Flask app and keep polling whatever ``config.INPUT_DIR`` points at next.
    """
    start_settings.remove_server_record(live.port)
    live.srv.shutdown()
    live.srv.server_close()
    live.thread.join(timeout=10)

    # Mid-boot close: let a near-finished build settle, else skip teardown; no
    # workers exist yet.
    live.ready.wait(timeout=1)
    if not live.boot.get("ready"):
        return

    # Lazy for the same reason as build_combined_app: keep cv2/onnxruntime off
    # unrelated import paths.
    import screenspace_server
    import transcripts_server
    import workflows_server

    if screenspace_server._worker is not None:
        screenspace_server._worker.stop()
        screenspace_server._worker = None
    # Its library joins the download threads at exit.
    transcripts_server.transcripts.stop_model_download()
    if transcripts_server._worker is not None:
        transcripts_server._worker.stop()
        transcripts_server._worker = None
    workflows_server._watch_stop.set()
    if workflows_server._watch_thread is not None:
        workflows_server._watch_thread.join(timeout=5)
        workflows_server._watch_thread = None
    workflows_server._watch_stop.clear()


def start_combined_server(
    worksheet: Any = None,
    port: int | None = None,
    default_page: str = "studio",
    gspread_client: Any = None,
    gspread_client_factory: Any = None,
    worksheet_factory: Any = None,
    open_browser: bool = True,
    until: Callable[[LiveServer], None] | None = None,
) -> None:
    """Start a combined Studio + Screenspace + Transcripts server on one port.

    All three blueprints are always registered. When *worksheet* is ``None``,
    sheet-dependent Studio routes return ``sheet_loaded: false`` placeholder
    responses; the frontend's Start overlay lets the user pick a spreadsheet
    via ``POST /api/spreadsheets/open``.

    If *gspread_client* is supplied (the CLI's auth already happened upstream),
    the Google Sheets list endpoint reports authenticated and skips the
    "Connect Google" CTA in the Start overlay.

    Opens the user's default browser once the socket is bound — the tab shows
    the boot page until the background build swaps the real app in — and blocks
    until interrupted. Desktop launches use :func:`serve_combined_app` directly.

    An explicit *port* must be free; only the default falls back to another.
    ``open_browser=False`` serves headless. *until* replaces the wait: the
    server stops when it returns (``--mcp`` passes its stdio loop).
    """
    if port is not None and not _port_available(port):
        utils.error_print(f"Port {port} is already in use.")
        sys.exit(1)
    live = serve_combined_app(
        worksheet=worksheet,
        port=port or config.SERVER_PORT,
        default_page=default_page,
        gspread_client=gspread_client,
        gspread_client_factory=gspread_client_factory,
        worksheet_factory=worksheet_factory,
    )
    utils.info_print(f"clipgen server running at {live.origin}")
    for share_url in collab.share_urls(live.port):
        utils.info_print(f"Others on your network open {share_url}")
    if open_browser:
        webbrowser.open(live.url)
    else:
        # A headless server is stopped by SIGTERM; shut down as Ctrl+C does.
        signal.signal(signal.SIGTERM, signal.default_int_handler)
    try:
        if until is not None:
            until(live)
        # Join in slices: on Windows a bare join swallows Ctrl+C.
        while until is None and live.thread.is_alive():
            live.thread.join(timeout=1)
    except KeyboardInterrupt:
        pass
    finally:
        stop_combined_app(live)
