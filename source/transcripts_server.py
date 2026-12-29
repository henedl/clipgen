"""Transcripts Flask blueprint for clipgen.

Registered at /transcripts/ by start_combined_server(). Works with or without a
spreadsheet; auto-discovers participant videos from the input directory.
Module-level state: _manifest, _worker, _participants (initialized by
_init_transcripts_state()). The input directory is deliberately *not* among
them — it is read live per request, since it can move mid-session.

API endpoints (all under /transcripts/):
  GET  /media/<filename>                          - serve source video files
  GET  /api/participants                          - list discovered videos with transcription status
  GET  /api/transcript/<participant>              - full transcript segments (corrections applied)
  PUT  /api/transcript/<participant>/segment      - edit a segment's text, creates correction
  GET  /api/vtt/<participant>                     - serve transcript as WebVTT
  POST /api/embed-subtitles                       - NDJSON: mux each requested participant's transcript into a subtitled copy of their video
  POST /api/embed-subtitles/cancel                - stop the in-flight embed run after the current file
  POST /api/normalize-audio                       - NDJSON: rewrite each requested participant's source video(s) in place with loudness-normalized audio (original kept as .orig)
  POST /api/normalize-audio/cancel                - stop the in-flight normalize run, interrupting the current file
  GET  /api/agent/<key>/<participant>            - a thinking agent's result (summary/citations/friction/report), status, or 404
  POST /api/agent/<key>/<participant>/regenerate - clear + re-trigger an agent (forces past its enabled config)
  POST /api/agent/<key>/<participant>/stop       - flag an in-flight agent run for discard
  GET  /api/agent/summary/<participant>/stream   - SSE token stream of the summary as it generates (summary-only)
  PUT  /api/agent/summary/<participant>          - save a user-edited summary (summary-only)
  GET  /api/corrections                           - list all study-local corrections
  POST /api/corrections                           - add a correction manually
  DELETE /api/corrections/<id>                    - remove a correction
  GET  /api/known-terms                           - list the study vocabulary
  POST /api/known-terms                           - add a known term
  DELETE /api/known-terms/<term>                  - remove a known term
  POST /api/redact-terms                          - add a manual redaction term
  DELETE /api/redact-terms/<term>                 - remove a redaction term
  POST /api/redact/permanent                      - preview or run a permanent redaction
  GET  /api/dictionary.csv                        - corrections + terms as one CSV
  POST /api/dictionary/import                     - merge a dictionary CSV
  GET  /api/dictionary/global                     - counts for the saved global copy
  POST /api/dictionary/global                     - save this study's dictionary globally
  POST /api/dictionary/global/load                - merge the global copy into the study
  GET  /api/intake-poll                           - Studio-intake poll: running-state booleans + resolved marks
  GET  /api/marks                                 - list all marks with resolved segment data
  POST /api/marks                                 - create marks for segments
  PUT  /api/marks/<id>                            - update a mark's category or label
  DELETE /api/marks/<id>                          - remove a mark (or bulk delete with JSON body)
  GET  /api/search?q=<query>                      - keyword search across all participants
  POST /api/transcribe                            - enqueue participant(s) for transcription
  GET  /api/transcribe/status                     - poll transcription task status
  GET  /api/transcribe/<task_id>/segments         - running task's partial-segment tail (?since=N, append-only)
  DELETE /api/transcribe/<task_id>                 - cancel or dismiss a transcription task
  POST /api/transcribe/warmup                     - background-load Whisper when prewarm is enabled (confirms before downloading a non-cached model; force=true to proceed)
  GET  /api/transcribe/model-status               - whether the Whisper model is loaded or warming
  PUT  /api/redact/<participant>                  - switch PII redaction on/off for one participant
  POST /api/redact/<participant>/regenerate       - re-run PII detection
  POST /api/redact/<participant>/stop             - cancel a running redact task
  PUT  /api/redact/<participant>/exclude          - restore one detection, or redact it again
  POST /api/models/redact/download                - download the Redact model in the background
  GET  /api/models/redact/download-status         - poll progress of that download
  DELETE /api/models/redact                       - delete the downloaded Redact model
  POST /api/models/llm/download                 - download a GGUF model in the background
  GET  /api/models/llm/download-status          - poll progress of an in-flight model download
  DELETE /api/models/llm/<name>                   - delete a downloaded GGUF (or unlink an external model)
  POST /api/models/llm/projector/download       - download a model's vision projector in the background
  GET  /api/models/llm/projector/download-status - poll progress of that download
  DELETE /api/models/llm/projector/<name>         - delete a model's vision projector
"""

import atexit
import json
import math
import os
import shutil
import sys
import tempfile
import threading
import time
import uuid
from collections import defaultdict
from collections.abc import Callable
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

from flask import Blueprint, Response, request, send_file, stream_with_context

import agent_loop
import collab
import collab_comments
import config
import files
import friction
import llm_client
import manifest as manifest_io
import open_sheet
import profiling
import redact
import remux_server
import speakers
import start_settings
import thinking_agents
import transcripts
import server_utils
import utils
import video
from server_utils import (
    JobRegistry,
    refused,
    pending,
    ApiError,
    ai_refusal,
    require_ai,
    JobSlot,
    err,
    err_no_video,
    find_by_id,
    json_endpoint,
    make_debounced_persist,
    make_participant_cache,
    ndjson_batch_response,
    ok,
    profiled_stream,
    require_json_body,
)

FlaskResponse = Response | tuple[Response, int]

# ---- Module-level state (set once by _init_transcripts_state) ----

_manifest: dict[str, Any] = {}
_worker: transcripts.TranscriptWorker | None = None
_participants: list[dict[str, Any]] = []
# What _participants was built from: None before init, () to force a build.
_participants_key: tuple[Any, ...] | None = None
_participants_lock = threading.Lock()
_manifest_lock = threading.Lock()
# Merged once per task id, so a persist never re-applies frozen segments over edits.
_merged_task_ids: set[str] = set()
# Merged participants whose completion side effects haven't run; _on_task_complete
# drains it. Guarded by _manifest_lock.
_pending_chain_pids: list[str] = []
# Of those, the agent-transcribed ones; they get a Redact pass when agents need one.
_agent_transcribed: set[str] = set()
# Participants whose automatic chain waits for their Redact pass; same lock.
_awaiting_redact: set[str] = set()
_transcript_model_warming = False
_transcript_model_warming_lock = threading.Lock()
# Thinking-agent orchestrator; routes call its methods, nothing reaches into its internals.
_orchestrator: "AgentOrchestrator"

# Delayed post-Stop unload per model name; a new run for it cancels the timer.
_pending_model_unloads: dict[str, threading.Timer] = {}
# Reentrant: a timer reschedules itself while holding it.
_pending_model_unloads_lock = threading.RLock()


def _download_state() -> dict[str, Any]:
    return {
        "status": "starting",
        "completed": 0,
        "total": 0,
        "done": False,
        "succeeded": False,
        "error": None,
    }


# The one Redact model download; the UI polls /api/models/redact/download-status.
_REDACT_JOB = "redact"
_redact_downloads = JobRegistry(
    fresh=_download_state,
    running=lambda token: not token["done"],
)
# In-flight GGUF downloads by model value; the UI polls
# /api/models/llm/download-status.
_llm_downloads = JobRegistry(
    fresh=_download_state,
    running=lambda token: not token["done"],
)


def _model_busy(model: str) -> bool:
    """True while an agent, an investigation or any open request uses *model*."""
    busy = {llm_client.model_name(m) for m in _orchestrator.busy_models()}
    return llm_client.model_name(model) in busy | llm_client.models_in_use()


def _schedule_model_unload(model: str) -> None:
    """Unload *model* after ``config.LLM_UNLOAD_DELAY_SECONDS``.

    Replaces a pending timer, and retries while another run uses the model.
    """

    def _unload() -> None:
        with _pending_model_unloads_lock:
            if _pending_model_unloads.get(model) is not timer:
                return  # cancelled or replaced while it fired
            if _model_busy(model):
                _schedule_model_unload(model)
                return
            del _pending_model_unloads[model]
        # False when a run started just now; it keeps the model.
        llm_client.unload_if_idle(model)

    with _pending_model_unloads_lock:
        timer = threading.Timer(config.LLM_UNLOAD_DELAY_SECONDS, _unload)
        timer.daemon = True
        existing = _pending_model_unloads.get(model)
        if existing is not None:
            existing.cancel()
        _pending_model_unloads[model] = timer
        timer.start()


def _cancel_pending_unload(model: str) -> None:
    """Cancel any pending unload for *model* (because a new run is starting)."""
    with _pending_model_unloads_lock:
        timer = _pending_model_unloads.pop(model, None)
    if timer is not None:
        timer.cancel()


def _agent_model(agent_key: str) -> str | None:
    """Look up the model configured for *agent_key*.

    A blank model knob means "inherit the summary model" (friction's default), so
    unload scheduling targets the model the agent actually loaded.
    """
    agent = thinking_agents.get_agent(agent_key)
    if agent is None:
        return None
    return thinking_agents.resolve_model(agent)


def _step_state_transcription(entry: dict[str, Any], live: bool) -> str:
    # *live*: a queued or running transcribe task exists for this participant.
    if live:
        return "running"
    return "done" if entry.get("segments") else "idle"


# ---- Speaker attribution ----


def _speakers_summary(entry: dict[str, Any]) -> dict[str, Any]:
    """Pill/transcript payload; ``enabled`` is None until the participant chose."""
    block = entry.get("speakers") or {}
    return {
        "enabled": block.get("enabled") if "enabled" in block else None,
        "count": int(block.get("count") or 0),
        "labels": dict(block.get("labels") or {}),
        "error": block.get("error"),
    }


def _diarize_wanted(entry: dict[str, Any]) -> bool:
    """Per-participant choice when set, else ``config.TRANSCRIBE_SPEAKERS``."""
    block = entry.get("speakers")
    if isinstance(block, dict) and "enabled" in block:
        return bool(block["enabled"])
    return bool(config.TRANSCRIBE_SPEAKERS)


def _speakers_off(entry: dict[str, Any] | None) -> bool:
    """True once the participant switched speakers off; late results must not undo it."""
    block = (entry or {}).get("speakers")
    return isinstance(block, dict) and block.get("enabled") is False


def _speaker_model_ready() -> bool:
    return config.DEBUGGING or speakers.is_speaker_model_available()


def _active_tasks(kind: str, pid: str | None = None) -> list[dict[str, Any]]:
    """Queued or running *kind* tasks, for *pid* or for everyone."""
    if not _worker:
        return []
    live = (transcripts.TASK_STATUS_QUEUED, transcripts.TASK_STATUS_RUNNING)
    return [
        t
        for t in _worker.get_all_tasks(include_partials=False)
        if t.get("kind") == kind
        and (pid is None or t["participant"] == pid)
        and t["status"] in live
    ]


def redact_active(pid: str) -> bool:
    """True while a Redact pass for *pid* is queued or running."""
    return bool(_active_tasks("redact", pid))


def work_active() -> bool:
    """True while a transcript task, thinking agent or video batch is live."""
    live = (transcripts.TASK_STATUS_QUEUED, transcripts.TASK_STATUS_RUNNING)
    tasks = _worker.get_all_tasks(include_partials=False) if _worker else []
    if any(t["status"] in live for t in tasks):
        return True
    if _embed_slot.busy or _normalize_slot.busy:
        return True
    return _orchestrator.any_generating()


def _cancel_tasks(kind: str, pid: str) -> bool:
    cancelled = False
    for t in _active_tasks(kind, pid):
        cancelled = bool(_worker and _worker.cancel(t["id"])) or cancelled
    return cancelled


def stop_ai_work(kind: str) -> None:
    """Cancel the live work a switch (``ai`` / ``transcription``) just blocked."""
    task_kinds = ("transcribe",) if kind == "transcription" else ("speakers", "redact")
    for task_kind in task_kinds:
        for task in _active_tasks(task_kind):
            if _worker:
                _worker.cancel(task["id"])
    if kind == "transcription":
        transcripts.unload_transcription_model()
        return
    _orchestrator.stop_all()
    agent_loop.stop_investigation()
    llm_client.stop_server()


def _speakers_on_block(old: dict[str, Any]) -> dict[str, Any]:
    """Enabled speakers block keeping *old*'s labels, count and stash."""
    block = {
        "enabled": True,
        "labels": dict(old.get("labels") or {}),
        "count": int(old.get("count") or 0),
    }
    if old.get("stash"):
        block["stash"] = old["stash"]
    return block


def _task_info(task: dict[str, Any]) -> dict[str, Any]:
    """Task as the status poll reports it, so the client adopts it at once."""
    return {
        "id": task["id"],
        "kind": task.get("kind", "transcribe"),
        "participant": task["participant"],
        "status": task["status"],
        "phase": task["phase"],
        "progress": task["progress"],
        "download_progress": task.get("download_progress", 0.0),
        "error": task["error"],
        "created_at": task["created_at"],
        "completed_at": task["completed_at"],
        "start_seconds": task["start_seconds"],
        "end_seconds": task["end_seconds"],
        # A Redact pass the automatic summary waits for.
        "holds_summary": task.get("kind") == "redact"
        and task["participant"] in _awaiting_redact,
    }


def _enqueue_speakers_task(pid: str, entry: dict[str, Any]) -> dict[str, Any] | None:
    """Replace any live speakers run for *pid*; caller holds _manifest_lock."""
    _cancel_tasks("speakers", pid)
    video_paths = _video_paths_for_participant(pid)
    if not _worker or not video_paths:
        return None
    # Ids are normally minted at save; a snapshot without them would merge by None.
    transcripts.assign_segment_ids(pid, entry["segments"])
    task = transcripts.create_speakers_task(
        pid, video_paths, entry["segments"], audio_index=entry.get("audio_index")
    )
    # The merge drops the labels if a re-transcription lands first.
    task["transcribed_at"] = entry.get("transcribed_at")
    _worker.enqueue(task)
    return _task_info(task)


# ---- PII redaction ----


def _redaction_summary(entry: dict[str, Any]) -> dict[str, Any]:
    """Pill/transcript payload; ``enabled`` is None until the participant chose."""
    block = entry.get("redaction") or {}
    return {
        "enabled": block.get("enabled") if "enabled" in block else None,
        "detected": any(s.get("pii") for s in entry.get("segments") or []),
        "checked": redact.is_checked(entry.get("segments") or []),
        "excluded": list(block.get("excluded") or []),
    }


def _redact_off(entry: dict[str, Any] | None) -> bool:
    """True once the participant switched redaction off; late results must not undo it."""
    block = (entry or {}).get("redaction")
    return isinstance(block, dict) and block.get("enabled") is False


def _redact_model_ready() -> bool:
    return config.DEBUGGING or redact.is_redact_model_available()


def _enqueue_redact_task(pid: str, entry: dict[str, Any]) -> dict[str, Any] | None:
    """Replace any live redact run for *pid*; caller holds _manifest_lock.

    The snapshot is the corrected text readers see, so the spans it yields
    index that text.
    """
    _cancel_tasks("redact", pid)
    if not _worker or not entry.get("segments"):
        return None
    transcripts.assign_segment_ids(pid, entry["segments"])
    snapshot = _corrected_segments(
        pid, list(entry["segments"]), list(_manifest.get("corrections", []))
    )
    task = transcripts.create_redact_task(pid, snapshot)
    _worker.enqueue(task)
    return _task_info(task)


def _redact_terms() -> list[str]:
    """Snapshot of the study's manual redaction terms; caller holds _manifest_lock."""
    return list(_manifest.get("redact_terms") or [])


def _redacted_view(
    raw_segments: list[Any],
    corrected: list[Any],
    entry: dict[str, Any],
    terms: list[str],
) -> list[list[dict[str, Any]]] | None:
    """Numbered spans per corrected segment when redaction applies; else None."""
    return redact.entry_view(
        entry, raw_segments, [seg["text"] for seg in corrected], terms
    )


def _strict_entry(entry: dict[str, Any]) -> dict[str, Any]:
    """*entry* with redaction wanted, whatever its switch says.

    Outside agents read through this: every detection and study term already
    known is hidden from them, even where the researcher chose to see names.
    """
    return {**entry, "redaction": {**(entry.get("redaction") or {}), "enabled": True}}


def _agent_made(entry: dict[str, Any], field: str) -> dict[str, Any]:
    """Who supplied *field* when an outside agent did; ``{}`` for the app's own."""
    made = (entry.get("agent_analyses") or {}).get(field)
    return made if made and entry.get(field) else {}


def _agent_placeholders(pid: str, strict: bool = False) -> dict[str, str]:
    """Surface-to-placeholder map for agent output; empty when redaction is off."""
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(pid)
        if not entry or not entry.get("segments"):
            return {}
        entry = _strict_entry(entry) if strict else dict(entry)
        raw_segments = list(entry["segments"])
        corrections = list(_manifest.get("corrections", []))
        terms = _redact_terms()
        version = _corrections_version
    corrected = _corrected_segments(pid, raw_segments, corrections, version=version)
    view = _redacted_view(raw_segments, corrected, entry, terms)
    return redact.surface_placeholders(view) if view is not None else {}


def _recheck_locked(pid: str, entry: dict[str, Any], corrected: list[Any]) -> None:
    """Uncheck lines whose text changed since the pass, and queue a new one."""
    stale = False
    for raw, cor in zip(entry.get("segments") or [], corrected, strict=True):
        if raw.get("pii_crc") not in (None, redact.text_crc(cor["text"])):
            del raw["pii_crc"]
            stale = True
    can_run = _redact_model_ready() and not utils.ai_blocked()
    if stale and can_run and redact.entry_wanted(entry):
        _enqueue_redact_task(pid, entry)


def _requeue_stale_redactions() -> None:
    """After a text-changing correction, uncheck and re-detect the changed lines.

    Takes _manifest_lock itself; call it after the route's own lock block.
    """
    with _manifest_lock:
        corrections = list(_manifest.get("corrections", []))
        for pid, entry in _manifest.get("source_transcripts", {}).items():
            segs = entry.get("segments") or []
            _recheck_locked(pid, entry, _corrected_segments(pid, segs, corrections))


def _step_state_agent(pid: str, entry: dict[str, Any], agent_key: str) -> str:
    field_name = next(
        (a["manifest_field"] for a in thinking_agents.AGENTS if a["key"] == agent_key),
        agent_key,
    )
    if _orchestrator.is_generating(pid, agent_key):
        return "running"
    if entry.get(field_name):
        return "done"
    return "idle"


def _mark_friction_stale(entry: dict[str, Any]) -> None:
    """Flag a participant's friction analysis stale after a transcript/summary edit.

    Friction's programmatic scores and LLM prompt both depend on segment text and
    the session summary, so any edit invalidates them. We flag rather than
    recompute — the user re-runs friction explicitly (no auto-rerun). Callers must
    hold ``_manifest_lock``.
    """
    fr = entry.get("friction")
    if isinstance(fr, dict):
        fr["stale"] = True


def _invalidate_dependents(entry: dict[str, Any], agent: thinking_agents.Agent) -> None:
    """Invalidate every agent whose result depends on *agent*'s field.

    Driven off ``depends_on`` + each dependent's ``on_upstream_change`` so this
    stays generic: ``"stale"`` keeps the result but flags it for a prompted
    re-run (friction), ``"clear"`` drops it (citations). Callers must hold
    ``_manifest_lock``.
    """
    for dep in thinking_agents.AGENTS:
        # depends_on holds agent keys, not manifest fields.
        if agent["key"] not in dep["depends_on"]:
            continue
        if dep.get("on_upstream_change") == "stale":
            _mark_friction_stale(entry)  # only the friction shape has a stale flag
        else:
            entry.pop(dep["manifest_field"], None)


def _transcribe_prewarm_setting() -> str:
    """Return a validated TRANSCRIBE_PREWARM value for API clients."""
    v = config.TRANSCRIBE_PREWARM
    if v in ("off", "queue_open", "page_load"):
        return v
    return "queue_open"


# ---- Blueprint ----

transcripts_bp = Blueprint("transcripts", __name__)

server_utils.register_static_routes(
    transcripts_bp,
    "transcripts.html",
    # Resolved per request: POST /api/dirs moves config.INPUT_DIR mid-session, and
    # a snapshot 404'd every video.
    media_dir_getter=lambda: str(utils.get_effective_input_dir()),
    media_error="Input directory not configured",
)

remux_server.register_remux_routes(transcripts_bp)


# ---- Participants ----


# Reads this module's _participants globals as attributes, so monkeypatching
# tests keep working. See server_utils.make_participant_cache.
_refresh_participants, _find_participant_record = make_participant_cache(
    sys.modules[__name__],
    input_dir_getter=utils.get_effective_input_dir,
    sheet_getter=open_sheet.current,
    resolve=files.resolve_participant_videos,
)


@transcripts_bp.route("/api/participants")
def api_participants() -> FlaskResponse:
    """List discovered source videos with transcription status."""
    import viewer

    _refresh_participants()
    result = []
    # Queued or running transcribe tasks read as "running".
    transcribing = {t["participant"] for t in _active_tasks("transcribe")}
    with _manifest_lock:
        src = _manifest.get("source_transcripts", {})
        for p in _participants:
            pid = p["id"]
            entry = src.get(pid, {})
            has_transcript = bool(entry.get("segments"))
            video_paths = p["video_paths"]
            first_path = video_paths[0]
            info: dict[str, Any] = {
                "id": pid,
                "video_path": first_path,
                "video_paths": video_paths,
                "has_video": p["has_video"],
                "in_sheet": p.get("in_sheet", False),
                "browser_seekable": p.get("browser_seekable"),
                "has_transcript": has_transcript,
                "segment_count": len(entry.get("segments", [])),
                "video_filename": Path(first_path).name,
                "video_filenames": [Path(vp).name for vp in video_paths],
                # Filled outside the lock below (stat/probe I/O).
                "video_version": None,
                "agents": {
                    "transcription": _step_state_transcription(
                        entry, pid in transcribing
                    ),
                    "summary": _step_state_agent(pid, entry, "summary"),
                    "citations": _step_state_agent(pid, entry, "citations"),
                    "friction": _step_state_agent(pid, entry, "friction"),
                    "report": _step_state_agent(pid, entry, "report"),
                },
                "speakers": _speakers_summary(entry),
                "redaction": _redaction_summary(entry),
            }
            if has_transcript:
                info["language"] = entry.get("language", "")
                info["model"] = entry.get("model", "")
                info["transcribed_at"] = entry.get("transcribed_at", "")
                # What the last run transcribed; the picker shows it back.
                info["audio_index"] = entry.get("audio_index", 0)
                info["audio_track_label"] = entry.get("audio_track_label", "")
                info["has_summary"] = bool(entry.get("summary"))
            result.append(info)

    # Last-run agent failures; the pills poll watches every participant. Outside
    # the lock: errors_for takes _manifest_lock.
    for info in result:
        info["agent_errors"] = _orchestrator.errors_for(info["id"])

    # stat() and probe I/O runs outside the lock; it used to block every route.
    for info in result:
        if not info["has_video"]:
            continue
        video_paths = info["video_paths"]
        # Sum every part's mtime so replacing a non-first part busts the ?v= cache.
        try:
            info["video_version"] = sum(
                Path(vp).stat().st_mtime_ns for vp in video_paths
            )
        except OSError:
            info["video_version"] = None
        # Multi-part timeline lets the frontend switch <video> per part; omitted
        # for one video.
        if len(video_paths) >= 2:
            timeline = video.timeline_or_none(video_paths)
            if timeline is not None:
                info["timeline"] = [
                    {
                        "filename": Path(path).name,
                        "duration": dur,
                        "cumulativeStart": cum,
                    }
                    for path, dur, cum in timeline
                ]

    # Check for stale artifacts (transcript outdated relative to source)
    artifacts = viewer.load_manifest_artifacts()
    artifacts_by_participant: defaultdict[str, list[dict[str, Any]]] = defaultdict(list)
    for art in artifacts:
        artifacts_by_participant[art.get("participant", "")].append(art)
    for info in result:
        if not info.get("has_transcript"):
            info["has_stale_artifacts"] = False
            continue
        pid = info["id"]
        current_ta = info.get("transcribed_at", "")
        if not current_ta:
            info["has_stale_artifacts"] = False
            continue
        has_stale = False
        for art in artifacts_by_participant.get(pid, []):
            if not art.get("transcript"):
                continue
            art_tv = art.get("transcript_version", "")
            if not art_tv or art_tv < current_ta:
                has_stale = True
                break
        info["has_stale_artifacts"] = has_stale

    # has_sheet gates the off-sheet badge; config bootstraps shared frontend
    # config (hotkey overrides).
    return ok(
        participants=result,
        has_sheet=open_sheet.current().context is not None,
        transcribe_prewarm=_transcribe_prewarm_setting(),
        speaker_model=_speaker_model_ready(),
        redact_model=_redact_model_ready(),
        redact_terms=list(_manifest.get("redact_terms") or []),
        config=utils.get_frontend_config(),
    )


# ---- Transcript data ----


# ---- Corrected-segments cache ----
#
# Memoizes apply_corrections() per participant; lock order is _manifest_lock ->
# _corrected_cache_lock.
_corrected_cache: dict[str, tuple[int, list[Any]]] = {}
_friction_cache: dict[str, tuple[int, dict[str, Any]]] = {}
_corrected_cache_lock = threading.Lock()
_corrections_version = 0


def _bump_corrections_version() -> None:
    """Invalidate the corrected-segments cache (corrections or segments changed)."""
    global _corrections_version
    with _corrected_cache_lock:
        _corrections_version += 1
        _corrected_cache.clear()
        _friction_cache.clear()
    collab.bump("transcripts")


def _new_correction(frm: str, to: str) -> dict[str, Any]:
    return {
        "id": f"c_{uuid.uuid4().hex[:8]}",
        "from": frm,
        "to": to,
        "created": datetime.now(UTC).isoformat(),
        **collab.author_fields(),
    }


def _corrected_segments(
    participant: str,
    raw_segments: list[Any],
    corrections: list[Any],
    version: int | None = None,
) -> list[Any]:
    """apply_corrections() for *participant*, memoized by corrections version.

    *version* is the ``_corrections_version`` the caller observed when it
    snapshotted *raw_segments*/*corrections* under ``_manifest_lock``. Passing
    it keys the memo to that snapshot generation: without it, a reader whose
    snapshot predates a segment-list replacement could be served an entry a
    *newer* snapshot cached under the current version and zip mismatched
    lists. Callers that invoke this while still holding ``_manifest_lock`` may
    omit it (their snapshot is by construction the current generation).
    """
    with _corrected_cache_lock:
        if version is None:
            version = _corrections_version
        cached = _corrected_cache.get(participant)
        if cached is not None and cached[0] == version:
            return cached[1]
    corrected = transcripts.apply_corrections(raw_segments, corrections)
    with _corrected_cache_lock:
        # Skip the store if a concurrent mutation bumped the version mid-compute.
        if _corrections_version == version:
            _corrected_cache[participant] = (version, corrected)
    return corrected


def comment_segments(participant: str) -> dict[str, dict[str, Any]]:
    """Every line a comment can anchor to, by id, as displayed, with the stamp.

    One map per participant, so a reader with many comments walks the transcript
    once instead of once per comment.
    """
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if not entry:
            return {}
        raw = list(entry.get("segments") or [])
        corrections = list(_manifest.get("corrections", []))
        version = _corrections_version
        stamp = str(entry.get("transcribed_at") or "")
    return {
        seg["id"]: {
            "start": seg.get("start", 0.0),
            "end": seg.get("end", 0.0),
            "text": seg.get("text", ""),
            "transcribed_at": stamp,
        }
        for seg in _corrected_segments(participant, raw, corrections, version)
        if seg.get("id")
    }


@transcripts_bp.route("/api/transcript/<participant>")
def api_transcript(participant: str) -> FlaskResponse:
    """Return full transcript segments for a participant (corrections applied)."""
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if not entry or not entry.get("segments"):
            return err("No transcript for participant", 404)
        # Snapshot under the lock; concurrent edits must not mutate mid-iteration
        # (mirrors api_vtt).
        raw_segments = list(entry["segments"])
        corrections = list(_manifest.get("corrections", []))
        marks_snapshot = list(_manifest.get("marks", []))
        language = entry.get("language", "")
        model = entry.get("model", "")
        transcribed_at = entry.get("transcribed_at", "")
        speakers_summary = _speakers_summary(entry)
        redaction_summary = _redaction_summary(entry)
        entry_snapshot = {**entry, "redaction": dict(entry.get("redaction") or {})}
        terms = _redact_terms()
        version_snapshot = _corrections_version

    # Apply corrections to get corrected text (memoized per participant)
    corrected_segments = _corrected_segments(
        participant, raw_segments, corrections, version=version_snapshot
    )
    pii_view = _redacted_view(raw_segments, corrected_segments, entry_snapshot, terms)
    # The page shows chips on this flag; terms apply without a model pass.
    redaction_summary["applied"] = pii_view is not None

    # Build marks-by-segment-id lookup
    marks_by_seg: dict[str, list[dict[str, Any]]] = {}
    for mark in marks_snapshot:
        sid = mark.get("segment_id", "")
        marks_by_seg.setdefault(sid, []).append(mark)

    # Build response segments with corrected flag and marks
    segments = []
    for i, (raw, corrected) in enumerate(
        zip(raw_segments, corrected_segments, strict=True)
    ):
        seg_id = raw.get("id", "")
        seg: dict[str, Any] = {
            "id": seg_id,
            "start": corrected["start"],
            "end": corrected["end"],
            "text": corrected["text"],
            "corrected": raw["text"] != corrected["text"],
            "marks": marks_by_seg.get(seg_id, []),
            "words": corrected.get("words", []),
            "speaker": corrected.get("speaker", ""),
            # UTF-16 offsets so the page can slice; numbered per participant.
            "pii": redact.utf16_spans(corrected["text"], pii_view[i])
            if pii_view
            else [],
        }
        # Placeholder text for pages that show segments without chips.
        if pii_view and pii_view[i]:
            seg["display_text"] = redact.render_text(corrected["text"], pii_view[i])
        segments.append(seg)

    return ok(
        participant=participant,
        segments=segments,
        language=language,
        model=model,
        transcribed_at=transcribed_at,
        speakers=speakers_summary,
        redaction=redaction_summary,
    )


@transcripts_bp.route("/api/transcript/<participant>/segment", methods=["PUT"])
@json_endpoint
def api_edit_segment(participant: str) -> FlaskResponse:
    """Edit a segment's text. Creates a correction entry automatically."""
    data = require_json_body("Missing JSON body")

    segment_id = data.get("segment_id", "")
    text_raw = data.get("text", "")
    new_text = text_raw.strip() if isinstance(text_raw, str) else ""
    if not segment_id or not new_text:
        return err("segment_id and text required")

    with _manifest_lock:
        src = _manifest.get("source_transcripts", {})
        entry = src.get(participant)
        if not entry:
            return err("No transcript for participant", 404)

        # Find the raw segment by ID
        raw_seg = None
        for seg in entry.get("segments", []):
            if seg.get("id") == segment_id:
                raw_seg = seg
                break
        if raw_seg is None:
            return err("Segment not found", 404)

        # Match the text the user saw: earlier rules already rewrote the raw segment.
        corrections = _manifest.setdefault("corrections", [])
        original_text = transcripts.apply_corrections([raw_seg], corrections)[0]["text"]
        if original_text == new_text:
            return ok(correction=None)

        # A whole-line edit rewrites only this line, never the study.
        correction = {
            **_new_correction(original_text, new_text),
            "segment_id": segment_id,
        }
        corrections.append(correction)
        _bump_corrections_version()  # new correction invalidates corrected cache
        _mark_friction_stale(entry)  # edited segment text invalidates friction scores

    _requeue_stale_redactions()
    _schedule_persist()
    return ok(correction=correction)


# ---- WebVTT ----


def _formatted_result(participant: str) -> transcripts.TranscriptResult | None:
    """Snapshot one corrected transcript under the lock; None when it has no segments."""
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if not entry or not entry.get("segments"):
            return None
        segments_snapshot = list(entry["segments"])
        corrections_snapshot = list(_manifest.get("corrections", []))
        language = entry.get("language", "")
        source_file = entry.get("source_file", "")
        model = entry.get("model", "")
        speaker_labels = dict((entry.get("speakers") or {}).get("labels") or {})
        entry_snapshot = {
            **entry,
            "segments": segments_snapshot,
            "redaction": dict(entry.get("redaction") or {}),
        }
        terms = _redact_terms()
        version_snapshot = _corrections_version

    corrected = _corrected_segments(
        participant,
        segments_snapshot,
        corrections_snapshot,
        version=version_snapshot,
    )
    return transcripts.TranscriptResult(
        segments=redact.entry_segments(entry_snapshot, corrected, terms),
        language=language,
        source_file=source_file,
        model=model,
        speaker_labels=speaker_labels,
    )


@transcripts_bp.route("/api/vtt/<participant>")
def api_vtt(participant: str) -> FlaskResponse:
    """Serve transcript as WebVTT for <track> subtitle support."""
    result = _formatted_result(participant)
    if result is None:
        return Response("WEBVTT\n", content_type="text/vtt")
    return Response(
        transcripts.format_transcript(result, "vtt"), content_type="text/vtt"
    )


@transcripts_bp.route("/api/speakers/<participant>", methods=["PUT"])
@json_endpoint
def api_speakers_set(participant: str) -> FlaskResponse:
    """Switch speaker attribution on or off for one participant.

    Enabling a transcribed participant enqueues a ``speakers`` task; disabling
    strips every label at once. Either way the choice persists on the entry,
    so a later transcription of a still-untranscribed participant honours it
    over ``TRANSCRIBE_SPEAKERS``. A participant diarized under the global
    default ends up with an explicit ``enabled: true`` block; flipping the
    global off later does not strip it.
    """
    data = require_json_body("Missing JSON body")
    enabled = data.get("enabled")
    if not isinstance(enabled, bool):
        raise ApiError("enabled must be true or false")
    if enabled:
        refusal = ai_refusal()
        if refusal is not None:
            return refusal
    if enabled and not _speaker_model_ready():
        raise ApiError("Speaker model is not installed", 409)
    with _manifest_lock:
        src = _manifest.setdefault("source_transcripts", {})
        if participant not in src and not _video_paths_for_participant(participant):
            raise ApiError("Unknown participant", 404)
        entry = src.setdefault(participant, {})
        task = None
        if enabled:
            entry["speakers"] = _speakers_on_block(entry.get("speakers") or {})
            segs = entry.get("segments") or []
            if segs and not any(s.get("speaker") for s in segs):
                task = _enqueue_speakers_task(participant, entry)
        else:
            _cancel_tasks("speakers", participant)
            segs = entry.get("segments") or []
            # The stripped ids anchor the renames when the next pass permutes them.
            stash = {
                "assignments": {
                    s["id"]: s["speaker"]
                    for s in segs
                    if s.get("id") and s.get("speaker")
                },
                "manual": [
                    s["id"]
                    for s in segs
                    if s.get("id") and s.get("speaker") and s.get("speaker_manual")
                ],
            }
            for seg in segs:
                seg.pop("speaker", None)
                seg.pop("speaker_manual", None)
            block = entry.get("speakers") or {}
            entry["speakers"] = {
                "enabled": False,
                "labels": dict(block.get("labels") or {}),
                "count": int(block.get("count") or 0),
            }
            if stash["assignments"]:
                entry["speakers"]["stash"] = stash
            _bump_corrections_version()
        summary = _speakers_summary(entry)
    _persist_manifest()
    return ok(speakers=summary, task=task)


@transcripts_bp.route("/api/speakers/<participant>/regenerate", methods=["POST"])
@require_ai()
@json_endpoint
def api_speakers_regenerate(participant: str) -> FlaskResponse:
    """Re-run speaker detection; the merge maps new ids onto the old ones."""
    if not _speaker_model_ready():
        raise ApiError("Speaker model is not installed", 409)
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if not entry or not entry.get("segments"):
            raise ApiError("No transcript for participant", 404)
        entry["speakers"] = _speakers_on_block(entry.get("speakers") or {})
        task = _enqueue_speakers_task(participant, entry)
        if task is None:
            raise ApiError("No video for participant", 404)
    _persist_manifest()
    return ok(task=task)


@transcripts_bp.route("/api/speakers/<participant>/stop", methods=["POST"])
@json_endpoint
def api_speakers_stop(participant: str) -> FlaskResponse:
    return ok(stopped=_cancel_tasks("speakers", participant))


@transcripts_bp.route("/api/redact/<participant>", methods=["PUT"])
@json_endpoint
def api_redact_set(participant: str) -> FlaskResponse:
    """Switch PII redaction on or off for one participant.

    Enabling a transcribed participant enqueues a ``redact`` task unless spans
    already exist; disabling strips every span. The choice persists on the
    entry and beats ``TRANSCRIBE_REDACT``.
    """
    data = require_json_body("Missing JSON body")
    enabled = data.get("enabled")
    if not isinstance(enabled, bool):
        raise ApiError("enabled must be true or false")
    model_ready = _redact_model_ready() and not utils.ai_blocked()
    with _manifest_lock:
        # Manual terms need no model, so the switch works once one exists.
        if enabled and not model_ready and not _redact_terms():
            refusal = ai_refusal()
            if refusal is not None:
                return refusal
            return err("Redact model is not installed", 409, reason="model_missing")
        src = _manifest.setdefault("source_transcripts", {})
        if participant not in src and not _video_paths_for_participant(participant):
            raise ApiError("Unknown participant", 404)
        entry = src.setdefault(participant, {})
        task = None
        if enabled:
            entry["redaction"] = redact.on_block(entry)
            segs = entry.get("segments") or []
            if model_ready and segs and not any(s.get("pii") for s in segs):
                task = _enqueue_redact_task(participant, entry)
        else:
            _cancel_tasks("redact", participant)
            redact.strip_entry(entry.get("segments") or [])
            entry["redaction"] = {**redact.on_block(entry), "enabled": False}
        _bump_corrections_version()
        summary = _redaction_summary(entry)
    _persist_manifest()
    _start_redacted_chains()
    return ok(redaction=summary, task=task)


@transcripts_bp.route("/api/redact/<participant>/regenerate", methods=["POST"])
@require_ai()
@json_endpoint
def api_redact_regenerate(participant: str) -> FlaskResponse:
    """Re-run PII detection with the current settings."""
    if not _redact_model_ready():
        return err("Redact model is not installed", 409, reason="model_missing")
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if not entry or not entry.get("segments"):
            raise ApiError("No transcript for participant", 404)
        entry["redaction"] = redact.on_block(entry)
        task = _enqueue_redact_task(participant, entry)
        if task is None:
            raise ApiError("No transcript for participant", 404)
    _persist_manifest()
    return ok(task=task)


@transcripts_bp.route("/api/redact/<participant>/stop", methods=["POST"])
@json_endpoint
def api_redact_stop(participant: str) -> FlaskResponse:
    stopped = _cancel_tasks("redact", participant)
    # A queued re-run ends here with no callback; its transcript may still count.
    _start_redacted_chains()
    return ok(stopped=stopped)


@transcripts_bp.route("/api/redact/<participant>/exclude", methods=["PUT"])
@json_endpoint
def api_redact_exclude(participant: str) -> FlaskResponse:
    """Restore one detection (or redact it again): ``{label, text, excluded}``.

    Keyed on the label plus the normalised surface, so every mention of that
    name flips together and the choice survives a re-run.
    """
    data = require_json_body("Missing JSON body")
    label = str(data.get("label") or "").strip()
    key = redact.surface_key(str(data.get("text") or ""))
    excluded = data.get("excluded")
    if not label or not key:
        raise ApiError("label and text are required")
    if not isinstance(excluded, bool):
        raise ApiError("excluded must be true or false")
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if not entry or not entry.get("segments"):
            raise ApiError("No transcript for participant", 404)
        block = entry.setdefault("redaction", {"enabled": True})
        rest = [
            e
            for e in block.get("excluded") or []
            if (e.get("label"), e.get("key")) != (label, key)
        ]
        if excluded:
            rest.append({"label": label, "key": key})
        block["excluded"] = rest
        _bump_corrections_version()
        summary = _redaction_summary(entry)
    _persist_manifest()
    return ok(redaction=summary)


@transcripts_bp.route("/api/speakers/<participant>/segment", methods=["PUT"])
@json_endpoint
def api_speakers_segment(participant: str) -> FlaskResponse:
    """Force one line onto a speaker: ``{"segment_id": "P01:3", "speaker": "2"}``.

    ``speaker`` may be ``count + 1`` to introduce a new speaker. The line is
    flagged ``speaker_manual`` so a later regenerate keeps the choice.
    """
    data = require_json_body("Missing JSON body")
    segment_id = data.get("segment_id")
    speaker = data.get("speaker")
    if not isinstance(segment_id, str) or not segment_id:
        raise ApiError("segment_id is required")
    if not (isinstance(speaker, str) and speaker.isdigit() and int(speaker) >= 1):
        raise ApiError("speaker must be a positive id")
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        block = (entry or {}).get("speakers")
        if not entry or not block or not block.get("enabled"):
            raise ApiError("Speakers are not enabled for participant", 404)
        count = int(block.get("count") or 0)
        if int(speaker) > count + 1:
            raise ApiError(f"Unknown speaker {speaker}")
        target = next(
            (s for s in entry.get("segments") or [] if s.get("id") == segment_id),
            None,
        )
        if target is None:
            raise ApiError("Unknown segment", 404)
        target["speaker"] = str(int(speaker))
        target["speaker_manual"] = True
        block["count"] = max(count, int(speaker))
        _bump_corrections_version()
        summary = _speakers_summary(entry)
    _persist_manifest()
    return ok(speakers=summary, segment_id=segment_id, speaker=target["speaker"])


@transcripts_bp.route("/api/speakers/<participant>/labels", methods=["PUT"])
@json_endpoint
def api_speakers_labels(participant: str) -> FlaskResponse:
    """Rename speakers: ``{"1": "Moderator"}``; an empty string resets one."""
    data = require_json_body("Missing JSON body")
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        block = (entry or {}).get("speakers")
        if not entry or not block or not block.get("enabled"):
            raise ApiError("Speakers are not enabled for participant", 404)
        count = int(block.get("count") or 0)
        labels = dict(block.get("labels") or {})
        for key, value in data.items():
            if not (isinstance(key, str) and key.isdigit() and 1 <= int(key) <= count):
                raise ApiError(f"Unknown speaker {key}")
            if not isinstance(value, str):
                raise ApiError("Label must be a string")
            name = value.strip()[: config.SPEAKER_LABEL_MAX_LEN]
            if name:
                labels[key] = name
            else:
                labels.pop(key, None)
        block["labels"] = labels
        summary = _speakers_summary(entry)
    _persist_manifest()
    return ok(speakers=summary)


# ---- Embed subtitles into video ----


def _video_paths_for_participant(participant: str) -> list[str]:
    """Return the ordered source video path(s) for *participant*, or [] if unknown."""
    record = _find_participant_record(participant)
    return list(record["video_paths"]) if record else []


@transcripts_bp.route("/api/audio-info/<participant>")
def api_audio_info(participant: str) -> FlaskResponse:
    """Return the participant's audio-track layout (count + per-track labels).

    Lazy per-participant probe (cached in ``video`` by file mtime) so the
    ``/api/participants`` list endpoint stays free of a probe per participant.
    Multi-part participants share the first part's audio setup.

    ``auto_index`` is the track transcription would auto-pick, computed by the
    same helper the worker uses — the transcribe picker labels its Auto option
    from this rather than re-deriving the heuristic in JS.
    """
    video_paths = _video_paths_for_participant(participant)
    if not video_paths:
        return err_no_video(participant)
    props = video.probe_video_properties(video_paths[0])
    if props is None:
        return err("Could not probe video file", 500)
    tracks = props.get("audio_tracks") or []
    return ok(
        audio_tracks=tracks,
        audio_track_count=props.get("audio_track_count") or 0,
        auto_index=video.pick_speech_audio_track(tracks),
    )


@transcripts_bp.route("/api/audio-track/<participant>/<int:idx>")
def api_audio_track(participant: str, idx: int) -> FlaskResponse:
    """Stream one demuxed audio track for the browser's per-track volume mixer."""
    video_paths = _video_paths_for_participant(participant)
    if not video_paths:
        return err_no_video(participant)
    out = video.extract_audio_track(video_paths[0], idx)
    if out is None:
        return err("Could not extract audio track", 500)
    response = send_file(str(out), mimetype="audio/mp4", conditional=True)
    response.headers["Cache-Control"] = "no-cache"
    return response


# One embed run at a time; the token scopes cancel and release to that run.
_embed_slot = JobSlot()


def _embed_subtitle_for_participant(
    participant: str, output_dir: Path, *, default_track: bool = True
) -> dict[str, Any]:
    """Mux *participant*'s transcript into a copy of their source video.

    Returns a dict describing the outcome:
        {"participant": pid, "ok": True, "output_path": str, "output_filename": str}
        {"participant": pid, "ok": False, "error": str}
    Snapshots manifest state under the lock so concurrent edits cannot mutate
    segments or corrections mid-format.
    """
    result = _formatted_result(participant)
    if result is None:
        return {
            "participant": participant,
            "ok": False,
            "error": "No transcript for participant",
        }
    with _manifest_lock:
        entry = _manifest["source_transcripts"].get(participant) or {}
        error = transcripts.redaction_error(entry, participant)
    if error:
        return {"participant": participant, "ok": False, "error": error}

    video_paths = _video_paths_for_participant(participant)
    if not video_paths or not Path(video_paths[0]).is_file():
        return {
            "participant": participant,
            "ok": False,
            "error": "Source video not found",
        }
    if len(video_paths) > 1:
        # A multi-part transcript spans several files; muxing would need
        # concatenation first.
        return {
            "participant": participant,
            "ok": False,
            "error": "Subtitle embedding isn't supported for multi-video participants.",
        }
    video_path = video_paths[0]

    srt_text = transcripts.format_transcript(result, "srt")
    if not srt_text:
        return {
            "participant": participant,
            "ok": False,
            "error": "Transcript produced no SRT output",
        }

    src = Path(video_path)
    output_dir.mkdir(parents=True, exist_ok=True)
    desired_name = f"{src.stem}-subtitled{src.suffix}"
    output_path = files.get_unique_filename(
        str(output_dir / desired_name), file_format=src.suffix
    )

    tmp_path = ""
    try:
        # delete=False: Windows won't let ffmpeg reopen the sidecar while our
        # handle is open.
        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".srt", delete=False, encoding="utf-8"
        ) as tmp:
            tmp_path = tmp.name
            tmp.write(srt_text)
        ok = video.mux_subtitles(
            str(video_path),
            tmp_path,
            output_path,
            track_language=result["language"] or "und",
            set_default=default_track,
        )
    finally:
        if tmp_path:
            try:
                os.unlink(tmp_path)
            except OSError:
                pass

    if not ok:
        # get_unique_filename reserves by creating an empty placeholder; release
        # it or a 0-byte fake export remains.
        files.release_reservation(output_path)
        return {
            "participant": participant,
            "ok": False,
            "error": "ffmpeg failed to mux subtitles",
        }
    return {
        "participant": participant,
        "ok": True,
        "output_path": output_path,
        "output_filename": Path(output_path).name,
    }


@transcripts_bp.route("/api/embed-subtitles", methods=["POST"])
def api_embed_subtitles() -> FlaskResponse:
    """Mux each requested participant's transcript into a subtitled copy.

    Body: ``{"participants": ["P01", ...], "default_track": true}``. Each write
    lands in the effective output dir as ``<video-stem>-subtitled<ext>``
    (uniquified if a previous run already took that name).

    Streams NDJSON so the browser can paint a progress bar over a whole study
    rather than waiting out one silent request:

      ``{"total": N, "output_dir": "..."}``                      - header line
      ``{"index": i, "participant": pid, "ok": true,  ...}``     - one per file
      ``{"index": i, "participant": pid, "ok": false, "error"}``
      ``{"cancelled": true}``                                    - if stopped

    A participant that has no transcript is an ``ok: false`` line, not a failed
    request: one bad id must not sink the rest of the batch.
    """
    data = request.get_json(silent=True) or {}
    participants = [str(pid) for pid in data.get("participants", []) if pid]
    if not participants:
        return err("No participants specified")
    default_track = bool(data.get("default_track", True))

    embed_token = _embed_slot.claim()
    if embed_token is None:
        return err("A subtitle embed is already in progress", 409)

    output_dir = Path(utils.get_effective_output_dir())

    # Sequential: muxes contend for one disk; ffmpeg cannot be interrupted,
    # so Stop lands between participants.
    return ndjson_batch_response(
        _embed_slot,
        embed_token,
        len(participants),
        lambda idx: _embed_subtitle_for_participant(
            participants[idx], output_dir, default_track=default_track
        ),
        header={"output_dir": str(output_dir)},
    )


@transcripts_bp.route("/api/embed-subtitles/cancel", methods=["POST"])
def api_embed_subtitles_cancel() -> FlaskResponse:
    """Stop the in-flight embed run once the current file finishes.

    Scoped by the run token from the stream's header line: a cancel POST that
    arrives after its own run released the slot (user stops run 1 and starts
    run 2 immediately) must not cancel the successor.
    """
    data = request.get_json(silent=True) or {}
    _embed_slot.cancel(data.get("token"))
    return ok()


# Separate from the embed slot: one reads sources, the other rewrites them.
_normalize_slot = JobSlot()


def _normalize_audio_for_participant(
    participant: str,
    tracks: str | list[int],
    cancel_flag: Callable[[], bool],
) -> dict[str, Any]:
    """Normalize *participant*'s source video(s) in place.

    Multi-part participants are supported — each part is an independent file
    (unlike subtitle muxing, where timing spans parts) — and failures are
    aggregated per part so a retry can name exactly what is left. Two rules
    make a run that failed (or was stopped) halfway through a participant
    retryable and honestly reported:

    - A part whose ``.orig`` slot is already occupied counts as done rather
      than failed, mirroring ``remux_server._already_remuxed``: without the
      skip, every retry would collect a "still kept" refusal line for the
      parts that already succeeded and read as a failure forever.
    - ``parts_done`` reports how many files this run actually swapped. It can
      be non-zero on an ``ok: false`` line (part 1 swapped, part 2 failed),
      and the client's post-run reload keys on it — after any swap the page
      is streaming a renamed-away inode, whatever the participant verdict.
    """
    video_paths = _video_paths_for_participant(participant)
    if not video_paths:
        return {
            "participant": participant,
            "ok": False,
            "error": "Source video not found",
            "parts_done": 0,
        }

    failures: list[str] = []
    done = 0
    already = 0
    for path in video_paths:
        if cancel_flag():
            failures.append(f"{Path(path).name}: cancelled")
            break
        if video.original_backup_path(path).exists():
            # Shared with remux, so this cannot prove normalization; same
            # ambiguity as _already_remuxed.
            already += 1
            continue
        props = video.probe_video_properties(path)
        if props is None:
            failures.append(f"{Path(path).name}: could not probe the file")
            continue
        indices = video.resolve_normalize_indices(props, tracks)
        if isinstance(indices, str):
            failures.append(f"{Path(path).name}: {indices}")
            continue
        success, message = video.normalize_audio_inplace(
            path, indices, cancel_flag=cancel_flag
        )
        if success:
            done += 1
        else:
            failures.append(f"{Path(path).name}: {message}")
    if failures:
        return {
            "participant": participant,
            "ok": False,
            "error": " ".join(failures),
            "parts_done": done,
        }
    if already and not done:
        message = "Already rewritten; the original is still kept beside the source."
    elif already:
        message = (
            f"Audio normalized ({already} already-rewritten "
            f"{'part' if already == 1 else 'parts'} skipped)."
        )
    else:
        message = "Audio normalized; original kept beside the source."
    return {
        "participant": participant,
        "ok": True,
        "message": message,
        "parts": len(video_paths),
        "parts_done": done,
    }


@transcripts_bp.route("/api/normalize-audio", methods=["POST"])
def api_normalize_audio() -> FlaskResponse:
    """Rewrite each requested participant's source video(s) in place with
    loudness-normalized audio (original kept as ``.orig``, like remux).

    Body: ``{"participants": ["P01", ...], "tracks": "auto" | "all" | [0, 1]}``.
    ``"auto"`` (the default) normalizes the speech track picked by the same
    heuristic transcription uses; an explicit index list comes from the
    current-participant track checkboxes.

    Streams the same NDJSON shape as the embed route: a ``{"total": N}`` header
    (no ``output_dir`` — the rewrite is in place), one ``{"index", "participant",
    "ok", ...}`` line per participant, ``{"cancelled": true}`` if stopped, and
    the terminal ``{"done": true}`` sentinel whose absence marks a truncated run.
    Every participant line carries ``parts_done`` — files actually swapped this
    run, possibly non-zero even when ``ok`` is false — because the client must
    reload after any swap, not just after fully-successful participants.

    Unlike the embed run, cancel is also threaded into ffmpeg itself, so Stop
    interrupts the current file mid-encode instead of waiting it out.
    """
    data = request.get_json(silent=True) or {}
    participants = [str(pid) for pid in data.get("participants", []) if pid]
    if not participants:
        return err("No participants specified")
    tracks_raw = data.get("tracks", "auto")
    tracks: str | list[int]
    if tracks_raw in ("auto", "all"):
        tracks = tracks_raw
    elif isinstance(tracks_raw, list) and all(
        isinstance(i, int) and not isinstance(i, bool) for i in tracks_raw
    ):
        if not tracks_raw:
            return err("No tracks selected")
        tracks = [int(i) for i in tracks_raw]
    else:
        return err("tracks must be 'auto', 'all', or a list of track indices")

    normalize_token = _normalize_slot.claim()
    if normalize_token is None:
        return err("An audio normalization is already in progress", 409)

    # Sequential: each rewrite streams a whole file, so concurrency only
    # contends for the disk.
    cancel_flag = _normalize_slot.cancel_event.is_set
    return ndjson_batch_response(
        _normalize_slot,
        normalize_token,
        len(participants),
        lambda idx: _normalize_audio_for_participant(
            participants[idx], tracks, cancel_flag
        ),
    )


@transcripts_bp.route("/api/normalize-audio/cancel", methods=["POST"])
def api_normalize_audio_cancel() -> FlaskResponse:
    """Stop the in-flight normalize run, interrupting the current file.

    Token-scoped like the embed cancel above.
    """
    data = request.get_json(silent=True) or {}
    _normalize_slot.cancel(data.get("token"))
    return ok()


# ---- AI thinking agents ----
#
# Generic routes keyed by <agent_key> cover every thinking_agents.AGENTS entry.


def _deterministic_friction(
    agent_key: str,
    participant: str,
    raw_segments: list[dict[str, Any]],
    corrections: list[Any],
    version: int | None = None,
) -> dict[str, Any] | None:
    """The friction payload that needs no summary and no LLM, or None.

    *raw_segments*, *corrections* and *version* must be a snapshot taken under
    ``_manifest_lock`` — the scorer iterates the whole list, and the live
    entry's list can be rebound by a concurrent merge mid-scan.

    Friction's per-segment scores + session stats come from a pure, deterministic
    scorer (friction.py). They are served both *before* the summary-gated agent
    has ever run and *while* it runs, so the heatmap/timeline/chips are usable
    the whole time; only the LLM-refined "moments" wait on the agent. The
    ``deterministic`` flag lets the client show programmatic-only copy and keeps
    the friction poll from mistaking this for a completed run.

    Scores the *corrected* text, exactly as the agent run does: the scorer
    matches phrases, so scoring raw text here would make the histogram, tinting
    and timeline band shift the moment a run lands, for no reason the user can see.
    """
    if agent_key != "friction" or not raw_segments:
        return None
    # Memoized: the agent poll refetches this every 3s for the whole run.
    with _corrected_cache_lock:
        if version is None:
            version = _corrections_version
        cached = _friction_cache.get(participant)
        if cached is not None and cached[0] == version:
            return cached[1]
    segments = _corrected_segments(
        participant, raw_segments, corrections, version=version
    )
    scored = friction.score_segments(segments)
    stats = friction.compute_stats(scored, friction.segments_duration(segments))
    payload = {
        "segments": scored,
        "moments": [],
        "stats": stats,
        "model": None,
        "llm_ok": None,
        "stale": False,
        "deterministic": True,
    }
    with _corrected_cache_lock:
        if _corrections_version == version:
            _friction_cache[participant] = (version, payload)
    return payload


@transcripts_bp.route("/api/agent/<agent_key>/<participant>")
def api_agent_get(agent_key: str, participant: str) -> FlaskResponse:
    """Return an agent's result, its generation status, or 404.

    Success carries the result under the agent's ``manifest_field`` key, so the
    summary/citations/friction responses keep their historic shape. For every
    agent that depends on this one, a ``<dep_field>_generating`` flag (and
    ``<dep_field>_started_at`` when true) is added generically — that is how the
    summary poll still surfaces citation-generation status to the UI without
    special-casing it.
    """
    agent = thinking_agents.get_agent(agent_key)
    if agent is None:
        return err("Unknown agent", 404)
    field = agent["manifest_field"]
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        result = entry.get(field) if entry else None
        made = dict(_agent_made(entry, field)) if entry else {}
        segments_snapshot = list(entry.get("segments") or []) if entry else []
        corrections_snapshot = list(_manifest.get("corrections", []))
        version_snapshot = _corrections_version
    # Results saved before agents read redacted text still hold names.
    placeholders = _agent_placeholders(participant)
    if result:
        resp: dict[str, Any] = {field: redact.scrub_value(result, placeholders)}
        if made:
            resp["created_by"] = made.get("created_by", "")
        for dep in thinking_agents.AGENTS:
            if agent_key in dep["depends_on"]:  # depends_on holds agent keys
                dep_field = dep["manifest_field"]
                generating = _orchestrator.is_generating(participant, dep["key"])
                resp[f"{dep_field}_generating"] = generating
                if generating:
                    resp[f"{dep_field}_started_at"] = _orchestrator.started_at(
                        participant, dep["key"]
                    )
        return ok(**resp)
    if _orchestrator.is_generating(participant, agent_key):
        resp = {
            "started_at": _orchestrator.started_at(participant, agent_key),
            "partial": redact.scrub_text(
                _orchestrator.partial_text(participant, agent_key), placeholders
            ),
        }
        # Regenerate pops the stored field first; without this the scores vanish
        # for the whole run.
        deterministic = _deterministic_friction(
            agent_key,
            participant,
            segments_snapshot,
            corrections_snapshot,
            version=version_snapshot,
        )
        if deterministic is not None:
            resp["friction"] = deterministic
        return pending(**resp)
    # Nothing stored, nothing running: report why the last run failed.
    error = _orchestrator.error_for(participant, agent_key)
    deterministic = _deterministic_friction(
        agent_key,
        participant,
        segments_snapshot,
        corrections_snapshot,
        version=version_snapshot,
    )
    if deterministic is not None:
        resp = {"friction": deterministic}
        if error:
            resp["error"] = error
        return ok(**resp)
    if error:
        return err(error, 404)
    # Empty message on purpose: the client reads "never ran", not "failed".
    return err("", 404)


@transcripts_bp.route(
    "/api/agent/<agent_key>/<participant>/regenerate", methods=["POST"]
)
@require_ai()
@json_endpoint
def api_agent_regenerate(agent_key: str, participant: str) -> FlaskResponse:
    """Clear an agent's result and re-trigger it (bypassing its enabled config)."""
    start_analysis(agent_key, participant)
    return ok(generating=True)


def _require_redacted(participant: str) -> None:
    """Refuse a run asked for by hand or by an agent until Redact is done."""
    if redact_active(participant):
        raise ApiError(
            "Redact is still running. Try again when it finishes.",
            409,
            reason="redacting",
        )
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant) or {}
        error = transcripts.redaction_error(entry, participant)
    if error and entry.get("segments"):
        raise ApiError(error, 409, reason="unredacted")


def start_analysis(
    agent_key: str, participant: str, created_by: str | None = None
) -> None:
    """Clear *agent_key*'s result for *participant* and run it again.

    Manual trigger: runs even when the agent's enabled config is False so the
    frontend's per-participant controls can force a run. Requires a transcript
    and every dependency's result. Regenerating an agent also invalidates its
    dependents (``_invalidate_dependents``): e.g. regenerating summary clears
    citations and flags friction stale. ``run_agent`` auto-advances the chain
    on completion, so downstream enabled agents still run. A run already in
    flight is left alone. Raises ``ApiError`` when it cannot start.

    An outside agent's run (*created_by*) needs an installed model, may replace
    only its own result, and keeps the old one until the new one commits.
    """
    agent = thinking_agents.get_agent(agent_key)
    if agent is None:
        raise ApiError("Unknown agent", 404)
    if _orchestrator.is_generating(participant, agent_key):
        return
    _require_redacted(participant)
    field = agent["manifest_field"]
    agent_run = created_by is not None
    if agent_run and not llm_client.is_model_installed(
        thinking_agents.resolve_model(agent)
    ):
        raise ApiError(
            f"No local model is installed for the {agent_key}",
            409,
            reason="model_missing",
        )
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if not entry or not entry.get("segments"):
            raise ApiError(f"No transcript for {participant}", 404)
        if not _agent_dependencies_met(agent, entry):
            raise ApiError(f"Run {', '.join(agent['depends_on'])} first", 404)
        maker = _agent_made(entry, field).get("created_by")
        if agent_run and entry.get(field) and maker != created_by:
            raise ApiError(
                f"{participant} already has a {agent_key} that is not yours",
                409,
                reason="not_owner",
            )
    # Stop dependents before clearing fields, or a stale run commits later; stop
    # takes _manifest_lock.
    for dep in thinking_agents.AGENTS:
        if agent_key in dep["depends_on"]:
            _orchestrator.stop(dep["key"], participant, keep_asked=True)
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if (
            not entry
            or not entry.get("segments")
            or not _agent_dependencies_met(agent, entry)
        ):
            raise ApiError("No transcript or unmet dependency", 404)
        # This caller's run now; whoever asked before may not stop it.
        _orchestrator.drop_asked_locked(participant, agent_key)
        # Started by hand, so nothing waits for Redact any more.
        _awaiting_redact.discard(participant)
        if not agent_run:
            entry.pop(field, None)
            _invalidate_dependents(entry, agent)
    if not agent_run:
        _persist_manifest()
    else:
        _orchestrator.note_asked(participant, [agent_key], created_by)
    _orchestrator.run_agent(agent_key, participant, force=True)


def write_missing_analyses(
    participant: str, kinds: list[str], created_by: str
) -> dict[str, list[str]]:
    """Have the local model write each of *kinds* that *participant* lacks.

    The passes run one after another in dependency order, through the chain
    every pass advances. A stored result is never replaced here, whoever made
    it. Returns ``queued`` (asked for now), ``running`` (already under way) and
    ``stored`` kinds. Raises ``ApiError`` without a transcript or a model.
    """
    agents = [a for a in thinking_agents.AGENTS if a["key"] in kinds]
    _require_redacted(participant)
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if not entry or not entry.get("segments"):
            raise ApiError(f"No transcript for {participant}", 404)
        stored = [a["key"] for a in agents if entry.get(a["manifest_field"])]
    missing = [a for a in agents if a["key"] not in stored]
    for agent in missing:
        if not llm_client.is_model_installed(thinking_agents.resolve_model(agent)):
            raise ApiError(
                f"No local model is installed for the {agent['key']}",
                409,
                reason="model_missing",
            )
    keys = [a["key"] for a in missing]
    queued = _orchestrator.note_asked(participant, keys, created_by)
    if queued:
        _orchestrator.run_chain(participant)
    return {
        "queued": queued,
        "running": [key for key in keys if key not in queued],
        "stored": stored,
    }


@transcripts_bp.route("/api/agent/<agent_key>/<participant>/stop", methods=["POST"])
def api_agent_stop(agent_key: str, participant: str) -> FlaskResponse:
    """Abort an in-flight agent run.

    Sets the cancel event so the streaming LLM call closes its response
    promptly, freeing the model for another run. The UI flips to idle
    immediately. After a short delay, the model is unloaded from memory if no
    new run has started in the meantime.
    """
    if thinking_agents.get_agent(agent_key) is None:
        return err("Unknown agent", 404)
    if _orchestrator.stop(agent_key, participant):
        model = _agent_model(agent_key)
        if model:
            _schedule_model_unload(model)
    return ok(running=False)


# ---- Summary-only routes (SSE token stream + user edit) ----


# Summary token stream cadence: the SSE generator samples the orchestrator's
# partial buffer and pushes deltas.
_SUMMARY_STREAM_TICK = 0.1  # seconds between buffer samples
_SUMMARY_STREAM_START_GRACE = 2.0  # seconds to wait for the run to claim its slot


@transcripts_bp.route("/api/agent/summary/<participant>/stream")
def api_summary_stream(participant: str) -> FlaskResponse:
    """Stream summary tokens to the browser via SSE as the model produces them.

    Emits ``data: {"partial": "<text-so-far>"}`` each time the buffer grows and a
    final ``data: {"done": true}`` when the run finishes (or was never running).
    The client closes the stream on ``done`` — EventSource would otherwise treat
    the server-side close as an error and reconnect. On any transport failure the
    client falls back to the GET poll, so this is a pure enhancement.
    """

    placeholders = _agent_placeholders(participant)

    def _events():  # type: ignore[no-untyped-def]
        sent = 0
        deadline = time.monotonic() + _SUMMARY_STREAM_START_GRACE
        while True:
            generating = _orchestrator.is_generating(participant, "summary")
            text = _orchestrator.partial_text(participant, "summary")
            if len(text) > sent:
                sent = len(text)
                shown = redact.scrub_text(text, placeholders)
                yield f"data: {json.dumps({'partial': shown})}\n\n"
            if not generating:
                # Open race: regenerate may not have flipped is_generating yet;
                # wait briefly before done.
                if sent == 0 and time.monotonic() < deadline:
                    time.sleep(_SUMMARY_STREAM_TICK)
                    continue
                yield f"data: {json.dumps({'done': True})}\n\n"
                return
            time.sleep(_SUMMARY_STREAM_TICK)

    return Response(
        # Timed, unlike make_sse_channel: this stream ends on `done`, so wall time
        # is generation time.
        profiled_stream(stream_with_context(_events())),
        mimetype="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@transcripts_bp.route("/api/agent/summary/<participant>", methods=["PUT"])
def api_summary_save(participant: str) -> FlaskResponse:
    """Save a user-edited summary for a participant."""
    data = request.get_json(silent=True)
    summary_raw = (data or {}).get("summary", "")
    if not isinstance(summary_raw, str) or not summary_raw.strip():
        return err("Summary text is required")
    summary_agent = thinking_agents.get_agent("summary")
    assert summary_agent is not None  # built-in agent, always registered
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if not entry:
            return err("Participant not found", 404)
        # The editor shows placeholders; saving would store them as the summary.
        if redact.entry_applied(entry, entry.get("segments") or [], _redact_terms()):
            return err("Turn off redaction to edit", 409)
        # Under the lock: a running dependent cannot commit against the old summary.
        for dep in thinking_agents.AGENTS:
            if "summary" in dep["depends_on"]:
                _orchestrator.stop_locked(dep["key"], participant)
        entry["summary"] = summary_raw.strip()
        # Edited by a person: no longer the outside agent's.
        (entry.get("agent_analyses") or {}).pop("summary", None)
        _orchestrator.forget_error_locked(participant, "summary")
        # An edited summary invalidates dependents exactly like the regenerate route.
        _invalidate_dependents(entry, summary_agent)
    _schedule_persist()
    return ok()


def save_analysis(
    participant: str, kind: str, payload: dict[str, Any], model: str, created_by: str
) -> Any:
    """Store a summary, citations, friction moments or a report an outside agent wrote.

    The result takes the shape the local pass stores, so every reader shows it
    unchanged. Refused (``ApiError``) when the local model is writing it, when a
    dependency is missing, or when the stored one is not this agent's own. No AI
    switch applies: nothing here runs a model.
    """
    agent = thinking_agents.get_agent(kind)
    if agent is None:
        kinds = ", ".join(a["key"] for a in thinking_agents.AGENTS)
        raise ApiError(f"kind must be one of: {kinds}", reason="bad_args")
    field = agent["manifest_field"]

    def check(entry: dict[str, Any] | None) -> dict[str, Any]:
        """The entry when this agent may write *field* now; ApiError otherwise."""
        if not entry or not entry.get("segments"):
            raise ApiError(f"No transcript for {participant}", 404)
        if _orchestrator.is_generating(participant, kind):
            raise ApiError(
                f"The local model is writing the {kind} right now", 409, reason="busy"
            )
        if not _agent_dependencies_met(agent, entry):
            needs = ", ".join(agent["depends_on"])
            raise ApiError(f"Save the {needs} first", 409, reason="needs_summary")
        if entry.get(field) and _agent_made(entry, field).get("created_by") != (
            created_by
        ):
            raise ApiError(
                f"{participant} already has a {kind} that is not yours",
                409,
                reason="not_owner",
            )
        return entry

    with _manifest_lock:
        entry = check(_manifest.get("source_transcripts", {}).get(participant))
        snapshot = dict(entry)
        snapshot["participant"] = participant
        snapshot["segments"] = _corrected_segments(
            participant,
            list(entry["segments"]),
            list(_manifest.get("corrections", [])),
        )
    # Outside the lock: a report counts marks, which takes it again.
    try:
        result = thinking_agents.submitted_result(
            kind, snapshot, payload, model or created_by
        )
    except (ValueError, TypeError, AttributeError) as exc:
        raise ApiError(str(exc), reason="bad_args") from exc
    with _manifest_lock:
        entry = check(_manifest.get("source_transcripts", {}).get(participant))
        # A dependent still running would commit against the replaced result.
        _orchestrator.stop_dependents_locked(kind, participant)
        entry[field] = result
        _orchestrator.forget_error_locked(participant, kind)
        entry.setdefault("agent_analyses", {})[field] = {
            "created_by": created_by,
            "model": model,
            "saved_at": datetime.now(UTC).isoformat(),
        }
        _invalidate_dependents(entry, agent)
    _persist_manifest()
    return result


# ---- Corrections ----


@transcripts_bp.route("/api/corrections")
def api_corrections_list() -> FlaskResponse:
    """List all study-local corrections."""
    with _manifest_lock:
        corrections = list(_manifest.get("corrections", []))
    return ok(corrections=corrections)


@transcripts_bp.route("/api/corrections", methods=["POST"])
@json_endpoint
def api_corrections_add() -> FlaskResponse:
    """Add a manual correction."""
    data = require_json_body("Missing JSON body")

    from_text = str(data.get("from") or "").strip()
    to_text = str(data.get("to") or "").strip()
    if not from_text or not to_text:
        return err("'from' and 'to' required")

    removed: list[str] = []
    updated: list[str] = []
    with _manifest_lock:
        corrections = _manifest.setdefault("corrections", [])

        # Rewrite rules producing this word; identity reverts delete. Add the
        # pair unless purely reverting.
        for c in list(corrections):
            if c.get("to", "").lower() != from_text.lower():
                continue
            if c.get("from", "").lower() == to_text.lower():
                corrections.remove(c)
                removed.append(c["id"])
            else:
                c["to"] = to_text
                updated.append(c["id"])
        correction = None
        exists = any(
            c.get("from", "").lower() == from_text.lower()
            and c.get("to", "").lower() == to_text.lower()
            for c in corrections
        )
        pure_revert = bool(removed) and not updated
        if not pure_revert and not exists:
            correction = _new_correction(from_text, to_text)
            corrections.append(correction)

        _bump_corrections_version()  # add/update/remove invalidates corrected cache
    # Schedule outside _manifest_lock so it never nests with the debounce timer lock.
    _requeue_stale_redactions()
    _schedule_persist()
    return ok(correction=correction, removed=removed, updated=updated)


@transcripts_bp.route("/api/corrections/<correction_id>", methods=["DELETE"])
def api_corrections_delete(correction_id: str) -> FlaskResponse:
    """Remove a correction by ID."""
    with _manifest_lock:
        corrections = _manifest.get("corrections", [])
        before = len(corrections)
        _manifest["corrections"] = [
            c for c in corrections if c.get("id") != correction_id
        ]
        removed = before - len(_manifest["corrections"])
        if removed:
            _bump_corrections_version()  # deletion invalidates corrected cache

    if removed == 0:
        return err("Correction not found", 404)

    _requeue_stale_redactions()
    _schedule_persist()
    return ok()


# ---- Known terms ----
#
# Study glossary, forwarded to Whisper as hotwords; never touches stored text.


@transcripts_bp.route("/api/known-terms")
def api_known_terms_list() -> FlaskResponse:
    """List the study vocabulary."""
    with _manifest_lock:
        terms = list(_manifest.get("known_terms", []))
    return ok(terms=terms)


@transcripts_bp.route("/api/known-terms", methods=["POST"])
@json_endpoint
def api_known_terms_add() -> FlaskResponse:
    """Add a known term."""
    data = require_json_body("Missing JSON body")

    term = str(data.get("term", "")).strip()
    if not term:
        return err("'term' required")

    with _manifest_lock:
        terms = _manifest.setdefault("known_terms", [])
        # A duplicate is not an error; the input should just clear.
        duplicate = any(t.lower() == term.lower() for t in terms)
        if not duplicate:
            terms.append(term)
    if duplicate:
        return ok(term=None, duplicate=True)
    _schedule_persist()
    return ok(term=term)


@transcripts_bp.route("/api/known-terms/<path:term>", methods=["DELETE"])
def api_known_terms_delete(term: str) -> FlaskResponse:
    """Remove a known term."""
    with _manifest_lock:
        terms = _manifest.get("known_terms", [])
        kept = [t for t in terms if t.lower() != term.lower()]
        removed = len(terms) - len(kept)
        _manifest["known_terms"] = kept

    if removed == 0:
        return err("Term not found", 404)

    _schedule_persist()
    return ok()


# ---- Manual redaction terms ----
#
# Study-wide and matched at read time; /api/participants carries the list.


@transcripts_bp.route("/api/redact-terms", methods=["POST"])
@json_endpoint
def api_redact_terms_add() -> FlaskResponse:
    """Add a term; ``hidden``/``off`` count its matches by Redact switch state."""
    data = require_json_body("Missing JSON body")
    term = " ".join(str(data.get("term", "")).split())
    key = redact.surface_key(term)
    if len(key) < redact.TERM_MIN_CHARS:
        return err(f"A term needs at least {redact.TERM_MIN_CHARS} characters")

    with _manifest_lock:
        terms = _manifest.setdefault("redact_terms", [])
        # A duplicate is not an error; the input should just clear.
        duplicate = any(redact.surface_key(t) == key for t in terms)
        if not duplicate:
            terms.append(term)
            _bump_corrections_version()
        listed = list(terms)
        corrections = list(_manifest.get("corrections", []))
        version = _corrections_version
        snapshots = [
            (pid, list(entry["segments"]), redact.entry_wanted(entry))
            for pid, entry in _manifest.get("source_transcripts", {}).items()
            if entry.get("segments")
        ]
    if duplicate:
        return ok(terms=listed, duplicate=True)
    _schedule_persist()

    pattern = redact.term_pattern([term])
    assert pattern is not None  # the key passed the length check
    hidden = off = 0
    for pid, raw_segments, wanted in snapshots:
        corrected = _corrected_segments(pid, raw_segments, corrections, version=version)
        count = sum(len(pattern.findall(seg["text"])) for seg in corrected)
        if wanted:
            hidden += count
        else:
            off += count
    return ok(terms=listed, hidden=hidden, off=off)


@transcripts_bp.route("/api/redact-terms/<path:term>", methods=["DELETE"])
def api_redact_terms_delete(term: str) -> FlaskResponse:
    """Remove a redaction term; its matches show again."""
    key = redact.surface_key(term)
    with _manifest_lock:
        terms = _redact_terms()
        kept = [t for t in terms if redact.surface_key(t) != key]
        if len(kept) == len(terms):
            return err("Term not found", 404)
        _manifest["redact_terms"] = kept
        _bump_corrections_version()
    _schedule_persist()
    return ok(terms=kept)


# ---- Permanent redaction ----
#
# Rewrites stored text study-wide; nothing below can be undone.

# Other blueprints' in-memory copies and busy state; server.py wires both.
_scrub_hooks: list[Callable[[Callable[[str], str]], int]] = []
_scrub_busy: Callable[[], bool] = lambda: False


def configure_scrub(
    hooks: list[Callable[[Callable[[str], str]], int]], busy: Callable[[], bool]
) -> None:
    """Register the sibling stores a permanent redaction must also rewrite."""
    global _scrub_hooks, _scrub_busy
    _scrub_hooks = list(hooks)
    _scrub_busy = busy


def _permanent_plan(
    target: tuple[str, str] | None,
) -> tuple[list[dict[str, Any]], dict[str, set[tuple[str, str]]]]:
    """Items to rewrite and, per participant, the restored ones to leave alone.

    *target* is one ``(label, surface)``; None means every applied redaction.
    Caller holds _manifest_lock.
    """
    terms = _redact_terms()
    corrections = _manifest.get("corrections", [])
    surfaces: dict[tuple[str, str], set[str]] = {}
    restored: dict[str, set[tuple[str, str]]] = {}
    taken: dict[str, int] = {}
    for pid, entry in _manifest.get("source_transcripts", {}).items():
        segs = entry.get("segments") or []
        texts = [seg["text"] for seg in _corrected_segments(pid, segs, corrections)]
        for label, number in redact.baked_counters(texts).items():
            taken[label] = max(taken.get(label, 0), number)
        if target is not None:
            spans = [span for seg in segs for span in seg.get("pii") or []]
        else:
            view = redact.entry_view(entry, segs, texts, terms) or []
            spans = [span for seg_spans in view for span in seg_spans]
        for span in spans:
            surface = str(span.get("text") or "")
            ident = (span["label"], redact.surface_key(surface))
            if span.get("excluded"):
                restored.setdefault(pid, set()).add(ident)
            elif target is None or ident == (target[0], redact.surface_key(target[1])):
                surfaces.setdefault(ident, set()).add(surface)
    if target is not None:
        ident = (target[0], redact.surface_key(target[1]))
        surfaces.setdefault(ident, set()).add(target[1])
    # Numbered last, so placeholders that appear in a transcript count from 1.
    unmatched: set[tuple[str, str]] = set()
    if target is None:
        for term in terms:
            ident = (redact.TERM_LABEL, redact.surface_key(term))
            if ident not in surfaces:
                unmatched.add(ident)
            surfaces.setdefault(ident, set()).add(term)
    items = []
    for label, key in sorted(surfaces, key=lambda i: (i in unmatched, i)):
        taken[label] = taken.get(label, 0) + 1
        item = redact.permanent_item(
            label, f"[{label}_{taken[label]}]", surfaces[(label, key)]
        )
        items.append({**item, "ident": (label, key)})
    return items, restored


_Subn = Callable[[str], tuple[str, int]]


def _permanent_subs(
    items: list[dict[str, Any]], restored: dict[str, set[tuple[str, str]]]
) -> tuple[_Subn, dict[str, _Subn]]:
    """``text -> (new, hits)``: study-wide, plus one per participant with restores."""

    def make(skip: set[tuple[str, str]]) -> _Subn:
        built = redact.permanent_sub(i for i in items if i["ident"] not in skip)
        if built is None:
            return lambda text: (text, 0)
        pattern, replace = built
        return lambda text: pattern.subn(replace, text)

    return make(set()), {pid: make(skip) for pid, skip in restored.items()}


def _apply_permanent_locked(
    items: list[dict[str, Any]],
    sub: Callable[[str], str],
    subs: dict[str, Callable[[str], str]],
    restored: dict[str, set[tuple[str, str]]],
) -> dict[str, int]:
    """Rewrite the transcripts section in memory; caller holds _manifest_lock."""
    chosen = {item["ident"] for item in items}
    src = _manifest.get("source_transcripts", {})
    # A correction naming the word is applied once to the stored text, then removed.
    corrections = _manifest.get("corrections", [])
    naming = [
        c
        for c in corrections
        if sub(str(c.get("from") or "")) != c.get("from")
        or sub(str(c.get("to") or "")) != c.get("to")
    ]
    _manifest["corrections"] = [c for c in corrections if c not in naming]
    fields = [agent["manifest_field"] for agent in thinking_agents.AGENTS]
    counts = {"segments": 0, "participants": 0, "strings": 0}
    for pid, entry in src.items():
        segs = entry.get("segments") or []
        if naming:
            for seg, folded in zip(
                segs, transcripts.apply_corrections(segs, naming), strict=True
            ):
                if folded["text"] != seg["text"]:
                    seg["text"] = folded["text"]
                    seg.pop("words", None)
        entry_sub = subs.get(pid, sub)
        baked = sum(redact.bake_segment(seg, entry_sub) for seg in segs)
        counts["segments"] += baked
        counts["participants"] += bool(baked)
        dropped = chosen - restored.get(pid, set())
        shown = transcripts.apply_corrections(segs, _manifest["corrections"])
        for seg, cor in zip(segs, shown, strict=True):
            redact.rebase_spans(seg, cor["text"], dropped)
        # Output written while redaction was off holds the real text too.
        holder = {f: entry[f] for f in fields if f in entry}
        holder["labels"] = (entry.get("speakers") or {}).get("labels") or {}
        counts["strings"] += redact.scrub_in_place(holder, entry_sub)
        entry.update({f: holder[f] for f in fields if f in holder})
        block = entry.get("redaction") or {}
        if block.get("excluded"):
            block["excluded"] = [
                e
                for e in block["excluded"]
                if (e.get("label"), e.get("key")) not in dropped
            ]
    counts["strings"] += redact.scrub_in_place(_manifest.get("marks") or [], sub)
    counts["strings"] += len(naming)
    for name in ("known_terms", "redact_terms"):
        kept = [t for t in _manifest.get(name) or [] if sub(t) == t]
        if name == "redact_terms":
            kept = [
                t
                for t in kept
                if (redact.TERM_LABEL, redact.surface_key(t)) not in chosen
            ]
        counts["strings"] += len(_manifest.get(name) or []) - len(kept)
        _manifest[name] = kept
    _bump_corrections_version()
    _do_persist()
    return counts


def _scrub_other_stores(sub: Callable[[str], str]) -> dict[str, Any]:
    """Rewrite every store outside the transcripts section; returns the report."""
    root = utils.get_effective_output_dir()
    kept_paths: set[str] = set()

    def guarded(text: str) -> str:
        new = sub(text)
        if new == text or len(text) > 1024 or "\n" in text:
            return new
        # A string naming a real file stays, or the record would point nowhere.
        try:
            is_file = Path(text).is_file() or (root / text).is_file()
        except (OSError, ValueError):
            return new
        if is_file:
            kept_paths.add(text)
            return text
        return new

    strings = sum(hook(guarded) for hook in _scrub_hooks)
    for name in sorted(manifest_io.manifest_sections() - {"transcripts"}):
        data = manifest_io.load_manifest_section(name)
        changed = redact.scrub_in_place(data, guarded)
        if changed:
            strings += changed
            manifest_io.save_manifest_section(name, data)
    files, named = redact.scrub_files(root, sub, root / config.MANIFEST_FILENAME)
    saved = start_settings.load_config_json(_GLOBAL_DICTIONARY_FILE, default=None)
    if isinstance(saved, dict):
        clean = {
            "corrections": [
                c
                for c in saved.get("corrections", [])
                if sub(str(c.get("from") or "")) == c.get("from")
                and sub(str(c.get("to") or "")) == c.get("to")
            ],
            "known_terms": [t for t in saved.get("known_terms", []) if sub(t) == t],
        }
        if clean != saved:
            strings += 1
            start_settings.save_config_json(_GLOBAL_DICTIONARY_FILE, clean)
    return {
        "strings": strings,
        "files": files,
        "unfixed": sorted(set(named) | kept_paths),
    }


@transcripts_bp.route("/api/redact/permanent", methods=["POST"])
@json_endpoint
def api_redact_permanent() -> FlaskResponse:
    """Preview or run a permanent redaction.

    Body: ``{scope: "item"|"term"|"all", label?, text?, preview?, confirm?}``.
    An item (a detected surface) or a term covers every match in the study;
    ``all`` covers every applied redaction and every term. A run needs
    ``confirm`` to equal the word the preview returned.
    """
    data = require_json_body("Missing JSON body")
    scope = data.get("scope")
    if scope not in ("item", "term", "all"):
        raise ApiError("scope must be item, term or all")
    target = None
    if scope != "all":
        label = redact.TERM_LABEL if scope == "term" else str(data.get("label") or "")
        target = (label.strip(), str(data.get("text") or ""))
        if not target[0] or not redact.surface_key(target[1]):
            raise ApiError("label and text are required")
    preview = bool(data.get("preview"))
    if not preview:
        if data.get("confirm") != redact.PERMANENT_CONFIRM:
            raise ApiError(f"Type {redact.PERMANENT_CONFIRM} to confirm")
        import agent_loop

        # Checked before the lock (the worker lock never nests inside ours).
        tasks = _worker.get_all_tasks(include_partials=False) if _worker else []
        live = (transcripts.TASK_STATUS_QUEUED, transcripts.TASK_STATUS_RUNNING)
        # A running investigation would save its pre-scrub copy over the result.
        if (
            any(t["status"] in live for t in tasks)
            or _orchestrator.any_generating()
            or _scrub_busy()
            or agent_loop.running_id()
        ):
            return err("Wait for running tasks to finish", 409, reason="busy")

    with _manifest_lock:
        if not preview:
            _merge_completed_results_locked()
        items, restored = _permanent_plan(target)
        subn, subns = _permanent_subs(items, restored)
        if preview:
            corrections = _manifest.get("corrections", [])
            matches = participants = 0
            for pid, entry in _manifest.get("source_transcripts", {}).items():
                segs = entry.get("segments") or []
                entry_subn = subns.get(pid, subn)
                hits = sum(
                    entry_subn(seg["text"])[1]
                    for seg in _corrected_segments(pid, segs, corrections)
                )
                matches += hits
                participants += bool(hits)
            return ok(
                items=len(items),
                matches=matches,
                participants=participants,
                confirm=redact.PERMANENT_CONFIRM,
            )

        def plain(fn: _Subn) -> Callable[[str], str]:
            return lambda text: fn(text)[0]

        sub = plain(subn)
        subs = {pid: plain(fn) for pid, fn in subns.items()}
        report: dict[str, Any] = _apply_permanent_locked(items, sub, subs, restored)
    redact.forget_surfaces()
    other = _scrub_other_stores(sub)
    report["strings"] += other["strings"]
    return ok(
        items=len(items), files=other["files"], unfixed=other["unfixed"], **report
    )


# ---- Dictionary import/export ----
#
# One `type,from,to` CSV plus a global config-dir copy; import always merges.

_GLOBAL_DICTIONARY_FILE = "dictionary.json"


def _merge_dictionary_locked(
    corrections: list[dict[str, str]], terms: list[str]
) -> tuple[int, int]:
    """Merge entries into _manifest, skipping duplicates. Caller holds the lock.

    Returns the (corrections, terms) actually added.
    """
    existing = _manifest.setdefault("corrections", [])
    seen = {(c.get("from", "").lower(), c.get("to", "").lower()) for c in existing}
    added_corrections = 0
    for c in corrections:
        key = (c["from"].lower(), c["to"].lower())
        if key in seen:
            continue
        seen.add(key)
        existing.append(_new_correction(c["from"], c["to"]))
        added_corrections += 1

    known = _manifest.setdefault("known_terms", [])
    seen_terms = {t.lower() for t in known}
    added_terms = 0
    for term in terms:
        if term.lower() in seen_terms:
            continue
        seen_terms.add(term.lower())
        known.append(term)
        added_terms += 1

    if added_corrections:
        # Imported corrections rewrite displayed text; terms never do.
        _bump_corrections_version()
    return added_corrections, added_terms


@transcripts_bp.route("/api/dictionary.csv")
def api_dictionary_export() -> FlaskResponse:
    """Download corrections + known terms as one CSV."""
    with _manifest_lock:
        corrections = list(_manifest.get("corrections", []))
        terms = list(_manifest.get("known_terms", []))
    return Response(
        transcripts.dictionary_to_csv(corrections, terms), content_type="text/csv"
    )


@transcripts_bp.route("/api/dictionary/import", methods=["POST"])
@json_endpoint
def api_dictionary_import() -> FlaskResponse:
    """Merge a dictionary CSV into the study."""
    data = require_json_body("Missing CSV content")
    if not str(data.get("csv", "")).strip():
        return err("Missing CSV content")

    corrections, terms = transcripts.parse_dictionary_csv(str(data["csv"]))
    if not corrections and not terms:
        return err("No corrections or terms found in that file")

    with _manifest_lock:
        added_corrections, added_terms = _merge_dictionary_locked(corrections, terms)
    if added_corrections:
        _requeue_stale_redactions()
    _schedule_persist()
    return ok(
        corrections=added_corrections,
        terms=added_terms,
        skipped=(len(corrections) + len(terms)) - (added_corrections + added_terms),
    )


@transcripts_bp.route("/api/dictionary/global")
def api_dictionary_global_status() -> FlaskResponse:
    """Counts for the saved global dictionary, so the UI can label its buttons."""
    saved = start_settings.load_config_json(_GLOBAL_DICTIONARY_FILE, default=None)
    if not isinstance(saved, dict):
        return ok(exists=False, corrections=0, terms=0)
    return ok(
        exists=True,
        corrections=len(saved.get("corrections", [])),
        terms=len(saved.get("known_terms", [])),
    )


@transcripts_bp.route("/api/dictionary/global", methods=["POST"])
def api_dictionary_global_save() -> FlaskResponse:
    """Copy this study's dictionary to the config dir for reuse elsewhere."""
    with _manifest_lock:
        corrections = [
            c for c in _manifest.get("corrections", []) if not c.get("segment_id")
        ]
        terms = list(_manifest.get("known_terms", []))
    if not corrections and not terms:
        return err("Nothing to save")

    path = start_settings.save_config_json(
        _GLOBAL_DICTIONARY_FILE,
        {
            "corrections": corrections,
            "known_terms": terms,
            "saved": datetime.now(UTC).isoformat(),
        },
    )
    if path is None:
        return err("Could not write the global dictionary")
    return ok(corrections=len(corrections), terms=len(terms))


@transcripts_bp.route("/api/dictionary/global/load", methods=["POST"])
def api_dictionary_global_load() -> FlaskResponse:
    """Merge the saved global dictionary into this study."""
    saved = start_settings.load_config_json(_GLOBAL_DICTIONARY_FILE, default=None)
    if not isinstance(saved, dict):
        return err("No global dictionary saved yet", 404)

    corrections = [
        {"from": c.get("from", ""), "to": c.get("to", "")}
        for c in saved.get("corrections", [])
        if c.get("from") and c.get("to")
    ]
    terms = [str(t).strip() for t in saved.get("known_terms", []) if str(t).strip()]
    with _manifest_lock:
        added_corrections, added_terms = _merge_dictionary_locked(corrections, terms)
    if added_corrections:
        _requeue_stale_redactions()
    _schedule_persist()
    return ok(corrections=added_corrections, terms=added_terms)


# ---- Marks ----


def _resolve_mark(
    mark: dict[str, Any],
    partial_lookup: dict[str, list],
    pii_views: dict[str, Any],
) -> dict[str, Any]:
    """Enrich a mark with its segment's data (participant, start, end, text, valid).

    *partial_lookup* maps participant IDs to ``partial_segments`` lists from
    running transcription tasks, allowing marks made during streaming to
    resolve before the transcript is persisted. *pii_views* keeps each
    participant's redaction spans for the caller's other marks.
    """

    def _view(
        valid: bool, pid: str, seg: dict[str, Any] | None = None, text: str = ""
    ) -> dict[str, Any]:
        start, end = (seg["start"], seg["end"]) if seg is not None else (0, 0)
        return {
            **mark,
            "valid": valid,
            "participant": pid,
            "start": start,
            "end": end,
            "text": text,
        }

    seg_id = mark.get("segment_id", "")
    # segment IDs are "{participant}:{index}"
    parts = seg_id.split(":", 1)
    if len(parts) != 2:
        return _view(False, "")
    pid, idx_str = parts

    # Resolve by stable segment id, never by position, so marks survive list edits.
    src = _manifest.get("source_transcripts", {})
    entry = src.get(pid, {})
    segments = entry.get("segments", [])
    idx = next((i for i, s in enumerate(segments) if s.get("id") == seg_id), None)
    if idx is not None:
        corrections = _manifest.get("corrections", [])
        # Correct the whole list once (memoized) instead of per mark.
        corrected = _corrected_segments(pid, segments, corrections)
        seg = corrected[idx]
        text = seg["text"]
        if pid not in pii_views:
            pii_views[pid] = _redacted_view(segments, corrected, entry, _redact_terms())
        pii_view = pii_views[pid]
        if pii_view is not None:
            text = redact.render_text(text, pii_view[idx])
        return _view(True, pid, seg, text)

    # Running-task partials carry no ids, so their suffix is a positional index.
    if partial_lookup:
        partial_segs = partial_lookup.get(pid, [])
        try:
            partial_idx = int(idx_str)
        except ValueError:
            partial_idx = -1
        if 0 <= partial_idx < len(partial_segs):
            seg = partial_segs[partial_idx]
            # Redact has not seen these lines yet, so they are not quoted.
            return _view(
                True, pid, seg, "" if redact.entry_wanted(entry) else seg["text"]
            )

    return _view(False, pid)


def _build_partial_lookup() -> dict[str, list]:
    """Build a participant→partial_segments map from running transcription tasks."""
    if not _worker:
        return {}
    lookup: dict[str, list] = {}
    for task in _worker.get_all_tasks():
        if task["status"] == transcripts.TASK_STATUS_RUNNING:
            segs = task.get("partial_segments", [])
            if segs:
                lookup[task["participant"]] = segs
    return lookup


def _resolved_marks() -> list[dict[str, Any]]:
    """Every mark resolved; the partial lookup runs outside _manifest_lock."""
    # get_all_tasks takes the worker lock, so never nest it inside ours.
    partial_lookup = _build_partial_lookup()
    pii_views: dict[str, Any] = {}
    with _manifest_lock:
        return [
            _resolve_mark(m, partial_lookup, pii_views)
            for m in _manifest.get("marks", [])
        ]


def marks_for_participant(pid: str) -> list[dict[str, Any]]:
    """Resolved, valid marks for one participant, sorted by start time.

    Reuses the in-memory manifest (no disk read) so the Screenspace blueprint
    can surface transcript marks without re-loading state. Mirrors the
    resolution in ``api_marks_list``; filters to marks whose resolved
    participant equals *pid* and drops any that no longer resolve.
    """
    resolved = _resolved_marks()
    out = [m for m in resolved if m.get("valid") and m.get("participant") == pid]
    out.sort(key=lambda m: m.get("start", 0))
    return out


def intake_transcript(pid: str, mark_ids: list[str]) -> tuple[str, str]:
    """Return (transcribed_at, reader text of the segments *mark_ids* name)."""
    mark_set = set(mark_ids)
    with _manifest_lock:
        entry = _manifest.get("source_transcripts", {}).get(pid, {})
        if transcripts.redaction_error(entry, pid):
            return entry.get("transcribed_at", ""), ""
        wanted = {
            m.get("segment_id")
            for m in _manifest.get("marks", []) or []
            if isinstance(m, dict) and m.get("id") in mark_set
        }
        segments = list(entry.get("segments", []) or [])
        corrected = _corrected_segments(pid, segments, _manifest.get("corrections", []))
        texts = redact.entry_texts(
            entry, [seg["text"] for seg in corrected], _redact_terms()
        )
        parts = [
            text.strip()
            for seg, text in zip(segments, texts, strict=True)
            if seg.get("id") in wanted and text.strip()
        ]
        return entry.get("transcribed_at", ""), " ".join(parts)


@transcripts_bp.route("/api/marks")
def api_marks_list() -> FlaskResponse:
    """List all marks, enriched with resolved segment data."""
    resolved = _resolved_marks()
    return ok(
        marks=resolved,
        categories=config.MARK_CATEGORIES,
    )


@transcripts_bp.route("/api/intake-poll")
def api_intake_poll() -> FlaskResponse:
    """Combined Studio-intake poll: running-state booleans + resolved marks.

    Collapses the Studio intake client's four transcript polls (transcribe
    status, model-status, participants, marks) into one request. ``agents_running``
    is read straight from the orchestrator's in-memory in-flight tracking, so —
    unlike /api/participants — this never stat()s or probes a video file."""
    tasks_running = False
    if _worker:
        for t in _worker.get_all_tasks(include_partials=False):
            if t["status"] == transcripts.TASK_STATUS_RUNNING:
                tasks_running = True
                break
    with _transcript_model_warming_lock:
        model_warming = _transcript_model_warming
    agents_running = any(
        _orchestrator.is_generating(p["id"], "summary")
        or _orchestrator.is_generating(p["id"], "citations")
        for p in _participants
    )
    resolved = _resolved_marks()
    return ok(
        status={
            "tasks_running": tasks_running,
            "model_warming": model_warming,
            "agents_running": agents_running,
        },
        marks={"marks": resolved, "categories": config.MARK_CATEGORIES},
    )


@transcripts_bp.route("/api/marks", methods=["POST"])
@json_endpoint
def api_marks_add() -> FlaskResponse:
    """Create marks for one or more segments."""
    data = require_json_body("Missing JSON body")

    segment_ids = data.get("segment_ids", [])
    if not segment_ids:
        return err("segment_ids required")

    touched = add_marks(
        segment_ids,
        data.get("category") or None,
        data.get("label") or None,
        data.get("severity") or None,
    )
    return ok(marks=touched)


def add_marks(
    segment_ids: list[str],
    category: str | None,
    label: str | None,
    severity: str | None = None,
    created_by: str = "",
) -> list[dict[str, Any]]:
    """Mark segments and persist; an agent never touches someone else's mark."""
    with _manifest_lock:
        touched, _ = transcripts.upsert_marks(
            _manifest.setdefault("marks", []),
            segment_ids,
            category,
            label,
            severity,
            created_by,
        )
        touched = [dict(mark) for mark in touched]

    _schedule_persist()
    return touched


@transcripts_bp.route("/api/marks/<mark_id>", methods=["PUT"])
@json_endpoint
def api_marks_update(mark_id: str) -> FlaskResponse:
    """Update a mark's category or label."""
    data = require_json_body("Missing JSON body")

    with _manifest_lock:
        marks = _manifest.get("marks", [])
        target = find_by_id(marks, mark_id)
        if not target:
            return err("Mark not found", 404)

        if "category" in data:
            target["category"] = data["category"] or None
        if "label" in data:
            target["label"] = data["label"] or None
        if "severity" in data:
            target["severity"] = data["severity"] or None
        transcripts.claim_mark(target)

    _schedule_persist()
    return ok(mark=target)


@transcripts_bp.route("/api/marks/<mark_id>", methods=["DELETE"])
def api_marks_delete(mark_id: str) -> FlaskResponse:
    """Remove a mark by ID, or bulk-delete with JSON body {ids: [...]}."""
    # Bulk delete: DELETE /api/marks with {ids: [...]} — mark_id may be a placeholder
    data = request.get_json(silent=True)
    ids_to_remove: list[str] = data["ids"] if data and data.get("ids") else [mark_id]

    with _manifest_lock:
        marks = _manifest.get("marks", [])
        remove_set = set(ids_to_remove)
        before = len(marks)
        _manifest["marks"] = [m for m in marks if m.get("id") not in remove_set]
        removed = before - len(_manifest["marks"])

    if removed == 0:
        return err("Mark not found", 404)

    _schedule_persist()
    return ok(removed=removed)


# ---- Search ----


def _shown_segments(
    participant: str = "", strict: bool = False
) -> dict[str, list[dict[str, Any]]]:
    """Reader-view segments per participant: corrected, redacted, speaker-named.

    *strict* hides every known detection and study term, whatever the
    participant's redaction switch says (see ``_strict_entry``).
    """
    # Snapshot under the lock; a cache-miss correction pass must not stall other
    # routes.
    with _manifest_lock:
        src = _manifest.get("source_transcripts", {})
        corrections = list(_manifest.get("corrections", []))
        version_snapshot = _corrections_version
        segment_snapshots = {
            pid: list(entry["segments"])
            for pid, entry in src.items()
            if entry.get("segments") and participant in ("", pid)
        }
        entries_by_pid = {
            pid: _strict_entry(src[pid]) if strict else dict(src[pid])
            for pid in segment_snapshots
        }
        terms = _redact_terms()

    shown: dict[str, list[dict[str, Any]]] = {}
    for pid, raw_segments in segment_snapshots.items():
        corrected = _corrected_segments(
            pid, raw_segments, corrections, version=version_snapshot
        )
        entry = entries_by_pid[pid]
        labels = dict((entry.get("speakers") or {}).get("labels") or {})
        pii_view = _redacted_view(raw_segments, corrected, entry, terms)
        if strict and pii_view is not None:
            # A speaker renamed to a detected name must not slip past the text.
            hidden = redact.surface_placeholders(pii_view)
            labels = {
                key: redact.scrub_text(name, hidden) for key, name in labels.items()
            }
        rows: list[dict[str, Any]] = []
        for i, (raw, seg) in enumerate(zip(raw_segments, corrected, strict=True)):
            speaker = seg.get("speaker", "")
            rows.append(
                {
                    "participant": pid,
                    "segment_id": raw.get("id", ""),
                    "start": seg["start"],
                    "end": seg["end"],
                    # Match what the page shows, so hidden names stay unfindable.
                    "text": (
                        redact.render_text(seg["text"], pii_view[i])
                        if pii_view is not None
                        else seg["text"]
                    ),
                    "speaker": speaker,
                    "speaker_name": (
                        speakers.speaker_display_name(speaker, labels)
                        if speaker
                        else ""
                    ),
                }
            )
        shown[pid] = rows
    return shown


def search_segments(
    query: str, participant: str = "", context: int = 0, strict: bool = False
) -> tuple[list[dict[str, Any]], dict[str, int]]:
    """Case-insensitive hits in the shown text, plus per-participant counts.

    *context* adds that many neighbouring segments as ``before`` / ``after``.
    """
    needle = query.lower()
    results: list[dict[str, Any]] = []
    counts: dict[str, int] = {}
    for pid, rows in _shown_segments(participant, strict).items():
        for i, row in enumerate(rows):
            n = row["text"].lower().count(needle)
            if not n:
                continue
            counts[pid] = counts.get(pid, 0) + n
            hit = {**row, "count": n}
            if context > 0:
                hit["before"] = rows[max(0, i - context) : i]
                hit["after"] = rows[i + 1 : i + 1 + context]
            results.append(hit)
    return results, counts


def segments_between(
    participant: str, start: float, end: float, strict: bool = False
) -> list[dict[str, Any]]:
    """Shown segments of *participant* that overlap ``start..end`` seconds."""
    rows = _shown_segments(participant, strict).get(participant, [])
    return [row for row in rows if row["start"] < end and row["end"] > start]


def transcript_states() -> dict[str, dict[str, Any]]:
    """What an outside agent meets per transcribed participant.

    ``redacted``: placeholders stand in for something in the strict view.
    ``screened``: the Redact pass has checked it; study terms alone do not
    count. ``wanted``: redaction is on for this participant. ``redacting``: a
    Redact pass is queued or running. ``analyses``: who supplied each stored
    analysis, ``"app"`` for the local model or a person.
    """
    redacting = {t["participant"] for t in _active_tasks("redact")}
    with _manifest_lock:
        # Merged agent transcriptions whose pass is not queued yet count too.
        if config.REQUIRE_REDACTION_FOR_AGENTS:
            redacting |= _agent_transcribed
        terms = _redact_terms()
        states: dict[str, dict[str, Any]] = {}
        for pid, entry in _manifest.get("source_transcripts", {}).items():
            segments = entry.get("segments")
            if not segments:
                continue
            states[pid] = {
                "segments": len(segments),
                "redacted": redact.entry_applied(_strict_entry(entry), segments, terms),
                "screened": redact.is_checked(segments),
                "wanted": redact.entry_wanted(entry),
                "redacting": pid in redacting,
                "analyses": {
                    agent["key"]: _agent_made(entry, agent["manifest_field"]).get(
                        "created_by", "app"
                    )
                    for agent in thinking_agents.AGENTS
                    if entry.get(agent["manifest_field"])
                },
            }
        return states


def untranscribed() -> dict[str, str]:
    """Participants with video and no transcript: ``queued``, ``running`` or ``none``."""
    _refresh_participants()
    active = {t["participant"]: t["status"] for t in _active_tasks("transcribe")}
    with _manifest_lock:
        src = _manifest.get("source_transcripts", {})
        done = {pid for pid, entry in src.items() if entry.get("segments")}
    return {
        p["id"]: active.get(p["id"], "none")
        for p in list(_participants)
        if p.get("has_video") and p["id"] not in done
    }


@transcripts_bp.route("/api/search")
def api_search() -> FlaskResponse:
    """Keyword search across all transcribed participants."""
    query = request.args.get("q", "").strip()
    if not query:
        return ok(
            query="",
            total_count=0,
            results=[],
            counts_by_participant={},
        )
    results, counts = search_segments(query)
    return ok(
        query=query,
        total_count=sum(counts.values()),
        results=results,
        counts_by_participant=counts,
    )


# ---- Transcription queue ----


@transcripts_bp.route("/api/transcribe/warmup", methods=["POST"])
def api_transcribe_warmup() -> FlaskResponse:
    """Background-load the Whisper model when automatic prewarm is not ``off``.

    Never downloads a model silently: if the configured model isn't cached yet,
    skips with ``reason: model_not_cached`` (plus ``model``/``size_mb``) so the
    frontend can confirm the download. Re-post with ``{"force": true}`` to
    proceed after the user agrees.
    """
    # A skip, not a 403: pages post this unprompted.
    if utils.ai_blocked("transcription"):
        return ok(skipped=True, reason="ai_disabled")
    if _transcribe_prewarm_setting() == "off":
        return ok(
            skipped=True,
            reason="prewarm_disabled",
        )

    if transcripts.is_transcription_model_loaded():
        return ok(already_loaded=True)

    data = request.get_json(silent=True) or {}
    force = bool(data.get("force"))
    # A force downloads onto the host, so only the host may send it.
    if force and not server_utils.is_local_request():
        return server_utils.host_only_refusal()
    model = config.TRANSCRIBE_MODEL
    if error := transcripts.missing_folder_error(model):
        return ok(skipped=True, reason="model_folder_missing", error=error)
    if not force and not transcripts.is_whisper_model_cached(model):
        return ok(
            skipped=True,
            reason="model_not_cached",
            model=model,
            size_mb=transcripts.whisper_size_mb(model),
        )

    global _transcript_model_warming

    with _transcript_model_warming_lock:
        if _transcript_model_warming:
            return ok(already_warming=True)
        if transcripts.is_transcription_model_loaded():
            return ok(already_loaded=True)
        _transcript_model_warming = True

    def _run_warmup() -> None:
        global _transcript_model_warming
        try:
            transcripts.warmup_transcription_model()
        finally:
            with _transcript_model_warming_lock:
                _transcript_model_warming = False

    threading.Thread(
        target=_run_warmup, daemon=True, name="transcript-model-warmup"
    ).start()
    return ok(started=True)


@transcripts_bp.route("/api/transcribe/model-status")
def api_transcribe_model_status() -> FlaskResponse:
    """Report whether faster-whisper is loaded or a warm-up is in progress."""
    with _transcript_model_warming_lock:
        warming = _transcript_model_warming
    return ok(
        loaded=transcripts.is_transcription_model_loaded(),
        # OR in on-demand loads, or a healthy load reads as "failed to load".
        warming=warming or transcripts.is_transcription_model_loading(),
        model=config.TRANSCRIBE_MODEL,
        error=transcripts.transcription_model_error(),
        download=transcripts.model_download_state(),
        prewarm=_transcribe_prewarm_setting(),
    )


def _download_job(
    registry: JobRegistry, job_key: str, fn: Callable[..., bool]
) -> Callable[[dict[str, Any]], None]:
    """Job body relaying *fn*'s progress into *registry*, then its outcome."""

    def _run_download(token: dict[str, Any]) -> None:
        def _on_progress(chunk: dict[str, Any]) -> None:
            fields: dict[str, Any] = {}
            if chunk.get("status"):
                fields["status"] = chunk["status"]
            for key in ("total", "completed"):
                if isinstance(chunk.get(key), (int, float)):
                    fields[key] = int(chunk[key])
            registry.publish(job_key, token, **fields)

        succeeded = False
        try:
            succeeded = fn(on_progress=_on_progress)
        finally:
            fields = {"done": True, "succeeded": succeeded}
            if succeeded:
                fields["status"] = "success"
            elif not token.get("error"):
                fields["error"] = "Download failed"
            registry.publish(job_key, token, **fields)

    return _run_download


@transcripts_bp.route("/api/models/llm/download", methods=["POST"])
@require_ai()
def api_llm_download() -> FlaskResponse:
    """Download a GGUF model in the background, tracking progress.

    The frontend calls this only after the user confirms the download, then
    polls /api/models/llm/download-status for progress.
    """
    data = request.get_json(silent=True) or {}
    model = (data.get("model") or "").strip()
    if not model:
        return err("Missing model")

    run = _download_job(
        _llm_downloads,
        model,
        lambda on_progress: llm_client.download_model(model, on_progress=on_progress),
    )
    if _llm_downloads.start(model, run, name=f"llm-download-{model}") is None:
        return ok(already_downloading=True)
    return ok(started=True)


@transcripts_bp.route("/api/models/llm/download-status")
def api_llm_download_status() -> FlaskResponse:
    """Report progress for a download started via /api/models/llm/download."""
    model = (request.args.get("model") or "").strip()
    if not model:
        return err("Missing model")
    snapshot = _llm_downloads.get(model)
    if snapshot is None:
        return ok(found=False)
    return ok(found=True, **snapshot)


@transcripts_bp.route("/api/models/llm/<name>", methods=["DELETE"])
def api_llm_delete(name: str) -> FlaskResponse:
    """Delete a downloaded GGUF (or an external model's symlink).

    Only touches the models dir; deleting a symlink to an ecosystem cache
    (llama.cpp, HF hub) removes the link, never the cached file. An Ollama
    model is refused outright: the scan re-offers it from Ollama's manifests,
    so only ``ollama rm`` removes it. Refused while any agent is generating
    with the model, since the unload would abort that run mid-stream.
    """
    name = (name or "").strip()
    if not name:
        return err("Missing model")
    if llm_client.is_ollama_model(name):
        return err("Managed by Ollama; remove it with ollama rm", 409)
    target = llm_client.model_file(name)
    if target.parent != llm_client.models_dir() or not (
        target.is_file() or target.is_symlink()
    ):
        return err("Model not found", 404)
    if _model_busy(name) or not llm_client.unload_if_idle(name):
        return err("Model is in use")
    try:
        target.unlink()
        # Its vision file is useless without it.
        llm_client.projector_file(name).unlink(missing_ok=True)
    except OSError as exc:
        return err(f"Delete failed: {exc}")
    return ok(deleted=True)


@transcripts_bp.route("/api/models/llm/projector/download", methods=["POST"])
@require_ai()
def api_projector_download() -> FlaskResponse:
    """Download a catalog model's vision projector in the background."""
    data = request.get_json(silent=True) or {}
    model = (data.get("model") or "").strip()
    if not model:
        return err("Missing model")
    if not llm_client.projector_info(model)["available"]:
        return err("No vision download for this model", 404)

    key = f"projector:{model}"
    run = _download_job(
        _llm_downloads,
        key,
        lambda on_progress: llm_client.download_projector(
            model, on_progress=on_progress
        ),
    )
    if _llm_downloads.start(key, run, name=f"projector-download-{model}") is None:
        return ok(already_downloading=True)
    return ok(started=True)


@transcripts_bp.route("/api/models/llm/projector/download-status")
def api_projector_download_status() -> FlaskResponse:
    """Progress of a download started via /api/models/llm/projector/download."""
    model = (request.args.get("model") or "").strip()
    if not model:
        return err("Missing model")
    snapshot = _llm_downloads.get(f"projector:{model}")
    if snapshot is None:
        return ok(found=False)
    return ok(found=True, **snapshot)


@transcripts_bp.route("/api/models/llm/projector/<name>", methods=["DELETE"])
def api_projector_delete(name: str) -> FlaskResponse:
    """Delete a model's vision projector; refused while the model is in use."""
    target = llm_client.projector_file((name or "").strip())
    if target.parent != llm_client.projectors_dir() or not target.is_file():
        return err("Vision is not installed for this model", 404)
    # The loaded instance holds the file; the next request restarts the router.
    if _model_busy(name) or not llm_client.unload_if_idle(name):
        return err("Model is in use")
    try:
        target.unlink()
    except OSError as exc:
        return err(f"Delete failed: {exc}")
    return ok(deleted=True)


@transcripts_bp.route("/api/models/redact/download", methods=["POST"])
@require_ai()
def api_redact_download() -> FlaskResponse:
    """Download the Redact model in the background; poll download-status."""
    if redact.is_redact_model_available():
        return ok(installed=True)

    run = _download_job(_redact_downloads, _REDACT_JOB, redact.download)
    if _redact_downloads.start(_REDACT_JOB, run, name="redact-download") is None:
        return ok(already_downloading=True)
    return ok(started=True)


@transcripts_bp.route("/api/models/redact/download-status")
def api_redact_download_status() -> FlaskResponse:
    """Progress of the Redact model download, plus whether it is installed."""
    snapshot = _redact_downloads.get(_REDACT_JOB)
    installed = redact.is_redact_model_available()
    if snapshot is None:
        return ok(found=False, installed=installed)
    return ok(found=True, installed=installed, **snapshot)


@transcripts_bp.route("/api/models/redact", methods=["DELETE"])
def api_redact_delete() -> FlaskResponse:
    """Delete the downloaded Redact model; refused while a redact task runs."""
    if not redact.is_redact_model_available():
        return err("Model not found", 404)
    if _active_tasks("redact"):
        return err("Model is in use")
    try:
        redact.remove()
    except OSError as exc:
        return err(f"Delete failed: {exc}")
    return ok(deleted=True)


def _downloaded_model_paths(kind: str) -> list[Path]:
    """Files and folders clipgen downloaded for one switch's models."""
    if kind == "transcription":
        return transcripts.whisper_cache_dirs()
    paths: list[Path] = []
    directory = llm_client.models_dir()
    if directory.is_dir():
        paths.extend(sorted(directory.glob("*.gguf")))
    projectors = llm_client.projectors_dir()
    if projectors.is_dir():
        paths.extend(sorted(projectors.glob("*.gguf")))
    base = redact.models_dir()
    paths.extend(
        base / a["filename"] for a in redact.ASSETS if (base / a["filename"]).is_file()
    )
    return paths


def _path_bytes(path: Path) -> int:
    """Bytes of regular files at or under *path*; symlinks count as nothing."""
    if path.is_symlink():
        return 0
    if path.is_file():
        return path.stat().st_size
    return sum(
        item.stat().st_size
        for item in path.rglob("*")
        if item.is_file() and not item.is_symlink()
    )


def _models_in_use(kind: str) -> bool:
    """True while a task, agent or download is using *kind*'s models."""
    if kind == "transcription":
        with _transcript_model_warming_lock:
            warming = _transcript_model_warming
        return warming or bool(_active_tasks("transcribe"))
    downloading = any(
        not token["done"]
        for registry in (_llm_downloads, _redact_downloads)
        for token in registry.snapshot().values()
    )
    return (
        downloading
        or bool(_orchestrator.busy_models() | llm_client.models_in_use())
        or bool(_active_tasks("redact"))
    )


@transcripts_bp.route("/api/models/downloaded")
def api_models_downloaded() -> FlaskResponse:
    """Count and size of the downloaded models, per AI switch."""
    usage = {}
    for kind in config.AI_OFF_MESSAGES:
        paths = _downloaded_model_paths(kind)
        try:
            size = sum(_path_bytes(p) for p in paths)
        except OSError:
            size = 0
        usage[kind] = {"count": len(paths), "bytes": size}
    return ok(**usage)


@transcripts_bp.route("/api/models/downloaded/<kind>", methods=["DELETE"])
def api_models_remove(kind: str) -> FlaskResponse:
    """Delete every model downloaded for one switch; refused while in use.

    LLM symlinks into another tool's cache lose the link only. Ollama's own
    store is never touched.
    """
    if kind not in config.AI_OFF_MESSAGES:
        return err("Unknown model kind", 404)
    if _models_in_use(kind):
        return err("Models are in use")
    paths = _downloaded_model_paths(kind)
    if kind == "transcription":
        transcripts.unload_transcription_model()
    else:
        llm_client.stop_server()
    removed = 0
    try:
        for path in paths:
            if path.is_dir() and not path.is_symlink():
                shutil.rmtree(path)
            else:
                path.unlink(missing_ok=True)
            removed += 1
        if kind == "ai":
            redact.remove()
    except OSError as exc:
        return err(f"Delete failed: {exc}", removed=removed)
    return ok(removed=removed)


@transcripts_bp.route("/api/models/llm/start", methods=["POST"])
@require_ai()
def api_llm_start() -> FlaskResponse:
    """Start ``llama-server`` on the user's behalf and report the outcome.

    ``llm_client.start_server()`` is lock-serialized and also reachable from
    the connection-refused retry inside ``generate()``; this route exists so a
    user looking at a dead AI panel can trigger it directly. Synchronous on
    purpose: it is bounded by the client's own 60 s startup timeout, and a
    user who just clicked "Start AI server" wants the answer, not a second
    poller to babysit.
    """
    if not llm_client.is_installed():
        return err("AI runtime is not installed")
    started = llm_client.start_server()
    if not started:
        return err(llm_client.take_last_error() or "AI server did not start")
    return ok(started=True)


@transcripts_bp.route("/api/transcribe", methods=["POST"])
@require_ai("transcription")
@json_endpoint
def api_transcribe() -> FlaskResponse:
    """Enqueue participant(s) for background transcription."""
    data = require_json_body("Missing JSON body")
    participant_ids = data.get("participants", [])
    if not participant_ids:
        return err("No participants specified")
    if data.get("allow_download") and not server_utils.is_local_request():
        return server_utils.host_only_refusal()
    try:
        tasks = queue_transcription(
            participant_ids,
            force=data.get("force", False),
            overrides=data.get("overrides") or {},
            allow_download=bool(data.get("allow_download")),
        )
    except ApiError as exc:
        if exc.fields.get("reason") == "model_not_cached":
            return refused("model_not_cached", uncached=exc.fields["uncached"])
        raise
    return ok(tasks=tasks)


def queue_transcription(
    participant_ids: list[str],
    force: bool = False,
    overrides: dict[str, Any] | None = None,
    allow_download: bool = False,
    created_by: str = "",
) -> list[dict[str, Any]]:
    """Queue transcription for *participant_ids*; returns the queued tasks.

    Skips participants without video, already queued, or already transcribed
    unless *force*. Raises ``ApiError`` on bad overrides or an uncached model.
    """
    overrides = overrides or {}
    # Refresh first so a video dropped in since page load can be enqueued.
    _refresh_participants()
    available = {p["id"]: p for p in _participants}
    enqueued = []

    with _manifest_lock:
        src = _manifest.get("source_transcripts", {})
        # Under the lock that covers the enqueue, so a concurrent POST cannot duplicate.
        transcribing = {t["participant"] for t in _active_tasks("transcribe")}

        # Resolve eligible participants and their effective Whisper model
        # (override → default).
        eligible: list[dict[str, Any]] = []
        for pid in participant_ids:
            p = available.get(pid)
            if not p or not p.get("has_video") or pid in transcribing:
                continue

            # Skip already-transcribed unless force
            if not force and pid in src and src[pid].get("segments"):
                continue

            o = overrides.get(pid) or {}
            model_override = o.get("model") or None
            language_override = o.get("language") or None
            # Not `or None`: track 0 is a valid selection.
            raw_index = o.get("audio_index")
            audio_override: int | None = None
            if raw_index is not None and str(raw_index).strip() != "":
                try:
                    audio_override = int(raw_index)
                except (TypeError, ValueError):
                    raise ApiError(f"Invalid audio_index for {pid}")
                if audio_override < 0:
                    raise ApiError(f"Invalid audio_index for {pid}")
            # Track upper bound and window clamping are the worker's job; 0.0 is
            # a valid start.
            window: dict[str, float | None] = {
                "start_seconds": None,
                "end_seconds": None,
            }
            for key in ("start_seconds", "end_seconds"):
                raw = o.get(key)
                if raw is None or str(raw).strip() == "":
                    continue
                try:
                    val = float(raw)
                except (TypeError, ValueError):
                    raise ApiError(f"Invalid marker range for {pid}")
                if not math.isfinite(val) or val < 0:
                    raise ApiError(f"Invalid marker range for {pid}")
                window[key] = val
            if (
                window["start_seconds"] is not None
                and window["end_seconds"] is not None
                and window["end_seconds"] <= window["start_seconds"]
            ):
                raise ApiError(f"Invalid marker range for {pid}")
            effective_model = model_override or config.TRANSCRIBE_MODEL
            if error := transcripts.missing_folder_error(effective_model):
                raise ApiError(error)
            entry = src.get(pid) or {}
            switch = {"redaction": entry.get("redaction")}
            if error := transcripts.redaction_error(switch, pid):
                raise ApiError(error, 409, reason="redaction")
            diarize = _diarize_wanted(entry) and not utils.ai_blocked()
            if diarize and not _speaker_model_ready():
                if "enabled" in (entry.get("speakers") or {}):
                    raise ApiError("Speaker model is not installed", 409)
                utils.warning_print("Speaker model is not installed; skipping.")
                diarize = False
            eligible.append(
                {
                    "participant": p,
                    "model": model_override,
                    "language": language_override,
                    "audio_index": audio_override,
                    "effective_model": effective_model,
                    "start_seconds": window["start_seconds"],
                    "end_seconds": window["end_seconds"],
                    "diarize": diarize,
                }
            )

        # Authoritative download gate for direct API calls; the browser
        # confirmation is advisory.
        if not allow_download:
            uncached: list[str] = []
            for e in eligible:
                effective_model = e["effective_model"]
                if (
                    effective_model not in uncached
                    and not transcripts.is_whisper_model_cached(effective_model)
                ):
                    uncached.append(effective_model)
            if uncached:
                raise ApiError(
                    "Whisper model not downloaded",
                    reason="model_not_cached",
                    uncached=[
                        {"model": m, "size_mb": transcripts.whisper_size_mb(m)}
                        for m in uncached
                    ],
                )

        for e in eligible:
            p = e["participant"]
            task = transcripts.create_transcript_task(
                p["id"],
                p["video_paths"],
                model=e["model"],
                language=e["language"],
                audio_index=e["audio_index"],
                start_seconds=e["start_seconds"],
                end_seconds=e["end_seconds"],
                diarize=e["diarize"],
            )
            if created_by:
                task["created_by"] = created_by
            if _worker:
                _worker.enqueue(task)
            enqueued.append(_task_info(task))
    return enqueued


@transcripts_bp.route("/api/transcribe/status")
def api_transcribe_status() -> FlaskResponse:
    """Poll transcription task status."""
    tasks = []
    if _worker:
        # include_partials=False keeps the poll cheap; clients pull segments via
        # /api/transcribe/<task_id>/segments?since=N.
        for t in _worker.get_all_tasks(include_partials=False):
            task_info = _task_info(t)
            if t["status"] == transcripts.TASK_STATUS_RUNNING:
                task_info["partial_count"] = t.get("partial_count", 0)
                task_info["transcribe_started_at"] = t.get("transcribe_started_at")
            else:
                # A finished task's stale phase would relabel pills.
                task_info.pop("phase")
            tasks.append(task_info)
    return ok(
        tasks=tasks,
        worker_alive=_worker.is_alive if _worker else False,
    )


@transcripts_bp.route("/api/transcribe/<task_id>/segments")
def api_transcribe_segments(task_id: str) -> FlaskResponse:
    """Return a running task's partial-segment tail from ``?since=N`` (append-only)."""
    if not _worker:
        return err("Worker not initialized", 500)
    try:
        since = int(request.args.get("since", 0))
    except (TypeError, ValueError):
        since = 0
    segments, total = _worker.get_partial_segments(task_id, since)
    return ok(segments=segments, total=total)


@transcripts_bp.route("/api/transcribe/<task_id>", methods=["DELETE"])
def api_transcribe_cancel(task_id: str) -> FlaskResponse:
    """Cancel or dismiss a transcription task. ?dismiss=true fully removes it."""
    if not _worker:
        return err("Worker not initialized", 500)

    if request.args.get("dismiss") == "true":
        if not _worker.remove_task(task_id):
            return err("Task not found", 404)
        _persist_manifest()
        return ok()

    if _worker.cancel(task_id):
        _persist_manifest()
        return ok()

    return err("Task not found or already finished")


# ---- Manifest persistence ----


def _persist_manifest() -> None:
    """Persist the current manifest state through a single synchronized path.

    Synchronous callers (task completion, atexit flush) supersede any pending
    debounced write — cancel the timer here so we don't double-flush.
    """
    _cancel_pending_persist_timer()
    with _manifest_lock:
        _do_persist()


def _merge_completed_results_locked() -> list[str]:
    """Merge completed task results into the in-memory manifest.

    Caller must hold _manifest_lock. Merges (not replaces) so that extra keys
    like "summary" added by other threads are preserved. Kept separate from the
    disk write so callers can register the thinking-agent chain off the freshly
    merged segments *before* the (slower) persist.

    Each task is merged exactly once (tracked in ``_merged_task_ids``). Returns
    the participant ids whose segments were freshly merged on this call, in
    completion order, so the completion handler can refresh their agent outputs.
    """
    if not _worker:
        return []
    merged_pids: list[str] = []
    entries_changed = False
    # include_partials=False: the merge needs only status/result, and this runs
    # under _manifest_lock.
    for task in _worker.get_all_tasks(include_partials=False):
        if (
            task["status"] == transcripts.TASK_STATUS_COMPLETED
            and task.get("result")
            and task["id"] not in _merged_task_ids
        ):
            pid = task["participant"]
            src = _manifest.setdefault("source_transcripts", {})
            if task.get("kind") == "speakers":
                # Labels land by id on the live list; marks and agents stay put.
                live = src.get(pid)
                if (
                    live
                    and live.get("segments")
                    and not _speakers_off(live)
                    and task.get("transcribed_at") == live.get("transcribed_at")
                ):
                    _apply_speaker_result(live, task["result"])
                    entries_changed = True
                _merged_task_ids.add(task["id"])
                continue
            if task.get("kind") == "redact":
                live = src.get(pid)
                if live and live.get("segments") and not _redact_off(live):
                    _apply_redact_result(live, task["result"])
                    # A correction made during the pass left it reading old text.
                    corrections = _manifest.get("corrections", [])
                    shown = transcripts.apply_corrections(live["segments"], corrections)
                    _recheck_locked(pid, live, shown)
                    entries_changed = True
                _merged_task_ids.add(task["id"])
                continue
            existing = src.get(pid, {})
            if "speakers" in task["result"] and _speakers_off(existing):
                # Switched off mid-transcription: the labels arrive unwanted.
                task["result"].pop("speakers", None)
                for seg in task["result"].get("segments") or []:
                    seg.pop("speaker", None)
            if existing.get("segments"):
                # Re-minted ids: drop marks made before this run started, not queued.
                task_started = task.get("started_at") or ""
                _manifest["marks"] = [
                    m
                    for m in _manifest.get("marks", [])
                    if (m.get("segment_id") or "").split(":", 1)[0] != pid
                    or (m.get("created") or "") >= task_started
                ]
                # Line edits name the old ids too.
                _manifest["corrections"] = [
                    c
                    for c in _manifest.get("corrections", [])
                    if (c.get("segment_id") or "").split(":", 1)[0] != pid
                ]
            retranscribed = bool(existing.get("segments"))
            if str(task.get("created_by") or "").startswith("agent:"):
                _agent_transcribed.add(pid)
            else:
                _agent_transcribed.discard(pid)
            existing.update(task["result"])
            # Agents can read, and cache, these lines before the save.
            transcripts.assign_segment_ids(pid, existing.get("segments") or [])
            src[pid] = existing
            _merged_task_ids.add(task["id"])
            merged_pids.append(pid)
            collab.add_activity(
                "transcript",
                "transcript ready",
                target={"kind": "transcript", "participant": pid},
            )
            if retranscribed:
                # Ids are positional; comments follow their time span instead.
                collab_comments.reanchor_segments(
                    pid,
                    [
                        (
                            f"{pid}:{i}",
                            float(s.get("start") or 0),
                            float(s.get("end") or 0),
                        )
                        for i, s in enumerate(existing.get("segments") or [])
                    ],
                    str(existing.get("transcribed_at") or ""),
                )
    # Queue completion side effects whichever caller merged (a debounced
    # _do_persist can win).
    _pending_chain_pids.extend(merged_pids)
    if merged_pids or entries_changed:
        # Segments were just replaced; invalidate the corrected-segments cache.
        _bump_corrections_version()
    return merged_pids


def _apply_speaker_result(live: dict[str, Any], result: dict[str, Any]) -> None:
    """Write a speaker pass onto the live entry, keeping ids, renames and overrides.

    Fresh cluster ids are remapped onto the previous run's by overlap so a
    "Moderator" rename still points at the same voice, and lines the user
    forced (``speaker_manual``) keep their choice. After an off/on round trip
    the live list carries no ids; the disable path's ``stash`` stands in.
    """
    fresh = {
        s.get("id"): s.get("speaker") for s in result["segments"] if s.get("speaker")
    }
    previous = {
        s.get("id"): s.get("speaker") for s in live["segments"] if s.get("speaker")
    }
    stash = (live.get("speakers") or {}).get("stash") or {}
    restored_manual: set[str] = set()
    if not previous and stash.get("assignments"):
        previous = dict(stash["assignments"])
        restored_manual = set(stash.get("manual") or [])
    mapping = speakers.remap_speaker_ids(previous, fresh) if previous else {}
    for seg in live["segments"]:
        if seg.get("speaker_manual") and seg.get("speaker"):
            continue
        sid = seg.get("id")
        if sid in restored_manual:
            seg["speaker"] = previous[sid]
            seg["speaker_manual"] = True
            continue
        label = fresh.get(sid)
        if label:
            seg["speaker"] = mapping.get(label, label)
        else:
            seg.pop("speaker", None)
    ids = {int(s["speaker"]) for s in live["segments"] if s.get("speaker")}
    block = dict(result["speakers"])
    block["count"] = max(ids) if ids else 0
    old_labels = (live.get("speakers") or {}).get("labels") or {}
    block["labels"] = {k: v for k, v in old_labels.items() if int(k) in ids}
    live["speakers"] = block


def _apply_redact_result(live: dict[str, Any], result: dict[str, Any]) -> None:
    """Write a redact pass onto the live entry by segment id; the text is untouched."""
    fresh = {s.get("id"): s for s in result["segments"] if s.get("id")}
    for seg in live["segments"]:
        redact.tag_segment(seg, fresh.get(seg.get("id")) or {})
    live["redaction"] = redact.on_block(live)


def _do_persist() -> None:
    """Persist manifest to disk - caller must hold _manifest_lock."""
    _merge_completed_results_locked()
    transcripts.save_transcripts_manifest(
        _manifest.get("source_transcripts", {}),
        _manifest.get("corrections", []),
        marks=_manifest.get("marks"),
        known_terms=_manifest.get("known_terms", []),
        redact_terms=_manifest.get("redact_terms", []),
    )


# Debounced manifest write; SIGKILL loses the pending flush (accepted). The
# lambda lets tests monkeypatch _do_persist.
(_schedule_persist, _flush_pending_persist, _cancel_pending_persist_timer) = (
    make_debounced_persist(lambda: _do_persist(), _manifest_lock)
)

atexit.register(_flush_pending_persist)


# ---- Thinking-agent orchestration ----


def _on_task_complete() -> None:
    """Merge completed results into memory, start the thinking-agent chain for
    newly completed participants, then persist to disk.

    Ordering matters: run_chain registers the summary agent in _in_flight (which
    drives the UI's "generating" state) *before* the slow disk write, shrinking
    the window where a task reads as completed but no agent reads as running.
    """
    with _manifest_lock:
        # Merge first so next_eligible() sees the new segments; drain
        # _pending_chain_pids, not this call's return.
        _merge_completed_results_locked()
        merged_pids = list(dict.fromkeys(_pending_chain_pids))
        _pending_chain_pids.clear()

    # Stop old-transcript runs before clearing, or they commit after the clear;
    # stop takes _manifest_lock.
    for pid in merged_pids:
        for agent in thinking_agents.AGENTS:
            _orchestrator.stop(agent["key"], pid)

    with _manifest_lock:
        src = _manifest.get("source_transcripts", {})
        for pid in merged_pids:
            entry = src.get(pid)
            if not entry:
                continue
            # A fresh transcript invalidates every agent's prior output.
            for agent in thinking_agents.AGENTS:
                entry.pop(agent["manifest_field"], None)
            # Fresh text carries no spans; queue the pass when wanted.
            agent_needs = (
                pid in _agent_transcribed and config.REQUIRE_REDACTION_FOR_AGENTS
            )
            _agent_transcribed.discard(pid)
            if (
                (redact.entry_wanted(entry) or agent_needs)
                and not _redact_off(entry)
                and _redact_model_ready()
                and not utils.ai_blocked()
            ):
                _enqueue_redact_task(pid, entry)
            # With redaction on, the chain starts after this transcript's pass.
            if redact.entry_wanted(entry):
                _awaiting_redact.add(pid)
            else:
                _awaiting_redact.discard(pid)

    # run_chain re-acquires the non-reentrant _manifest_lock, so it runs outside
    # the block.
    for pid in merged_pids:
        if pid not in _awaiting_redact:
            _orchestrator.run_chain(pid)
    _start_redacted_chains()

    _persist_manifest()


def _start_redacted_chains() -> None:
    """Start waiting chains whose Redact pass finished or was switched off."""
    with _manifest_lock:
        src = _manifest.get("source_transcripts", {})
        ready = [
            pid
            for pid in _awaiting_redact
            if not redact.entry_wanted(src.get(pid) or {})
            or redact.is_checked((src.get(pid) or {}).get("segments") or [])
        ]
        _awaiting_redact.difference_update(ready)
    for pid in ready:
        _orchestrator.run_chain(pid)


def _hold_for_redact(participant: str) -> bool:
    """Make the chain wait when Redact came on, or runs again, partway through."""
    with _manifest_lock:
        # Under the lock, so a pass that ends now still finds this chain waiting.
        active = redact_active(participant)
        entry = _manifest.get("source_transcripts", {}).get(participant) or {}
        held = redact.entry_wanted(entry) and (
            active or transcripts.redaction_error(entry, participant) is not None
        )
        if held:
            _awaiting_redact.add(participant)
    return held


def _agent_enabled(agent: thinking_agents.Agent) -> bool:
    """Return True if *agent* is enabled in the current config."""
    if utils.ai_blocked():
        return False
    return agent["key"] in config.LLM_AUTO_RUN


def _agent_dependencies_met(
    agent: thinking_agents.Agent, entry: dict[str, Any]
) -> bool:
    """Return True if every dependency agent's manifest field is populated
    on *entry*."""
    for dep_key in agent["depends_on"]:
        dep = thinking_agents.get_agent(dep_key)
        if dep is None:
            return False
        if not entry.get(dep["manifest_field"]):
            return False
    return True


class AgentOrchestrator:
    """Owns per-agent in-flight, cancel-event, and thread state.

    Encapsulates the dicts and orchestration helpers that previously lived as
    module-level globals. Methods reach into module-level ``_manifest``,
    ``_persist_manifest``, and ``_cancel_pending_unload`` directly — fine
    because this class is module-internal and those names resolve at call
    time.

    The shared ``_manifest_lock`` is passed in at construction so atomicity
    between manifest reads and in-flight slot claims is preserved verbatim
    against the pre-refactor behavior.

    Per-run cancel events: when an agent starts for a participant, a fresh
    ``threading.Event`` is registered; the LLM transport closes its
    streaming HTTP response on ``event.set()``, which unblocks the read loop
    and frees the model promptly. ``stop`` looks up the event and sets it.
    The ``cancel_event.is_set()`` re-check in ``run_agent`` gates the
    result-and-chain-advance step as defense-in-depth for finish-vs-cancel
    races.
    """

    def __init__(self, lock: threading.Lock) -> None:
        self._lock = lock
        self._in_flight: dict[str, set[str]] = {
            a["key"]: set() for a in thinking_agents.AGENTS
        }
        self._cancel_events: dict[str, dict[str, threading.Event]] = {
            a["key"]: {} for a in thinking_agents.AGENTS
        }
        # Claim time (epoch seconds) so a UI reattach shows true elapsed time;
        # tracks _in_flight.
        self._started_at: dict[str, dict[str, float]] = {
            a["key"]: {} for a in thinking_agents.AGENTS
        }
        self._threads: dict[str, set[threading.Thread]] = {
            a["key"]: set() for a in thinking_agents.AGENTS
        }
        # Streamed tokens per run (only summary streams); its own lock keeps
        # per-token appends off _manifest_lock.
        self._partial: dict[str, dict[str, list[str]]] = {
            a["key"]: {} for a in thinking_agents.AGENTS
        }
        self._partial_lock = threading.Lock()
        # Passes an agent asked for, per participant: {key: who asked}.
        self._asked: dict[str, dict[str, str]] = {}
        # Why the last run stored nothing; set on empty runs, read by status routes.
        self._errors: dict[str, dict[str, str]] = {
            a["key"]: {} for a in thinking_agents.AGENTS
        }

    def error_for(self, participant: str, agent_key: str) -> str:
        """Why *agent_key*'s last run for *participant* stored nothing (``""``).

        Peeked, not popped: a reload must still explain an empty panel, and two
        surfaces read it (the agent route and the participants payload). The
        next run for that pair clears it.
        """
        with self._lock:
            return self._errors.get(agent_key, {}).get(participant, "")

    def errors_for(self, participant: str) -> dict[str, str]:
        """Every agent's last failure reason for *participant*, keyed by agent."""
        with self._lock:
            return {
                key: per_pid[participant]
                for key, per_pid in self._errors.items()
                if participant in per_pid
            }

    def _record_failure(self, agent_key: str, participant: str, message: str) -> None:
        """Remember why a run stored nothing; it is no longer asked for."""
        with self._lock:
            self._errors.setdefault(agent_key, {})[participant] = message
            self.drop_asked_locked(participant, agent_key)

    def forget_error_locked(self, participant: str, agent_key: str) -> None:
        """Someone else's result replaced the failed one; caller holds the lock."""
        self._errors.get(agent_key, {}).pop(participant, None)

    def drop_asked_locked(self, participant: str, agent_key: str) -> None:
        """Forget one asked pass; caller holds the lock."""
        asked = self._asked.get(participant, {})
        asked.pop(agent_key, None)
        if not asked:
            self._asked.pop(participant, None)

    def note_asked(self, participant: str, keys: list[str], actor: str) -> list[str]:
        """Record that *actor* wants *keys*; returns those not already under way.

        An asked pass runs even when it is not automatic, as soon as the chain
        reaches it. The record goes when the pass ends or anything is stopped.
        """
        with self._lock:
            asked = self._asked.setdefault(participant, {})
            new = [
                key
                for key in keys
                if key not in asked and participant not in self._in_flight[key]
            ]
            asked.update(dict.fromkeys(new, actor))
            if not asked:
                del self._asked[participant]
        return new

    def queued(self, participant: str) -> list[str]:
        """Asked passes still waiting for their turn."""
        with self._lock:
            return [
                key
                for key in self._asked.get(participant, {})
                if participant not in self._in_flight[key]
            ]

    def stop_asked(self, participant: str, actor: str) -> list[str]:
        """Drop and stop the passes *actor* asked for; others keep running."""
        with self._lock:
            asked = self._asked.get(participant, {})
            mine = [key for key, who in asked.items() if who == actor]
            theirs = {key: who for key, who in asked.items() if who != actor}
            for key in mine:
                self.stop_locked(key, participant)
            self._asked.pop(participant, None)
            if theirs:
                self._asked[participant] = theirs
        if theirs:
            # The stopped pass would have started the next one.
            self.run_chain(participant)
        return mine

    def _busy_locked(self, participant: str) -> bool:
        """True while any pass runs for *participant*; caller holds the lock."""
        return any(participant in pids for pids in self._in_flight.values())

    def _drop_stranded(self, participant: str, keys: list[str]) -> None:
        """Forget asked *keys* when no run is left to start them."""
        with self._lock:
            if self._busy_locked(participant):
                return
            for key in keys:
                self.drop_asked_locked(participant, key)

    def partial_text(self, participant: str, agent_key: str) -> str:
        """Return the tokens streamed so far for an in-flight run (``""`` if none)."""
        with self._partial_lock:
            return "".join(self._partial.get(agent_key, {}).get(participant, []))

    def is_generating(self, participant: str, agent_key: str) -> bool:
        """Return True if *agent_key* is currently running for *participant*."""
        return participant in self._in_flight.get(agent_key, set())

    def started_at(self, participant: str, agent_key: str) -> float | None:
        """Epoch seconds when *agent_key* started running for *participant*.

        ``None`` when no run is in flight. Lets the frontend seed its elapsed
        clock from the true start so navigating away and back doesn't reset it.
        """
        return self._started_at.get(agent_key, {}).get(participant)

    def stop(self, agent_key: str, participant: str, keep_asked: bool = False) -> bool:
        """Abort an in-flight run. Returns True iff a run was actually stopped.

        Releases the in-flight slot immediately so subsequent ``is_generating``
        polls (e.g. from the UI) flip to idle without waiting for the daemon
        thread's ``finally`` block to fire. Passes asked for go too, unless
        *keep_asked*: the caller then runs something that advances the chain.
        """
        with self._lock:
            return self.stop_locked(agent_key, participant, keep_asked)

    def stop_dependents_locked(
        self, agent_key: str, participant: str, keep_asked: bool = False
    ) -> None:
        """Stop every agent that reads *agent_key*'s result; caller holds the lock."""
        for dep in thinking_agents.AGENTS:
            if agent_key in dep["depends_on"]:
                self.stop_locked(dep["key"], participant, keep_asked)

    def stop_locked(
        self, agent_key: str, participant: str, keep_asked: bool = False
    ) -> bool:
        """:meth:`stop` for a caller already holding ``_manifest_lock``."""
        if participant not in self._in_flight.get(agent_key, set()):
            return False
        event = self._cancel_events.get(agent_key, {}).get(participant)
        if not keep_asked:
            # Nothing advances the chain now, so what waited goes too.
            self._asked.pop(participant, None)
        self._in_flight[agent_key].discard(participant)
        self._started_at.get(agent_key, {}).pop(participant, None)
        with self._partial_lock:
            self._partial.get(agent_key, {}).pop(participant, None)
        if event is not None:
            event.set()
        return True

    def any_generating(self) -> bool:
        """True while any agent runs for any participant."""
        with self._lock:
            return any(self._in_flight.values())

    def busy_models(self) -> set[str]:
        """Model values of agents with an in-flight run, and of the live investigation."""
        with self._lock:
            keys = [k for k, pids in self._in_flight.items() if pids]
        models = set()
        for key in keys:
            model = _agent_model(key)
            if model:
                models.add(model)
        if agent_loop.running_id():
            models.add(agent_loop.investigate_model())
        return models

    def stop_all(self) -> None:
        """Abort every in-flight run across all agents (output-folder move).

        The cancel events gate the commit step in ``run_agent``, so a run that
        finishes after this returns discards its result instead of writing it
        into the new folder's manifest.
        """
        events: list[threading.Event] = []
        with self._lock:
            for agent_key, pids in self._in_flight.items():
                for participant in pids:
                    event = self._cancel_events.get(agent_key, {}).get(participant)
                    if event is not None:
                        events.append(event)
                pids.clear()
                self._started_at.get(agent_key, {}).clear()
                # The next study reuses these participant ids.
                self._errors.get(agent_key, {}).clear()
            self._asked.clear()
        with self._partial_lock:
            for per_agent in self._partial.values():
                per_agent.clear()
        for event in events:
            event.set()

    def next_eligible(
        self,
        participant: str,
        force: bool = False,
        skip: set[str] | None = None,
    ) -> thinking_agents.Agent | None:
        """Find the first agent that should run next for *participant*.

        An agent is eligible when:
          - it is enabled, or an agent asked for it (*force* bypasses this too),
          - its result is not already on the entry,
          - all of its dependencies are satisfied,
          - it is not already running for this participant,
          - its key is not in *skip*.

        *skip* exists for the chain advance after a run that stored nothing: the
        agent's field is still empty, so it would otherwise be picked again
        immediately and loop.
        """
        with self._lock:
            entry = _manifest.get("source_transcripts", {}).get(participant)
            if not entry or not entry.get("segments"):
                return None
            asked = self._asked.get(participant, {})
            # An outside agent wrote here: the local model runs only when asked.
            outside = any(
                _agent_made(entry, agent["manifest_field"])
                for agent in thinking_agents.AGENTS
            )
            for agent in thinking_agents.AGENTS:
                if skip and agent["key"] in skip:
                    continue
                wanted = force or agent["key"] in asked
                if not wanted and (outside or not _agent_enabled(agent)):
                    continue
                if entry.get(agent["manifest_field"]):
                    continue
                if participant in self._in_flight.get(agent["key"], set()):
                    continue
                if not _agent_dependencies_met(agent, entry):
                    continue
                return agent
        return None

    def _commit_locked(
        self, agent: thinking_agents.Agent, snapshot: dict[str, Any], result: Any
    ) -> bool:
        """Store *result* over what the run's *snapshot* held; caller holds the lock.

        A result someone saved while the pass ran stands instead. False when the
        participant's transcript is gone.
        """
        participant, field = snapshot["participant"], agent["manifest_field"]
        entry = _manifest.get("source_transcripts", {}).get(participant)
        if entry is None:
            return False
        now = entry.get(field)
        if now is not None and now != snapshot.get(field):
            return True
        # A kept old result is replaced only now; so are its dependents.
        if now is not None:
            self.stop_dependents_locked(agent["key"], participant, keep_asked=True)
            _invalidate_dependents(entry, agent)
        entry[field] = result
        # The local model's now, not the outside agent's.
        (entry.get("agent_analyses") or {}).pop(field, None)
        return True

    def run_agent(
        self,
        agent_key: str,
        participant: str,
        force: bool = False,
        skip: set[str] | None = None,
    ) -> None:
        """Spawn a daemon thread to run a single agent for *participant*.

        On success, the agent's result is written to the manifest and the chain
        advances to the next eligible agent. Guards against double-spawning via
        the in-flight set. Pass *force* to bypass the config enabled check
        (used by manual triggers from the UI).

        *skip* carries the keys of agents that already had their turn in this
        chain and stored nothing; it is forwarded to the next ``run_chain`` so
        the exclusion accumulates. Without that, two agents that both fail to
        commit take turns re-qualifying each other forever — each one's field
        stays empty and it leaves the in-flight set when its thread ends.
        """
        agent = thinking_agents.get_agent(agent_key)
        if agent is None:
            return
        # The switch beats force; manual triggers obey it too.
        if utils.ai_blocked():
            return
        if not force and not _agent_enabled(agent):
            return
        chain_skip = set(skip or ())

        cancel_event = threading.Event()
        # Check-and-claim atomically so two near-simultaneous triggers cannot
        # both spawn a thread.
        with self._lock:
            if participant in self._in_flight[agent_key]:
                return
            self._in_flight[agent_key].add(participant)
            self._cancel_events[agent_key][participant] = cancel_event
            self._started_at[agent_key][participant] = datetime.now(UTC).timestamp()
            self._errors[agent_key].pop(participant, None)
        # Bound once so a stopped run cannot write into its successor's buffer.
        buf: list[str] = []
        with self._partial_lock:
            self._partial[agent_key][participant] = buf

        # Cancel a Stop-scheduled unload for this model; the run would only force
        # a reload.
        model = _agent_model(agent_key)
        if model:
            _cancel_pending_unload(model)

        def _run() -> None:
            leftover, tried = False, chain_skip
            try:
                with self._lock:
                    entry = _manifest.get("source_transcripts", {}).get(participant)
                    if not entry or not entry.get("segments"):
                        return
                    # Snapshot so the slow model call runs without the lock.
                    snapshot = {**entry, "participant": participant}
                    # What the model reads: corrected, then redacted. self._lock
                    # is _manifest_lock, so no version is needed.
                    shown = transcripts.analysis_input(
                        entry,
                        participant,
                        _corrected_segments(
                            participant,
                            list(entry["segments"]),
                            list(_manifest.get("corrections", [])),
                        ),
                        _redact_terms(),
                    )

                def _sink(tok: str) -> None:
                    with self._partial_lock:
                        buf.append(tok)

                result = agent["run"](shown, cancel_event, _sink)
                # Defense in depth: a Stop in the same tick drops the result.
                if cancel_event.is_set():
                    return
                committed = False
                if result is not None:
                    with self._lock:
                        # Re-check inside the lock so a Stop between snapshot and
                        # commit wins.
                        if cancel_event.is_set():
                            return
                        committed = self._commit_locked(agent, snapshot, result)
                        self.drop_asked_locked(participant, agent_key)
                if committed:
                    _persist_manifest()
                    collab.bump("transcripts.analysis")
                    # Auto-advance is always force=False, so a regenerate never
                    # cross-triggers a disabled sibling.
                    self.run_chain(participant, force=False, skip=chain_skip)
                else:
                    # Stored nothing; skip this agent so the chain advances instead
                    # of spinning on it.
                    tried = chain_skip | {agent_key}
                    self._record_failure(
                        agent_key,
                        participant,
                        llm_client.take_last_error()
                        or f"The {agent_key} agent produced no result.",
                    )
                    self.run_chain(participant, force=False, skip=tried)
            except Exception as exc:
                utils.warning_print(
                    f"{agent_key} generation failed for {participant}: {exc}"
                )
                tried = chain_skip | {agent_key}
                self._record_failure(agent_key, participant, str(exc))
                # A raising agent stores nothing either, so advance the chain; not
                # after a Stop.
                if not cancel_event.is_set():
                    self.run_chain(participant, force=False, skip=tried)
            finally:
                with self._lock:
                    # Clean up only if the slot is still ours; Stop-then-Regenerate
                    # may have installed a successor.
                    slot = self._cancel_events.get(agent_key, {}).get(participant)
                    if slot is cancel_event:
                        self._in_flight[agent_key].discard(participant)
                        self._cancel_events[agent_key].pop(participant, None)
                        self._started_at[agent_key].pop(participant, None)
                        with self._partial_lock:
                            self._partial.get(agent_key, {}).pop(participant, None)
                        leftover = participant in self._asked and not (
                            self._busy_locked(participant)
                        )
                    self._threads[agent_key].discard(t)
                if leftover:
                    # Asked for after this run last advanced the chain.
                    self.run_chain(participant, skip=tried)

        t = threading.Thread(
            target=profiling.scoped(
                "agent", meta={"agent": agent_key, "participant": participant}
            )(_run),
            daemon=True,
            name=f"{agent['key']}-{participant}",
        )
        with self._lock:
            self._threads[agent_key].add(t)
        t.start()

    def run_chain(
        self, participant: str, force: bool = False, skip: set[str] | None = None
    ) -> None:
        """Advance the thinking-agent chain for *participant* by one step.

        Starts the first eligible agent (if any). When that agent completes,
        ``run_agent`` re-enters this method to start the next step. Pass
        *force* to bypass config enable checks for manual/UI-triggered runs, and
        *skip* to exclude agent keys from consideration (see ``next_eligible``).
        """
        # Only what waited before the look below; a newer request looks itself.
        waiting = self.queued(participant)
        if _hold_for_redact(participant):
            # Asked passes wait too; _start_redacted_chains comes back here.
            return
        agent = self.next_eligible(participant, force=force, skip=skip)
        if agent is None or utils.ai_blocked():
            self._drop_stranded(participant, waiting)
            return
        force = force or agent["key"] in self._asked.get(participant, {})
        self.run_agent(agent["key"], participant, force=force, skip=skip)


_orchestrator = AgentOrchestrator(_manifest_lock)


# ---- State initialization ----


def _init_transcripts_state() -> None:
    """Initialize module-level state for Transcript routes.

    Loads manifest, resolves participant video paths, and starts the
    background worker thread. Runs at launch and when the output folder moves.
    """
    global _manifest, _worker, _participants_key

    # Retire the old session's background work first, or it merges into the new
    # study's manifest.
    if _worker is not None:
        _worker.on_task_complete = None
        _worker.cancel_all()
        _worker.stop(join_timeout=2.0)
    _orchestrator.stop_all()

    _manifest = transcripts.load_transcripts_manifest()
    _merged_task_ids.clear()
    _pending_chain_pids.clear()
    _awaiting_redact.clear()
    # The memo is keyed on (participant, version), and participant ids repeat
    # across studies.
    _bump_corrections_version()

    _participants_key = ()
    _refresh_participants()

    _worker = transcripts.TranscriptWorker()
    _worker.on_task_complete = _on_task_complete
    _worker.start()

    # Reclaim a stale empty manifest from a prior session; the guarded save
    # removes it.
    _persist_manifest()
