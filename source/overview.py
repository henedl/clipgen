"""Overview: Flask blueprint for /overview/.

Serves the Overview frontend (assets/web/overview.html + the overview-*.js
satellites) — cohort-level tabs for Metadata, Convergence, and Reports. The
tabs are thin over other blueprints' data (sheet/baseline via ../studio/,
transcripts + report agent via ../transcripts/); the only state owned here is
the Convergence tab's per-lane display offsets, persisted in the output dir.

The Investigate tab's routes sit here too: the page carries no agent token, so
they cannot live under ``/agent/``. They start and list ``agent_loop`` runs,
which use the local model and the agent tool registry.
"""

from __future__ import annotations

import math
import threading
from typing import Any, cast

from flask import Blueprint, request

from server_utils import err, ok, require_ai

import agent_loop
import agent_tools
import config
import llm_client
import manifest
import server_utils

overview_bp = Blueprint("overview", __name__)


def _clean_convergence_offsets(raw: object) -> dict[str, dict[str, float]]:
    """Normalize nested per-lane convergence offsets to {pid: {source: float}}.

    Drops: non-string/empty participant ids, non-dict participant values,
    unknown source keys (outside config.CONVERGENCE_SOURCES), non-numeric /
    non-finite / zero lane values, and participants left with no lanes.
    """
    cleaned: dict[str, dict[str, float]] = {}
    if not isinstance(raw, dict):
        return cleaned
    raw_map = cast(dict[str, Any], raw)
    for pid, lanes in raw_map.items():
        if not isinstance(pid, str) or not pid or not isinstance(lanes, dict):
            continue
        lane_map = cast(dict[str, Any], lanes)
        clean_lanes: dict[str, float] = {}
        for source, value in lane_map.items():
            if source not in config.CONVERGENCE_SOURCES:
                continue
            try:
                num = float(value)
            except (TypeError, ValueError):
                continue
            if math.isfinite(num) and num != 0:
                clean_lanes[source] = num
        if clean_lanes:
            cleaned[pid] = clean_lanes
    return cleaned


# Serializes the load-merge-save of a partial offsets update.
_offsets_lock = threading.Lock()


def lane_offsets() -> dict[str, dict[str, float]]:
    """Persisted per-lane convergence offsets, as {participant: {source: seconds}}."""
    data = manifest.load_manifest_section("convergence", default={})
    raw = data.get("offsets") if isinstance(data, dict) else None
    return _clean_convergence_offsets(raw)


# Registered before register_static_routes so the catch-all static route cannot shadow it.
@overview_bp.route("/api/convergence/offsets")
def api_convergence_offsets_get():
    """Return persisted per-lane convergence display offsets (seconds, signed).

    Independent from /studio/api/sheet/baseline: baselines convert sheet
    wall-clock to video-time (sheet-only). Offsets shift a participant's
    events per data source so misaligned recording start times — or a single
    drifting source such as spreadsheet timestamps — can be nudged until lanes
    line up visually in the Convergence tab.

    Response: {"ok": true, "offsets": {"P01": {"sheet": 12.5, "screenspace": 12.5}}}
    """
    return ok(offsets=lane_offsets())


@overview_bp.route("/api/convergence/offsets", methods=["PUT"])
def api_convergence_offsets_put():
    """Persist per-lane convergence display offsets.

    Body: {"offsets": {"P01": {"sheet": 12.5, ...}, ...}}. Unknown sources,
    zeros, and non-finite values are dropped per lane; participants left with
    no lanes are dropped. When the cleaned dict is empty, the section is
    removed so a clean output dir has no leftover empty manifest.
    """
    data = request.get_json(silent=True) or {}
    raw = data.get("offsets")
    if not isinstance(raw, dict):
        return err("Invalid offsets payload")

    cleaned = _clean_convergence_offsets(raw)
    # Only the participants this client touched are replaced; the rest stay stored.
    changed = data.get("participants")
    with _offsets_lock:
        if isinstance(changed, list):
            merged = lane_offsets()
            for pid in changed:
                if not isinstance(pid, str):
                    continue
                if pid in cleaned:
                    merged[pid] = cleaned[pid]
                else:
                    merged.pop(pid, None)
            cleaned = merged
        manifest.save_manifest_section(
            "convergence", {"offsets": cleaned} if cleaned else None
        )

    return ok(offsets=cleaned)


@overview_bp.route("/api/investigations")
def api_investigations_get():
    """Finished investigations and findings, plus the running one with its steps."""
    return ok(items=agent_loop.list_investigations(), running=agent_loop.running_id())


@overview_bp.route("/api/investigations", methods=["POST"])
@require_ai()
def api_investigations_start():
    """Start ``{"question": ..., "thread"?: id}`` on the local model.

    With ``thread`` the question is a follow-up in that investigation.
    """
    data = request.get_json(silent=True) or {}
    question = str(data.get("question") or "").strip()
    if not question:
        return err("Ask a question first")
    # The local model sees the core tools; one that can see also gets frames.
    catalog = agent_tools.list_tools("core")
    if llm_client.can_see(agent_loop.investigate_model()):
        catalog += [
            agent_loop.frame_tool(tool)
            for tool in agent_tools.list_tools()
            if tool["name"] == "get_frame"
        ]
    tools = agent_loop.openai_tools(catalog)
    try:
        record = agent_loop.start_investigation(
            question, tools, agent_tools.call_tool, str(data.get("thread") or "")
        )
    except LookupError:
        return err("Investigation not found", 404)
    if record is None:
        return err("An investigation is already running", 409)
    return ok(item=record)


@overview_bp.route("/api/investigations/stop", methods=["POST"])
def api_investigations_stop():
    """Stop the running investigation; what it found so far is kept."""
    return ok(stopped=agent_loop.stop_investigation())


@overview_bp.route("/api/investigations/<investigation_id>", methods=["DELETE"])
def api_investigations_delete(investigation_id: str):
    if agent_loop.running_id() == investigation_id:
        return err("Stop the investigation first", 409)
    if not agent_loop.delete_investigation(investigation_id):
        return err("Investigation not found", 404)
    return ok()


server_utils.register_static_routes(overview_bp, "overview.html")
