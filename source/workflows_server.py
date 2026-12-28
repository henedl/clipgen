"""Workflows Flask blueprint — serves the node-canvas page and its REST API.

Registered at ``/workflows`` by ``server.build_combined_app``. Static page
routes, module-state init, the ``/api/catalog`` node registry, blueprint CRUD
(the canvas autosave target), and the run lifecycle: ``POST /api/runs`` spawns a
:class:`workflows.WorkflowRunner` on a daemon thread, with per-run SSE
(``/api/runs/<id>/stream``) plus a polling fallback, mirroring
``screenspace_server``'s task stream.

Module state (``_manifest``, ``_runs``) is initialized by
:func:`_init_workflows_state`. Mutations hold ``_manifest_lock`` and persist via
:func:`_persist_locked`. Live runner progress stays in ``_runs``; the manifest is
written only at run creation and terminal, never per tick.
"""

from __future__ import annotations

import copy
import json
import os
import shutil
import threading
import uuid
from concurrent.futures import ThreadPoolExecutor
from datetime import UTC, datetime
from collections.abc import Callable
from typing import Any

from flask import Blueprint, Response, request

import collab
import config
import profiling
import redact
import manifest as manifest_io
import open_sheet
import server_utils
import transcripts
import utils
import workflows
from server_utils import (
    ApiError,
    err,
    find_by_id,
    json_endpoint,
    make_sse_channel,
    ok,
    remove_by_id,
    require_json_body,
)

# ---- Module state (initialized by _init_workflows_state) ----

_manifest: dict[str, Any] = {}
_manifest_lock = threading.Lock()

# ---- Run state ----

# Live runners by id; the manifest holds persisted history.
_runs: dict[str, workflows.WorkflowRunner] = {}
_runs_lock = threading.Lock()
# Per-run SSE channel; ``_sse_clients`` holds ``(run_id, queue)`` pairs. See make_sse_channel.
_notify_run_clients, _run_stream, _sse_clients = make_sse_channel()
_MAX_RUN_HISTORY = 50  # cap persisted runs (small ephemeral tool; keep most recent)

# ---- Batch state (whole-study fan-out) ----

# Live batch coordinators by id; history is derived by grouping persisted runs on ``batchId``.
_batches: dict[str, dict[str, Any]] = {}
_batches_lock = threading.Lock()
# A batch SSE client is a (batch_id, queue) pair; notify with the batch_id key.
_notify_batch_clients, _batch_stream, _batch_sse_clients = make_sse_channel()
_RUN_TERMINAL = {
    workflows.RUN_STATUS_COMPLETED,
    workflows.RUN_STATUS_DEGRADED,
    workflows.RUN_STATUS_FAILED,
    workflows.RUN_STATUS_CANCELLED,
}

# ---- Auto-run trigger state ----
_watch_seen: set[str] = set()  # pids already accounted for (never fire again)
_watch_pending: dict[str, tuple] = {}  # pid -> last-poll (path, size, mtime) per part
# Chaining-trigger baselines: completions already accounted for (never re-fire).
_watch_transcript_baseline: dict[str, str] = {}  # pid -> transcribed_at stamp
_watch_unchecked: dict[str, str] = {}  # same, seen once with no Redact pass live
_watch_scan_seen: set[str] = set()  # completed screenspace task ids
# mtime-gated parse caches so an unchanged manifest is never re-read per poll.
_watch_memo: dict[str, tuple[tuple[int, int] | None, dict[str, str]]] = {}
_watch_lock = threading.Lock()
_watch_thread: threading.Thread | None = None
_watch_stop = threading.Event()  # tests only; production never sets it


# ---- Blueprint ----

workflows_bp = Blueprint("workflows", __name__)

server_utils.register_static_routes(
    workflows_bp,
    "workflows.html",
    # Per request: POST /api/dirs moves config.INPUT_DIR mid-session. See transcripts_bp.
    media_dir_getter=lambda: str(utils.get_effective_input_dir()),
    media_error="Input directory not configured",
)


def run_active() -> bool:
    """True while any workflow run or batch is queued or running."""
    live = (workflows.RUN_STATUS_QUEUED, workflows.RUN_STATUS_RUNNING)
    with _batches_lock:
        if _batches:
            return True
    with _runs_lock:
        return any(runner.status in live for runner in _runs.values())


def scrub_strings(sub: Callable[[str], str]) -> int:
    """Permanent redaction over the in-memory manifest and finished run results."""
    with _runs_lock:
        runners = list(_runs.values())
    changed = sum(redact.scrub_in_place(runner._results, sub) for runner in runners)
    with _manifest_lock:
        in_manifest = redact.scrub_in_place(_manifest, sub)
        if in_manifest:
            _persist_locked()
    return changed + in_manifest


def _persist_locked() -> None:
    """Write the workflows manifest to disk. Caller must hold ``_manifest_lock``.

    Passes the live ``stashes``/``runs`` through so a blueprint write never
    clobbers them (the save helper rewrites the whole file).
    """
    workflows.save_workflows_manifest(
        _manifest.get("blueprints", []),
        _manifest.get("stashes", []),
        _manifest.get("runs", []),
    )


# ---- Catalog ----


@workflows_bp.route("/api/catalog")
def api_catalog() -> Any:
    """Serialized node-type catalog + launch-context flags (for palette grey-out).

    ``context.sheet`` / ``context.videoDir`` tell the frontend which nodes'
    ``requires`` are satisfiable in this launch, so it can disable the rest;
    ``context.participants`` populates the Video-Source participant dropdown
    (reusing the one discovery call ``videoDir`` already needs — no extra route).
    Only participants with an actual video file are listed, matching the set the
    batch endpoint will fan out over (so the dropdown never offers a participant a
    run can't resolve).
    """
    import screenspace

    videos = utils.discover_participant_videos()
    # Region names for the Region node's picker; a typoed free string silently full-frames.
    region_names = sorted(
        (screenspace.load_screenspace_manifest().get("regions") or {}).keys()
    )
    return ok(
        # Shared frontend config rides along; this page has no sheet-data fetch.
        config=utils.get_frontend_config(),
        catalog=workflows.serialize_catalog(),
        # Adapter pairs the runner coerces, so canConnect accepts the same wires.
        adapters=workflows.serialize_adapters(),
        context={
            "sheet": open_sheet.current().context is not None,
            "videoDir": bool(videos),
            "participants": [v["id"] for v in videos if v.get("has_video")],
            "regions": region_names,
            # Shown in the run panel so the user can find their artifacts.
            "outputDir": str(utils.get_effective_output_dir()),
            # Auto-run trigger types for the toolbar picker (no duplicated
            # Python↔JS constants; workflows.TRIGGER_TYPES is the source).
            "triggerTypes": workflows.TRIGGER_TYPES,
        },
    )


# ---- Blueprint CRUD (the canvas autosave target) ----


@workflows_bp.route("/api/blueprints")
def api_blueprints() -> Any:
    """Return the persisted workflow blueprints."""
    with _manifest_lock:
        blueprints = copy.deepcopy(_manifest.get("blueprints", []))
        # A save names the revision it loaded; read it with the graph it belongs to.
        for blueprint in blueprints:
            blueprint["rev"] = collab.revision(f"workflows/{blueprint.get('id')}")
    return ok(blueprints=blueprints)


@workflows_bp.route("/api/blueprints", methods=["POST"])
def api_blueprints_create() -> Any:
    """Create a new (usually empty) blueprint and return it with its assigned id."""
    data = request.get_json(silent=True) or {}
    blueprint = {
        "id": "bp_" + uuid.uuid4().hex[:8],
        "name": (data.get("name") or "Untitled").strip() or "Untitled",
        "nodes": data.get("nodes", []),
        "edges": data.get("edges", []),
        "viewport": data.get("viewport", {"x": 0, "y": 0, "zoom": 1}),
        # Auto-run binding: null when never armed, else {"type": <TRIGGER_TYPES
        # id>, "enabled": bool} — see api_blueprint_trigger.
        "trigger": None,
        "createdAt": datetime.now(UTC).isoformat(),
    }
    with _manifest_lock:
        _manifest.setdefault("blueprints", []).append(blueprint)
        _persist_locked()
    return ok(blueprint=blueprint)


@workflows_bp.route("/api/blueprints/<bp_id>", methods=["PUT"])
@json_endpoint
def api_blueprints_update(bp_id: str) -> Any:
    """Update a blueprint's name/nodes/edges/viewport (the debounced autosave)."""
    data = require_json_body()
    with _manifest_lock:
        blueprints = _manifest.get("blueprints", [])
        blueprint = find_by_id(blueprints, bp_id)
        if blueprint is None:
            return err("Blueprint not found", 404)
        doc = f"workflows/{bp_id}"
        # A pan saves the viewport only; that never conflicts with a graph edit.
        graph_changed = any(
            key in data and blueprint.get(key) != data[key]
            for key in ("name", "nodes", "edges")
        )
        if graph_changed:
            conflict = collab.stale(doc, data.get("base_rev"))
            if conflict is not None:
                return err(
                    "Someone else changed this blueprint.",
                    409,
                    reason="stale",
                    **conflict,
                )
        for key in ("name", "nodes", "edges", "viewport"):
            if key in data:
                blueprint[key] = data[key]
        _persist_locked()
        rev = collab.revise(doc) if graph_changed else collab.revision(doc)
    return ok(blueprint=blueprint, rev=rev)


@workflows_bp.route("/api/blueprints/<bp_id>", methods=["DELETE"])
def api_blueprints_delete(bp_id: str) -> Any:
    """Delete a blueprint by id."""
    with _manifest_lock:
        if remove_by_id(_manifest.get("blueprints", []), bp_id) is None:
            return err("Blueprint not found", 404)
        _persist_locked()
    return ok()


@workflows_bp.route("/api/blueprints/<bp_id>/trigger", methods=["PUT"])
def api_blueprint_trigger(bp_id: str) -> Any:
    """Arm/disarm an auto-run trigger on a blueprint.

    ``type`` picks the trigger source: ``new_video`` (the watch-dir trigger),
    ``transcript_complete``, or ``scan_event``. A *single* blueprint may be
    armed **per trigger type**: arming one disables the same-type trigger on
    every other, so a "new video → transcribe" pipeline and a "transcript done →
    export" pipeline can chain. Kept on its own endpoint so the debounced canvas
    autosave (the generic ``PUT`` above, which never sends ``trigger``) can't
    clobber the armed state. Arming requires a runnable graph — a passing DAG
    check and at least one ``video_source`` node to bind the firing participant
    onto (uniform across trigger types).
    """
    data = request.get_json(silent=True) or {}
    enabled = bool(data.get("enabled"))
    trigger_type = str(data.get("type") or "new_video")
    if trigger_type not in workflows.TRIGGER_TYPE_IDS:
        return err("Unknown trigger type")
    with _manifest_lock:
        blueprints = _manifest.get("blueprints", [])
        target = find_by_id(blueprints, bp_id)
        if target is None:
            return err("Blueprint not found", 404)
        if enabled:
            try:
                workflows.topo_order(target.get("nodes", []), target.get("edges", []))
            except workflows.WorkflowCycleError as exc:
                return err(str(exc))
            if not workflows.blueprint_participant_nodes(target):
                return err("Add a Video Source node before arming auto-run")
            for b in blueprints:
                if b is target:
                    b["trigger"] = {"type": trigger_type, "enabled": True}
                else:
                    b["trigger"] = _disarmed_trigger(b.get("trigger"), trigger_type)
        else:
            # Disarm whatever type is bound (the client may not know it).
            current = target.get("trigger")
            off_type = (
                str(current.get("type"))
                if isinstance(current, dict) and current.get("type")
                else trigger_type
            )
            target["trigger"] = {"type": off_type, "enabled": False}
        _persist_locked()
        result = copy.deepcopy(target)
    # Re-seed this type only: the backlog never retro-fires, other armed types keep their pending arrivals.
    if enabled:
        _seed_watch_seen(trigger_type)
    return ok(blueprint=result)


def _disarmed_trigger(trigger: Any, trigger_type: str) -> Any:
    """Force a same-type trigger off; leave any other trigger type untouched."""
    if isinstance(trigger, dict) and trigger.get("type") == trigger_type:
        return {"type": trigger_type, "enabled": False}
    return trigger


# ---- Stash CRUD (save/instantiate sub-graphs) ----


@workflows_bp.route("/api/stashes")
def api_stashes() -> Any:
    """Return the built-in recipes (read-only) followed by the user's stashes."""
    with _manifest_lock:
        user_stashes = copy.deepcopy(_manifest.get("stashes", []))
    return ok(stashes=workflows.BUILTIN_STASHES + user_stashes)


@workflows_bp.route("/api/stashes", methods=["POST"])
def api_stashes_create() -> Any:
    """Save a selected sub-graph as a named stash and return it with its id."""
    data = request.get_json(silent=True) or {}
    nodes = data.get("nodes", [])
    if not nodes:
        return err("No nodes to stash")
    stash = {
        "id": "stash_" + uuid.uuid4().hex[:8],
        "name": (data.get("name") or "Stash").strip() or "Stash",
        "nodes": nodes,
        "edges": data.get("edges", []),
        "builtin": False,  # P4 built-ins are served from code; CRUD guards on this
        "createdAt": datetime.now(UTC).isoformat(),
    }
    with _manifest_lock:
        _manifest.setdefault("stashes", []).append(stash)
        _persist_locked()
    return ok(stash=stash)


@workflows_bp.route("/api/stashes/<stash_id>", methods=["PUT"])
@json_endpoint
def api_stashes_update(stash_id: str) -> Any:
    """Rename a user stash. Built-in recipes are read-only (403)."""
    if any(s["id"] == stash_id for s in workflows.BUILTIN_STASHES):
        return err("Built-in recipes are read-only", 403)
    data = require_json_body()
    with _manifest_lock:
        stashes = _manifest.get("stashes", [])
        stash = find_by_id(stashes, stash_id)
        if stash is None:
            return err("Stash not found", 404)
        if "name" in data:
            stash["name"] = (data["name"] or stash["name"]).strip() or stash["name"]
        _persist_locked()
    return ok(stash=stash)


@workflows_bp.route("/api/stashes/<stash_id>", methods=["DELETE"])
def api_stashes_delete(stash_id: str) -> Any:
    """Delete a user stash by id. Built-in recipes are read-only (403)."""
    if any(s["id"] == stash_id for s in workflows.BUILTIN_STASHES):
        return err("Built-in recipes are read-only", 403)
    with _manifest_lock:
        if remove_by_id(_manifest.get("stashes", []), stash_id) is None:
            return err("Stash not found", 404)
        _persist_locked()
    return ok()


# ---- Run lifecycle ----


def _build_node_context(cancel_event: threading.Event) -> workflows.NodeContext:
    """Build the per-run ``NodeContext``; the run keeps this sheet to its end.

    Sheet and directories resolve live: the Start overlay changes them long
    after this blueprint was initialized.
    """
    sheet = open_sheet.current()
    return workflows.NodeContext(
        input_dir=utils.get_effective_input_dir(),
        output_dir=utils.get_effective_output_dir(),
        sheet_context=sheet.context,
        worksheet=sheet.worksheet,
        cancel_event=cancel_event,
    )


def _run_snapshot(run_id: str) -> dict[str, Any] | None:
    """Live runner snapshot if in-flight, else the persisted manifest record."""
    with _runs_lock:
        runner = _runs.get(run_id)
    if runner is not None:
        return runner.snapshot()
    with _manifest_lock:
        record = find_by_id(_manifest.get("runs", []), run_id)
        return copy.deepcopy(record) if record else None


def _run_meta_index() -> dict[str, dict[str, Any]]:
    """Per-run scalar metadata keyed by id, without deep-copying run records.

    The batch-summary and batch-discover paths only read a handful of scalars per
    child run (status + grouping fields), yet fire on every child node transition
    and every discover poll. Reading scalars here avoids ``_merged_runs``'s
    whole-history deep copy on those hot paths.
    """
    meta: dict[str, dict[str, Any]] = {}
    with _manifest_lock:
        for record in _manifest.get("runs", []):
            rid = record.get("id")
            if rid:
                meta[rid] = {
                    "id": rid,
                    "status": record.get("status", workflows.RUN_STATUS_QUEUED),
                    "batchId": record.get("batchId", ""),
                    "participant": record.get("participant", ""),
                    "blueprintId": record.get("blueprintId", ""),
                    "startedAt": record.get("startedAt"),
                }
    with _runs_lock:
        live = list(_runs.items())
    for run_id, runner in live:
        meta[run_id] = {
            "id": run_id,
            "status": runner.status,
            "batchId": runner.batch_id,
            "participant": runner.participant,
            "blueprintId": runner.blueprint_id,
            "startedAt": runner.started_at,
        }
    return meta


def _trim_run_history(runs: list[dict[str, Any]]) -> list[str]:
    """Cap persisted run history in place, evicting whole units oldest-first.

    A *unit* is one loose run or one batch's whole set of child runs (grouped by
    ``batchId``). Evicting by unit keeps a batch's children together — a partial
    batch would make its derived summary lie — and the newest unit plus any live
    batch are always kept, so a single large batch is never split or dropped (the
    cap yields to integrity). Without this, a 50+-participant batch would shed its
    earliest children and 404 on drill-in.

    Returns the run ids that were dropped, so the caller can prune their per-node
    result sidecars in lockstep.
    """
    if len(runs) <= _MAX_RUN_HISTORY:
        return []
    with _batches_lock:
        live = set(_batches)
    # Group into units preserving first-seen (≈ oldest-first) order.
    order: list[tuple[str, str]] = []  # ("batch"|"run", key)
    members: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for rec in runs:
        bid = rec.get("batchId")
        key = ("batch", bid) if bid else ("run", str(rec.get("id")))
        if key not in members:
            members[key] = []
            order.append(key)
        members[key].append(rec)
    kept = sum(len(members[k]) for k in order)
    drop: set[tuple[str, str]] = set()
    for i, key in enumerate(order):
        if kept <= _MAX_RUN_HISTORY or i == len(order) - 1:
            break  # under cap, or never drop the newest unit
        if key[0] == "batch" and key[1] in live:
            continue  # never evict a live batch's children
        drop.add(key)
        kept -= len(members[key])
    if not drop:
        return []
    dropped_ids = [str(r.get("id")) for k in drop for r in members[k] if r.get("id")]
    runs[:] = [r for k in order if k not in drop for r in members[k]]
    return dropped_ids


def _persist_run(snapshot: dict[str, Any] | None) -> None:
    """Upsert a run snapshot into the manifest history (capped, most-recent kept)."""
    if not snapshot:
        return
    collab.bump("workflows.runs")
    with _manifest_lock:
        runs = _manifest.setdefault("runs", [])
        idx = next(
            (i for i, r in enumerate(runs) if r.get("id") == snapshot.get("id")), None
        )
        if idx is None:
            runs.append(snapshot)
        else:
            runs[idx] = snapshot
        dropped = _trim_run_history(runs)
        _persist_locked()
    # Delete evicted runs' sidecar dirs outside the manifest lock.
    if dropped:
        base = utils.get_effective_output_dir()
        for rid in dropped:
            shutil.rmtree(workflows.run_results_dir(base, rid), ignore_errors=True)


def _sse_data(key: str, value: Any) -> str:
    """SSE ``data:`` line carrying one run or batch snapshot."""
    return "data: " + json.dumps({"ok": value is not None, key: value}) + "\n\n"


def node_for_comment(bp_id: str, node_id: str) -> dict[str, Any] | None:
    """The node a comment names, with its shown title; None once gone."""
    with _manifest_lock:
        blueprint = find_by_id(_manifest.get("blueprints", []), bp_id)
        node = find_by_id(blueprint.get("nodes", []), node_id) if blueprint else None
        if node is None:
            return None
        node_type = str(node.get("type") or "")
        name = str(node.get("name") or "")
    label = workflows.NODE_TYPES.get(node_type, {}).get("label")
    return {"name": name or str(label or node_type)}


def _load_blueprint(bp_id: Any) -> dict[str, Any]:
    """Deep copy of a stored blueprint; ApiError when missing or cyclic."""
    with _manifest_lock:
        blueprint = find_by_id(_manifest.get("blueprints", []), bp_id)
        blueprint = copy.deepcopy(blueprint) if blueprint else None
    if blueprint is None:
        raise ApiError("Blueprint not found", 404)
    try:
        workflows.topo_order(blueprint.get("nodes", []), blueprint.get("edges", []))
    except workflows.WorkflowCycleError as exc:
        raise ApiError(str(exc)) from exc
    return blueprint


def _redaction_mark(blueprint: dict[str, Any]) -> int | None:
    """Checksum of what redaction hides in this run; None while it hides nothing.

    Results from a run with another mark may hold text that is hidden now.
    """
    manifest = transcripts.load_transcripts_manifest()
    stored = manifest["source_transcripts"]
    params = [n.get("params") or {} for n in blueprint.get("nodes", [])]
    pids = {
        str((node.get("params") or {}).get("participant") or "")
        for node in workflows.blueprint_participant_nodes(blueprint)
    }
    # These read every participant; "" stands for one with nothing saved.
    if any(p.get("include_friction") for p in params) or any(
        n.get("type") == "sheet_selection" for n in blueprint.get("nodes", [])
    ):
        pids |= {"", *stored}
    covered = []
    for pid in sorted(pids):
        entry = stored.get(pid) or {}
        if redact.entry_wanted(entry):
            restored = (entry.get("redaction") or {}).get("excluded") or []
            covered.append([pid, sorted([e["label"], e["key"]] for e in restored)])
    if not covered:
        return None
    return redact.text_crc(json.dumps([sorted(manifest["redact_terms"]), covered]))


def _launch_run(
    blueprint: dict[str, Any],
    participant: str = "",
    trigger_type: str = "",
    target_node_id: str = "",
    seed_results: dict[str, dict[str, Any]] | None = None,
    seed_note: str = "",
    sample_window: float = 0.0,
) -> dict[str, Any]:
    """Create + spawn one run on a daemon thread; return the initial snapshot.

    Shared by ``POST /api/runs`` and the watch-dir trigger. The blueprint is
    assumed already validated (``topo_order``) and, for a triggered run, already
    participant-bound by the caller. ``target_node_id`` restricts the run to
    that node and its ancestors. ``seed_results`` (resume) pre-completes nodes
    whose output was reloaded from a prior run's sidecars.
    """
    run_id = "run_" + uuid.uuid4().hex[:8]
    cancel_event = threading.Event()
    ctx = _build_node_context(cancel_event)
    runner = workflows.WorkflowRunner(
        run_id,
        blueprint,
        ctx,
        on_update=lambda: _notify_run_clients(run_id),
        participant=participant,
        trigger_type=trigger_type,
        target_node_id=target_node_id,
        seed_results=seed_results,
        seed_note=seed_note,
        sample_window=sample_window,
        redaction_mark=lambda: _redaction_mark(blueprint),
    )
    with _runs_lock:
        _runs[run_id] = runner
    _persist_run(runner.snapshot())
    profiling.op_open(
        "workflow_run",
        op_id=run_id,
        meta={"blueprint": str(blueprint.get("id", "")), "participant": participant},
    )

    def _run_and_finalize() -> None:
        try:
            with profiling.op_run(run_id, kind="workflow_run"):
                runner.run()
                profiling.op_outcome(run_id, runner.status)
        finally:
            _persist_run(runner.snapshot())
            _notify_run_clients(run_id)
            # Evict the finished runner; its summary and sidecars are already on disk.
            with _runs_lock:
                _runs.pop(run_id, None)

    threading.Thread(
        target=_run_and_finalize, daemon=True, name=f"workflow-{run_id}"
    ).start()
    return runner.snapshot()


@workflows_bp.route("/api/runs", methods=["POST"])
@json_endpoint
def api_run_create() -> Any:
    """Validate a blueprint's DAG, spawn a runner thread, return the run snapshot."""
    data = request.get_json(silent=True) or {}
    blueprint = _load_blueprint(data.get("blueprintId"))
    # Optional partial run (target + ancestors); an unknown id errors rather than running everything.
    target = str(data.get("targetNodeId") or "")
    if target and not any(n.get("id") == target for n in blueprint.get("nodes", [])):
        return err("Unknown target node")

    # Optional sample window: bound unwired detector timeRanges (see WorkflowRunner._apply_sample_window).
    try:
        sample_window = max(0.0, float(data.get("sampleWindowSeconds") or 0.0))
    except (TypeError, ValueError):
        return err("sampleWindowSeconds must be a number")

    # Optional resume: seed completed-node sidecars against the CURRENT blueprint; an edited graph seeds fewer nodes.
    participant = ""
    seed_results: dict[str, dict[str, Any]] | None = None
    seed_note = ""
    notice = {}
    resume_from = str(data.get("resumeFromRunId") or "")
    if resume_from:
        prior = _run_snapshot(resume_from)
        if prior is None:
            return err("Run to resume not found", 404)
        if prior.get("status") in (
            workflows.RUN_STATUS_QUEUED,
            workflows.RUN_STATUS_RUNNING,
        ):
            return err("Run is still in progress")
        # A batch child / triggered run keeps its participant binding.
        participant = str(prior.get("participant") or "")
        if participant:
            blueprint = workflows.bind_participant(blueprint, participant)
        output_dir = utils.get_effective_output_dir()

        def _load_sidecar(node_id: str) -> dict[str, Any] | None:
            return workflows.read_node_sidecar(output_dir, resume_from, node_id)

        mark = _redaction_mark(blueprint)
        if mark is not None and prior.get("redaction") != mark:
            notice = {"notice": "Redaction changed, so everything runs again"}
        else:
            seed_results, plan_notes = workflows.compute_resume_plan(
                blueprint, prior.get("nodeStates") or {}, _load_sidecar, sample_window
            )
            seed_note = "; ".join([f"Reused from run {resume_from}"] + plan_notes)

    return ok(
        **notice,
        run=_launch_run(
            blueprint,
            participant=participant,
            target_node_id=target,
            seed_results=seed_results,
            seed_note=seed_note,
            sample_window=sample_window,
        ),
    )


def _merged_runs() -> dict[str, dict[str, Any]]:
    """All run snapshots keyed by id (live runners override manifest history)."""
    merged: dict[str, dict[str, Any]] = {}
    with _manifest_lock:
        for record in _manifest.get("runs", []):
            rid = record.get("id")
            if rid:
                merged[rid] = copy.deepcopy(record)
    with _runs_lock:
        live = list(_runs.items())
    for run_id, runner in live:
        merged[run_id] = runner.snapshot()
    return merged


@workflows_bp.route("/api/runs")
def api_runs_list() -> Any:
    """Recent runs (live runners override manifest history), newest first."""
    bp_filter = request.args.get("blueprintId")
    runs = list(_merged_runs().values())
    if bp_filter:
        runs = [r for r in runs if r.get("blueprintId") == bp_filter]
    runs.sort(key=lambda r: r.get("startedAt") or "", reverse=True)
    return ok(runs=runs)


@workflows_bp.route("/api/runs/<run_id>")
def api_run_get(run_id: str) -> Any:
    """Polling fallback for one run's live/persisted snapshot."""
    snap = _run_snapshot(run_id)
    if snap is None:
        return err("Run not found", 404)
    return ok(run=snap)


@workflows_bp.route("/api/runs/<run_id>/nodes/<node_id>/result")
def api_run_node_result(run_id: str, node_id: str) -> Any:
    """Serve a node's inspectable result sidecar written by the runner.

    Lazily fetched by the run-history UI on row-expand. Returns the raw stored
    payload (already JSON-sanitized at write time). 404 when no sidecar exists.
    """
    payload = workflows.read_node_sidecar(
        utils.get_effective_output_dir(), run_id, node_id
    )
    # Sidecars keep every port for resume; the inspector shows only the inspectable subset.
    view = workflows.inspectable_sidecar_view(payload) if payload else None
    if not view:
        return err("No result for node", 404)
    return ok(result=view)


@workflows_bp.route("/api/runs/<run_id>/cancel", methods=["POST"])
def api_run_cancel(run_id: str) -> Any:
    """Signal an in-flight run's cancel event (no-op once finished)."""
    with _runs_lock:
        runner = _runs.get(run_id)
    if runner is None:
        return err("Run not found or finished", 404)
    runner.cancel()
    return ok()


@workflows_bp.route("/api/runs/<run_id>/stream")
def api_run_stream(run_id: str) -> Response:
    """SSE stream of one run's snapshot (mirrors screenspace_server.api_tasks_stream)."""
    return _run_stream(lambda: _sse_data("run", _run_snapshot(run_id)), key=run_id)


# ---- Batch lifecycle (whole-study fan-out) ----


def _aggregate_batch_status(child_statuses: list[str], cancelled: bool) -> str:
    """Roll child run statuses up to one batch status.

    Any non-terminal child ⇒ the batch is still ``running`` (or ``queued`` before
    the first child starts). Once all children are terminal: ``cancelled`` if the
    batch was cancelled or any child was, else ``failed`` if any failed, else
    ``completed``.
    """
    if any(s not in _RUN_TERMINAL for s in child_statuses):
        return (
            workflows.RUN_STATUS_RUNNING
            if any(s == workflows.RUN_STATUS_RUNNING for s in child_statuses)
            else workflows.RUN_STATUS_QUEUED
        )
    if cancelled or any(s == workflows.RUN_STATUS_CANCELLED for s in child_statuses):
        return workflows.RUN_STATUS_CANCELLED
    if any(s == workflows.RUN_STATUS_FAILED for s in child_statuses):
        return workflows.RUN_STATUS_FAILED
    if any(s == workflows.RUN_STATUS_DEGRADED for s in child_statuses):
        return workflows.RUN_STATUS_DEGRADED
    return workflows.RUN_STATUS_COMPLETED


def _batch_summary(batch_id: str) -> dict[str, Any] | None:
    """JSON-safe batch summary (counts + per-child status), live or historical.

    A live batch reads its identity from ``_batches``; a finished one is rebuilt by
    grouping the persisted runs that carry this ``batchId``. Returns ``None`` if no
    such batch exists in either place.
    """
    all_meta = _run_meta_index()
    with _batches_lock:
        live = _batches.get(batch_id)
        record = dict(live) if live else None
        cancelled = bool(live and live["cancel_event"].is_set())
    if record is not None:
        run_ids = list(record.get("runIds", []))
        blueprint_id = record.get("blueprintId", "")
        participants = list(record.get("participants", []))
        created_at = record.get("createdAt")
    else:
        grouped = [
            r for r in all_meta.values() if r.get("batchId") == batch_id and r.get("id")
        ]
        if not grouped:
            return None
        grouped.sort(key=lambda r: r.get("startedAt") or "")
        run_ids = [r["id"] for r in grouped]
        blueprint_id = grouped[0].get("blueprintId", "")
        participants = [r.get("participant", "") for r in grouped]
        created_at = grouped[0].get("startedAt")

    children: list[dict[str, Any]] = []
    counts: dict[str, int] = {}
    child_statuses: list[str] = []
    for run_id, participant in zip(run_ids, participants, strict=True):
        meta = all_meta.get(run_id)
        status = (meta or {}).get("status", workflows.RUN_STATUS_QUEUED)
        child_statuses.append(status)
        counts[status] = counts.get(status, 0) + 1
        children.append({"runId": run_id, "participant": participant, "status": status})
    status = _aggregate_batch_status(child_statuses, cancelled)
    return {
        "id": batch_id,
        "blueprintId": blueprint_id,
        "participants": participants,
        "createdAt": created_at,
        "status": status,
        "counts": counts,
        "children": children,
    }


# Participant-independent sources computed once per batch; sheet_selection hits the rate-limited Sheets API.
_BATCH_CACHEABLE_TYPES = {"sheet_selection"}


def _precompute_shared_nodes(
    blueprint: dict[str, Any], ctx: workflows.NodeContext
) -> dict[str, dict[str, Any]]:
    """Run a batch's participant-independent source nodes once.

    Returns ``{node_id: result}`` to seed into every child runner, so a batch hits
    the rate-limited Sheets API once instead of once per participant. A node that
    raises is simply omitted — the child re-runs it normally (no behavior change).
    A node with any incoming edge (a gate; these sources take no data) is left to
    the children, whose gates must be able to skip it.
    """
    gated = {str(e.get("to")) for e in blueprint.get("edges", [])}
    seeded: dict[str, dict[str, Any]] = {}
    for node in blueprint.get("nodes", []):
        if node.get("type") not in _BATCH_CACHEABLE_TYPES or node.get("disabled"):
            continue
        if str(node.get("id")) in gated:
            continue
        executor = workflows.NODE_TYPES.get(node["type"], {}).get("execute")
        if executor is None:
            continue
        try:
            result = executor(ctx, {}, node.get("params", {}) or {})
        except Exception as exc:  # the child run re-runs this; don't sink the batch
            utils.warning_print(f"workflow batch precompute failed: {exc}")
            continue
        if isinstance(result, dict):
            seeded[str(node["id"])] = result
    return seeded


def _run_batch_child(
    run_id: str,
    participant: str,
    batch_id: str,
    blueprint: dict[str, Any],
    seed_results: dict[str, dict[str, Any]],
    batch_cancel: threading.Event,
) -> None:
    """One batch child, start to finish (register → run → persist → evict).

    Self-contained so the coordinator can run children sequentially or in a
    thread pool: every shared-state touch is already behind ``_runs_lock`` /
    ``_manifest_lock``, per-run sidecar dirs are keyed by run id, and
    ``files.get_unique_filename`` reserves output paths atomically.
    """
    child_cancel = threading.Event()
    if batch_cancel.is_set():
        child_cancel.set()  # short-circuits run() to all-skipped + cancelled
    ctx = _build_node_context(child_cancel)
    child_bp = workflows.bind_participant(blueprint, participant)

    def _on_child_update() -> None:
        _notify_run_clients(run_id)
        _notify_batch_clients(batch_id)

    runner = workflows.WorkflowRunner(
        run_id,
        child_bp,
        ctx,
        on_update=_on_child_update,
        participant=participant,
        batch_id=batch_id,
        # Own deep copy per child: executors mutate seeds in place (files.prepare_clip adds `times`).
        seed_results=copy.deepcopy(seed_results),
        redaction_mark=lambda: _redaction_mark(child_bp),
    )
    with _runs_lock:
        _runs[run_id] = runner
        # A cancel between the check above and this registration saw no runner.
        if batch_cancel.is_set():
            runner.cancel()
    try:
        with profiling.op_run(
            run_id,
            kind="workflow_run",
            parent=batch_id,
            meta={"participant": participant},
        ):
            runner.run()
            profiling.op_outcome(run_id, runner.status)
    except Exception as exc:  # belt-and-suspenders; run() catches per node
        utils.error_print(f"workflow batch child {participant} crashed: {exc}")
    _persist_run(runner.snapshot())
    _notify_run_clients(run_id)
    _notify_batch_clients(batch_id)
    with _runs_lock:
        _runs.pop(run_id, None)


def _run_batch(batch_id: str, blueprint: dict[str, Any]) -> None:
    """Coordinator thread: run the blueprint once per participant.

    Sequential by default; ``config.WORKFLOWS_BATCH_WORKERS`` > 1 opts into a
    thread pool over the children (clamped to 4 — heavy nodes serialize on
    Whisper/ffmpeg/OCR anyway, so wide pools mostly add memory pressure).
    Continue-on-error is mandatory — one bad participant must not sink the
    batch. A cancel signals the in-flight children (via their runners) and
    short-circuits every not-yet-started child to ``cancelled``. Each child
    runner is evicted from ``_runs`` once persisted (its summary lives in the
    manifest thereafter).
    """
    with _batches_lock:
        record = _batches.get(batch_id)
    if record is None:
        return
    cancel_event: threading.Event = record["cancel_event"]
    plan = list(zip(record["runIds"], record["participants"], strict=True))

    # A crashed child must still free the batch slot, or run_active() sticks.
    try:
        # Shared sources once per batch: one Sheets API hit, not N.
        seed_results = _precompute_shared_nodes(
            blueprint, _build_node_context(threading.Event())
        )

        workers = max(1, min(4, int(config.WORKFLOWS_BATCH_WORKERS or 1)))
        _child = profiling.timed("workflows.batch_child")(_run_batch_child)
        with (
            profiling.op_run(batch_id, kind="workflow_batch"),
            profiling.span("workflows.batch_wall"),
        ):
            _child = profiling.bind(_child)
            if workers == 1 or len(plan) <= 1:
                for run_id, participant in plan:
                    _child(
                        run_id,
                        participant,
                        batch_id,
                        blueprint,
                        seed_results,
                        cancel_event,
                    )
            else:
                with ThreadPoolExecutor(
                    max_workers=min(workers, len(plan)),
                    thread_name_prefix=f"workflow-{batch_id}",
                ) as pool:
                    futures = [
                        pool.submit(
                            _child,
                            run_id,
                            participant,
                            batch_id,
                            blueprint,
                            seed_results,
                            cancel_event,
                        )
                        for run_id, participant in plan
                    ]
                    for future in futures:
                        future.result()  # child bodies swallow their own errors
    finally:
        with _batches_lock:
            _batches.pop(batch_id, None)
        _notify_batch_clients(batch_id)


@workflows_bp.route("/api/batches", methods=["POST"])
@json_endpoint
def api_batch_create() -> Any:
    """Fan a blueprint out across participants, one run each."""
    data = request.get_json(silent=True) or {}
    blueprint = _load_blueprint(data.get("blueprintId"))
    bp_id = str(blueprint.get("id", "") or "")
    if not workflows.blueprint_participant_nodes(blueprint):
        return err("Blueprint has no Video Source to fan out over")

    available = [
        v["id"] for v in utils.discover_participant_videos() if v.get("has_video")
    ]
    requested = data.get("participants")
    participants = [p for p in requested if p in available] if requested else available
    if not participants:
        return err("No participants with video found")

    batch_id = "batch_" + uuid.uuid4().hex[:8]
    # Children persist as they run; pre-persisting N queued records could breach the history cap.
    run_ids = ["run_" + uuid.uuid4().hex[:8] for _ in participants]
    with _batches_lock:
        _batches[batch_id] = {
            "id": batch_id,
            "blueprintId": bp_id,
            "participants": participants,
            "runIds": run_ids,
            "cancel_event": threading.Event(),
            "createdAt": datetime.now(UTC).isoformat(),
        }
    profiling.op_open(
        "workflow_batch",
        op_id=batch_id,
        work=len(participants),
        meta={"blueprint": bp_id},
    )

    threading.Thread(
        target=_run_batch,
        args=(batch_id, blueprint),
        daemon=True,
        name=f"workflow-batch-{batch_id}",
    ).start()
    return ok(batch=_batch_summary(batch_id))


@workflows_bp.route("/api/batches")
def api_batches_list() -> Any:
    """Recent batches (derived by grouping runs on ``batchId``), newest first."""
    bp_filter = request.args.get("blueprintId")
    batch_ids: list[str] = []
    seen: set[str] = set()
    with _batches_lock:
        for bid in _batches:
            if bid not in seen:
                batch_ids.append(bid)
                seen.add(bid)
    for run in _run_meta_index().values():
        bid = run.get("batchId")
        if bid and bid not in seen:
            batch_ids.append(bid)
            seen.add(bid)
    summaries = [s for s in (_batch_summary(bid) for bid in batch_ids) if s]
    if bp_filter:
        summaries = [s for s in summaries if s.get("blueprintId") == bp_filter]
    summaries.sort(key=lambda s: s.get("createdAt") or "", reverse=True)
    return ok(batches=summaries)


@workflows_bp.route("/api/batches/<batch_id>")
def api_batch_get(batch_id: str) -> Any:
    """One batch's summary + per-child run snapshots (drill-in)."""
    summary = _batch_summary(batch_id)
    if summary is None:
        return err("Batch not found", 404)
    all_runs = _merged_runs()
    runs = [all_runs[c["runId"]] for c in summary["children"] if c["runId"] in all_runs]
    return ok(batch=summary, runs=runs)


@workflows_bp.route("/api/batches/<batch_id>/cancel", methods=["POST"])
def api_batch_cancel(batch_id: str) -> Any:
    """Cancel a batch: stop launching children and cancel the in-flight one."""
    with _batches_lock:
        record = _batches.get(batch_id)
    if record is None:
        return err("Batch not found or finished", 404)
    record["cancel_event"].set()
    with _runs_lock:
        for runner in _runs.values():
            if runner.batch_id == batch_id:
                runner.cancel()
    return ok()


@workflows_bp.route("/api/batches/<batch_id>/stream")
def api_batch_stream(batch_id: str) -> Response:
    """SSE stream of one batch's summary (mirrors :func:`api_run_stream`)."""
    return _batch_stream(
        lambda: _sse_data("batch", _batch_summary(batch_id)), key=batch_id
    )


# ---- Auto-run trigger watcher ----


def _trigger_enabled(trigger: Any, trigger_type: str) -> bool:
    """True if ``trigger`` is an armed binding of the given type."""
    return (
        isinstance(trigger, dict)
        and trigger.get("type") == trigger_type
        and bool(trigger.get("enabled"))
    )


def _transcript_markers() -> dict[str, str]:
    """``{pid: transcribed_at}`` for every transcribed participant (mtime-gated)."""

    def build(manifest: dict[str, Any]) -> dict[str, str]:
        source = manifest.get("source_transcripts", {}) or {}
        if not isinstance(source, dict):
            return {}
        return {
            str(pid): str(entry["transcribed_at"])
            for pid, entry in source.items()
            if isinstance(entry, dict) and entry.get("transcribed_at")
        }

    return manifest_io.memo_section(_watch_memo, "transcripts", "transcripts", build)


def _scan_markers() -> dict[str, str]:
    """``{task_id: participant}`` for every completed Screenspace task (mtime-gated)."""

    def build(manifest: dict[str, Any]) -> dict[str, str]:
        return {
            str(task["id"]): str(task.get("participant", "") or "")
            for task in manifest.get("tasks", []) or []
            if isinstance(task, dict)
            and task.get("status") == "completed"
            and task.get("id")
        }

    return manifest_io.memo_section(_watch_memo, "screenspace", "screenspace", build)


def _seed_watch_seen(trigger_type: str | None = None) -> None:
    """Baseline a trigger source so its existing backlog never auto-fires.

    Present videos, already-transcribed participants, and already-completed
    scans are recorded; the watcher fires only for arrivals/completions that
    happen *after* this call.

    *trigger_type* scopes the reset to one source. ``None`` seeds all three and
    belongs to startup only: re-seeding a type that is already armed throws away
    its live state — a video mid-partial-copy sitting in ``_watch_pending`` would
    be marked seen and never fire, and any completion since the last poll tick
    would be swallowed. Arming passes the type it is arming.
    """
    with _watch_lock:
        if trigger_type in (None, "new_video"):
            _watch_seen.clear()
            _watch_pending.clear()
            for entry in utils.discover_participant_videos():
                if entry.get("has_video"):
                    _watch_seen.add(str(entry["id"]))
        if trigger_type in (None, "transcript_complete"):
            # Force a fresh parse (the cached mtime may predate this call).
            _watch_memo.pop("transcripts", None)
            _watch_transcript_baseline.clear()
            _watch_unchecked.clear()
            _watch_transcript_baseline.update(_transcript_markers())
        if trigger_type in (None, "scan_event"):
            _watch_memo.pop("screenspace", None)
            _watch_scan_seen.clear()
            _watch_scan_seen.update(_scan_markers())


def _stat_videos(video_paths: list[str]) -> tuple | None:
    """``(path, size, mtime)`` per part, or ``None`` if any part is unreadable.

    Every part counts: a multi-part recording whose later part is still copying
    must not read as stable.
    """
    if not video_paths:
        return None
    stats = []
    for path in video_paths:
        try:
            st = os.stat(path)
        except OSError:
            return None  # mid-rename / vanished — treat as not-yet-stable
        stats.append((str(path), st.st_size, st.st_mtime))
    return tuple(stats)


def _armed_blueprint_locked(trigger_type: str) -> dict[str, Any] | None:
    """A deepcopy of the single armed blueprint of this type, or ``None``.
    Caller holds lock.

    Single-active-per-type is enforced on write (``api_blueprint_trigger``);
    this still defends by returning ``None`` when zero or (defensively) more
    than one are armed, so an inconsistent manifest never fans out unexpectedly.
    """
    armed = [
        b
        for b in _manifest.get("blueprints", [])
        if _trigger_enabled(b.get("trigger"), trigger_type)
    ]
    return copy.deepcopy(armed[0]) if len(armed) == 1 else None


def _maybe_fire_trigger(participant: str, trigger_type: str) -> None:
    """Auto-run this type's armed blueprint for one arrival/completion."""
    with _manifest_lock:
        blueprint = _armed_blueprint_locked(trigger_type)
    if blueprint is None:
        return  # disarmed/ambiguous — the marker is already baselined, won't refire
    bound = workflows.bind_participant(blueprint, participant)
    try:
        workflows.topo_order(bound.get("nodes", []), bound.get("edges", []))
    except workflows.WorkflowCycleError:
        utils.warning_print(
            f"auto-run trigger: armed blueprint has a cycle; skipping {participant}"
        )
        return
    _launch_run(bound, participant=participant, trigger_type=trigger_type)


def _poll_new_videos() -> None:
    """The original watch-dir tick: fire on newly-arrived, stable participants.

    A pid fires only after every part stats identically across two consecutive
    polls (the partial-copy guard).
    """
    entries = {
        str(e["id"]): e
        for e in utils.discover_participant_videos()
        if e.get("has_video")
    }
    fire: list[str] = []
    with _watch_lock:
        current = set(entries)
        # Drop pendings whose file vanished (e.g. a copy that was aborted).
        for pid in [p for p in _watch_pending if p not in current]:
            _watch_pending.pop(pid, None)
        for pid, entry in entries.items():
            if pid in _watch_seen:
                continue
            stat = _stat_videos(entry.get("video_paths", []))
            if stat is None:
                continue
            if _watch_pending.get(pid) == stat:
                # Stable across two polls -> mark seen + queue a fire.
                _watch_seen.add(pid)
                _watch_pending.pop(pid, None)
                fire.append(pid)
            else:
                _watch_pending[pid] = stat
    for pid in fire:
        _maybe_fire_trigger(pid, "new_video")


def _poll_transcript_completions() -> None:
    """Fire once per (participant, transcribed_at) the baseline hasn't seen.

    A re-transcription bumps ``transcribed_at`` and fires again — deliberate:
    the chained graph should re-process the fresh transcript. Workflow-launched
    Transcribe nodes never write the transcripts manifest, so a triggered graph
    can't re-fire itself.

    An unchecked transcript waits while its Redact pass is live, plus one poll
    for a pass not queued or saved yet. Then it fires, and the node says why.
    """
    import transcripts_server

    fire: list[str] = []
    with _watch_lock:
        # Under the lock: an arming _seed_watch_seen also rebinds the cache.
        markers = _transcript_markers()
        new = [p for p, s in markers.items() if _watch_transcript_baseline.get(p) != s]
        stored = (
            transcripts.load_transcripts_manifest()["source_transcripts"] if new else {}
        )
        for pid in new:
            entry = stored.get(pid) or {}
            if transcripts.redaction_error(entry, pid):
                if transcripts_server.redact_active(pid):
                    _watch_unchecked.pop(pid, None)
                    continue
                if _watch_unchecked.get(pid) != markers[pid]:
                    _watch_unchecked[pid] = markers[pid]
                    continue
            _watch_unchecked.pop(pid, None)
            _watch_transcript_baseline[pid] = markers[pid]
            fire.append(pid)
    for pid in fire:
        _maybe_fire_trigger(pid, "transcript_complete")


def _poll_scan_completions() -> None:
    """Fire once per newly-completed Screenspace task (keyed by task id)."""
    fire: list[str] = []
    with _watch_lock:
        markers = _scan_markers()
        for task_id, pid in markers.items():
            if task_id not in _watch_scan_seen:
                _watch_scan_seen.add(task_id)
                if pid:
                    fire.append(pid)
    for pid in fire:
        _maybe_fire_trigger(pid, "scan_event")


def _watch_poll_once() -> None:
    """One watcher tick: check each trigger type's source, but only while a
    blueprint of that type is armed — with nothing armed the tick does no I/O
    (no glob, no stat, no manifest parse), the common case even in Studio /
    Screenspace / Transcripts launches where this daemon also runs. The
    no-retro-fire guarantee is upheld by re-baselining on arm
    (``api_blueprint_trigger``), not by maintaining baselines here.
    """
    with _manifest_lock:
        blueprints = _manifest.get("blueprints", [])
        # Count without copying; exactly one armed blueprint fires, like _armed_blueprint_locked.
        armed = {
            t["id"]: sum(
                _trigger_enabled(b.get("trigger"), t["id"]) for b in blueprints
            )
            == 1
            for t in workflows.TRIGGER_TYPES
        }
    if armed.get("new_video"):
        _poll_new_videos()
    if armed.get("transcript_complete"):
        _poll_transcript_completions()
    if armed.get("scan_event"):
        _poll_scan_completions()


def _watch_loop() -> None:
    """Daemon body: poll until stopped, never dying on a transient error."""
    while not _watch_stop.is_set():
        try:
            _watch_poll_once()
        except Exception as exc:  # a poll error must not kill the daemon
            utils.warning_print(f"watch-dir trigger poll failed: {exc}")
        _watch_stop.wait(config.WORKFLOWS_WATCH_POLL_SECONDS)


def _start_watch_thread() -> None:
    """Start the watch-dir daemon (idempotent; daemon dies with the process)."""
    global _watch_thread
    with _watch_lock:
        if _watch_thread is not None and _watch_thread.is_alive():
            return
        _watch_stop.clear()
        _watch_thread = threading.Thread(
            target=_watch_loop, daemon=True, name="workflow-watch-dir"
        )
        _watch_thread.start()


def _init_workflows_state(keep_video_watch: bool = False) -> None:
    """Initialize module-level state for Workflows routes.

    Loads the workflows manifest, then seeds the watch-dir baseline. The open
    sheet, video paths and input dir are resolved on demand.

    Deliberately does *not* start the trigger daemon: an armed trigger firing
    here could launch a workflow run before the sibling blueprints (and
    ``thinking_agents.configure``) are initialized. ``server._init_combined_state``
    calls :func:`_start_watch_thread` as its last step instead.

    Called from ``build_combined_app`` and on an output-dir switch, which passes
    *keep_video_watch*: the new-video watcher follows the input dir, so its
    pending copies must survive.
    """
    global _manifest

    _manifest = workflows.load_workflows_manifest()
    # A run still open on disk died with its process; nothing else closes it.
    open_statuses = (workflows.RUN_STATUS_QUEUED, workflows.RUN_STATUS_RUNNING)
    with _runs_lock:
        live_ids = set(_runs)
    for run in _manifest.get("runs", []):
        if run.get("id") in live_ids or run.get("status") not in open_statuses:
            continue
        run["status"] = workflows.RUN_STATUS_CANCELLED
        for node_state in (run.get("nodeStates") or {}).values():
            if node_state.get("status") in open_statuses:
                node_state["status"] = workflows.NODE_STATUS_SKIPPED
    # Reclaim a stale empty manifest from a prior session (the save deletes empty files).
    with _manifest_lock:
        _persist_locked()
    if keep_video_watch:
        _seed_watch_seen("transcript_complete")
        _seed_watch_seen("scan_event")
    else:
        _seed_watch_seen()
