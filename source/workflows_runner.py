"""Workflows run engine: DAG topo-sort + sequential ready-set execution.

Reads ``NODE_TYPES[...]["execute"]`` and ``ADAPTERS`` only at call time — after
``workflows.py``'s import-time wiring has attached the executors — so importing
``workflows`` (the facade) remains the supported entry point for running graphs.
"""

from __future__ import annotations

import copy
import json
import os
import threading
import time
from collections.abc import Callable
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import profiling
import utils
from workflows_catalog import ADAPTERS, NODE_TYPES, NodeContext, node_ai_kind

# ``WorkflowRunner`` calls executors directly, bypassing the per-domain worker
# queues. Sequential: Whisper/LLM are single-resource.

# Duplicates screenspace_manifest's TASK_STATUS_* on purpose: importing it would
# pull in cv2. Sync by eye.
RUN_STATUS_QUEUED = "queued"
RUN_STATUS_RUNNING = "running"
RUN_STATUS_COMPLETED = "completed"
# Every node ran, but a result is known incomplete; never reused as a resume seed.
RUN_STATUS_DEGRADED = "degraded"
RUN_STATUS_FAILED = "failed"
RUN_STATUS_CANCELLED = "cancelled"

NODE_STATUS_QUEUED = "queued"
NODE_STATUS_RUNNING = "running"
NODE_STATUS_COMPLETED = "completed"
NODE_STATUS_FAILED = "failed"
NODE_STATUS_DEGRADED = "degraded"
NODE_STATUS_SKIPPED = "skipped"

# Frontend-only sticky note, absent from NODE_TYPES; lives in blueprint nodes,
# filtered before running.
NOTE_NODE_TYPE = "note"

# Served via /api/catalog so the frontend never duplicates the list; watcher
# polls only armed types.
TRIGGER_TYPES: list[dict[str, str]] = [
    {"id": "new_video", "label": "New video lands"},
    {"id": "transcript_complete", "label": "Transcript completes"},
    {"id": "scan_event", "label": "Screenspace scan completes"},
]
TRIGGER_TYPE_IDS = frozenset(t["id"] for t in TRIGGER_TYPES)

_PROGRESS_NOTIFY_INTERVAL = (
    0.5  # seconds; throttle SSE notifies (copy screenspace_worker)
)


class WorkflowCycleError(ValueError):
    """Raised by :func:`topo_order` when the graph is not a DAG (rejected at submit)."""


def _now_iso() -> str:
    """UTC ISO-8601 timestamp for run/node start+complete stamps."""
    return datetime.now(UTC).isoformat()


def topo_order(nodes: list[dict[str, Any]], edges: list[dict[str, Any]]) -> list[str]:
    """Return node ids in execution order (Kahn); raise on a cycle.

    Stable: ties break by the given node order, so a run is reproducible. Edges
    referencing unknown node ids are ignored (a stale wire never blocks a run).
    """
    ids = [n["id"] for n in nodes]
    id_set = set(ids)
    adj: dict[str, list[str]] = {nid: [] for nid in ids}
    indeg: dict[str, int] = dict.fromkeys(ids, 0)
    for edge in edges:
        src, dst = edge.get("from"), edge.get("to")
        # Malformed wire, not stale. The isinstance check also narrows the Optional
        # for ty.
        if not isinstance(src, str) or not isinstance(dst, str):
            continue
        if src in id_set and dst in id_set:
            adj[src].append(dst)
            indeg[dst] += 1
    ready = [nid for nid in ids if indeg[nid] == 0]
    order: list[str] = []
    while ready:
        nid = ready.pop(0)
        order.append(nid)
        for nxt in adj[nid]:
            indeg[nxt] -= 1
            if indeg[nxt] == 0:
                ready.append(nxt)
    if len(order) != len(ids):
        raise WorkflowCycleError("Workflow graph contains a cycle")
    return order


def blueprint_participant_nodes(blueprint: dict[str, Any]) -> list[dict[str, Any]]:
    """The blueprint's participant-bound source nodes (``video_source``).

    Whole-study batch fans out over these — a blueprint with none can't be
    rebound per participant, so the batch endpoint rejects it.
    """
    return [n for n in blueprint.get("nodes", []) if n.get("type") == "video_source"]


def bind_participant(blueprint: dict[str, Any], participant: str) -> dict[str, Any]:
    """Deep-copy ``blueprint`` and rebind every ``video_source`` node to ``participant``.

    Pure: the original is never mutated. Non-source nodes are untouched — only the
    participant-bound sources are rewritten, so one blueprint can run once per
    participant in a batch.
    """
    clone = copy.deepcopy(blueprint)
    for node in clone.get("nodes", []):
        if node.get("type") == "video_source":
            params = node.setdefault("params", {})
            params["participant"] = participant
    return clone


def _port_type(type_id: str, port_name: str | None, direction: str) -> str | None:
    """Look up a port's wire type from ``NODE_TYPES`` ('in' or 'out' direction)."""
    node_type = NODE_TYPES.get(type_id)
    if not node_type or not port_name:
        return None
    ports = node_type["outputs"] if direction == "out" else node_type["inputs"]
    for port in ports:
        if port["name"] == port_name:
            return port["type"]
    return None


def _port_optional(type_id: str | None, port_name: str | None) -> bool:
    """True if a node type's *input* port is declared ``optional`` (else False)."""
    node_type = NODE_TYPES.get(type_id) if type_id else None
    if not node_type or not port_name:
        return False
    for port in node_type["inputs"]:
        if port["name"] == port_name:
            return bool(port.get("optional"))
    return False


def _summarize_value(value: Any) -> Any:
    """Shrink a node output to a JSON-safe summary (counts + terminal pointers).

    The full result (raw frames, whole segment lists, ClipRecords) stays in the
    runner's in-memory store; the snapshot ships only what a panel needs.
    """
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, list):
        return {"count": len(value)}
    if isinstance(value, dict):
        out: dict[str, Any] = {}
        for list_key in (
            "events",
            "segments",
            "artifacts",
            "records",
            "ranges",
            "times",
        ):
            seq = value.get(list_key)
            if isinstance(seq, list):
                out["count"] = len(seq)
                break
        for scalar_key in ("path", "study", "name", "participant", "count"):
            sval = value.get(scalar_key)
            if isinstance(sval, (str, int, float, bool)):
                out[scalar_key] = sval
        return out
    return type(value).__name__


def _node_result_summary(result: Any) -> dict[str, Any]:
    """Per-port summary of a completed node's output (see :func:`_summarize_value`)."""
    if not isinstance(result, dict):
        return {}
    return {port: _summarize_value(val) for port, val in result.items()}


# ---- Per-node result sidecars ----------------------------------------------
#
# Full results land in ``workflow_runs/<run_id>/<node_id>.json``; snapshots carry
# only pointers.

# Port types the run-history inspector renders; plumbing types stay hidden.
_INSPECTABLE_PORT_TYPES = frozenset(
    {
        "artifacts",
        "events",
        "segments",
        "summary",
        "citations",
        "friction",
        "report",
        "manifest",
        "viewerHtml",
        "scalar",
    }
)

# JSON-safe port types persisted for resume. ``clipRecords`` is excluded: gspread
# ``Cell`` objects don't serialize.
_SIDECAR_PORT_TYPES = _INSPECTABLE_PORT_TYPES | frozenset(
    {
        "transcript",
        "timeRange",
        "timestamps",
        "video",
        "participant",
        "region",
        "control",  # a gate's pass verdict is a JSON bool; resume needs it
    }
)


def run_results_dir(output_dir: Path | str, run_id: str) -> Path:
    """Directory holding one run's per-node result sidecars."""
    return Path(output_dir) / "workflow_runs" / run_id


def _project_inspectable(port_type: str, value: Any) -> Any:
    """Strip a port value down to its inspectable (JSON-safe) projection.

    The only heavy/non-serializable rider is an ``events`` value's
    ``raw_results`` — per-frame scoring kept for the heatmap node, which can
    carry numpy arrays and is large. Drop it; the rest of every inspectable type
    is already JSON-safe (paths, counts, text, timestamps).
    """
    if port_type == "events" and isinstance(value, dict):
        return {k: v for k, v in value.items() if k != "raw_results"}
    return value


def _filter_result_ports(
    node_type_id: str, result: Any, allowed: frozenset[str]
) -> dict[str, Any]:
    """Keep only the result ports whose declared type is in ``allowed`` (projected)."""
    if not isinstance(result, dict):
        return {}
    node_type = NODE_TYPES.get(node_type_id)
    out_types = {p["name"]: p["type"] for p in (node_type or {}).get("outputs", [])}
    kept: dict[str, Any] = {}
    for port, val in result.items():
        ptype = out_types.get(port)
        if ptype in allowed:
            kept[port] = _project_inspectable(ptype, val)
    return kept


def _inspectable_result(node_type_id: str, result: Any) -> dict[str, Any]:
    """The UI-inspectable projection of a node result."""
    return _filter_result_ports(node_type_id, result, _INSPECTABLE_PORT_TYPES)


def inspectable_sidecar_view(payload: dict[str, Any]) -> dict[str, Any]:
    """Project a stored sidecar payload down to its UI-inspectable ports.

    Sidecars persist every JSON-safe port (for resume) plus a self-describing
    ``__type__`` key; the run-history inspector should render only the
    inspectable subset, exactly as it did before the widening.
    """
    node_type_id = str(payload.get("__type__", "") or "")
    out_types = {
        p["name"]: p["type"]
        for p in (NODE_TYPES.get(node_type_id) or {}).get("outputs", [])
    }
    return {
        port: val
        for port, val in payload.items()
        if not port.startswith("__") and out_types.get(port) in _INSPECTABLE_PORT_TYPES
    }


def node_exec_definition(
    node: dict[str, Any], edges: list[dict[str, Any]], sample_window: float = 0.0
) -> dict[str, Any]:
    """What a node's result depends on: params, incoming wiring, sample window.

    Stored in the sidecar as ``__exec__``; resume reuses a result only when the
    current definition still matches.
    """
    nid = node.get("id")
    inputs = sorted(
        [str(e.get("from", "")), str(e.get("fromPort", "")), str(e.get("toPort", ""))]
        for e in edges
        if e.get("to") == nid
    )
    return {
        "params": copy.deepcopy(node.get("params", {}) or {}),
        "inputs": inputs,
        "sampleWindow": float(sample_window or 0.0),
    }


def _safe_segment(segment: str) -> bool:
    """True when *segment* is one bare path segment that cannot escape its dir."""
    return (
        bool(segment)
        and segment == os.path.basename(segment)
        and segment not in (".", "..")
    )


def read_node_sidecar(
    output_dir: Path | str, run_id: str, node_id: str
) -> dict[str, Any] | None:
    """A node's stored sidecar, or None when unsafe, missing, or unreadable."""
    if not (_safe_segment(run_id) and _safe_segment(node_id)):
        return None
    path = run_results_dir(output_dir, run_id) / f"{node_id}.json"
    try:
        loaded = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return loaded if isinstance(loaded, dict) else None


def write_node_sidecar(
    output_dir: Path | str,
    run_id: str,
    node_id: str,
    node_type_id: str,
    result: Any,
    exec_def: dict[str, Any] | None = None,
) -> str:
    """Atomically write a node's JSON-safe result ports to its run sidecar.

    Persists every ``_SIDECAR_PORT_TYPES`` port plus a self-describing
    ``__type__`` key and the ``__exec__`` definition (both consumed by resume;
    the read-time inspectable filter drops every ``__`` key).
    Returns ``"written"`` when a sidecar now exists, ``"empty"`` when there was
    nothing to persist (bad ``node_id`` or no sidecar-able ports — not a problem),
    and ``"failed"`` when the write itself errored. The caller must tell those
    last two apart: collapsing them hides a full disk behind a missing
    ``hasResult`` badge, and a later resume then silently re-executes every node
    because no sidecar exists to seed from. JSON-sanitizes via
    :func:`utils.sanitize_floats` (non-finite floats / numpy scalars).
    """
    if not _safe_segment(node_id):
        return "empty"
    payload = _filter_result_ports(node_type_id, result, _SIDECAR_PORT_TYPES)
    if not payload:
        return "empty"
    payload["__type__"] = node_type_id
    if exec_def is not None:
        payload["__exec__"] = exec_def
    path = run_results_dir(output_dir, run_id) / f"{node_id}.json"
    written = utils.write_json_atomic(
        path, utils.sanitize_floats(payload), f"workflow sidecar ({node_id})"
    )
    return "written" if written is not None else "failed"


# Collection nodes that pass ``raw_results`` through; the resume planner walks
# heatmap ancestry through them.
_RAW_RESULTS_PRESERVING = frozenset(
    {
        "filter_events",
        "merge_events",
        "limit_events",
        "dedup_events",
    }
)


def compute_resume_plan(
    blueprint: dict[str, Any],
    prior_node_states: dict[str, Any],
    load_sidecar: Callable[[str], dict[str, Any] | None],
    sample_window: float = 0.0,
) -> tuple[dict[str, dict[str, Any]], list[str]]:
    """Plan a resume: which prior-run nodes can be reused as seeds vs. re-run.

    Pure. ``load_sidecar(node_id)`` returns the stored sidecar payload (with
    its ``__type__`` key) or None. Returns ``(seed_results, notes)`` where
    ``seed_results`` feeds :class:`WorkflowRunner`'s ``seed_results`` and
    ``notes`` carries human-readable degradation reasons.

    A node re-runs when: it didn't complete in the prior run; it is muted now;
    its id/type, params, incoming wiring, or sample window changed since (the
    sidecar's ``__exec__`` no longer matches); its sidecar is missing or
    doesn't cover every declared output port (e.g. clipRecords producers,
    which are never sidecar-persisted); OR any ancestor re-runs (fresh inputs
    invalidate the cached output). Additionally, a re-running ``heatmap``
    forces its completed events-ancestry to re-run too — sidecars project out
    the heavy ``raw_results`` the heatmap consumes, so a seeded events
    producer would make the resumed heatmap silently emit nothing.
    """
    nodes = [n for n in blueprint.get("nodes", []) if n.get("type") != NOTE_NODE_TYPE]
    by_id = {n["id"]: n for n in nodes}
    children: dict[str, list[str]] = {n["id"]: [] for n in nodes}
    parents: dict[str, list[str]] = {n["id"]: [] for n in nodes}
    for edge in blueprint.get("edges", []):
        src, dst = edge.get("from"), edge.get("to")
        if src in by_id and dst in by_id:
            children[src].append(dst)
            parents[dst].append(src)

    notes: list[str] = []
    rerun: set[str] = set()
    seeds: dict[str, dict[str, Any]] = {}
    edges = list(blueprint.get("edges", []))
    for n in nodes:
        nid = n["id"]
        prior = prior_node_states.get(nid) or {}
        if prior.get("status") != NODE_STATUS_COMPLETED or n.get("disabled"):
            rerun.add(nid)
            continue
        payload = load_sidecar(nid)
        if not isinstance(payload, dict):
            rerun.add(nid)
            continue
        if str(payload.get("__type__", "")) != str(n.get("type", "")):
            rerun.add(nid)  # the node changed type since the prior run
            continue
        if payload.get("__exec__") != node_exec_definition(n, edges, sample_window):
            rerun.add(nid)  # params / wiring / sample window changed
            notes.append(f"{nid} changed since the prior run")
            continue
        declared = (NODE_TYPES.get(str(n.get("type", ""))) or {}).get("outputs", [])
        stored = {k: v for k, v in payload.items() if not k.startswith("__")}
        if not declared or any(p["name"] not in stored for p in declared):
            # A missing port would hand downstream None; re-run instead.
            rerun.add(nid)
            continue
        seeds[nid] = stored

    def _close_under_descendants() -> None:
        stack = list(rerun)
        while stack:
            for child in children.get(stack.pop(), []):
                if child not in rerun:
                    rerun.add(child)
                    stack.append(child)

    # Fixpoint: descendant closure and the heatmap raw_results rule feed each other.
    while True:
        before = len(rerun)
        _close_under_descendants()
        for n in nodes:
            if n.get("type") != "heatmap" or n["id"] not in rerun:
                continue
            stack = list(parents.get(n["id"], []))
            visited: set[str] = set()
            while stack:
                pid = stack.pop()
                # Visited is separate from rerun: already-rerunning ancestors must
                # still be walked through.
                if pid in visited:
                    continue
                visited.add(pid)
                rerun.add(pid)
                if by_id[pid].get("type") in _RAW_RESULTS_PRESERVING:
                    stack.extend(parents.get(pid, []))
        if len(rerun) == before:
            break

    seed_results = {nid: val for nid, val in seeds.items() if nid not in rerun}
    if not seed_results:
        notes.append("No prior results could be reused — running everything")
    return seed_results, notes


class WorkflowRunner:
    """Executes one blueprint DAG; ``run()`` is the daemon-thread target.

    Holds per-node state + an in-memory per-(node,port) result store. ``on_update``
    is invoked on every status transition (immediately) and on throttled progress
    ticks; the server wires it to the SSE notify. ``snapshot()`` returns the
    JSON-safe run record (counts + status, large blobs stripped) for the API.
    """

    def __init__(
        self,
        run_id: str,
        blueprint: dict[str, Any],
        ctx: NodeContext,
        on_update: Callable[[], None] | None = None,
        participant: str = "",
        batch_id: str = "",
        trigger_type: str = "",
        target_node_id: str = "",
        seed_results: dict[str, dict[str, Any]] | None = None,
        seed_note: str = "",
        sample_window: float = 0.0,
        redaction_mark: Callable[[], int | None] = lambda: None,
    ) -> None:
        self.run_id = run_id
        # Set while redaction is on; see workflows_server._redaction_mark.
        self._redaction_mark = redaction_mark
        self.redaction = redaction_mark()
        self.blueprint_id = str(blueprint.get("id", "") or "")
        # >0 bounds every unwired detector timeRange to the first N seconds; wired
        # ranges untouched.
        self.sample_window = max(0.0, float(sample_window or 0.0))
        # Partial run: only this node and its ancestors execute; empty runs
        # everything.
        self.target_node_id = target_node_id
        # {node_id: result} known up front (batch precompute or resume); seeded
        # nodes skip their executor.
        self._seed_results = seed_results or {}
        self._seed_note = seed_note
        # Batch identity; empty for a single run, set on child runs for grouping.
        self.participant = participant
        self.batch_id = batch_id
        # The watcher sets trigger_type when it launches a run.
        self.triggered = bool(trigger_type)
        self.trigger_type = trigger_type
        # Drop sticky notes before node_states exists; they must never run or pad
        # counts.
        self.nodes = [
            n for n in blueprint.get("nodes", []) if n.get("type") != NOTE_NODE_TYPE
        ]
        self.edges = list(blueprint.get("edges", []))
        self.ctx = ctx
        self.on_update = on_update or (lambda: None)
        self._nodes_by_id = {n["id"]: n for n in self.nodes}
        self.node_states: dict[str, dict[str, Any]] = {
            n["id"]: {
                "status": NODE_STATUS_QUEUED,
                "progress": 0.0,
                "error": None,
                # Non-fatal note for a degraded node; ``error`` alone means FAILED.
                "note": None,
                "started_at": None,
                "completed_at": None,
            }
            for n in self.nodes
        }
        self._results: dict[str, dict[str, Any]] = {}
        # Node ids with an inspectable sidecar on disk; the snapshot's ``hasResult``.
        self._sidecars: set[str] = set()
        self.status = RUN_STATUS_QUEUED
        self.started_at: str | None = None
        self.completed_at: str | None = None
        self._lock = threading.Lock()
        self._last_notify = 0.0

    # ---- control ----

    def cancel(self) -> None:
        """Signal the run-wide cancel event (checked between nodes + by executors)."""
        self.ctx.cancel_event.set()

    # ---- graph helpers ----

    def _incoming(self, node_id: str) -> list[dict[str, Any]]:
        return [e for e in self.edges if e.get("to") == node_id]

    def _deps(self, node_id: str) -> set[str]:
        deps: set[str] = set()
        for edge in self._incoming(node_id):
            src = edge.get("from")
            if isinstance(src, str) and src in self._nodes_by_id:
                deps.add(src)
        return deps

    def _ancestors_inclusive(self, node_id: str) -> set[str]:
        """``node_id`` plus everything it transitively depends on (for partial runs)."""
        seen: set[str] = set()
        stack = [node_id]
        while stack:
            nid = stack.pop()
            if nid in seen:
                continue
            seen.add(nid)
            stack.extend(self._deps(nid))
        return seen

    def _record_result(
        self, node: dict[str, Any], result: Any, notes: list[str], degraded: bool
    ) -> None:
        """Store a node's result, persist its sidecar, and mark it finished."""
        node_id = node["id"]
        # Redaction changed mid-run: Resume must not trust these results.
        if self.redaction is not None and self._redaction_mark() != self.redaction:
            self.redaction = None
        with self._lock:
            self._results[node_id] = result
        # Sidecars outlive this runner (resume, inspector); only "written" means one exists.
        sidecar = write_node_sidecar(
            self.ctx.output_dir,
            self.run_id,
            node_id,
            node["type"],
            result,
            self._exec_definition(node),
        )
        if sidecar == "written" and _inspectable_result(node["type"], result):
            with self._lock:
                self._sidecars.add(node_id)
        if sidecar == "failed":
            notes.append("Result sidecar could not be written")
            degraded = True
        self._set_node(
            node_id,
            status=NODE_STATUS_DEGRADED if degraded else NODE_STATUS_COMPLETED,
            progress=1.0,
            completed_at=_now_iso(),
            note="; ".join(notes) if notes else None,
        )

    def _exec_definition(self, node: dict[str, Any]) -> dict[str, Any]:
        return node_exec_definition(node, self.edges, self.sample_window)

    def _gate_blocks(self, node_id: str) -> bool:
        """True if ``node_id`` is a gate that completed with ``pass`` False."""
        node = self._nodes_by_id.get(node_id)
        if not node or node.get("type") not in ("gate", "gate_collection"):
            return False
        return (self._results.get(node_id) or {}).get("pass") is False

    def _should_skip(self, node_id: str) -> bool:
        """Decide whether ``node_id`` is skipped before it runs.

        Skipped when a *required* input's producer failed/skipped (the node can't
        run without it) or when a gate gating this node blocks it. A dead producer
        feeding an *optional* input is tolerated — the node runs with that input
        absent (executors already read ``inputs.get(...)``), so a muted or broken
        branch of a ``merge`` (or any optional input) doesn't sink the whole
        downstream.
        """
        node = self._nodes_by_id.get(node_id)
        node_type = node.get("type") if node else None
        for edge in self._incoming(node_id):
            dep = edge.get("from")
            if not isinstance(dep, str) or dep not in self._nodes_by_id:
                continue
            status = self.node_states[dep]["status"]
            out_type = _port_type(
                self._nodes_by_id[dep].get("type"), edge.get("fromPort"), "out"
            )
            if out_type == "control":
                # Gate edge: skip when the gate blocked or never completed.
                if status in (NODE_STATUS_FAILED, NODE_STATUS_SKIPPED):
                    return True
                if status in (
                    NODE_STATUS_COMPLETED,
                    NODE_STATUS_DEGRADED,
                ) and self._gate_blocks(dep):
                    return True
                continue
            # A data edge: only a *required* input's dead producer forces a skip.
            if status in (
                NODE_STATUS_FAILED,
                NODE_STATUS_SKIPPED,
            ) and not _port_optional(node_type, edge.get("toPort")):
                return True
        return False

    def _gather_inputs(
        self, node: dict[str, Any]
    ) -> tuple[dict[str, Any], list[str], bool]:
        """Map upstream results onto this node's input ports, applying adapters.

        Returns ``(inputs, notes, degraded)``. ``notes`` carries any adapter-failure
        messages so the runner can surface them on the node — a coercion that
        raises otherwise degrades the input to ``None`` invisibly (only a server
        log). ``degraded`` is True when that happened: the node still runs, but on
        less data than the graph promised it, so the run must not report a clean
        completion. Control edges (a gate's ``control`` output) establish a
        dependency but carry no data, so they are excluded here — they never
        clobber a real input.
        """
        inputs: dict[str, Any] = {}
        notes: list[str] = []
        degraded = False
        for edge in self._incoming(node["id"]):
            src_id = edge.get("from")
            to_port = edge.get("toPort")
            from_port = edge.get("fromPort")
            if not (
                isinstance(src_id, str)
                and isinstance(to_port, str)
                and isinstance(from_port, str)
            ):
                continue
            src_node = self._nodes_by_id.get(src_id)
            if src_node is None:
                continue
            out_type = _port_type(src_node["type"], from_port, "out")
            if out_type == "control":
                continue
            in_type = _port_type(node["type"], to_port, "in")
            value = (self._results.get(src_id) or {}).get(from_port)
            if out_type is not None and in_type is not None and out_type != in_type:
                adapter = ADAPTERS.get((out_type, in_type))
                # None is a dead optional producer; there is nothing to convert.
                if adapter is not None and value is not None:
                    try:
                        value = adapter(value)
                    except Exception as exc:  # adapter failure → empty input + note
                        utils.warning_print(
                            f"workflow adapter {out_type}->{in_type} failed: {exc}"
                        )
                        notes.append(f"Couldn't convert {out_type} to {in_type}")
                        value = None
                        degraded = True
            inputs[to_port] = value
        return inputs, notes, degraded

    def _apply_sample_window(
        self, node: dict[str, Any], inputs: dict[str, Any]
    ) -> None:
        """Bound an unwired detector timeRange to the first ``sample_window`` s.

        Only the per-frame detectors (``detect`` / ``ss_*``) take the injected
        window — they declare an optional ``timeRange`` scan-window input. A
        wired timeRange always wins: the user already scoped the scan.
        """
        ntype = str(node.get("type", "") or "")
        if ntype != "detect" and not ntype.startswith("ss_"):
            return
        if inputs.get("timeRange"):
            return
        inputs["timeRange"] = {
            "ranges": [(0.0, self.sample_window)],
            "source": {},
        }

    # ---- state + notify ----

    def _set_node(self, node_id: str, **changes: Any) -> None:
        with self._lock:
            self.node_states[node_id].update(changes)

    def _notify(self, force: bool = False) -> None:
        now = time.monotonic()
        if force or now - self._last_notify >= _PROGRESS_NOTIFY_INTERVAL:
            self._last_notify = now
            try:
                self.on_update()
            except Exception as exc:
                # A broken progress listener must never abort the run itself.
                utils.verbose_print(f"workflow progress notify failed: {exc}")

    def _make_progress(self, node_id: str) -> Callable[[float], None]:
        def _on_progress(fraction: float) -> None:
            with self._lock:
                self.node_states[node_id]["progress"] = max(
                    0.0, min(1.0, float(fraction))
                )
            self._notify()

        return _on_progress

    # ---- run ----

    def run(self) -> None:
        """Execute the DAG in topological order. Safe to call once, on a thread."""
        if not any("execute" in spec for spec in NODE_TYPES.values()):
            raise RuntimeError(
                "Workflow executors are unwired; import workflows before running graphs"
            )
        with profiling.span("workflows.run"):
            self._run()

    def _run(self) -> None:
        self.status = RUN_STATUS_RUNNING
        self.started_at = _now_iso()
        self._notify(force=True)
        try:
            order = topo_order(self.nodes, self.edges)
        except WorkflowCycleError:
            self.status = RUN_STATUS_FAILED
            self.completed_at = _now_iso()
            self._notify(force=True)
            return

        # Partial run: skip everything outside the target's ancestry up front.
        if self.target_node_id and self.target_node_id in self._nodes_by_id:
            keep = self._ancestors_inclusive(self.target_node_id)
            for nid in order:
                if nid not in keep:
                    self._set_node(
                        nid, status=NODE_STATUS_SKIPPED, completed_at=_now_iso()
                    )
            order = [nid for nid in order if nid in keep]

        for node_id in order:
            node = self._nodes_by_id[node_id]
            if self.ctx.cancel_event.is_set():
                self._set_node(
                    node_id, status=NODE_STATUS_SKIPPED, completed_at=_now_iso()
                )
                continue
            # Mute and gate checks precede the seed check: a seed never bypasses either.
            if node.get("disabled") or self._should_skip(node_id):
                self._set_node(
                    node_id, status=NODE_STATUS_SKIPPED, completed_at=_now_iso()
                )
                self._notify(force=True)
                continue
            if node_id in self._seed_results:
                seed_notes = [self._seed_note] if self._seed_note else []
                self._record_result(
                    node, self._seed_results[node_id], seed_notes, False
                )
                self._notify(force=True)
                continue

            inputs, input_notes, inputs_degraded = self._gather_inputs(node)
            if self.sample_window > 0:
                self._apply_sample_window(node, inputs)
            params = node.get("params", {}) or {}
            executor = NODE_TYPES.get(node["type"], {}).get("execute")
            self._set_node(
                node_id, status=NODE_STATUS_RUNNING, started_at=_now_iso(), progress=0.0
            )
            self._notify(force=True)
            if executor is None:
                self._set_node(
                    node_id,
                    status=NODE_STATUS_FAILED,
                    error=f"No executor for node type: {node.get('type')}",
                    completed_at=_now_iso(),
                )
                self._notify(force=True)
                continue

            ai_kind = node_ai_kind(node["type"], params)
            if ai_kind and utils.ai_blocked(ai_kind):
                self._set_node(
                    node_id,
                    status=NODE_STATUS_FAILED,
                    error=utils.ai_off_message(ai_kind),
                    completed_at=_now_iso(),
                )
                self._notify(force=True)
                continue

            self.ctx.on_progress = self._make_progress(node_id)
            try:
                with profiling.span(f"workflows.node {node['type']}"):
                    result = executor(self.ctx, inputs, params)
                # A cancelled executor returns partial output; Resume must not reuse it.
                if self.ctx.cancel_event.is_set():
                    self._set_node(
                        node_id, status=NODE_STATUS_SKIPPED, completed_at=_now_iso()
                    )
                    self._notify(force=True)
                    continue
                result = result if isinstance(result, dict) else {}
                # Reserved keys shown on the node, never a port: informational note or
                # degraded reason.
                notes = list(input_notes)
                exec_note = result.pop("__note__", None)
                if exec_note:
                    notes.append(str(exec_note))
                exec_degraded = result.pop("__degraded__", None)
                if exec_degraded:
                    notes.append(str(exec_degraded))
                degraded = bool(exec_degraded) or inputs_degraded
                self._record_result(node, result, notes, degraded)
            except Exception as exc:
                self._set_node(
                    node_id,
                    status=NODE_STATUS_FAILED,
                    error=str(exc),
                    completed_at=_now_iso(),
                )
            self._notify(force=True)

        if self.ctx.cancel_event.is_set():
            self.status = RUN_STATUS_CANCELLED
        elif any(s["status"] == NODE_STATUS_FAILED for s in self.node_states.values()):
            self.status = RUN_STATUS_FAILED
        elif any(
            s["status"] == NODE_STATUS_DEGRADED for s in self.node_states.values()
        ):
            self.status = RUN_STATUS_DEGRADED
        else:
            self.status = RUN_STATUS_COMPLETED
        self.completed_at = _now_iso()
        self._notify(force=True)

    # ---- serialization ----

    def snapshot(self) -> dict[str, Any]:
        """JSON-safe run record for the API/SSE/manifest (counts + status only)."""
        with self._lock:
            node_states = {
                nid: {
                    **st,
                    "hasResult": nid in self._sidecars,
                }
                for nid, st in self.node_states.items()
            }
            results = {
                nid: _node_result_summary(res) for nid, res in self._results.items()
            }
        return {
            "id": self.run_id,
            "blueprintId": self.blueprint_id,
            "batchId": self.batch_id,
            "participant": self.participant,
            "triggered": self.triggered,
            "triggerType": self.trigger_type,
            "sampleWindow": self.sample_window or None,
            "redaction": self.redaction,
            "status": self.status,
            "nodeStates": node_states,
            "results": results,
            "startedAt": self.started_at,
            "completedAt": self.completed_at,
        }
