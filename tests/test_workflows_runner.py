"""Engine tests for the Workflows run engine (M4).

Exercises ``topo_order`` + ``WorkflowRunner`` directly (synchronously, no HTTP),
using ``config.DEBUGGING`` + a forced-unavailable AI server so no Whisper / ffmpeg /
LLM is needed. The HTTP surface is covered in tests/test_workflows_api.py.
"""

import json
import threading
from typing import Any, cast

import pytest

import config
import workflows
import workflows_runner


def _ctx(tmp_path, **kw):
    kw.setdefault("cancel_event", threading.Event())
    return workflows.NodeContext(input_dir=tmp_path, output_dir=tmp_path, **kw)


def _runner(tmp_path, nodes, edges, **ctx_kw):
    return workflows.WorkflowRunner(
        "run_test",
        {"id": "bp", "nodes": nodes, "edges": edges},
        _ctx(tmp_path, **ctx_kw),
    )


# ---- topo_order ----


def test_topo_order_is_dependency_respecting():
    nodes = [{"id": "a"}, {"id": "b"}, {"id": "c"}]
    edges = [
        {"from": "a", "fromPort": "o", "to": "b", "toPort": "i"},
        {"from": "b", "fromPort": "o", "to": "c", "toPort": "i"},
    ]
    assert workflows.topo_order(nodes, edges) == ["a", "b", "c"]


def test_topo_order_rejects_cycle():
    nodes = [{"id": "a"}, {"id": "b"}]
    edges = [
        {"from": "a", "fromPort": "o", "to": "b", "toPort": "i"},
        {"from": "b", "fromPort": "o", "to": "a", "toPort": "i"},
    ]
    with pytest.raises(workflows.WorkflowCycleError):
        workflows.topo_order(nodes, edges)


def test_topo_order_ignores_stale_edges():
    # An edge to a node that no longer exists must not block the run.
    nodes = [{"id": "a"}]
    edges = [{"from": "ghost", "fromPort": "o", "to": "a", "toPort": "i"}]
    assert workflows.topo_order(nodes, edges) == ["a"]


def test_topo_order_ignores_edges_with_a_missing_endpoint():
    # A half-drawn wire persisted mid-drag carries no "to" at all. This already
    # held via the `in id_set` membership test (None is never a node id); the
    # explicit isinstance guard in topo_order makes that provable to ty rather
    # than incidental. Pinned here so a future rewrite of the guard keeps it.
    nodes = [{"id": "a"}, {"id": "b"}]
    edges = [
        {"from": "a", "fromPort": "o"},
        {"to": "b", "toPort": "i"},
        {"from": None, "to": "b"},
    ]
    assert workflows.topo_order(nodes, edges) == ["a", "b"]


# ---- bind_participant (P3 whole-study fan-out) ----


def test_bind_participant_rebinds_every_video_source_without_mutating_original():
    blueprint: dict[str, Any] = {
        "id": "bp",
        "nodes": [
            {"id": "v1", "type": "video_source", "params": {"participant": "P01"}},
            {"id": "v2", "type": "video_source", "params": {}},
            {"id": "t", "type": "transcribe", "params": {"foo": "bar"}},
        ],
        "edges": [],
    }
    bound = workflows.bind_participant(blueprint, "P07")
    # Every video_source is rebound; non-source nodes are untouched.
    by_id = {n["id"]: n for n in bound["nodes"]}
    assert by_id["v1"]["params"]["participant"] == "P07"
    assert by_id["v2"]["params"]["participant"] == "P07"
    assert by_id["t"]["params"] == {"foo": "bar"}
    # Pure: the original blueprint is never mutated (deep copy).
    orig_nodes = cast(list[dict[str, Any]], blueprint["nodes"])
    orig_by_id = {n["id"]: n for n in orig_nodes}
    assert orig_by_id["v1"]["params"]["participant"] == "P01"
    assert "participant" not in orig_by_id["v2"]["params"]


def test_blueprint_participant_nodes_finds_only_video_sources():
    blueprint = {
        "nodes": [
            {"id": "v", "type": "video_source", "params": {}},
            {"id": "s", "type": "sheet_selection", "params": {}},
        ]
    }
    found = workflows.blueprint_participant_nodes(blueprint)
    assert [n["id"] for n in found] == ["v"]
    assert workflows.blueprint_participant_nodes({"nodes": []}) == []


def test_runner_snapshot_carries_batch_identity(tmp_path):
    runner = workflows.WorkflowRunner(
        "run_x",
        {"id": "bp", "nodes": [], "edges": []},
        _ctx(tmp_path),
        participant="P03",
        batch_id="batch_abc",
    )
    snap = runner.snapshot()
    assert snap["participant"] == "P03"
    assert snap["batchId"] == "batch_abc"
    # A normal single run carries blank batch identity and is not triggered.
    plain = workflows.WorkflowRunner(
        "run_y",
        {"id": "bp", "nodes": [], "edges": []},
        _ctx(tmp_path),
    )
    assert plain.snapshot()["batchId"] == ""
    assert plain.snapshot()["participant"] == ""
    assert plain.snapshot()["triggered"] is False


def test_runner_snapshot_carries_triggered_flag(tmp_path):
    runner = workflows.WorkflowRunner(
        "run_t",
        {"id": "bp", "nodes": [], "edges": []},
        _ctx(tmp_path),
        participant="P01",
        trigger_type="new_video",
    )
    assert runner.snapshot()["triggered"] is True


# ---- WorkflowRunner ----


def test_runner_executes_chain_to_completion(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", True, raising=False)
    import llm_client

    monkeypatch.setattr(llm_client, "ensure_server", lambda: False)

    runner = _runner(
        tmp_path,
        nodes=[
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
            {"id": "t", "type": "transcribe", "params": {}},
            {"id": "s", "type": "summarize", "params": {}},
        ],
        edges=[
            {"from": "v", "fromPort": "video", "to": "t", "toPort": "video"},
            {"from": "t", "fromPort": "transcript", "to": "s", "toPort": "transcript"},
        ],
    )
    runner.run()
    # AI server mocked down: the summary node is degraded, so a resume retries it.
    assert runner.status == "degraded"
    assert runner.node_states["s"]["status"] == "degraded"
    assert "AI server" in runner.node_states["s"]["note"]
    assert {runner.node_states[n]["status"] for n in ("v", "t")} == {"completed"}


# ---- Per-node result sidecars ----


def test_runner_writes_node_result_sidecars(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", True, raising=False)
    import llm_client

    monkeypatch.setattr(llm_client, "ensure_server", lambda: False)
    runner = _runner(
        tmp_path,
        nodes=[
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
            {"id": "t", "type": "transcribe", "params": {}},
            {"id": "s", "type": "summarize", "params": {}},
        ],
        edges=[
            {"from": "v", "fromPort": "video", "to": "t", "toPort": "video"},
            {"from": "t", "fromPort": "transcript", "to": "s", "toPort": "transcript"},
        ],
    )
    runner.run()
    rdir = workflows.run_results_dir(tmp_path, "run_test")
    # Every node with JSON-safe output ports gets a sidecar now (resume needs
    # them) — including the plumbing-only video source.
    assert (rdir / "t.json").exists()
    assert (rdir / "s.json").exists()
    assert (rdir / "v.json").exists()
    # hasResult still advertises only nodes with something the inspector can
    # render — the video source's sidecar is resume-only.
    states = runner.snapshot()["nodeStates"]
    assert states["t"]["hasResult"] is True
    assert states["s"]["hasResult"] is True
    assert states["v"]["hasResult"] is False
    # The sidecar holds the payload plus its self-describing node type.
    payload = json.loads((rdir / "s.json").read_text(encoding="utf-8"))
    assert "summary" in payload
    assert payload["__type__"] == "summarize"


def test_inspectable_result_projects_and_filters_ports():
    # ss_text declares one output port `events` (inspectable). The heavy
    # raw_results rider is projected out; the events list survives.
    keep = workflows._inspectable_result(
        "ss_text",
        {"events": {"events": [{"time_in": 1}], "source": {}, "raw_results": [1, 2]}},
    )
    assert keep["events"]["events"] == [{"time_in": 1}]
    assert "raw_results" not in keep["events"]
    # sheet_selection outputs `clips` (clipRecords) — dropped, so gspread Cells
    # never reach a sidecar.
    assert (
        workflows._inspectable_result(
            "sheet_selection", {"clips": {"records": ["x"], "study": "s"}}
        )
        == {}
    )


def test_write_node_sidecar_guards_and_empty_payload(tmp_path):
    arts = {"artifacts": {"artifacts": [], "study": "", "count": 0}}
    # A node id that isn't a bare basename is rejected — nothing to write, which
    # is "empty", not "failed" (the caller must not report a degraded run for it).
    assert (
        workflows.write_node_sidecar(tmp_path, "run_x", "../escape", "make_clips", arts)
        == "empty"
    )
    # A clipRecords producer has no JSON-safe port — writes nothing (gspread
    # Cells never reach a sidecar; such nodes always re-run on resume).
    assert (
        workflows.write_node_sidecar(
            tmp_path, "run_x", "sel", "sheet_selection", {"clips": {"records": ["x"]}}
        )
        == "empty"
    )
    # A plumbing-only video source IS persisted now (resume seeds need it),
    # even though it has nothing inspectable.
    assert (
        workflows.write_node_sidecar(
            tmp_path, "run_x", "v", "video_source", {"video": {"participant": "P01"}}
        )
        == "written"
    )
    # A real inspectable payload writes a loadable sidecar carrying __type__.
    assert (
        workflows.write_node_sidecar(tmp_path, "run_x", "m", "make_clips", arts)
        == "written"
    )
    written = workflows.run_results_dir(tmp_path, "run_x") / "m.json"
    loaded = json.loads(written.read_text(encoding="utf-8"))
    assert "artifacts" in loaded
    assert loaded["__type__"] == "make_clips"


def test_inspectable_sidecar_view_hides_resume_only_ports():
    # A transcribe sidecar persists transcript (resume-only) + segments
    # (inspectable); the view keeps only the inspectable subset.
    view = workflows.inspectable_sidecar_view(
        {
            "__type__": "transcribe",
            "transcript": {"segments": [], "language": "en"},
            "segments": {"segments": [{"text": "hi"}], "source": {}},
        }
    )
    assert list(view.keys()) == ["segments"]
    # A resume-only sidecar (video source) projects to nothing.
    assert (
        workflows.inspectable_sidecar_view(
            {"__type__": "video_source", "video": {}, "participant": "P01"}
        )
        == {}
    )


def test_failed_node_skips_its_downstream(tmp_path, monkeypatch):
    # Force the summarize executor to raise; the run is 'failed' and a downstream
    # node wired to it through a *required* input is 'skipped'.
    def _boom(ctx, inputs, params):
        raise RuntimeError("kaboom")

    monkeypatch.setitem(workflows.NODE_TYPES["summarize"], "execute", _boom)
    runner = _runner(
        tmp_path,
        nodes=[
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
            {"id": "t", "type": "transcribe", "params": {}},
            {"id": "s", "type": "summarize", "params": {}},
            {"id": "c", "type": "citations", "params": {}},
        ],
        edges=[
            {"from": "v", "fromPort": "video", "to": "t", "toPort": "video"},
            {"from": "t", "fromPort": "transcript", "to": "s", "toPort": "transcript"},
            # summarize -> citations through citations' required `summary` input.
            {"from": "s", "fromPort": "summary", "to": "c", "toPort": "summary"},
        ],
    )
    monkeypatch.setattr(config, "DEBUGGING", True, raising=False)
    runner.run()
    assert runner.status == "failed"
    assert runner.node_states["s"]["status"] == "failed"
    assert runner.node_states["s"]["error"]
    assert runner.node_states["c"]["status"] == "skipped"


def test_disabled_node_skips_itself_and_downstream(tmp_path, monkeypatch):
    # Muting 't' skips it and propagates SKIPPED to its dependent 's'; the run
    # still completes (a mute is not a failure) and the unrelated 'v' runs.
    monkeypatch.setattr(config, "DEBUGGING", True, raising=False)
    runner = _runner(
        tmp_path,
        nodes=[
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
            {"id": "t", "type": "transcribe", "params": {}, "disabled": True},
            {"id": "s", "type": "summarize", "params": {}},
        ],
        edges=[
            {"from": "v", "fromPort": "video", "to": "t", "toPort": "video"},
            {"from": "t", "fromPort": "transcript", "to": "s", "toPort": "transcript"},
        ],
    )
    runner.run()
    assert runner.node_states["t"]["status"] == "skipped"
    assert runner.node_states["s"]["status"] == "skipped"
    assert runner.status == "completed"


def _gate_graph():
    return (
        [
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
            {"id": "g", "type": "gate", "params": {"op": ">=", "threshold": 0}},
            {"id": "m", "type": "make_clips", "params": {}},
        ],
        [
            {"from": "v", "fromPort": "video", "to": "g", "toPort": "value"},
            {"from": "g", "fromPort": "pass", "to": "m", "toPort": "__gate__"},
            {"from": "v", "fromPort": "video", "to": "m", "toPort": "video"},
        ],
    )


def test_gate_false_skips_downstream_branch(tmp_path):
    nodes, edges = _gate_graph()
    # No real video -> duration 0; threshold 10 -> gate False -> 'm' skipped.
    nodes[1]["params"]["threshold"] = 10
    runner = _runner(tmp_path, nodes, edges)
    runner.run()
    assert runner.node_states["g"]["status"] == "completed"
    assert runner.node_states["m"]["status"] == "skipped"


def test_gate_true_runs_downstream_branch(tmp_path):
    nodes, edges = _gate_graph()
    nodes[1]["params"]["threshold"] = 0  # 0 >= 0 -> pass -> 'm' runs
    runner = _runner(tmp_path, nodes, edges)
    runner.run()
    assert runner.node_states["m"]["status"] == "completed"


def test_run_to_target_executes_only_ancestors(tmp_path, monkeypatch):
    # A partial run keeps the target + its ancestors and skips the rest: targeting
    # 't' runs 'v' and 't' but skips downstream 's'.
    monkeypatch.setattr(config, "DEBUGGING", True, raising=False)
    nodes = [
        {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
        {"id": "t", "type": "transcribe", "params": {}},
        {"id": "s", "type": "summarize", "params": {}},
    ]
    edges = [
        {"from": "v", "fromPort": "video", "to": "t", "toPort": "video"},
        {"from": "t", "fromPort": "transcript", "to": "s", "toPort": "transcript"},
    ]
    runner = workflows.WorkflowRunner(
        "run_target",
        {"id": "bp", "nodes": nodes, "edges": edges},
        _ctx(tmp_path),
        target_node_id="t",
    )
    runner.run()
    assert runner.node_states["t"]["status"] == "completed"
    assert runner.node_states["s"]["status"] == "skipped"
    assert runner.status == "completed"


def test_gate_collection_blocks_downstream(tmp_path, monkeypatch):
    # The fused measure+gate node reduces a wired collection then gates: a 1-event
    # collection with threshold 2 -> pass False -> the downstream 'm' is skipped.
    monkeypatch.setattr(config, "DEBUGGING", True, raising=False)
    monkeypatch.setitem(
        workflows.NODE_TYPES["ss_color"],
        "execute",
        lambda ctx, inputs, params: {
            "events": {"events": [{"time_in": 0, "time_out": 1}]}
        },
    )
    nodes = [
        {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
        {"id": "d", "type": "ss_color", "params": {}},
        {
            "id": "gc",
            "type": "gate_collection",
            "params": {"metric": "count", "op": ">=", "threshold": 2},
        },
        {"id": "m", "type": "make_clips", "params": {}},
    ]
    edges = [
        {"from": "v", "fromPort": "video", "to": "d", "toPort": "video"},
        {"from": "d", "fromPort": "events", "to": "gc", "toPort": "events"},
        {"from": "gc", "fromPort": "pass", "to": "m", "toPort": "__gate__"},
        {"from": "v", "fromPort": "video", "to": "m", "toPort": "video"},
    ]
    runner = _runner(tmp_path, nodes, edges)
    runner.run()
    assert runner.node_states["gc"]["status"] == "completed"
    assert runner.node_states["m"]["status"] == "skipped"


def test_cancel_skips_remaining_nodes(tmp_path):
    nodes, edges = _gate_graph()
    cancel = threading.Event()
    cancel.set()  # pre-cancelled: every node is skipped, run is 'cancelled'
    runner = _runner(tmp_path, nodes, edges, cancel_event=cancel)
    runner.run()
    assert runner.status == "cancelled"
    assert all(s["status"] == "skipped" for s in runner.node_states.values())


def test_node_cancelled_mid_run_is_not_reusable(tmp_path, monkeypatch):
    """A detector cancelled mid-scan returns partial events; Resume must rerun it."""

    def cancel_mid_scan(ctx, inputs, params):
        ctx.cancel_event.set()
        return {"events": {"events": [{"id": "e1"}], "source": {}, "raw_results": []}}

    monkeypatch.setitem(workflows.NODE_TYPES["ss_color"], "execute", cancel_mid_scan)
    nodes = [{"id": "n1", "type": "ss_color", "params": {}}]
    runner = _runner(tmp_path, nodes, [])
    runner.run()
    assert runner.status == "cancelled"
    assert runner.node_states["n1"]["status"] == "skipped"
    seeds, _notes = workflows_runner.compute_resume_plan(
        {"nodes": nodes, "edges": []},
        runner.snapshot()["nodeStates"],
        lambda nid: workflows_runner.read_node_sidecar(tmp_path, "run_test", nid),
    )
    assert seeds == {}


def test_control_edges_are_excluded_from_inputs(tmp_path):
    # A gate's control edge establishes a dependency but never feeds data: 'm'
    # gets its 'video' input but not '__gate__'.
    nodes, edges = _gate_graph()
    runner = _runner(tmp_path, nodes, edges)
    runner._results["v"] = {"video": {"participant": "P01", "video_paths": []}}
    runner._results["g"] = {"pass": True}
    inputs, _notes, _deg = runner._gather_inputs({"id": "m", "type": "make_clips"})
    assert "video" in inputs
    assert "__gate__" not in inputs


def test_adapter_is_applied_on_type_mismatch(tmp_path):
    # ss_color emits `events`; make_clips consumes `clips` (clipRecords). The
    # runner must apply the events->clipRecords adapter when gathering inputs.
    nodes = [
        {"id": "a", "type": "ss_color", "params": {}},
        {"id": "b", "type": "make_clips", "params": {}},
    ]
    edges = [{"from": "a", "fromPort": "events", "to": "b", "toPort": "clips"}]
    runner = _runner(tmp_path, nodes, edges)
    runner._results["a"] = {
        "events": {
            "events": [
                {
                    "time_in": 1.0,
                    "time_out": 2.0,
                    "source_video": "study_P01.mp4",
                    "participant": "P01",
                }
            ],
            "source": {},
        }
    }
    inputs, _notes, _deg = runner._gather_inputs(nodes[1])
    assert "clips" in inputs
    assert "records" in inputs["clips"]  # adapter produced ClipRecords


def test_sample_window_bounds_unwired_detector_timerange(tmp_path, monkeypatch):
    # A sample-window test run injects a bounded timeRange into detectors whose
    # scan window is unwired; wired windows and non-detector nodes are untouched.
    seen: dict[str, dict] = {}

    def spy(node_id):
        def _exec(ctx, inputs, params):
            seen[node_id] = inputs
            return {"events": {"events": [], "source": {}, "raw_results": []}}

        return _exec

    monkeypatch.setitem(workflows.NODE_TYPES["detect"], "execute", spy("d"))
    monkeypatch.setitem(workflows.NODE_TYPES["ss_text"], "execute", spy("s"))
    monkeypatch.setitem(
        workflows.NODE_TYPES["time_range"],
        "execute",
        lambda ctx, inputs, params: (
            seen.__setitem__("t", inputs)
            or {"timeRange": {"ranges": [(5.0, 9.0)], "source": {}}}
        ),
    )
    nodes = [
        {"id": "t", "type": "time_range", "params": {}},
        {"id": "d", "type": "detect", "params": {}},
        {"id": "s", "type": "ss_text", "params": {"search_string": "x"}},
    ]
    edges = [
        {
            "id": "e1",
            "from": "t",
            "fromPort": "timeRange",
            "to": "s",
            "toPort": "timeRange",
        }
    ]
    runner = workflows.WorkflowRunner(
        "run_test",
        {"id": "bp", "nodes": nodes, "edges": edges},
        _ctx(tmp_path),
        sample_window=30,
    )
    runner.run()
    assert seen["d"]["timeRange"]["ranges"] == [(0.0, 30.0)]  # unwired → bounded
    assert seen["s"]["timeRange"]["ranges"] == [(5.0, 9.0)]  # wired wins
    assert "timeRange" not in seen["t"]  # non-detector untouched
    assert runner.snapshot()["sampleWindow"] == 30


def test_no_sample_window_leaves_detector_timerange_unset(tmp_path, monkeypatch):
    """A full run must not hand detectors a zero-length scan window."""
    seen: dict[str, dict] = {}

    def _exec(ctx, inputs, params):
        seen["d"] = inputs
        return {"events": {"events": [], "source": {}, "raw_results": []}}

    monkeypatch.setitem(workflows.NODE_TYPES["detect"], "execute", _exec)
    runner = _runner(tmp_path, [{"id": "d", "type": "detect", "params": {}}], [])
    runner.run()
    assert "timeRange" not in seen["d"]


def test_executor_note_surfaces_and_is_stripped(tmp_path, monkeypatch):
    # A node that completes with the reserved __note__ key surfaces it as the
    # node's `note` (a non-fatal degraded outcome, not a FAILED error) and never
    # stores it as a result port.
    nodes = [{"id": "m", "type": "gate", "params": {}}]
    monkeypatch.setitem(
        workflows.NODE_TYPES["gate"],
        "execute",
        lambda ctx, inputs, params: {"pass": False, "__note__": "nothing measured"},
    )
    runner = _runner(tmp_path, nodes, [])
    runner.run()
    snap = runner.snapshot()
    assert snap["nodeStates"]["m"]["status"] == "completed"
    assert snap["nodeStates"]["m"]["note"] == "nothing measured"
    assert "__note__" not in runner._results["m"]
    assert "__note__" not in (snap["results"].get("m") or {})


def test_adapter_failure_records_a_note(tmp_path, monkeypatch):
    # A coercion that raises degrades the input to None *and* leaves a note, so the
    # failure isn't invisible (previously only a server-log warning).
    nodes = [
        {"id": "a", "type": "ss_color", "params": {}},
        {"id": "b", "type": "make_clips", "params": {}},
    ]
    edges = [{"from": "a", "fromPort": "events", "to": "b", "toPort": "clips"}]

    def _boom(_value):
        raise ValueError("nope")

    monkeypatch.setitem(workflows.ADAPTERS, ("events", "clipRecords"), _boom)
    runner = _runner(tmp_path, nodes, edges)
    runner._results["a"] = {"events": {"events": [], "source": {}}}
    inputs, notes, degraded = runner._gather_inputs(nodes[1])
    assert inputs["clips"] is None
    assert any("convert" in n.lower() for n in notes)
    # The node still runs, but on data the graph promised and did not deliver —
    # the run must not roll up as a clean completion.
    assert degraded is True


def test_adapter_failure_rolls_up_to_a_degraded_run(tmp_path, monkeypatch):
    """A lost input marks its node and the whole run degraded, not completed.

    Before this the node was set COMPLETED and the run rolled up COMPLETED (the
    roll-up only looked for FAILED), so a run that quietly produced less than the
    graph describes showed green in the history with the reason one drill-in deep.
    """
    nodes = [
        {"id": "a", "type": "ss_color", "params": {}},
        {"id": "b", "type": "make_clips", "params": {}},
    ]
    edges = [{"from": "a", "fromPort": "events", "to": "b", "toPort": "clips"}]

    def _boom(_value):
        raise ValueError("nope")

    monkeypatch.setitem(workflows.ADAPTERS, ("events", "clipRecords"), _boom)
    monkeypatch.setitem(
        workflows.NODE_TYPES["ss_color"],
        "execute",
        lambda ctx, inputs, params: {"events": {"events": [], "source": {}}},
    )
    monkeypatch.setitem(
        workflows.NODE_TYPES["make_clips"],
        "execute",
        lambda ctx, inputs, params: {
            "artifacts": {"artifacts": [], "study": "", "count": 0}
        },
    )

    runner = _runner(tmp_path, nodes, edges)
    runner.run()
    snap = runner.snapshot()

    assert snap["nodeStates"]["a"]["status"] == "completed"
    assert snap["nodeStates"]["b"]["status"] == "degraded"
    assert runner.status == workflows.RUN_STATUS_DEGRADED
    # A degraded node re-runs on resume rather than seeding from its (known
    # incomplete) sidecar — compute_resume_plan only seeds from COMPLETED.
    seeds, _notes = workflows.compute_resume_plan(
        {"nodes": nodes, "edges": edges},
        snap["nodeStates"],
        lambda _n: {"__type__": "make_clips", "artifacts": {"artifacts": []}},
    )
    assert "b" not in seeds


def test_optional_input_failure_does_not_skip_consumer(tmp_path, monkeypatch):
    # merge inputs are all optional: muting one branch leaves the merge running on
    # the surviving stream (previously any dead upstream skipped the whole node).
    nodes = [
        {"id": "a", "type": "ss_color", "params": {}, "disabled": True},
        {"id": "b", "type": "ss_color", "params": {}},
        {"id": "m", "type": "merge_events", "params": {}},
    ]
    # Live producer 'b' feeds the required in1; muted 'a' feeds the optional in2.
    edges = [
        {"from": "b", "fromPort": "events", "to": "m", "toPort": "in1"},
        {"from": "a", "fromPort": "events", "to": "m", "toPort": "in2"},
    ]
    monkeypatch.setitem(
        workflows.NODE_TYPES["ss_color"],
        "execute",
        lambda ctx, inputs, params: {
            "events": {
                "events": [{"time_in": 1.0, "time_out": 2.0}],
                "source": {},
                "raw_results": [],
            }
        },
    )
    runner = _runner(tmp_path, nodes, edges)
    runner.run()
    assert runner.node_states["a"]["status"] == "skipped"  # muted
    assert runner.node_states["m"]["status"] == "completed"  # optional dep tolerated
    assert len(runner._results["m"]["out"]["events"]) == 1  # only the b stream


def test_required_input_failure_still_skips_consumer(tmp_path, monkeypatch):
    # heatmap's `events` input is required: a failed producer still skips it.
    nodes = [
        {"id": "a", "type": "ss_color", "params": {}},
        {"id": "h", "type": "heatmap", "params": {}},
    ]
    edges = [{"from": "a", "fromPort": "events", "to": "h", "toPort": "events"}]

    def _boom(ctx, inputs, params):
        raise RuntimeError("scan failed")

    monkeypatch.setitem(workflows.NODE_TYPES["ss_color"], "execute", _boom)
    runner = _runner(tmp_path, nodes, edges)
    runner.run()
    assert runner.node_states["a"]["status"] == "failed"
    assert runner.node_states["h"]["status"] == "skipped"


def test_snapshot_is_json_safe_and_summarized(tmp_path):
    nodes, edges = _gate_graph()
    runner = _runner(tmp_path, nodes, edges)
    runner.run()
    snap = runner.snapshot()
    # Round-trips through json without TypeErrors (no raw frames / ndarrays).
    json.dumps(snap)
    assert set(snap) >= {"id", "blueprintId", "status", "nodeStates", "results"}
    assert all("started_at" in ns for ns in snap["nodeStates"].values())


# ---- Sticky-note pseudo-nodes (canvas annotations) ----


def test_note_nodes_are_ignored_by_runner(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", True, raising=False)
    runner = _runner(
        tmp_path,
        nodes=[
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
            {
                "id": "memo",
                "type": "note",
                "params": {"text": "remember to widen the region"},
                "position": {"x": 10, "y": 10},
            },
        ],
        edges=[],
    )
    runner.run()
    assert runner.status == "completed"
    # The note never enters node_states / the snapshot — no executor lookup,
    # no "No executor for node type" failure, no padded node counts.
    assert "memo" not in runner.node_states
    snap = runner.snapshot()
    assert "memo" not in snap["nodeStates"]
    assert runner.node_states["v"]["status"] == "completed"


# ---- Resume-from-failure (compute_resume_plan + seed ordering) ----


def _chain_blueprint():
    return {
        "id": "bp",
        "nodes": [
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
            {"id": "t", "type": "transcribe", "params": {}},
            {"id": "s", "type": "summarize", "params": {}},
        ],
        "edges": [
            {"from": "v", "fromPort": "video", "to": "t", "toPort": "video"},
            {"from": "t", "fromPort": "transcript", "to": "s", "toPort": "transcript"},
        ],
    }


_V_SIDECAR = {
    "__type__": "video_source",
    "video": {"participant": "P01", "video_paths": []},
    "participant": "P01",
}
_T_SIDECAR = {
    "__type__": "transcribe",
    "transcript": {"segments": [], "language": "", "model": "", "source_file": ""},
    "segments": {"segments": [], "source": {}},
}


def _stamped(bp, sidecars, sample_window=0.0):
    """Sidecars as a real run wrote them: with the node's ``__exec__`` stamp."""
    by_id = {n["id"]: n for n in bp["nodes"]}
    return {
        nid: {
            **payload,
            "__exec__": workflows.node_exec_definition(
                by_id[nid], bp["edges"], sample_window
            ),
        }
        for nid, payload in sidecars.items()
    }


def test_resume_plan_reruns_failed_node_and_descendants():
    prior = {
        "v": {"status": "completed"},
        "t": {"status": "failed"},
        "s": {"status": "completed"},
    }
    bp = _chain_blueprint()
    sidecars = _stamped(bp, {"v": _V_SIDECAR, "t": _T_SIDECAR})
    seeds, _notes = workflows.compute_resume_plan(bp, prior, sidecars.get)
    # Only the pre-failure ancestor is reused; the failed node and everything
    # downstream (even previously-completed) re-run with fresh inputs.
    assert set(seeds) == {"v"}


def test_resume_plan_missing_sidecar_degrades_to_full_rerun():
    prior = {nid: {"status": "completed"} for nid in ("v", "t", "s")}
    seeds, notes = workflows.compute_resume_plan(
        _chain_blueprint(), prior, lambda nid: None
    )
    assert seeds == {}
    assert notes  # "nothing reusable" degradation note


def test_resume_plan_changed_node_type_invalidates_seed():
    bp = _chain_blueprint()
    prior = {nid: {"status": "completed"} for nid in ("v", "t", "s")}
    # The sidecar says "t" was a transcribe run, but the blueprint now has a
    # different type under that id — its seed (and its descendants) re-run.
    sidecars = _stamped(bp, {"v": _V_SIDECAR, "t": _T_SIDECAR})
    sidecars["t"]["__type__"] = "find_word"
    seeds, _notes = workflows.compute_resume_plan(bp, prior, sidecars.get)
    assert set(seeds) == {"v"}


def test_resume_plan_changed_params_invalidate_node_and_descendants():
    bp = {
        "id": "bp",
        "nodes": [
            {"id": "range", "type": "time_range", "params": {"ranges": "0:01-0:02"}},
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
        ],
        "edges": [],
    }
    prior = {"range": {"status": "completed"}, "v": {"status": "completed"}}
    sidecars = _stamped(
        bp,
        {
            "range": {
                "__type__": "time_range",
                "timeRange": {"ranges": [[1.0, 2.0]], "source": {}},
            },
            "v": _V_SIDECAR,
        },
    )
    # Unchanged graph: both reused.
    seeds, _ = workflows.compute_resume_plan(bp, prior, sidecars.get)
    assert set(seeds) == {"range", "v"}
    # Edited range: its stale result must not come back.
    bp["nodes"][0]["params"] = {"ranges": "0:10-0:20"}
    seeds, notes = workflows.compute_resume_plan(bp, prior, sidecars.get)
    assert set(seeds) == {"v"}
    assert any("range" in n for n in notes)
    # A different sample window is a different result too.
    bp["nodes"][0]["params"] = {"ranges": "0:01-0:02"}
    seeds, _ = workflows.compute_resume_plan(bp, prior, sidecars.get, 30.0)
    assert set(seeds) == set()


def test_resume_plan_rewired_or_muted_node_reruns():
    bp = _chain_blueprint()
    prior = {nid: {"status": "completed"} for nid in ("v", "t", "s")}
    sidecars = _stamped(bp, {"v": _V_SIDECAR, "t": _T_SIDECAR})
    # Rewire t's input to a new source node: t (and s) re-run, v is kept.
    bp["nodes"].append(
        {"id": "v2", "type": "video_source", "params": {"participant": "P02"}}
    )
    bp["edges"][0] = {"from": "v2", "fromPort": "video", "to": "t", "toPort": "video"}
    seeds, _ = workflows.compute_resume_plan(bp, prior, sidecars.get)
    assert set(seeds) == {"v"}
    # Muting a completed node drops its seed and its descendants'.
    bp = _chain_blueprint()
    bp["nodes"][1]["disabled"] = True
    seeds, _ = workflows.compute_resume_plan(bp, prior, sidecars.get)
    assert set(seeds) == {"v"}


def test_resumed_runner_retries_a_degraded_node(tmp_path, monkeypatch):
    """An AI-server outage is degraded, so the resume re-executes the node."""
    monkeypatch.setattr(config, "DEBUGGING", True, raising=False)
    import llm_client

    calls = {"n": 0}

    def _ensure():
        calls["n"] += 1
        return calls["n"] > 1  # down on the first run, up on the resume

    monkeypatch.setattr(llm_client, "ensure_server", _ensure)
    bp = _chain_blueprint()
    first = workflows.WorkflowRunner("run_first", bp, _ctx(tmp_path))
    first.run()
    assert first.node_states["s"]["status"] == "degraded"
    results_dir = workflows.run_results_dir(tmp_path, "run_first")

    def _load(nid):
        path = results_dir / f"{nid}.json"
        return json.loads(path.read_text()) if path.exists() else None

    seeds, _ = workflows.compute_resume_plan(bp, first.node_states, _load)
    assert set(seeds) == {"v", "t"}
    second = workflows.WorkflowRunner(
        "run_second", bp, _ctx(tmp_path), seed_results=seeds
    )
    second.run()
    assert calls["n"] == 2
    assert second.node_states["s"]["status"] == "completed"
    assert second.status == "completed"


def test_resume_plan_cliprecords_producer_always_reruns():
    bp = {
        "id": "bp",
        "nodes": [
            {"id": "sel", "type": "sheet_selection", "params": {}},
            {"id": "m", "type": "make_clips", "params": {}},
        ],
        "edges": [{"from": "sel", "fromPort": "clips", "to": "m", "toPort": "clips"}],
    }
    prior = {"sel": {"status": "completed"}, "m": {"status": "failed"}}
    # sheet_selection never gets a sidecar (gspread Cells) → loader has nothing.
    seeds, _notes = workflows.compute_resume_plan(bp, prior, lambda nid: None)
    assert seeds == {}


def test_resume_plan_heatmap_pulls_events_ancestry_through_filter():
    bp = {
        "id": "bp",
        "nodes": [
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
            {"id": "d", "type": "detect", "params": {"detector": "change"}},
            {"id": "f", "type": "filter_events", "params": {}},
            {"id": "h", "type": "heatmap", "params": {}},
        ],
        "edges": [
            {"from": "v", "fromPort": "video", "to": "d", "toPort": "video"},
            {"from": "d", "fromPort": "events", "to": "f", "toPort": "in"},
            {"from": "f", "fromPort": "out", "to": "h", "toPort": "events"},
        ],
    }
    prior = {
        "v": {"status": "completed"},
        "d": {"status": "completed"},
        "f": {"status": "completed"},
        "h": {"status": "failed"},
    }
    ev = {"__type__": "detect", "events": {"events": [], "source": {}}}
    sidecars = _stamped(
        bp,
        {
            "v": _V_SIDECAR,
            "d": ev,
            "f": {**ev, "__type__": "filter_events", "out": ev["events"]},
        },
    )
    sidecars["f"].pop("events", None)
    seeds, _notes = workflows.compute_resume_plan(bp, prior, sidecars.get)
    # Sidecars project out raw_results, which the heatmap consumes — so its
    # whole events ancestry re-runs (through the raw_results-preserving filter),
    # leaving only the video source seeded.
    assert set(seeds) == {"v"}


def test_seed_never_bypasses_a_muted_parent(tmp_path):
    # A muted parent changed the graph: the seeded child skips instead of replaying.
    runner = workflows.WorkflowRunner(
        "run_seed",
        {
            "id": "bp",
            "nodes": [
                {
                    "id": "t",
                    "type": "transcribe",
                    "params": {},
                    "disabled": True,  # parent skipped this run
                },
                {"id": "s", "type": "summarize", "params": {}},
            ],
            "edges": [
                {
                    "from": "t",
                    "fromPort": "transcript",
                    "to": "s",
                    "toPort": "transcript",
                },
            ],
        },
        _ctx(tmp_path),
        seed_results={"s": {"summary": {"text": "cached", "bullets": []}}},
        seed_note="Reused from run run_prior",
    )
    runner.run()
    assert runner.node_states["t"]["status"] == "skipped"
    assert runner.node_states["s"]["status"] == "skipped"
    assert "s" not in runner._results
    assert runner.status == "completed"


def test_seed_never_bypasses_a_closed_gate(tmp_path):
    """Batch precompute seeds must still honour a gate that says no."""
    runner = workflows.WorkflowRunner(
        "run_seed_gate",
        {
            "id": "bp",
            "nodes": [
                {"id": "g", "type": "gate_collection", "params": {"threshold": 1}},
                {"id": "sel", "type": "sheet_selection", "params": {}},
            ],
            "edges": [
                {"from": "g", "fromPort": "pass", "to": "sel", "toPort": "__gate__"}
            ],
        },
        _ctx(tmp_path),
        seed_results={"sel": {"clips": []}},
    )
    runner.run()
    assert runner.node_states["g"]["status"] == "completed"
    assert runner.node_states["sel"]["status"] == "skipped"
    assert "sel" not in runner._results


def test_seeded_node_reports_a_failed_sidecar_write_as_degraded(tmp_path, monkeypatch):
    """The resume-seed path must compare the sidecar status, not its truthiness.

    `write_node_sidecar` returns "written" / "empty" / "failed" — all three are
    truthy strings, so a truthiness check advertises a `hasResult` badge for a
    node whose sidecar was never written (404 on fetch) and reports a failed
    write as a green COMPLETED. Regression guard for that call site.
    """
    monkeypatch.setattr(
        workflows_runner, "write_node_sidecar", lambda *_a, **_k: "failed"
    )
    runner = workflows.WorkflowRunner(
        "run_seed",
        {
            "id": "bp",
            "nodes": [{"id": "s", "type": "summarize", "params": {}}],
            "edges": [],
        },
        _ctx(tmp_path),
        seed_results={"s": {"summary": {"text": "cached", "bullets": []}}},
        seed_note="Reused from run run_prior",
    )
    runner.run()

    assert runner.node_states["s"]["status"] == "degraded"
    assert "sidecar" in (runner.node_states["s"]["note"] or "").lower()
    # The original seed note survives alongside the new one.
    assert "Reused from run run_prior" in runner.node_states["s"]["note"]
    assert runner.status == workflows.RUN_STATUS_DEGRADED
    # No hasResult badge for a sidecar that isn't on disk.
    assert runner.snapshot()["nodeStates"]["s"]["hasResult"] is False


def test_seeded_node_with_no_sidecar_payload_is_not_advertised(tmp_path, monkeypatch):
    """An "empty" sidecar is not a failure, but must not claim hasResult either."""
    monkeypatch.setattr(
        workflows_runner, "write_node_sidecar", lambda *_a, **_k: "empty"
    )
    runner = workflows.WorkflowRunner(
        "run_seed2",
        {
            "id": "bp",
            "nodes": [{"id": "s", "type": "summarize", "params": {}}],
            "edges": [],
        },
        _ctx(tmp_path),
        seed_results={"s": {"summary": {"text": "cached", "bullets": []}}},
    )
    runner.run()

    assert runner.node_states["s"]["status"] == "completed"
    assert runner.status == workflows.RUN_STATUS_COMPLETED
    assert runner.snapshot()["nodeStates"]["s"]["hasResult"] is False


def test_unwired_executors_fail_loudly(tmp_path, monkeypatch):
    """Importing the runner without the facade must not fail as a bare KeyError."""
    stripped = {
        key: {k: v for k, v in spec.items() if k != "execute"}
        for key, spec in workflows_runner.NODE_TYPES.items()
    }
    monkeypatch.setattr(workflows_runner, "NODE_TYPES", stripped)
    runner = _runner(tmp_path, [], [])
    with pytest.raises(RuntimeError, match="import workflows"):
        runner.run()


def test_adapter_skips_a_dead_optional_producer(tmp_path):
    # A muted or gated producer leaves None; converting it must not degrade the run.
    nodes = [
        {"id": "a", "type": "ss_color", "params": {}},
        {"id": "b", "type": "make_clips", "params": {}},
    ]
    edges = [{"from": "a", "fromPort": "events", "to": "b", "toPort": "clips"}]
    runner = _runner(tmp_path, nodes, edges)
    inputs, notes, degraded = runner._gather_inputs(nodes[1])
    assert inputs["clips"] is None
    assert notes == []
    assert degraded is False
