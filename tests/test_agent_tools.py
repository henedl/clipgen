"""Agent tool registry: catalog shape, argument checks, and the read tools."""

import json
import re
import os
from pathlib import Path
import types

import pytest
from flask import Flask
from werkzeug.exceptions import HTTPException

import agent_server
import agent_loop
import agent_tools
import agent_view
import config
import llm_client
import manifest
import screenspace_server
import server
import start_settings
import transcripts_server
from server_utils import ApiError


def _auto_run(monkeypatch, kind, on):
    """Add *kind* to, or drop it from, ``LLM_AUTO_RUN`` for one test."""
    current = [k for k in config.LLM_AUTO_RUN if k != kind]
    monkeypatch.setattr(config, "LLM_AUTO_RUN", current + ([kind] if on else []))


@pytest.fixture
def project(tmp_path, monkeypatch):
    """One participant with an event, a transcript, a mark and a sheet row."""
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(agent_tools, "_activity", agent_tools._activity.__class__())
    monkeypatch.setattr(agent_tools, "_activity_seq", 0)

    monkeypatch.setattr(
        screenspace_server,
        "_manifest",
        {
            "regions": {"toolbar": {"x": 0.1, "y": 0.2, "w": 0.3, "h": 0.4}},
            "tasks": [],
            "events": [
                _event("ev_1", "P01", 11.0),
                _event("ev_2", "P01", 30.0),
                _event("ev_3", "P02", 11.0),
                {**_event("ev_4", "P01", 12.0), "excluded": True},
            ],
        },
    )
    monkeypatch.setattr(
        screenspace_server,
        "_participants",
        [
            {"id": "P01", "video_paths": [], "has_video": False, "in_sheet": True},
            {"id": "P02", "video_paths": [], "has_video": False, "in_sheet": False},
        ],
    )
    monkeypatch.setattr(screenspace_server, "_refresh_participants", lambda: None)

    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {
            "source_transcripts": {
                "P01": {
                    "segments": [
                        _segment("P01:0", 0, 4, "Acme hired Bo"),
                        _segment("P01:1", 10, 14, "the button is hidden"),
                        _segment("P01:2", 20, 24, "finally found it"),
                    ]
                }
            },
            "corrections": [],
            "marks": [{"id": "m1", "segment_id": "P01:1", "category": "confusion"}],
        },
    )
    monkeypatch.setattr(transcripts_server, "_corrected_cache", {})
    monkeypatch.setattr(transcripts_server, "_worker", None)
    # P02 has a video and no transcript yet.
    monkeypatch.setattr(
        transcripts_server,
        "_participants",
        [
            {"id": "P01", "video_paths": ["P01.mp4"], "has_video": True},
            {"id": "P02", "video_paths": ["P02.mp4"], "has_video": True},
        ],
    )
    monkeypatch.setattr(transcripts_server, "_refresh_participants", lambda: None)

    sheet_data = [
        ["ID", "P01", "P02", "Observation", "Category"],
        ["Baseline time", "09:12:00", "", "", ""],
        ["1", "09:12:10-09:12:15", "1:00", "cannot find save", "nav"],
        ["2", "09:20:00", "", "late remark", "nav"],
    ]
    ctx = types.SimpleNamespace(
        header_row=sheet_data[0],
        id_cell=types.SimpleNamespace(row=1, col=1),
        num_participants=2,
        study_name="study",
        observation_cell=types.SimpleNamespace(col=4),
        category_cell=types.SimpleNamespace(col=5),
        severity_cell=None,
        baseline_row_idx=1,
        filename_row_idx=None,
        first_data_row_idx=1,
        sheet_data=sheet_data,
    )
    monkeypatch.setattr(server, "_sheet_context", ctx)
    monkeypatch.setattr(server, "_sheet_payload_cache", None)
    monkeypatch.setattr(server, "_worksheet", None)


def _event(event_id, participant, at):
    return {
        "id": event_id,
        "participant": participant,
        "detector": "color",
        "event_type": "save dialog",
        "time_in": at,
        "time_out": at,
        "confidence": 0.9,
        "excluded": False,
        "task_id": "ss_a",
        "region": "toolbar",
    }


def _segment(segment_id, start, end, text):
    """A segment a redaction pass has checked and found nothing in."""
    import redact

    words = [{"word": w, "start": start, "end": end} for w in text.split()]
    segment = {"id": segment_id, "start": start, "end": end, "text": text}
    return {**segment, "words": words, "pii_crc": redact.text_crc(text)}


def _unscreen(pid="P01"):
    """Forget the redaction pass, as for a transcript nobody has checked."""
    for segment in transcripts_server._manifest["source_transcripts"][pid]["segments"]:
        segment.pop("pii_crc", None)


def _call(tool, /, **args):
    return agent_tools.call_tool(tool, args, "agent:test")


def _refusal(tool, /, **args):
    with pytest.raises(ApiError) as raised:
        _call(tool, **args)
    return raised.value


# ---- Catalog ----


def test_catalog_is_well_formed():
    names = [tool["name"] for tool in agent_tools.TOOLS]
    assert len(names) == len(set(names))
    for tool in agent_tools.TOOLS:
        assert set(tool) - {"loop"} == {
            "name",
            "description",
            "params",
            "handler",
            "writes",
        }
        assert tool["description"].endswith(".")
        params = tool["params"]
        assert params["type"] == "object"
        assert params["additionalProperties"] is False
        assert set(params["required"]) <= set(params["properties"])
        for name, prop in params["properties"].items():
            assert prop.get("description"), f"{tool['name']}.{name} has no description"


def test_list_tools_is_json_and_filters_by_tier():
    everything = agent_tools.list_tools()
    json.dumps(everything)
    assert all("handler" not in tool for tool in everything)
    core = {tool["name"] for tool in agent_tools.list_tools("core")}
    assert "find_evidence" in core
    assert "get_frame" not in core
    assert "get_frame" in {tool["name"] for tool in everything}


def test_core_and_writing_tools_are_the_ones_named_here():
    core = [tool["name"] for tool in agent_tools.list_tools("core")]
    assert core == [
        "get_project",
        "describe_detector",
        "read_frame",
        "start_scan",
        "get_scan",
        "find_evidence",
        "search_transcript",
        "get_analysis",
        "start_transcription",
        "get_transcript",
        "run_analysis",
        "add_marks",
        "save_region",
        "cancel_scan",
        "exclude_events",
    ]
    writers = {tool["name"] for tool in agent_tools.TOOLS if tool["writes"]}
    assert writers == {
        "start_scan",
        "add_marks",
        "save_analysis",
        "save_finding",
        "save_region",
        "cancel_scan",
        "exclude_events",
        "make_clips",
        "make_reel",
        "start_transcription",
        "run_analysis",
    }


# ---- What the in-app loop is offered ----

# The chat template's own text around the tool list, measured on Qwen 3.5.
_TEMPLATE_TOKENS = 197


@pytest.fixture
def offer(monkeypatch):
    """The loop's offer for a model with a given window, sighted or not."""

    def build(window=llm_client.MIN_CONTEXT, sees=False):
        monkeypatch.setattr(llm_client, "context_tokens", lambda _model: window)
        monkeypatch.setattr(llm_client, "can_see", lambda _model: sees)
        return agent_tools.loop_offer("some-model")

    return build


def _names(offered):
    return [tool["function"]["name"] for tool in offered["tools"]]


@pytest.mark.parametrize("sees", [False, True])
@pytest.mark.parametrize("window", [8192, 16384, 32768])
def test_the_offer_leaves_room_for_history_and_a_reply(offer, window, sees):
    offered = offer(window, sees)
    assert offered["window"] == window
    schemas = len(json.dumps(offered["tools"]))
    history = agent_loop.budgets(window)["history"]
    fixed = _TEMPLATE_TOKENS + agent_loop.REPLY_TOKENS
    assert (schemas + history) / llm_client.CHARS_PER_TOKEN + fixed < window
    # Measured worst case: all history is event tables; schemas read 3.7 a token.
    assert schemas / 3.5 + history / 2.4 + fixed < window


@pytest.mark.parametrize("window", [8192, 16384, 32768])
def test_a_larger_window_brings_more_tools(offer, window):
    offered = offer(window)
    names = _names(offered)
    assert {"get_project", "get_transcript", "exclude_events", "finish"} <= set(names)
    assert ("list_findings" in names) is (window >= 16384)
    assert offered["withheld"] == ([] if window >= 16384 else ["list_findings"])
    # finish cuts and the turn is stored, so these would only cost room.
    never = {"save_analysis", "save_finding", "make_clips", "make_reel"}
    assert not never & {*names, *offered["withheld"]}


def test_the_loop_block_cuts_the_schema_and_leaves_the_registry_alone(offer):
    for tool in agent_tools.TOOLS:
        if loop := tool.get("loop"):
            assert set(loop) <= {"window", "description", "params", "args", "vision"}
            # A required parameter must be offered or fixed.
            given = set(loop["params"]) | set(loop.get("args", {}))
            assert (
                set(tool["params"]["required"])
                <= given
                <= set(tool["params"]["properties"])
            )
    offered = offer(sees=True)
    text = json.dumps(offered["tools"])
    for keyword in ("minimum", "minLength", "maxItems", "additionalProperties"):
        assert keyword not in text
        assert keyword in json.dumps(agent_tools.list_tools())
    functions = {t["function"]["name"]: t["function"] for t in offered["tools"]}
    kinds = functions["find_evidence"]["parameters"]["properties"]["kinds"]
    assert kinds["items"] == {"type": "string", "enum": list(agent_tools._KINDS)}


def test_a_parameter_the_loop_hides_is_dropped_and_an_invented_one_refused(offer):
    offered = offer()
    assert offered["hidden"]["run_analysis"] == ["cancel", "kind", "regenerate"]
    seen: list = []

    def call_tool(name, args, actor):
        seen.append(args)
        return {}

    sent = {"participant": "P01", "kind": "summary", "made_up": 1}
    hidden = offered["hidden"]["run_analysis"]
    agent_loop._run_tool("run_analysis", sent, call_tool, [], {}, hidden)
    # The registry still sees, and refuses, a name it does not know.
    assert seen == [{"participant": "P01", "made_up": 1}]


def test_frames_go_only_to_a_model_that_sees_at_a_fixed_width(offer):
    assert "get_frame" not in _names(offer())
    offered = offer(sees=True)
    assert _names(offered)[-1] == "finish" and "get_frame" in _names(offered)
    frame = next(
        t["function"] for t in offered["tools"] if t["function"]["name"] == "get_frame"
    )
    assert set(frame["parameters"]["properties"]) == {
        "participant",
        "timestamp",
        "rect",
    }
    assert offered["args"]["get_frame"] == {"width": agent_loop.FRAME_WIDTH}


# ---- Argument checks ----


@pytest.mark.parametrize(
    ("schema", "value", "fragment"),
    [
        ({"type": "string"}, 3, "must be of type string"),
        ({"type": "number"}, True, "must be of type number"),
        ({"type": "integer"}, 1.5, "must be of type integer"),
        ({"type": "string", "enum": ["a", "b"]}, "c", "must be one of"),
        ({"type": "number", "minimum": 0}, -1, "at least 0"),
        ({"type": "number", "maximum": 60}, float("nan"), "finite number"),
        ({"type": "number", "minimum": 0}, float("inf"), "finite number"),
        ({"type": "number", "maximum": 5}, 6, "at most 5"),
        ({"type": "number", "exclusiveMinimum": 0}, 0, "greater than 0"),
        ({"type": "string", "minLength": 1}, "", "must not be empty"),
        ({"type": "array", "minItems": 1}, [], "at least 1 item"),
        ({"type": "array", "maxItems": 1}, [1, 2], "at most 1 items"),
        ({"type": "array", "items": {"type": "string"}}, ["a", 2], "arguments[1]"),
        ({"type": "object", "required": ["a"]}, {}, "needs 'a'"),
        (
            {"type": "object", "properties": {"a": {}}, "additionalProperties": False},
            {"b": 1},
            "has no field 'b'; known fields: a",
        ),
        (
            {"type": "object", "properties": {"a": {"type": "integer"}}},
            {"a": "x"},
            "arguments.a must be of type integer",
        ),
    ],
)
def test_check_args_rejects(schema, value, fragment):
    with pytest.raises(ApiError) as raised:
        agent_tools.check_args(schema, value)
    assert fragment in raised.value.message
    assert raised.value.code == 400
    assert raised.value.fields == {"reason": "bad_args"}


def test_check_args_accepts_valid_values():
    (schema,) = (
        tool["params"] for tool in agent_tools.TOOLS if tool["name"] == "find_evidence"
    )
    agent_tools.check_args(
        schema, {"participant": "P01", "start": 0, "end": 2.5, "kinds": ["marks"]}
    )


# ---- call_tool ----


def test_unknown_tool_lists_the_real_ones(project):
    refusal = _refusal("delete_everything")
    assert refusal.code == 404
    assert refusal.fields == {"reason": "unknown_tool"}
    assert "find_evidence" in refusal.message


def test_arguments_must_be_an_object(project):
    with pytest.raises(ApiError) as raised:
        agent_tools.call_tool("get_project", ["P01"], "agent:test")
    assert raised.value.fields == {"reason": "bad_args"}


def test_a_crashing_handler_becomes_a_tool_error(project, monkeypatch):
    def boom(_args, _actor):
        raise KeyError("lost")

    monkeypatch.setattr(agent_tools.utils, "warning_print", lambda *_a, **_k: None)
    monkeypatch.setitem(agent_tools.TOOLS[0], "handler", boom)
    refusal = _refusal("get_project")
    assert refusal.code == 500
    assert refusal.fields == {"reason": "tool_failed"}
    assert "KeyError" in refusal.message


def test_activity_records_each_call(project):
    _call("search_transcript", query="button", participant="P01")
    _refusal("find_evidence", participant="P01", start=5, end=1)

    first, second = agent_tools.recent_activity()
    assert (first["seq"], first["tool"], first["ok"]) == (1, "search_transcript", True)
    assert first["actor"] == "agent:test"
    assert first["participant"] == "P01"
    assert "error" not in first
    assert second["ok"] is False
    assert "greater than start" in second["error"]
    assert agent_tools.recent_activity(since=1) == [second]
    assert agent_tools.recent_activity(since=2) == []


def test_the_loops_repeated_reads_are_one_activity(project):
    for _poll in range(3):
        agent_tools.call_tool("get_project", {}, agent_loop.ACTOR)
    assert len(agent_tools.recent_activity()) == 1
    _call("get_project")
    _call("get_project")
    assert len(agent_tools.recent_activity()) == 3


# ---- get_project / describe_detector ----


def test_get_project_describes_the_open_project(project, tmp_path):
    result = _call("get_project")
    assert result["output_dir"] == str(tmp_path)
    assert result["sheet"]["loaded"] is True
    assert result["participants"] == [
        {
            "id": "P01",
            "has_video": False,
            "in_sheet": True,
            "transcript": {
                "segments": 3,
                "redacted": False,
                "screened": True,
                "redacting": False,
                "analyses": {},
                "readable": True,
            },
        },
        {"id": "P02", "has_video": False, "in_sheet": False, "transcript": None},
    ]
    assert result["regions"] == {"toolbar": {"x": 0.1, "y": 0.2, "w": 0.3, "h": 0.4}}
    detectors = {d["name"]: d for d in result["detectors"]}
    assert detectors["color"]["described"] is True
    assert detectors["multitool"]["described"] is False
    assert detectors["text"]["ai"] is True
    json.dumps(result)


def test_describe_detector_returns_its_schema(project):
    result = _call("describe_detector", detector="color")
    assert result["name"] == "color"
    assert result["params"]["additionalProperties"] is False
    assert "interval" in result["params"]["properties"]


@pytest.mark.parametrize("name", ["multitool", "nope"])
def test_describe_detector_refuses_undescribed(project, name):
    refusal = _refusal("describe_detector", detector=name)
    assert refusal.fields == {"reason": "bad_args"}
    assert "color" in refusal.message


# ---- read_frame / get_frame ----


@pytest.fixture
def readout_bodies(monkeypatch):
    seen = []

    def fake(participant, ts, body):
        seen.append((participant, ts, body))
        return {"status": "ok", "passed": True}

    monkeypatch.setattr(screenspace_server, "read_frame", fake)
    return seen


def test_read_frame_maps_the_region_choices(project, readout_bodies):
    # No target_color: a read works before the agent has picked one.
    base = {"participant": "P01", "timestamp": 2, "detector": "color"}
    assert _call("read_frame", **base) == {"status": "ok", "passed": True}
    _call("read_frame", **base, region="toolbar")
    _call("read_frame", **base, rect={"x": 0.1, "y": 0.2, "w": 0.3, "h": 0.4})

    bodies = [body for _pid, _ts, body in readout_bodies]
    assert bodies[0]["region_ref"] == {"source": "full_frame"}
    assert bodies[1]["region"] == "toolbar"
    assert bodies[2]["rect"] == "0.1,0.2,0.3,0.4"
    assert readout_bodies[0][:2] == ("P01", 2)
    assert all(body["tool"] == "color" for body in bodies)


def test_read_frame_checks_detector_parameters_first(project, readout_bodies):
    refusal = _refusal(
        "read_frame",
        participant="P01",
        timestamp=2,
        detector="color",
        parameters={"tolerence": 5},
    )
    assert refusal.fields == {"reason": "bad_args"}
    assert "parameters has no field 'tolerence'" in refusal.message
    assert readout_bodies == []


def test_read_frame_rejects_a_partial_rect(project, readout_bodies):
    refusal = _refusal(
        "read_frame",
        participant="P01",
        timestamp=2,
        detector="color",
        rect={"x": 0.1, "y": 0.2},
    )
    assert "arguments.rect needs 'w'" in refusal.message


def test_get_frame_zooms_into_a_rect(project, monkeypatch):
    seen = []

    def fake_jpeg(participant, ts, width, rect):
        seen.append((participant, ts, width, rect))
        return b"\xff\xd8crop"

    monkeypatch.setattr(screenspace_server, "frame_jpeg", fake_jpeg)
    rect = {"x": 0.5, "y": 0.25, "w": 0.4, "h": 0.5}

    result = _call("get_frame", participant="P01", timestamp=2, width=768, rect=rect)

    assert seen == [("P01", 2, 768, (0.5, 0.25, 0.4, 0.5))]
    # A crop never overwrites the whole frame's file.
    assert Path(result["path"]).name == "P01_2000_768_500-250-400-500.jpg"
    _call("get_frame", participant="P01", timestamp=2, width=768)
    assert seen[1][3] is None


def test_get_frame_refuses_a_rect_outside_the_frame(project, monkeypatch):
    monkeypatch.setattr(screenspace_server, "frame_jpeg", lambda *_a: b"x")
    past = _refusal(
        "get_frame",
        participant="P01",
        timestamp=2,
        rect={"x": 0.8, "y": 0, "w": 0.4, "h": 0.5},
    )
    assert past.message == "arguments.rect reaches past the frame"
    assert past.fields["reason"] == "bad_args"
    empty = _refusal(
        "get_frame",
        participant="P01",
        timestamp=2,
        rect={"x": 0, "y": 0, "w": 0, "h": 0.5},
    )
    assert empty.message == "arguments.rect needs a width and a height"


def test_get_frame_writes_a_jpeg_and_prunes_old_ones(project, monkeypatch):
    monkeypatch.setattr(screenspace_server, "frame_jpeg", lambda *_a: b"\xff\xd8jpeg")
    monkeypatch.setattr(agent_tools, "_FRAME_CACHE_FILES", 2)
    folder = start_settings.config_dir() / "agent_frames"
    folder.mkdir(parents=True)
    for name, stamp in (("oldest.jpg", 1000), ("older.jpg", 2000)):
        (folder / name).write_bytes(b"x")
        os.utime(folder / name, (stamp, stamp))

    result = _call("get_frame", participant="P 01/x", timestamp=1.5, width=640)

    assert result == {
        "path": str(folder / "P_01_x_1500_640.jpg"),
        "mime": "image/jpeg",
        "bytes": 6,
    }
    assert sorted(p.name for p in folder.iterdir()) == [
        "P_01_x_1500_640.jpg",
        "older.jpg",
    ]


# ---- find_evidence / search_transcript ----


def test_find_evidence_joins_every_lane(project):
    result = _call("find_evidence", participant="P01", start=9, end=16)

    assert [e["id"] for e in result["events"]] == ["ev_1"]
    assert [s["segment_id"] for s in result["transcript"]] == ["P01:1"]
    assert result["transcript"][0]["text"] == "the button is hidden"
    assert [(m["id"], m["start"], m["end"]) for m in result["marks"]] == [
        ("m1", 10, 14)
    ]
    # The baseline turns 09:12:10 into video second 10.
    assert result["observations"] == [
        {
            "row": 3,
            "category": "nav",
            "severity": "",
            "text": "cannot find save",
            "spans": [(10.0, 15.0)],
        }
    ]
    assert result["totals"] == {
        "events": 1,
        "transcript": 1,
        "marks": 1,
        "observations": 1,
    }
    assert result["redacted"] is False
    assert "lane_offsets" not in result
    json.dumps(result)


def test_find_evidence_keeps_a_point_event_at_the_window_start(project):
    def found(start, end):
        result = _call(
            "find_evidence", participant="P01", start=start, end=end, kinds=["events"]
        )
        return [event["id"] for event in result["events"]]

    # ev_1 sits at 11.0 with time_out == time_in.
    assert found(11, 12) == ["ev_1"]
    assert found(10, 11) == []
    assert found(11.01, 12) == []


def test_find_evidence_honours_kinds_and_limit(project):
    result = _call(
        "find_evidence",
        participant="P01",
        start=0,
        end=60,
        kinds=["transcript"],
        limit=2,
    )
    assert result["totals"] == {"transcript": 3}
    assert len(result["transcript"]) == 2
    assert "events" not in result


def test_find_evidence_applies_lane_offsets(project):
    manifest.save_manifest_section(
        "convergence", {"offsets": {"P01": {"transcript": 5, "sheet": -3}}}
    )

    result = _call("find_evidence", participant="P01", start=15, end=19)

    # The transcript lane plays 5 s late, so native 10–14 sits at video 15–19.
    assert [s["segment_id"] for s in result["transcript"]] == ["P01:1"]
    assert result["transcript"][0]["start"] == 10
    assert [m["id"] for m in result["marks"]] == ["m1"]
    assert result["events"] == []
    assert result["observations"] == []
    assert result["lane_offsets"] == {"transcript": 5.0, "sheet": -3.0}

    early = _call("find_evidence", participant="P01", start=7, end=9)
    # The sheet lane plays 3 s early: native 10–15 sits at video 7–12.
    assert [row["row"] for row in early["observations"]] == [3]
    assert [s["segment_id"] for s in early["transcript"]] == ["P01:0"]


def test_find_evidence_rejects_an_empty_window(project):
    refusal = _refusal("find_evidence", participant="P01", start=4, end=4)
    assert refusal.fields == {"reason": "bad_args"}


def test_transcript_tools_return_the_redacted_view(project):
    transcripts_server._manifest["redact_terms"] = ["acme"]
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    entry["redaction"] = {"enabled": True}

    evidence = _call("find_evidence", participant="P01", start=0, end=4)
    hits = _call("search_transcript", query="hired")
    hidden = _call("search_transcript", query="acme")

    assert evidence["redacted"] is True
    assert evidence["transcript"][0]["text"] == "[REDACTED_1] hired Bo"
    assert hits["redacted"] == {"P01": True}
    assert hits["results"][0]["text"] == "[REDACTED_1] hired Bo"
    assert hidden["total_count"] == 0
    # Word timings would carry the hidden name past the placeholder.
    assert "Acme" not in json.dumps([evidence, hits, hidden])


def test_search_transcript_adds_context_and_filters(project):
    result = _call("search_transcript", query="BUTTON", context=1)
    assert result["total_count"] == 1
    assert result["counts_by_participant"] == {"P01": 1}
    hit = result["results"][0]
    assert hit["segment_id"] == "P01:1"
    assert [row["segment_id"] for row in hit["before"]] == ["P01:0"]
    assert [row["segment_id"] for row in hit["after"]] == ["P01:2"]
    assert (
        _call("search_transcript", query="button", participant="P02")["results"] == []
    )
    with pytest.raises(ApiError) as blank:
        _call("search_transcript", query="   ")
    assert blank.value.fields == {"reason": "bad_args"}


# ---- HTTP ----


@pytest.fixture(scope="module")
def agent_app():
    app = Flask(__name__)
    app.register_blueprint(agent_server.agent_bp, url_prefix="/agent")
    app.register_error_handler(HTTPException, agent_server.http_error)
    return app


@pytest.fixture
def http(agent_app, project, monkeypatch):
    """A client with agent access on, and the header that carries the token."""
    monkeypatch.setattr(config, "AGENT_ACCESS_ENABLED", True)
    monkeypatch.setattr(agent_server, "_token", "")
    monkeypatch.setattr(agent_server, "_port", 0)
    token = agent_server.sync_access()
    return agent_app.test_client(), {"Authorization": f"Bearer {token}"}


def test_routes_refuse_while_access_is_off(agent_app, monkeypatch):
    monkeypatch.setattr(config, "AGENT_ACCESS_ENABLED", False)
    monkeypatch.setattr(agent_server, "_token", "leftover")
    resp = agent_app.test_client().get(
        "/agent/api/tools", headers={"Authorization": "Bearer leftover"}
    )
    assert resp.status_code == 403
    assert resp.get_json()["reason"] == "agent_access_off"


@pytest.mark.parametrize("header", [{}, {"Authorization": "Bearer wrong"}])
def test_routes_need_the_token(http, header):
    client, _auth = http
    for resp in (
        client.get("/agent/api/tools", headers=header),
        client.post("/agent/api/call/get_project", json={}, headers=header),
        client.get("/agent/api/activity", headers=header),
    ):
        assert resp.status_code == 401
        assert resp.get_json() == {
            "ok": False,
            "error": "Missing or wrong agent token.",
            "reason": "unauthorized",
        }


def test_tools_route_serves_the_catalog(http):
    client, auth = http
    body = client.get("/agent/api/tools", headers=auth).get_json()
    assert body["ok"] is True
    assert body["tools"] == agent_tools.list_tools()
    core = client.get("/agent/api/tools?tier=core", headers=auth).get_json()
    assert core["tools"] == agent_tools.list_tools("core")


def test_call_route_runs_a_tool_and_credits_the_actor(http):
    client, auth = http
    resp = client.post(
        "/agent/api/call/search_transcript",
        json={"query": "button"},
        headers={**auth, "X-Clipgen-Actor": "Claude Code!"},
    )
    assert resp.status_code == 200
    assert resp.get_json()["result"]["total_count"] == 1

    activity = client.get("/agent/api/activity", headers=auth).get_json()["activity"]
    assert [entry["actor"] for entry in activity] == ["agent:claude-code"]
    later = client.get("/agent/api/activity?since=1", headers=auth).get_json()
    assert later["activity"] == []


def test_call_route_reports_tool_errors_as_json(http):
    client, auth = http
    bad = client.post("/agent/api/call/find_evidence", json={"start": 1}, headers=auth)
    assert bad.status_code == 400
    assert bad.get_json()["reason"] == "bad_args"
    unknown = client.post("/agent/api/call/nope", json={}, headers=auth)
    assert unknown.status_code == 404
    assert unknown.get_json()["reason"] == "unknown_tool"
    # No body at all means no arguments.
    empty = client.post("/agent/api/call/get_project", headers=auth)
    assert empty.get_json()["ok"] is True


def test_http_errors_are_json_under_the_prefix_only(http):
    client, auth = http
    missing = client.get("/agent/api/nothing", headers=auth)
    assert missing.status_code == 404
    assert missing.get_json()["reason"] == "http_error"
    wrong_method = client.get("/agent/api/call/get_project", headers=auth)
    assert wrong_method.status_code == 405
    assert wrong_method.get_json()["ok"] is False
    elsewhere = client.get("/studio/nothing")
    assert elsewhere.status_code == 404
    assert elsewhere.get_json(silent=True) is None


# ---- Write tools ----


class _FakeWorker:
    """Hands out queued-then-completed task copies, like the real worker."""

    def __init__(self, task, reads_until_done=0):
        self.task = task
        self.reads_until_done = reads_until_done
        self.cancelled = []
        self.is_paused = False

    def get_task(self, task_id):
        if task_id != self.task["id"]:
            return None
        if self.reads_until_done > 0:
            self.reads_until_done -= 1
            return {**self.task, "status": "running", "progress": 0.4}
        return dict(self.task)

    def cancel(self, task_id):
        self.cancelled.append(task_id)
        return self.task["status"] != "completed"


@pytest.fixture
def scan(project, monkeypatch):
    """A finished scan by agent:test that produced ev_1 and ev_2."""
    task = {
        "id": "ss_a",
        "type": "color",
        "participant": "P01",
        "region": "toolbar",
        "status": "completed",
        "progress": 1.0,
        "created_by": "agent:test",
    }
    worker = _FakeWorker(task)
    monkeypatch.setattr(screenspace_server, "_worker", worker)
    monkeypatch.setattr(screenspace_server, "_persist_manifest", lambda: None)
    monkeypatch.setattr(screenspace_server, "_do_persist", lambda **_k: None)
    monkeypatch.setattr(screenspace_server, "_schedule_persist", lambda: None)
    monkeypatch.setattr(screenspace_server, "_notify_sse_clients", lambda _e: None)
    monkeypatch.setattr(agent_tools.time, "sleep", lambda _s: None)
    return worker


def _last_activity():
    return agent_tools.recent_activity()[-1]


def test_start_scan_queues_a_tagged_task(project, monkeypatch):
    seen = []

    def fake_enqueue(body, created_by):
        seen.append((body, created_by))
        return {
            "id": "ss_new",
            "status": "queued",
            "name": "Color",
            "participant": "P01",
        }

    monkeypatch.setattr(screenspace_server, "enqueue_task", fake_enqueue)
    target = {"h": 10, "s": 20, "v": 30}

    result = _call(
        "start_scan",
        participant="P01",
        detector="color",
        region="toolbar",
        parameters={"target_color": target},
    )
    _call(
        "start_scan",
        participant="P01",
        detector="color",
        parameters={"target_color": target},
    )

    assert result == {"task_id": "ss_new", "status": "queued", "name": "Color"}
    assert seen[0] == (
        {
            "type": "color",
            "participant": "P01",
            "parameters": {"target_color": target},
            "region": "toolbar",
        },
        "agent:test",
    )
    assert seen[1][0]["region_ref"] == {"source": "full_frame"}
    assert _last_activity()["writes"] == [
        {"kind": "task", "id": "ss_new", "participant": "P01"}
    ]


def test_start_scan_needs_what_the_detector_requires(project, monkeypatch):
    monkeypatch.setattr(
        screenspace_server,
        "enqueue_task",
        lambda *_a: pytest.fail("a bad scan must not be queued"),
    )
    missing = _refusal("start_scan", participant="P01", detector="color")
    assert "parameters needs 'target_color'" in missing.message
    assert _refusal("start_scan", participant="P01", detector="multitool").fields == {
        "reason": "bad_args"
    }
    slow = _refusal(
        "start_scan",
        participant="P01",
        detector="timelapse",
        parameters={"speedup_factor": 0.001},
    )
    assert "speedup_factor must be at least 1" in slow.message
    assert "writes" not in _last_activity()


def test_get_scan_waits_for_the_end_and_lists_events(scan):
    scan.reads_until_done = 3

    waiting = _call("get_scan", task_id="ss_a")
    done = _call("get_scan", task_id="ss_a", wait_seconds=5, limit=1)

    assert waiting == {
        "task_id": "ss_a",
        "status": "running",
        "progress": 0.4,
        "detector": "color",
        "participant": "P01",
        "region": "toolbar",
    }
    assert done["status"] == "completed"
    # ev_1, ev_2 and the excluded ev_4 came from this scan; ev_3 is P02's.
    assert done["events_total"] == 4
    assert [event["id"] for event in done["events"]] == ["ev_1"]
    json.dumps(done)
    assert _refusal("get_scan", task_id="nope").fields == {"reason": "not_found"}


def test_get_scan_reports_a_failure(scan):
    scan.task.update(status="failed", error="ffmpeg exited 1")
    result = _call("get_scan", task_id="ss_a")
    assert result["error"] == "ffmpeg exited 1"
    assert "events" not in result


def test_cancel_scan_only_stops_its_own(scan):
    scan.task["status"] = "running"
    assert _call("cancel_scan", task_id="ss_a") == {"task_id": "ss_a"}
    assert scan.cancelled == ["ss_a"]

    scan.task["created_by"] = "agent:other"
    assert _refusal("cancel_scan", task_id="ss_a").fields == {"reason": "not_owner"}
    del scan.task["created_by"]
    assert _refusal("cancel_scan", task_id="ss_a").code == 403
    assert scan.cancelled == ["ss_a"]

    scan.task.update(status="completed", created_by="agent:test")
    assert _refusal("cancel_scan", task_id="ss_a").fields == {"reason": "already_ended"}


def _excluded():
    return {e["id"] for e in screenspace_server._manifest["events"] if e["excluded"]}


def test_a_scan_held_by_a_paused_queue_reads_as_paused(scan):
    # Pausing leaves waiting tasks "queued"; the loop would wait on them.
    scan.task["status"] = "queued"
    scan.is_paused = True
    held = _call("get_scan", task_id="ss_a")
    assert held["status"] == "paused"
    assert "queue is paused" in held["hint"]


def test_exclude_events_hides_and_restores(scan):
    hidden = _call("exclude_events", event_ids=["ev_1", "ev_1", "nope"])
    assert hidden == {"updated": 1}
    assert _last_activity()["writes"] == [{"kind": "event", "id": "ev_1"}]
    assert _call("find_evidence", participant="P01", start=9, end=16)["events"] == []
    _call("exclude_events", event_ids=["ev_1"], excluded=False)
    found = _call("find_evidence", participant="P01", start=9, end=16)["events"]
    assert [event["id"] for event in found] == ["ev_1"]


def test_exclude_events_by_scan_participant_and_time(scan):
    # P01 has ev_1 (11s), ev_2 (30s), person-excluded ev_4 (12s); P02 has ev_3.
    assert _call("exclude_events", task_id="ss_a", start=20) == {"updated": 1}
    assert _excluded() == {"ev_2", "ev_4"}
    # The person's exclusion stays; the agent restores only what it may.
    restored = _call("exclude_events", participant="P01", excluded=False)
    assert restored["updated"] == 2 and "hint" in restored
    assert _excluded() == {"ev_4"}
    # A point event at the window's start belongs; one at its end does not.
    _call("exclude_events", participant="P01", start=11, end=30)
    assert _excluded() == {"ev_1", "ev_4"}
    assert _last_activity()["writes"] == [{"kind": "event", "id": "ev_1"}]
    _call("exclude_events", task_id="ss_a", event_ids=["ev_3", "nope"])
    assert _excluded() == {"ev_1", "ev_3", "ev_4"}


def test_exclude_events_records_the_agent_and_keeps_others_off(scan):
    _call("exclude_events", event_ids=["ev_1"])
    event = next(e for e in screenspace_server._manifest["events"] if e["id"] == "ev_1")
    assert event["excluded_by"] == "agent:test"
    other = agent_tools.call_tool(
        "exclude_events", {"event_ids": ["ev_1"], "excluded": False}, "agent:other"
    )
    assert other["updated"] == 0 and "ev_1" in _excluded()
    # A person may always change it, and then owns the choice.
    screenspace_server.set_events_excluded({"ev_1"}, False)
    assert "excluded_by" not in event and "ev_1" not in _excluded()


def test_exclude_events_says_when_nothing_matched(scan):
    invented = _call("exclude_events", event_ids=["P01#30"])
    assert invented["updated"] == 0
    assert invented["hint"].startswith("No event matched.")
    assert "hint" not in _call("exclude_events", event_ids=["ev_1"])


def test_exclude_events_needs_a_selector(scan):
    everything = _refusal("exclude_events", start=0, end=100)
    assert everything.fields == {"reason": "bad_args"}
    backwards = _refusal("exclude_events", task_id="ss_a", start=20, end=10)
    assert "end must be greater" in backwards.message
    assert _excluded() == {"ev_4"}


def test_list_findings_reads_the_investigate_tab(project, monkeypatch):
    monkeypatch.setattr(agent_loop, "_live", {})
    first = agent_loop.save_finding("Why?", "Because.", None, "agent:scout")
    second = agent_loop.save_finding("Where?", "There.", None, "agent:local")
    live = {
        "id": "inv_live",
        "created_at": "now",
        "turns": [
            {
                "question": "Still?",
                "status": "running",
                "steps": [{"tool": "get_project"}, {"tool": "start_scan"}],
            }
        ],
    }
    monkeypatch.setattr(agent_loop, "_live", {"record": live})

    page = _call("list_findings", limit=2)

    assert (page["total"], page["running"], page["next_offset"]) == (3, "inv_live", 2)
    assert [item["id"] for item in page["items"]] == ["inv_live", second["id"]]
    assert page["items"][0]["turns"] == [
        {"question": "Still?", "status": "running", "steps": 2}
    ]
    turn = page["items"][1]["turns"][0]
    assert (turn["answer"], turn["created_by"], turn["steps"]) == (
        "There.",
        "agent:local",
        0,
    )
    rest = _call("list_findings", offset=2)
    assert [item["id"] for item in rest["items"]] == [first["id"]]
    assert "next_offset" not in rest
    json.dumps(page)


def test_list_findings_hides_known_names(project, monkeypatch):
    monkeypatch.setattr(agent_loop, "_live", {})
    transcripts_server._manifest["redact_terms"] = ["acme"]
    agent_loop.save_finding("Who hired Bo?", "acme hired Bo.", None, "agent:scout")
    turn = _call("list_findings")["items"][0]["turns"][0]
    assert turn["answer"] == "[REDACTED_1] hired Bo."


def test_save_region_stores_frame_fractions(scan, monkeypatch):
    monkeypatch.setattr(
        screenspace_server, "_participant_video_paths", lambda _pid: ["/x/P01.mp4"]
    )
    monkeypatch.setattr(
        agent_tools, "_video_props", lambda _p, _m: {"width": 320, "height": 240}
    )
    rect = {"x": 0.25, "y": 0.5, "w": 0.5, "h": 0.25}

    result = _call(
        "save_region", name=" bar ", participant="P01", rect=rect, description="top bar"
    )

    assert result == {"name": "bar", "region": rect}
    stored = screenspace_server._manifest["regions"]["bar"]
    assert stored["created_by"] == "agent:test"
    assert (stored["source_width"], stored["source_height"]) == (320, 240)
    assert stored["description"] == "top bar"
    assert _last_activity()["writes"] == [{"kind": "region", "id": "bar"}]
    assert _call("get_project")["regions"]["bar"]["created_by"] == "agent:test"

    # "toolbar" is the researcher's region.
    taken = _refusal("save_region", name="toolbar", participant="P01", rect=rect)
    assert taken.fields == {"reason": "not_owner"}
    assert taken.code == 409


@pytest.mark.parametrize(
    ("rect", "fragment"),
    [
        ({"x": 0.1, "y": 0.1, "w": 0, "h": 0.2}, "needs a width and a height"),
        ({"x": 0.8, "y": 0.1, "w": 0.3, "h": 0.2}, "reaches past the frame"),
    ],
)
def test_save_region_rejects_a_bad_rect(scan, rect, fragment):
    refusal = _refusal("save_region", name="bar", participant="P01", rect=rect)
    assert fragment in refusal.message
    assert refusal.fields == {"reason": "bad_args"}


def test_add_marks_tags_new_marks_and_skips_taken_lines(project, monkeypatch):
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)

    result = _call(
        "add_marks",
        segment_ids=["P01:1", "P01:2", "P01:2"],
        category="quote",
        label="hunting",
    )

    # m1 on P01:1 is the researcher's; only P01:2 is new.
    assert [m["segment_id"] for m in result["marked"]] == ["P01:2"]
    assert result["skipped"] == ["P01:1"]
    marks = {m["segment_id"]: m for m in transcripts_server._manifest["marks"]}
    assert marks["P01:1"] == {
        "id": "m1",
        "segment_id": "P01:1",
        "category": "confusion",
    }
    assert marks["P01:2"]["created_by"] == "agent:test"
    assert (marks["P01:2"]["category"], marks["P01:2"]["label"]) == ("quote", "hunting")
    assert _last_activity()["writes"] == [
        {"kind": "mark", "id": marks["P01:2"]["id"], "participant": "P01"}
    ]
    json.dumps(result)


def test_a_person_edit_takes_an_agent_mark(project, monkeypatch):
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    _call("add_marks", segment_ids=["P01:2"], category="quote")
    mark = next(
        m for m in transcripts_server._manifest["marks"] if m["segment_id"] == "P01:2"
    )
    app = Flask(__name__)
    app.register_blueprint(transcripts_server.transcripts_bp, url_prefix="/transcripts")
    reply = app.test_client().put(
        f"/transcripts/api/marks/{mark['id']}", json={"label": "theirs now"}
    )
    assert reply.status_code == 200
    assert "created_by" not in mark
    again = _call("add_marks", segment_ids=["P01:2"], category="quote", label="mine")
    assert again["skipped"] == ["P01:2"]
    assert mark["label"] == "theirs now"


def test_add_marks_refuses_unknown_lines_and_categories(project):
    unknown = _refusal("add_marks", segment_ids=["P01:1", "P01:9", "P07:0"])
    assert "P01:9, P07:0" in unknown.message
    assert unknown.fields == {"reason": "bad_args"}
    category = _refusal("add_marks", segment_ids=["P01:2"], category="nope")
    assert "pain_point" in category.message
    assert len(transcripts_server._manifest["marks"]) == 1


def test_get_project_lists_mark_categories(project):
    categories = _call("get_project")["mark_categories"]
    assert categories["pain_point"] == "Pain Point"
    assert set(categories) == set(config.MARK_CATEGORIES)


def test_make_clips_maps_spans_to_intake_items(project, monkeypatch, tmp_path):
    seen = []

    def fake_cut(items, output_format, created_by):
        seen.append((items, output_format, created_by))
        made = {
            "_ok": True,
            "id": "intake_1",
            "type": "gif",
            "file": "clip one.mp4",
            "participant": "P01",
            "start": 1,
            "end": 5,
        }
        return [made, {"_ok": False, "_error": "No video for P09"}]

    monkeypatch.setattr(server, "cut_intake_items", fake_cut)

    result = _call(
        "make_clips",
        format="gif",
        clips=[
            {
                "participant": "P01",
                "start": 1,
                "end": 5,
                "label": " export hunt ",
                "event_ids": ["ev_1"],
            },
            {"participant": "P09", "start": 2, "end": 3, "mark_ids": ["m1"]},
        ],
    )

    items, output_format, created_by = seen[0]
    assert (output_format, created_by) == ("gif", "agent:test")
    assert items[0] == {
        "participant": "P01",
        "start": 1,
        "end": 5,
        "event_type": "export hunt",
        "label": "export hunt",
        "event_ids": ["ev_1"],
        "mark_ids": [],
        "source": "screenspace",
    }
    # Marked lines make it a transcript clip, which carries their text.
    assert (items[1]["source"], items[1]["mark_ids"]) == ("transcript", ["m1"])
    assert result == {
        "clips": [
            {
                "id": "intake_1",
                "type": "gif",
                "path": str(tmp_path / "clip one.mp4"),
                "participant": "P01",
                "start": 1,
                "end": 5,
            }
        ],
        "failed": [{"index": 1, "error": "No video for P09"}],
    }
    assert _last_activity()["writes"] == [
        {"kind": "clip", "id": "intake_1", "participant": "P01"}
    ]
    json.dumps(result)


def test_make_reel_joins_spans_into_one_reel(project, monkeypatch, tmp_path):
    seen = []

    def fake_reel(segments, titlecards_enabled, created_by):
        seen.append((segments, titlecards_enabled, created_by))
        return {"id": "reel_intake_1", "file": "study intake reel.mp4"}

    monkeypatch.setattr(server, "make_segment_reel", fake_reel)

    result = _call(
        "make_reel",
        segments=[
            {"participant": "P01", "start": 1, "end": 5, "label": " hunt "},
            {"participant": "P01", "start": 8, "end": 9},
        ],
        titlecards=False,
    )

    segments, cards, created_by = seen[0]
    assert (cards, created_by) == (False, "agent:test")
    assert segments == [
        {"participant": "P01", "start": 1, "end": 5, "desc": "hunt"},
        {"participant": "P01", "start": 8, "end": 9, "desc": ""},
    ]
    assert result == {
        "id": "reel_intake_1",
        "path": str(tmp_path / "study intake reel.mp4"),
        "segments": 2,
    }
    assert _last_activity()["writes"] == [{"kind": "reel", "id": "reel_intake_1"}]
    backwards = _refusal(
        "make_reel", segments=[{"participant": "P01", "start": 5, "end": 5}]
    )
    assert "segments[0].end must be greater than start" in backwards.message
    assert len(seen) == 1


def test_make_segment_reel_holds_the_reel_slot(monkeypatch):
    monkeypatch.setattr(
        server, "build_segment_reel", lambda *_a: pytest.fail("no build while busy")
    )
    token = server._try_claim_busy("reel")
    try:
        with pytest.raises(ApiError) as busy:
            server.make_segment_reel([{"participant": "P01", "start": 0, "end": 1}])
        assert busy.value.code == 409
    finally:
        server._release_busy("reel", token)

    def failing_build(segments, emit_event, cards, duration, created_by):
        emit_event({"ok": False, "error": "Reel aborted", "failedSegments": ["s1"]})

    monkeypatch.setattr(server, "build_segment_reel", failing_build)
    with pytest.raises(ApiError) as failed:
        server.make_segment_reel([{"participant": "P01", "start": 0, "end": 1}])
    assert (failed.value.message, failed.value.fields) == (
        "Reel aborted",
        {"failed_segments": ["s1"]},
    )
    # The slot is free again after a failure.
    assert server._try_claim_busy("reel") is not None
    server._release_busy("reel")


def test_make_clips_rejects_bad_requests(project, monkeypatch):
    monkeypatch.setattr(
        server, "cut_intake_items", lambda *_a: pytest.fail("nothing may be cut")
    )
    span = {"participant": "P01", "start": 1, "end": 5}
    backwards = _refusal("make_clips", clips=[{**span, "end": 1}])
    assert "clips[0].end must be greater than start" in backwards.message
    assert "at most 20" in _refusal("make_clips", clips=[span] * 21).message
    assert (
        "must be one of" in _refusal("make_clips", clips=[span], format="mov").message
    )


# ---- Transcript reads and the strict redaction view ----


def _detected(text, name):
    """A segment's stored detection of *name*, as a redaction pass writes it."""
    import redact

    at = text.index(name)
    span = {"label": "GIVEN_NAME", "start": at, "end": at + len(name), "score": 0.9}
    return {"pii": [{**span, "text": name}], "pii_crc": redact.text_crc(text)}


_WINDOW = {"participant": "P01", "start": 0, "end": 60}
_TEXT_READS = [
    ("get_transcript", {"participant": "P01"}),
    ("find_evidence", _WINDOW),
    ("find_evidence", {**_WINDOW, "kinds": ["marks"]}),
    ("search_transcript", {"query": "button", "participant": "P01"}),
    ("get_analysis", {"participant": "P01"}),
]


@pytest.mark.parametrize(("tool", "args"), [*_TEXT_READS, ("get_project", {})])
def test_the_loops_view_shows_only_what_the_handler_returned(analyses, tool, args):
    transcripts_server._manifest["redact_terms"] = ["acme", "hidden"]
    analyses["summary"] = _SUMMARY
    analyses["friction"] = {
        "moments": [{"segment_ids": ["P01:1"], "rationale": "Hidden button"}]
    }
    result = _call(tool, **args)
    text = agent_view.render(tool, args, result, 3000)
    assert "acme" not in text.lower() and "hidden" not in text.lower()
    # A quoted placeholder came from the handler, never from the view.
    said = json.dumps(result)
    assert all(found in said for found in re.findall(r"\[REDACTED_\d+\]", text))
    if tool != "get_project":
        assert "[REDACTED_" in text


def _set_state(state, monkeypatch):
    """Put P01's transcript in *state*: checked, unchecked, terms or redacting."""
    if state == "checked":
        return
    _unscreen()
    if state == "terms":
        transcripts_server._manifest["redact_terms"] = ["acme"]
    if state == "redacting":
        monkeypatch.setattr(
            transcripts_server,
            "_active_tasks",
            lambda kind, pid=None: (
                [{"participant": "P01", "status": "running"}]
                if kind == "redact"
                else []
            ),
        )


def _read_as(agent, tool, args):
    """``(reason, message)`` of a refusal, or ``(None, result)``, as *agent* reads."""
    if agent == "local":
        result = agent_loop._run_tool(tool, args, agent_tools.call_tool, [], {}, [])
        if isinstance(result, dict) and set(result) == {"error"}:
            return "refused", result["error"]
        return None, result
    try:
        return None, _call(tool, **args)
    except ApiError as exc:
        return exc.fields.get("reason"), exc.message


@pytest.mark.parametrize("agent", ["external", "local"])
@pytest.mark.parametrize("state", ["checked", "unchecked", "terms", "redacting"])
@pytest.mark.parametrize("required", [True, False])
@pytest.mark.parametrize(("tool", "args"), _TEXT_READS)
def test_the_setting_alone_decides_who_reads_what(
    project, monkeypatch, agent, state, required, tool, args
):
    monkeypatch.setattr(config, "REQUIRE_REDACTION_FOR_AGENTS", required)
    _set_state(state, monkeypatch)

    reason, answer = _read_as(agent, tool, args)

    if not required or state == "checked":
        assert reason is None, answer
        return
    want = "redacting" if state == "redacting" else "unredacted"
    if agent == "external":
        assert reason == want
    else:
        assert reason == "refused"
    # The agent is told who decides, never offered a way past.
    hint = "try again" if want == "redacting" else "Ask the researcher"
    assert hint in answer
    assert "allow_unredacted" not in answer


@pytest.mark.parametrize("agent", ["external", "local"])
@pytest.mark.parametrize("required", [True, False])
def test_a_study_wide_search_follows_the_setting(project, monkeypatch, agent, required):
    monkeypatch.setattr(config, "REQUIRE_REDACTION_FOR_AGENTS", required)
    _unscreen()
    reason, wide = _read_as(agent, "search_transcript", {"query": "button"})
    assert reason is None
    if required:
        assert (wide["results"], wide["unchecked"]) == ([], ["P01"])
    else:
        assert ("unchecked" not in wide, wide["total_count"]) == (True, 1)


@pytest.mark.parametrize("query", ["button", "zebra"])
def test_a_study_wide_search_says_what_it_left_out(project, query):
    _unscreen()
    wide = _call("search_transcript", query=query)
    # Named with or without a hit: a hit would tell what the text says.
    assert (wide["unchecked"], wide["total_count"]) == (["P01"], 0)
    assert "Redact has not checked P01" in wide["hint"]
    # P02 has no transcript; that hint stays.
    assert "start_transcription" in wide["hint"]


def test_events_need_no_transcript_check(project):
    _unscreen()
    events = _call("find_evidence", **_WINDOW, kinds=["events"])
    assert [e["id"] for e in events["events"]] == ["ev_1", "ev_2"]


@pytest.mark.parametrize(("tool", "args"), _TEXT_READS)
def test_no_agent_can_pass_allow_unredacted(project, monkeypatch, tool, args):
    _unscreen()
    refusal = _refusal(tool, **args, allow_unredacted=True)
    assert refusal.fields == {"reason": "bad_args"}
    assert "allow_unredacted" in refusal.message
    assert all(
        "allow_unredacted" not in t["params"]["properties"]
        for t in agent_tools.list_tools()
    )


def test_the_refusal_names_why_redact_cannot_run(project, monkeypatch):
    _unscreen()
    monkeypatch.setattr(transcripts_server, "_redact_model_ready", lambda: False)
    missing = _refusal("get_transcript", participant="P01")
    assert "Redact model is not downloaded" in missing.message
    monkeypatch.setattr(config, "AI_ENABLED", False)
    off = _refusal("get_transcript", participant="P01")
    assert "AI is off" in off.message


@pytest.mark.parametrize(
    ("required", "state", "readable"),
    [
        (True, "checked", True),
        (True, "unchecked", False),
        (True, "terms", False),
        (True, "redacting", False),
        (False, "unchecked", True),
    ],
)
def test_get_project_says_when_a_transcript_is_readable(
    project, monkeypatch, required, state, readable
):
    monkeypatch.setattr(config, "REQUIRE_REDACTION_FOR_AGENTS", required)
    _set_state(state, monkeypatch)
    (p01, _p02) = _call("get_project")["participants"]
    assert p01["transcript"]["readable"] is readable
    assert p01["transcript"]["redacting"] is (state == "redacting")


def test_get_transcript_sends_unchecked_text_when_not_required(project, monkeypatch):
    monkeypatch.setattr(config, "REQUIRE_REDACTION_FOR_AGENTS", False)
    _unscreen()
    refusal = _refusal("get_transcript", participant="P09")
    assert refusal.fields == {"reason": "not_found"}

    agreed = _call("get_transcript", participant="P01")
    assert (agreed["total"], agreed["redacted"], agreed["screened"]) == (
        3,
        False,
        False,
    )
    assert agreed["segments"][0] == {
        "segment_id": "P01:0",
        "start": 0,
        "end": 4,
        "text": "Acme hired Bo",
        "speaker_name": "",
    }


def test_get_transcript_pages_and_windows(project):
    transcripts_server._manifest["redact_terms"] = ["acme"]

    first = _call("get_transcript", participant="P01", limit=2)
    rest = _call(
        "get_transcript", participant="P01", limit=2, offset=first["next_offset"]
    )
    late = _call("get_transcript", participant="P01", start=12, end=30)

    assert [s["segment_id"] for s in first["segments"]] == ["P01:0", "P01:1"]
    assert (first["total"], first["next_offset"]) == (3, 2)
    assert [s["segment_id"] for s in rest["segments"]] == ["P01:2"]
    assert "next_offset" not in rest
    assert [s["segment_id"] for s in late["segments"]] == ["P01:1", "P01:2"]
    # A study term hides the word.
    assert (first["screened"], first["redacted"]) == (True, True)
    assert first["segments"][0]["text"] == "[REDACTED_1] hired Bo"
    json.dumps(first)


def test_agents_get_placeholders_even_where_the_researcher_sees_names(project):
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    entry["redaction"] = {"enabled": False}
    segment = entry["segments"][1]
    segment["text"] = "Anna says the button is hidden"
    segment.update(_detected(segment["text"], "Anna"))
    entry["summary"] = "Anna could not find the button."
    hidden = "[GIVEN_NAME_1] says the button is hidden"

    # The page still shows the name: the participant's switch is off.
    (shown,) = transcripts_server.segments_between("P01", 9, 15)
    assert shown["text"] == "Anna says the button is hidden"

    transcript = _call("get_transcript", participant="P01")
    evidence = _call("find_evidence", participant="P01", start=9, end=15)
    search = _call("search_transcript", query="button")
    analysis = _call("get_analysis", participant="P01")

    assert transcript["redacted"] is True
    assert transcript["segments"][1]["text"] == hidden
    assert evidence["transcript"][0]["text"] == hidden
    assert evidence["marks"][0]["text"] == hidden
    assert search["results"][0]["text"] == hidden
    assert _call("search_transcript", query="anna")["total_count"] == 0
    assert analysis["summary"] == "[GIVEN_NAME_1] could not find the button."
    assert "Anna" not in json.dumps([transcript, evidence, search, analysis])


def test_known_names_stay_hidden_in_speaker_names_and_mark_labels(project):
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    segment = entry["segments"][1]
    segment["text"] = "Anna says the button is hidden"
    segment.update(_detected(segment["text"], "Anna"), speaker="1")
    entry["segments"][2]["speaker"] = "2"
    # The researcher renamed one speaker to the participant's real name.
    entry["speakers"] = {"enabled": True, "labels": {"1": "Anna", "2": "Moderator"}}
    transcripts_server._manifest["marks"][0]["label"] = "Anna cannot find it"

    transcript = _call("get_transcript", participant="P01")
    evidence = _call("find_evidence", participant="P01", start=9, end=30)
    search = _call("search_transcript", query="button", context=1)

    names = [line["speaker_name"] for line in transcript["segments"]]
    assert names == ["", "[GIVEN_NAME_1]", "Moderator"]
    assert [line["speaker_name"] for line in evidence["transcript"]] == names[1:]
    assert evidence["marks"][0]["label"] == "[GIVEN_NAME_1] cannot find it"
    assert search["results"][0]["speaker_name"] == "[GIVEN_NAME_1]"
    assert "Anna" not in json.dumps([transcript, evidence, search])

    # The researcher's own page still shows the names they typed.
    page = transcripts_server.segments_between("P01", 9, 15)
    assert page[0]["speaker_name"] == "Anna"


# ---- Analyses an agent writes ----


@pytest.fixture
def analyses(project, monkeypatch):
    """The project with manifest writes stubbed; returns P01's transcript entry."""
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    return transcripts_server._manifest["source_transcripts"]["P01"]


_SUMMARY = "They hunted for the button. It was hidden.\n- Found it late"


def test_save_summary_stores_text_and_numbers_its_claims(analyses):
    result = _call(
        "save_analysis",
        participant="P01",
        kind="summary",
        text=f"  {_SUMMARY}  ",
        model="fable-5",
    )

    assert result == {
        "participant": "P01",
        "kind": "summary",
        "claims": ["They hunted for the button.", "It was hidden.", "Found it late"],
    }
    assert analyses["summary"] == _SUMMARY
    made = analyses["agent_analyses"]["summary"]
    assert (made["created_by"], made["model"]) == ("agent:test", "fable-5")
    assert _last_activity()["writes"] == [
        {"kind": "analysis", "id": "summary", "participant": "P01"}
    ]
    assert _call("get_project")["participants"][0]["transcript"]["analyses"] == {
        "summary": "agent:test"
    }


def test_save_citations_points_claims_at_lines(analyses):
    _call("save_analysis", participant="P01", kind="summary", text=_SUMMARY)

    _call(
        "save_analysis",
        participant="P01",
        kind="citations",
        citations=[
            {"claim": 1, "segment_ids": ["P01:2", "P01:1", "P01:1"]},
            {"claim": 3, "segment_ids": ["P01:2"]},
        ],
    )

    assert analyses["citations"] == [
        {
            "sentence": "They hunted for the button.",
            "refs": [
                {"start": 10, "end": 14, "segment_index": 1},
                {"start": 20, "end": 24, "segment_index": 2},
            ],
        },
        {"sentence": "It was hidden.", "refs": []},
        {
            "sentence": "Found it late",
            "refs": [{"start": 20, "end": 24, "segment_index": 2}],
        },
    ]
    read = _call("get_analysis", participant="P01")
    assert read["made_by"] == {"summary": "agent:test", "citations": "agent:test"}
    assert read["claims"][2] == "Found it late"
    assert read["citations"] == [
        {"claim": 1, "segment_ids": ["P01:1", "P01:2"], "starts": [10, 20]},
        {"claim": 3, "segment_ids": ["P01:2"], "starts": [20]},
    ]
    json.dumps(read)


def test_save_friction_and_report_take_the_apps_shapes(analyses, monkeypatch):
    import thinking_agents

    monkeypatch.setattr(
        thinking_agents, "report_source_lines", lambda _pid: (["a", "b"], ["m"])
    )
    _call("save_analysis", participant="P01", kind="summary", text=_SUMMARY)

    _call(
        "save_analysis",
        participant="P01",
        kind="friction",
        model="fable-5",
        moments=[
            {
                "segment_ids": ["P01:1"],
                "category": "confusion",
                "rationale": "Cannot see the button.",
                "score": 0.75,
            }
        ],
    )
    _call("save_analysis", participant="P01", kind="report", text="## P01\nStruggled.")

    friction = analyses["friction"]
    assert friction["moments"] == [
        {
            "segment_ids": ["P01:1"],
            "category": "confusion",
            "rationale": "Cannot see the button.",
            "score": 0.75,
        }
    ]
    assert (friction["model"], friction["llm_ok"], friction["stale"]) == (
        "fable-5",
        True,
        False,
    )
    # The phrase scores stay the app's own, one per line.
    assert len(friction["segments"]) == 3
    assert "stats" in friction
    report = analyses["report"]
    assert report["text"] == "## P01\nStruggled."
    # No model named: the agent's own name stands in.
    assert report["model"] == "agent:test"
    assert report["sources"] == {"observations": 2, "bookmarks": 1}
    read = _call("get_analysis", participant="P01")
    assert read["friction"]["moments"][0]["category"] == "confusion"
    # The moment's line gives it seconds.
    assert (
        read["friction"]["moments"][0]["start"],
        read["friction"]["moments"][0]["end"],
    ) == (
        analyses["segments"][1]["start"],
        analyses["segments"][1]["end"],
    )
    assert read["report"] == "## P01\nStruggled."
    # kind narrows the read to one analysis.
    only = _call("get_analysis", participant="P01", kind="friction")
    assert only["made_by"] == {"friction": "agent:test"}
    assert "friction" in only and not {"summary", "claims", "report"} & set(only)
    summary = _call("get_analysis", participant="P01", kind="summary")
    assert {"summary", "claims"} <= set(summary) and "friction" not in summary
    assert _refusal("get_analysis", participant="P01", kind="x").code == 400


@pytest.mark.parametrize(
    ("args", "fragment"),
    [
        ({"kind": "summary"}, "needs text"),
        ({"kind": "summary", "text": "x" * 20001}, "over 20000"),
        ({"kind": "citations"}, "at least one claim"),
        (
            {
                "kind": "citations",
                "citations": [{"claim": 9, "segment_ids": ["P01:1"]}],
            },
            "claim 9 is outside 1..3",
        ),
        (
            {
                "kind": "citations",
                "citations": [{"claim": 1, "segment_ids": ["P01:9"]}],
            },
            "no such transcript lines",
        ),
        ({"kind": "friction"}, "needs moments"),
        (
            {
                "kind": "friction",
                "moments": [{"segment_ids": ["P01:1"], "category": "rage"}],
            },
            "category must be one of",
        ),
    ],
)
def test_save_analysis_rejects_what_the_app_could_not_show(analyses, args, fragment):
    analyses["summary"] = _SUMMARY
    analyses["agent_analyses"] = {"summary": {"created_by": "agent:test"}}
    refusal = _refusal("save_analysis", participant="P01", **args)
    assert fragment in refusal.message
    assert refusal.fields == {"reason": "bad_args"}
    assert "citations" not in analyses and "friction" not in analyses


def test_save_analysis_respects_order_ownership_and_running_work(analyses, monkeypatch):
    early = _refusal(
        "save_analysis",
        participant="P01",
        kind="citations",
        citations=[{"claim": 1, "segment_ids": ["P01:1"]}],
    )
    assert early.fields == {"reason": "needs_summary"}
    assert (
        _refusal("save_analysis", participant="P09", kind="summary", text="x").code
        == 404
    )

    # A summary the local model or a person wrote is not the agent's to replace.
    analyses["summary"] = "The app's summary."
    taken = _refusal("save_analysis", participant="P01", kind="summary", text="mine")
    assert (taken.code, taken.fields) == (409, {"reason": "not_owner"})
    assert analyses["summary"] == "The app's summary."
    assert _call("get_analysis", participant="P01")["made_by"] == {"summary": "app"}

    monkeypatch.setattr(
        transcripts_server._orchestrator, "is_generating", lambda _p, _k: True
    )
    busy = _refusal(
        "save_analysis",
        participant="P01",
        kind="friction",
        moments=[],
    )
    assert busy.fields == {"reason": "busy"}


def test_replacing_its_own_summary_drops_what_was_built_on_it(analyses):
    _call("save_analysis", participant="P01", kind="summary", text=_SUMMARY)
    _call(
        "save_analysis",
        participant="P01",
        kind="citations",
        citations=[{"claim": 1, "segment_ids": ["P01:1"]}],
    )
    _call("save_analysis", participant="P01", kind="friction", moments=[])

    _call("save_analysis", participant="P01", kind="summary", text="A new take.")

    assert analyses["summary"] == "A new take."
    # As with Regenerate: citations go, friction is flagged for a re-run.
    assert "citations" not in analyses
    assert analyses["friction"]["stale"] is True


def test_the_local_chain_leaves_agent_supplied_participants_alone(
    analyses, monkeypatch
):
    _auto_run(monkeypatch, "summary", True)
    _auto_run(monkeypatch, "citations", True)

    def next_key(force=False):
        agent = transcripts_server._orchestrator.next_eligible("P01", force=force)
        return agent["key"] if agent else None

    assert next_key() == "summary"

    _call("save_analysis", participant="P01", kind="summary", text=_SUMMARY)

    # Nothing starts by itself; the researcher can still ask for citations.
    assert next_key() is None
    assert next_key(force=True) == "citations"

    # Once the summary is the app's again, the chain picks the participant up.
    analyses["agent_analyses"].pop("summary")
    assert next_key() == "citations"


def test_save_analysis_needs_no_ai_switch(analyses, monkeypatch):
    monkeypatch.setattr(config, "AI_ENABLED", False)
    _call("save_analysis", participant="P01", kind="summary", text=_SUMMARY)
    assert analyses["summary"] == _SUMMARY


# ---- Missing transcripts ----


def test_reads_name_participants_without_a_transcript(project):
    wide = _call("search_transcript", query="button")
    assert wide["untranscribed"] == {"P02": "none"}
    assert "start_transcription" in wide["hint"]
    one = _call("search_transcript", query="button", participant="P02")
    assert one["untranscribed"] == {"P02": "none"}
    # A transcribed participant needs no hint.
    assert "hint" not in _call("search_transcript", query="x", participant="P01")

    evidence = _call("find_evidence", participant="P02", start=0, end=60)
    assert evidence["untranscribed"] == {"P02": "none"}
    assert "hint" not in _call(
        "find_evidence", participant="P02", start=0, end=60, kinds=["events"]
    )

    missing = _refusal("get_transcript", participant="P02")
    assert missing.fields == {"reason": "not_found"}
    assert "start_transcription" in missing.message


def test_the_hint_follows_running_work_and_the_switch(project, monkeypatch):
    monkeypatch.setattr(
        transcripts_server,
        "_active_tasks",
        lambda kind, pid=None: [{"participant": "P02", "status": "running"}],
    )
    busy = _call("search_transcript", query="button")
    assert busy["untranscribed"] == {"P02": "running"}
    assert busy["hint"].startswith("Transcribing P02")

    monkeypatch.setattr(transcripts_server, "_active_tasks", lambda kind, pid=None: [])
    monkeypatch.setattr(config, "AI_TRANSCRIPTION_ENABLED", False)
    off = _call("search_transcript", query="button")
    assert "ask the researcher" in off["hint"]


def test_start_transcription_queues_tagged_tasks(project, monkeypatch):
    queued = []
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        types.SimpleNamespace(
            enqueue=queued.append, get_all_tasks=lambda include_partials=False: []
        ),
    )
    monkeypatch.setattr(
        transcripts_server.transcripts, "is_whisper_model_cached", lambda m: True
    )
    monkeypatch.setattr(transcripts_server, "_diarize_wanted", lambda entry: False)

    result = _call("start_transcription", participants=["P02", "P01", "P02"])

    assert result["queued"] == ["P02"]
    assert result["skipped"] == ["P01"]
    assert [task["created_by"] for task in queued] == ["agent:test"]
    write = agent_tools.recent_activity()[-1]["writes"]
    assert write == [
        {"kind": "transcription", "id": queued[0]["id"], "participant": "P02"}
    ]


def test_start_transcription_names_one_already_running(project, monkeypatch):
    monkeypatch.setattr(transcripts_server, "untranscribed", lambda: {"P02": "running"})
    monkeypatch.setattr(transcripts_server, "queue_transcription", lambda *a, **k: [])
    result = _call("start_transcription", participants=["P01", "P02"])
    assert (result["queued"], result["running"]) == ([], ["P02"])


@pytest.mark.parametrize("required", [True, False])
def test_start_transcription_names_one_being_redacted(project, monkeypatch, required):
    monkeypatch.setattr(config, "REQUIRE_REDACTION_FOR_AGENTS", required)
    monkeypatch.setattr(transcripts_server, "queue_transcription", lambda *a, **k: [])
    _set_state("redacting", monkeypatch)
    result = _call("start_transcription", participants=["P01"])
    # Readable at once when the setting is off.
    assert result["running"] == (["P01"] if required else [])


def test_get_project_names_a_running_transcription(project, monkeypatch):
    monkeypatch.setattr(transcripts_server, "untranscribed", lambda: {"P02": "running"})
    (p01, p02) = _call("get_project")["participants"]
    assert (p02["transcribing"], "transcribing" in p01) == (True, False)


@pytest.mark.parametrize(
    ("required", "ai_on", "model", "redaction", "hint"),
    [
        (True, True, True, None, "Redact then checks each one"),
        (True, True, False, None, "Redact model is not downloaded"),
        (True, False, True, None, "AI is off"),
        (True, True, True, {"enabled": False}, "Redaction is off for P02"),
        (False, True, True, None, None),
    ],
)
def test_start_transcription_says_when_the_agent_can_read(
    project, monkeypatch, required, ai_on, model, redaction, hint
):
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        types.SimpleNamespace(
            enqueue=lambda task: None, get_all_tasks=lambda include_partials=False: []
        ),
    )
    monkeypatch.setattr(
        transcripts_server.transcripts, "is_whisper_model_cached", lambda m: True
    )
    monkeypatch.setattr(transcripts_server, "_diarize_wanted", lambda entry: False)
    monkeypatch.setattr(config, "REQUIRE_REDACTION_FOR_AGENTS", required)
    monkeypatch.setattr(config, "AI_ENABLED", ai_on)
    monkeypatch.setattr(transcripts_server, "_redact_model_ready", lambda: model)
    if redaction:
        transcripts_server._manifest["source_transcripts"]["P02"] = {
            "redaction": redaction
        }

    result = _call("start_transcription", participants=["P02"])

    assert result["queued"] == ["P02"]
    if hint is None:
        assert "Redact" not in result["hint"]
    else:
        assert hint in result["hint"]


def test_start_transcription_refusals(project, monkeypatch):
    monkeypatch.setattr(
        transcripts_server.transcripts, "is_whisper_model_cached", lambda m: False
    )
    monkeypatch.setattr(transcripts_server.transcripts, "whisper_size_mb", lambda m: 1)
    monkeypatch.setattr(transcripts_server, "_diarize_wanted", lambda entry: False)
    uncached = _refusal("start_transcription", participants=["P02"])
    assert uncached.fields == {"reason": "model_not_cached"}

    monkeypatch.setattr(config, "AI_TRANSCRIPTION_ENABLED", False)
    off = _refusal("start_transcription", participants=["P02"])
    assert (off.code, off.fields) == (403, {"reason": "ai_disabled"})


# ---- run_analysis ----


@pytest.fixture
def runs(analyses, monkeypatch):
    """Records the local runs run_analysis starts instead of starting them."""
    started = []
    monkeypatch.setattr(
        transcripts_server._orchestrator,
        "run_agent",
        lambda key, pid, force=False, skip=None: started.append((key, pid, force)),
    )
    # Nothing really runs here, so asked passes would look stranded.
    monkeypatch.setattr(transcripts_server._orchestrator, "_asked", {})
    monkeypatch.setattr(transcripts_server.llm_client, "is_model_installed", bool)
    monkeypatch.setattr(config, "LLM_SUMMARY_MODEL", "some-model")
    return started


def test_run_analysis_starts_a_report_once_a_summary_exists(analyses, runs):
    early = _refusal("run_analysis", participant="P01", kind="report")
    assert "Run summary first" in early.message
    assert runs == []

    analyses["summary"] = _SUMMARY
    result = _call("run_analysis", participant="P01", kind="report")
    assert (result["status"], runs) == ("running", [("report", "P01", True)])
    assert agent_tools.recent_activity()[-1]["writes"] == [
        {"kind": "analysis", "id": "report", "participant": "P01"}
    ]


def test_run_analysis_keeps_a_stored_result_unless_told(analyses, runs):
    analyses["summary"] = _SUMMARY
    analyses["agent_analyses"] = {"summary": {"created_by": "agent:test"}}
    kept = _call("run_analysis", participant="P01", kind="summary")
    assert (kept["status"], runs, analyses["summary"]) == ("done", [], _SUMMARY)

    redone = _call("run_analysis", participant="P01", kind="summary", regenerate=True)
    assert (redone["status"], runs) == ("running", [("summary", "P01", True)])
    # The old result stays until the new one commits.
    assert analyses["summary"] == _SUMMARY


def test_run_analysis_replaces_only_its_own_result(analyses, runs):
    analyses["summary"] = _SUMMARY
    for maker in (None, "agent:other"):
        analyses["agent_analyses"] = {"summary": {"created_by": maker}} if maker else {}
        refused = _refusal(
            "run_analysis", participant="P01", kind="summary", regenerate=True
        )
        assert (refused.code, refused.fields) == (409, {"reason": "not_owner"})
    assert (runs, analyses["summary"]) == ([], _SUMMARY)


def test_run_analysis_needs_an_installed_model(analyses, runs, monkeypatch):
    monkeypatch.setattr(
        transcripts_server.llm_client, "is_model_installed", lambda _m: False
    )
    refused = _refusal("run_analysis", participant="P01", kind="summary")
    assert (refused.code, refused.fields) == (409, {"reason": "model_missing"})
    assert runs == []


def test_run_analysis_refusals(analyses, runs, monkeypatch):
    missing = _refusal("run_analysis", participant="P02", kind="summary")
    assert "start_transcription" in missing.message
    monkeypatch.setattr(config, "AI_ENABLED", False)
    off = _refusal("run_analysis", participant="P01", kind="summary")
    assert (off.code, off.fields) == (403, {"reason": "ai_disabled"})
    assert runs == []


def test_run_analysis_without_a_kind_writes_what_is_missing(analyses, runs):
    result = _call("run_analysis", participant="P01")
    assert (result["status"], result["queued"]) == (
        "running",
        ["summary", "citations", "friction"],
    )
    # The first pass starts now; the chain brings the rest.
    assert runs == [("summary", "P01", True)]
    writes = agent_tools.recent_activity()[-1]["writes"]
    assert [w["id"] for w in writes] == ["summary", "citations", "friction"]
    assert _call("get_analysis", participant="P01")["queued"] == result["queued"]

    stopped = _call("run_analysis", participant="P01", cancel=True)
    assert stopped["cancelled"] == ["summary", "citations", "friction"]
    assert "queued" not in _call("get_analysis", participant="P01")


def test_run_analysis_adds_the_report_only_when_told(analyses, runs):
    analyses.update(summary=_SUMMARY, citations=[], friction={"moments": []})
    analyses["citations"] = [{"sentence": "", "refs": []}]
    done = _call("run_analysis", participant="P01")
    assert (done["status"], done["stored"], runs) == (
        "done",
        ["summary", "citations", "friction"],
        [],
    )
    more = _call("run_analysis", participant="P01", report=True)
    assert (more["queued"], runs) == (["report"], [("report", "P01", True)])


def test_run_analysis_without_a_kind_refusals(analyses, runs, monkeypatch):
    vague = _refusal("run_analysis", participant="P01", regenerate=True)
    assert vague.fields == {"reason": "bad_args"}
    # An unchecked transcript: the caller could not read the result.
    _unscreen()
    unread = _refusal("run_analysis", participant="P01")
    assert unread.fields == {"reason": "unredacted"}
    monkeypatch.setattr(config, "AI_ENABLED", False)
    off = _refusal("run_analysis", participant="P01")
    assert off.fields == {"reason": "ai_disabled"}
    # Stop still works after the switch went off.
    assert _call("run_analysis", participant="P01", cancel=True)["cancelled"] == []
    assert runs == []


def test_get_analysis_never_misses_a_pass_that_ends_meanwhile(analyses, monkeypatch):
    analyses["summary"] = _SUMMARY
    states = transcripts_server.transcript_states
    orch = transcripts_server._orchestrator
    monkeypatch.setitem(orch._in_flight, "friction", {"P01"})

    def ending():
        # The pass commits once the reader has looked at what runs.
        analyses["friction"] = {"moments": []}
        orch._in_flight["friction"].clear()
        return states()

    monkeypatch.setattr(transcripts_server, "transcript_states", ending)
    read = _call("get_analysis", participant="P01")
    assert read["running"] == ["friction"] and "friction" in read["made_by"]


def test_get_analysis_says_why_a_pass_failed(analyses, monkeypatch):
    transcripts_server._manifest["redact_terms"] = ["acme"]
    analyses["summary"] = _SUMMARY
    analyses["friction"] = {"moments": [], "llm_ok": False}
    errors = {"citations": "No answer about Acme."}
    monkeypatch.setattr(
        transcripts_server._orchestrator, "errors_for", lambda _pid: dict(errors)
    )
    failed = _call("get_analysis", participant="P01")["failed"]
    assert failed == {
        "citations": "No answer about [REDACTED_1].",
        "friction": "The model call failed; no moments were picked.",
    }
    only = _call("get_analysis", participant="P01", kind="friction")
    assert list(only["failed"]) == ["friction"]
    # Never run is not a failure.
    errors.clear()
    del analyses["friction"]
    assert "failed" not in _call("get_analysis", participant="P01")


def test_get_analysis_names_what_is_still_running(analyses, monkeypatch):
    monkeypatch.setattr(
        transcripts_server._orchestrator,
        "is_generating",
        lambda _p, key: key == "report",
    )
    assert _call("get_analysis", participant="P01")["running"] == ["report"]


def test_turning_off_require_redaction_sends_unchecked_text(project, monkeypatch):
    _unscreen()
    monkeypatch.setattr(config, "REQUIRE_REDACTION_FOR_AGENTS", False)
    lines = _call("get_transcript", participant="P01")
    assert lines["screened"] is False
    assert lines["segments"][0]["text"] == "Acme hired Bo"
    evidence = _call("find_evidence", participant="P01", start=0, end=60)
    assert len(evidence["transcript"]) == 3
    wide = _call("search_transcript", query="button")
    assert ("unchecked" not in wide, wide["total_count"]) == (True, 1)
    # Study terms still become placeholders.
    transcripts_server._manifest["redact_terms"] = ["acme"]
    hidden = _call("get_transcript", participant="P01")
    assert hidden["segments"][0]["text"] == "[REDACTED_1] hired Bo"


def test_require_redaction_is_on_by_default_and_named_in_the_refusal(project):
    assert config.REQUIRE_REDACTION_FOR_AGENTS is True
    _unscreen()
    refusal = _refusal("get_transcript", participant="P01")
    assert "Agents read only redacted transcripts" in refusal.message
