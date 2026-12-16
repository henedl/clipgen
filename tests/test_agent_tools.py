"""Agent tool registry: catalog shape, argument checks, and the read tools."""

import json
import os
import types

import pytest
from flask import Flask
from werkzeug.exceptions import HTTPException

import agent_server
import agent_tools
import config
import manifest
import screenspace_server
import server
import start_settings
import transcripts_server
from server_utils import ApiError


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
    words = [{"word": w, "start": start, "end": end} for w in text.split()]
    return {"id": segment_id, "start": start, "end": end, "text": text, "words": words}


def _call(name, **args):
    return agent_tools.call_tool(name, args, "agent:test")


def _refusal(name, **args):
    with pytest.raises(ApiError) as raised:
        _call(name, **args)
    return raised.value


# ---- Catalog ----


def test_catalog_is_well_formed():
    names = [tool["name"] for tool in agent_tools.TOOLS]
    assert len(names) == len(set(names))
    for tool in agent_tools.TOOLS:
        assert set(tool) == {
            "name",
            "description",
            "params",
            "handler",
            "writes",
            "tier",
        }
        assert tool["tier"] in ("core", "extended")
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


def test_p2_tools_only_read():
    assert not any(tool["writes"] for tool in agent_tools.TOOLS)


# ---- Argument checks ----


@pytest.mark.parametrize(
    ("schema", "value", "fragment"),
    [
        ({"type": "string"}, 3, "must be of type string"),
        ({"type": "number"}, True, "must be of type number"),
        ({"type": "integer"}, 1.5, "must be of type integer"),
        ({"type": "string", "enum": ["a", "b"]}, "c", "must be one of"),
        ({"type": "number", "minimum": 0}, -1, "at least 0"),
        ({"type": "number", "maximum": 5}, 6, "at most 5"),
        ({"type": "number", "exclusiveMinimum": 0}, 0, "greater than 0"),
        ({"type": "string", "minLength": 1}, "", "must not be empty"),
        ({"type": "array", "minItems": 1}, [], "at least 1 item"),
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
    schema = agent_tools.TOOLS[3]["params"]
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
            "transcript": {"segments": 3, "redacted": False},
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
    token = agent_server.issue_token()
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
