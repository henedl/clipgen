"""Finding and driving a running clipgen server from another process."""

import base64
import io
import json
import os
import urllib.error
from email.message import Message

import pytest

import agent_client
import cli_event_clips
import config
import start_settings


class _Reply(io.BytesIO):
    """What urlopen hands back: readable, and usable in a with-block."""


@pytest.fixture
def servers(monkeypatch, tmp_path):
    """Two recorded servers; ``status`` maps a port to its /api/status reply."""
    status: dict[int, object] = {}
    requests: list = []

    def fake_urlopen(req, timeout=0):
        requests.append(req)
        port = int(req.full_url.split(":")[2].split("/")[0])
        reply = status.get(port)
        if isinstance(reply, Exception):
            raise reply
        if req.full_url.endswith("/api/status"):
            return _Reply(json.dumps(reply).encode("utf-8"))
        return _Reply(b'{"ok": true}')

    monkeypatch.setattr(agent_client.urllib.request, "urlopen", fake_urlopen)
    monkeypatch.setattr(agent_client.time, "sleep", lambda _s: None)
    start_settings.save_server_record(9001)
    start_settings.save_server_record(9002, "tok")
    return status, requests


def _http_error(code, body=b"{}"):
    return urllib.error.HTTPError("http://x", code, "nope", Message(), io.BytesIO(body))


# ---- Discovery ----


def test_find_server_matches_the_output_dir(servers, tmp_path):
    status, _requests = servers
    status[9001] = {"ok": True, "output_dir": str(tmp_path / "other")}
    status[9002] = {"ok": True, "output_dir": str(tmp_path / "out")}

    record = agent_client.find_server(str(tmp_path / "out" / ".." / "out"))

    assert record is not None
    assert (record["port"], record["token"]) == (9002, "tok")
    assert agent_client.find_server(str(tmp_path / "nowhere")) is None


def test_find_server_skips_dead_and_odd_servers(servers, tmp_path):
    status, _requests = servers
    status[9001] = urllib.error.URLError(ConnectionRefusedError())
    status[9002] = ["not", "a", "status"]
    assert agent_client.find_server(str(tmp_path)) is None
    # A refused port is a killed server; a slow or odd one keeps its record.
    assert [r["port"] for r in start_settings.load_server_records()] == [9002]
    status[9002] = urllib.error.URLError(TimeoutError())
    assert agent_client.find_server(str(tmp_path)) is None
    assert [r["port"] for r in start_settings.load_server_records()] == [9002]


def test_request_waits_out_a_booting_server(monkeypatch):
    replies = [_http_error(503), _http_error(503), _Reply(b'{"ok": true, "n": 1}')]

    def fake_urlopen(_req, timeout=0):
        reply = replies.pop(0)
        if isinstance(reply, Exception):
            raise reply
        return reply

    monkeypatch.setattr(agent_client.urllib.request, "urlopen", fake_urlopen)
    monkeypatch.setattr(agent_client.time, "sleep", lambda _s: None)

    assert agent_client._request(9001, "/api/status") == {"ok": True, "n": 1}
    assert replies == []


def test_request_returns_an_error_envelope_and_sends_the_headers(monkeypatch):
    seen = []

    def fake_urlopen(req, timeout=0):
        seen.append((req, timeout))
        raise _http_error(400, b'{"ok": false, "reason": "bad_args"}')

    monkeypatch.setattr(agent_client.urllib.request, "urlopen", fake_urlopen)

    reply = agent_client._request(9001, "/agent/api/call/x", "tok", {"a": 1}, "me", 7)

    assert reply == {"ok": False, "reason": "bad_args"}
    req, timeout = seen[0]
    assert req.full_url == "http://127.0.0.1:9001/agent/api/call/x"
    assert req.get_header("Authorization") == "Bearer tok"
    assert req.get_header("X-clipgen-actor") == "me"
    assert json.loads(req.data) == {"a": 1}
    assert timeout == 7


@pytest.mark.parametrize(
    ("name", "header"),
    [
        ("Zed \u2013 editor", "Zed-editor"),
        ("na\u00efve bot", "na-ve-bot"),
        ("\u2013\u2013", None),
    ],
)
def test_request_survives_a_name_no_header_can_carry(monkeypatch, name, header):
    """HTTP headers are Latin-1; an en dash used to raise out of the MCP loop."""
    seen = []

    def fake_urlopen(req, timeout=0):
        seen.append(req)
        return _Reply(b'{"ok": true}')

    monkeypatch.setattr(agent_client.urllib.request, "urlopen", fake_urlopen)

    assert agent_client._request(9001, "/x", "tok", {}, name) == {"ok": True}
    assert seen[0].get_header("X-clipgen-actor") == header


def test_mcp_session_outlives_an_unusual_client_name(monkeypatch):
    monkeypatch.setattr(
        agent_client.urllib.request,
        "urlopen",
        lambda _req, timeout=0: _Reply(b'{"ok": true, "result": {"n": 1}}'),
    )
    _hello, called, pong = _mcp(
        [
            _rpc("initialize", 1, clientInfo={"name": "Zed \u2013 editor"}),
            _rpc("tools/call", 2, name="get_project"),
            _rpc("ping", 3),
        ]
    )
    assert called["result"]["isError"] is False
    assert pong["result"] == {}


def test_request_rejects_a_stranger_on_the_port(monkeypatch):
    monkeypatch.setattr(
        agent_client.urllib.request, "urlopen", lambda *_a, **_k: _Reply(b"<html>")
    )
    with pytest.raises(OSError, match="did not answer JSON"):
        agent_client._request(9001, "/api/status")


def test_pick_server_explains_each_dead_end(servers, tmp_path):
    status, _requests = servers
    mine, theirs = str(tmp_path / "mine"), str(tmp_path / "theirs")
    status[9001] = {"ok": True, "output_dir": theirs}
    status[9002] = {"ok": True, "output_dir": mine}

    picked, code, _problem = agent_client.pick_server(mine)
    assert picked is not None
    assert (picked["port"], code) == (9002, agent_client.EXIT_OK)

    _none, code, problem = agent_client.pick_server(None)
    assert (code, problem["reason"]) == (agent_client.EXIT_USAGE, "usage")
    assert problem["output_dirs"] == [theirs, mine]

    # 9001 was started without --serve: no token in its record.
    _none, code, problem = agent_client.pick_server(theirs)
    assert (code, problem["reason"]) == (agent_client.EXIT_REFUSED, "agent_access_off")

    _none, code, problem = agent_client.pick_server(str(tmp_path / "nowhere"))
    assert (code, problem["reason"]) == (agent_client.EXIT_NO_SERVER, "no_server")
    assert "--serve" in problem["hint"]

    status[9001] = urllib.error.URLError(ConnectionRefusedError())
    picked, code, _problem = agent_client.pick_server(None)
    assert picked is not None
    assert (picked["port"], code) == (9002, agent_client.EXIT_OK)


# ---- --transcript-mark ----


def test_marks_post_to_the_recorded_port(servers, tmp_path, monkeypatch):
    status, requests = servers
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    status[9001] = urllib.error.URLError(ConnectionRefusedError())
    status[9002] = {"ok": True, "output_dir": str(tmp_path)}

    assert cli_event_clips._post_marks_to_running_server(["P01:0"], "", "") == "posted"
    assert requests[-1].full_url == "http://127.0.0.1:9002/transcripts/api/marks"


def test_marks_post_to_the_recorded_host(servers, tmp_path, monkeypatch):
    status, requests = servers
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    status[9001] = status[9002] = urllib.error.URLError(ConnectionRefusedError())
    start_settings.save_server_record(9003, host="192.168.1.5")
    status[9003] = {"ok": True, "output_dir": str(tmp_path)}

    assert cli_event_clips._post_marks_to_running_server(["P01:0"], "", "") == "posted"
    assert requests[-1].full_url == "http://192.168.1.5:9003/transcripts/api/marks"


def test_marks_never_post_to_another_project(servers, tmp_path, monkeypatch):
    status, requests = servers
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path / "mine"))
    status[9001] = {"ok": True, "output_dir": str(tmp_path / "theirs")}
    status[9002] = urllib.error.URLError(ConnectionRefusedError())

    result = cli_event_clips._post_marks_to_running_server(["P01:0"], "", "")

    assert result == "unreachable"
    assert all(req.full_url.endswith("/api/status") for req in requests)


# ---- --agent ----


@pytest.fixture
def one_server(monkeypatch):
    """One live server with agent access; records every request made to it."""
    calls: list = []
    replies: dict[str, object] = {}

    def fake_request(port, path, token="", body=None, actor="", timeout=5.0):
        calls.append({"port": port, "path": path, "token": token, "body": body})
        calls[-1].update(actor=actor, timeout=timeout)
        reply = replies.get(path, {"ok": True, "result": {"path": path}})
        if isinstance(reply, Exception):
            raise reply
        return reply

    server = {"port": 9002, "token": "tok", "output_dir": "/out"}
    monkeypatch.setattr(agent_client, "_request", fake_request)
    monkeypatch.setattr(agent_client, "pick_server", lambda _dir: (server, 0, {}))
    return calls, replies


def _run(call, actor="cli"):
    out = io.StringIO()
    code = agent_client.run_call(call, "/out", actor, out)
    (line,) = out.getvalue().splitlines()
    return code, json.loads(line)


def test_run_call_posts_the_tool_and_prints_the_reply(one_server):
    calls, _replies = one_server

    code, reply = _run(["find evidence", '{"participant": "P01"}'], actor="scout")

    assert code == agent_client.EXIT_OK
    assert reply == {"ok": True, "result": {"path": "/agent/api/call/find%20evidence"}}
    assert calls == [
        {
            "port": 9002,
            "path": "/agent/api/call/find%20evidence",
            "token": "tok",
            "body": {"participant": "P01"},
            "actor": "scout",
            "timeout": agent_client._CALL_TIMEOUT,
        }
    ]


def test_run_call_defaults_to_no_arguments_and_lists_tools(one_server):
    calls, replies = one_server
    replies["/agent/api/tools"] = {"ok": True, "tools": []}

    assert _run(["get_project"])[0] == agent_client.EXIT_OK
    assert _run(["tools"]) == (agent_client.EXIT_OK, {"ok": True, "tools": []})
    assert calls[0]["body"] == {}
    assert calls[1]["path"] == "/agent/api/tools"


def test_run_call_reads_arguments_from_stdin(one_server, monkeypatch):
    calls, _replies = one_server
    monkeypatch.setattr(agent_client.sys, "stdin", io.StringIO('{"detector": "color"}'))
    assert _run(["describe_detector", "-"])[0] == agent_client.EXIT_OK
    assert calls[0]["body"] == {"detector": "color"}


def test_run_call_exit_codes(one_server, monkeypatch):
    calls, replies = one_server
    replies["/agent/api/call/bad"] = {"ok": False, "error": "no", "reason": "bad_args"}
    replies["/agent/api/call/lost"] = OSError("reset")
    off = {"ok": False, "error": "off", "reason": "agent_access_off"}
    replies["/agent/api/call/off"] = off
    assert _run(["off"]) == (agent_client.EXIT_REFUSED, off)

    assert _run(["bad"]) == (
        agent_client.EXIT_TOOL_ERROR,
        {"ok": False, "error": "no", "reason": "bad_args"},
    )
    code, reply = _run(["lost"])
    assert (code, reply["reason"]) == (agent_client.EXIT_NO_SERVER, "no_server")
    made = len(calls)
    code, reply = _run(["x", "{oops"])
    assert (code, reply["reason"]) == (agent_client.EXIT_USAGE, "usage")
    code, reply = _run(["x", "{}", "extra"])
    assert (code, reply["reason"]) == (agent_client.EXIT_USAGE, "usage")
    assert len(calls) == made

    problem = {"ok": False, "error": "none", "reason": "no_server"}
    monkeypatch.setattr(
        agent_client,
        "pick_server",
        lambda _dir: (None, agent_client.EXIT_NO_SERVER, problem),
    )
    assert _run(["get_project"]) == (agent_client.EXIT_NO_SERVER, problem)


# ---- --mcp ----


def _mcp(messages, calls_and_replies=None):
    """Feed JSON-RPC messages through serve_stdio; returns the replies written."""
    lines = [m if isinstance(m, bytes) else json.dumps(m).encode() for m in messages]
    out = io.StringIO()
    agent_client.serve_stdio(9002, "tok", io.BytesIO(b"\n".join(lines) + b"\n"), out)
    return [json.loads(line) for line in out.getvalue().splitlines()]


def _rpc(method, msg_id=1, **params):
    return {"jsonrpc": "2.0", "id": msg_id, "method": method, "params": params}


def test_mcp_answers_malformed_params_and_keeps_serving():
    bad_params, bad_client, pong = _mcp(
        [
            {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": [1]},
            _rpc("initialize", 2, clientInfo="editor"),
            _rpc("ping", 3),
        ]
    )
    assert bad_params["error"]["code"] == -32602
    assert bad_client["result"]["serverInfo"]["name"] == "clipgen"
    assert pong == {"jsonrpc": "2.0", "id": 3, "result": {}}


def test_mcp_handshake_negotiates_a_version():
    known, unknown, pong = _mcp(
        [
            _rpc(
                "initialize", 1, protocolVersion="2024-11-05", clientInfo={"name": "c"}
            ),
            {"jsonrpc": "2.0", "method": "notifications/initialized"},
            _rpc("initialize", 2, protocolVersion="1999-01-01"),
            _rpc("ping", 3),
        ]
    )
    assert known["result"]["protocolVersion"] == "2024-11-05"
    assert known["result"]["capabilities"] == {"tools": {}}
    assert known["result"]["serverInfo"]["name"] == "clipgen"
    assert "get_project" in known["result"]["instructions"]
    assert unknown["result"]["protocolVersion"] == agent_client._MCP_VERSIONS[0]
    assert pong == {"jsonrpc": "2.0", "id": 3, "result": {}}


def test_mcp_lists_tools_with_schemas_and_hints(one_server):
    _calls, replies = one_server
    tools = [
        {
            "name": "a",
            "description": "Reads.",
            "params": {"type": "object"},
            "writes": False,
        },
        {
            "name": "b",
            "description": "Writes.",
            "params": {"type": "object"},
            "writes": True,
        },
    ]
    replies["/agent/api/tools"] = {"ok": True, "tools": tools}

    (reply,) = _mcp([_rpc("tools/list")])

    assert reply["result"]["tools"] == [
        {
            "name": "a",
            "description": "Reads.",
            "inputSchema": {"type": "object"},
            "annotations": {"readOnlyHint": True},
        },
        {
            "name": "b",
            "description": "Writes.",
            "inputSchema": {"type": "object"},
            "annotations": {"readOnlyHint": False},
        },
    ]


def test_mcp_calls_credit_the_client_by_name(one_server):
    calls, replies = one_server
    replies["/agent/api/call/add_marks"] = {"ok": True, "result": {"marked": []}}

    _hello, reply = _mcp(
        [
            _rpc("initialize", 1, clientInfo={"name": "Desk Agent"}),
            _rpc(
                "tools/call", 2, name="add_marks", arguments={"segment_ids": ["P01:0"]}
            ),
        ]
    )

    assert reply["result"] == {
        "content": [{"type": "text", "text": '{"marked": []}'}],
        "isError": False,
    }
    assert calls[0]["actor"] == "Desk Agent"
    assert calls[0]["body"] == {"segment_ids": ["P01:0"]}
    assert calls[0]["timeout"] == agent_client._CALL_TIMEOUT


def test_mcp_sends_a_frame_as_an_image(one_server, tmp_path):
    _calls, replies = one_server
    frame = tmp_path / "f.jpg"
    frame.write_bytes(b"\xff\xd8jpeg")
    found = {"path": str(frame), "mime": "image/jpeg", "bytes": 6}
    missing = {**found, "path": str(tmp_path / "gone.jpg")}
    replies["/agent/api/call/get_frame"] = {"ok": True, "result": found}
    replies["/agent/api/call/lost_frame"] = {"ok": True, "result": missing}

    image, text_only = _mcp(
        [
            _rpc("tools/call", 1, name="get_frame"),
            _rpc("tools/call", 2, name="lost_frame"),
        ]
    )

    content = image["result"]["content"]
    assert content[0] == {
        "type": "image",
        "data": base64.b64encode(b"\xff\xd8jpeg").decode(),
        "mimeType": "image/jpeg",
    }
    assert json.loads(content[1]["text"]) == found
    assert [part["type"] for part in text_only["result"]["content"]] == ["text"]


def test_mcp_reports_failures_where_the_model_can_read_them(one_server):
    _calls, replies = one_server
    refused = {"ok": False, "error": "needs 'start'", "reason": "bad_args"}
    replies["/agent/api/call/find_evidence"] = refused
    replies["/agent/api/call/nope"] = {**refused, "reason": "unknown_tool"}
    replies["/agent/api/call/lost"] = OSError("reset")
    off = {"ok": False, "error": "off", "reason": "agent_access_off"}
    replies["/agent/api/call/off"] = off
    assert _run(["off"]) == (agent_client.EXIT_REFUSED, off)

    tool_error, unknown, lost, no_method = _mcp(
        [
            _rpc("tools/call", 1, name="find_evidence"),
            _rpc("tools/call", 2, name="nope"),
            _rpc("tools/call", 3, name="lost"),
            _rpc("resources/list", 4),
        ]
    )

    assert tool_error["result"]["isError"] is True
    assert json.loads(tool_error["result"]["content"][0]["text"]) == {
        "error": "needs 'start'",
        "reason": "bad_args",
    }
    assert unknown["error"]["code"] == -32602
    assert lost["error"]["code"] == -32603
    assert no_method["error"] == {
        "code": -32601,
        "message": "Method not found: resources/list",
    }


def test_mcp_survives_noise_and_answers_batches():
    replies = _mcp(
        [
            b"not json",
            b"",
            {"jsonrpc": "2.0", "id": 9, "result": {}},
            {"jsonrpc": "2.0", "method": "notifications/cancelled"},
            b"["
            + json.dumps(_rpc("ping", 1)).encode()
            + b","
            + json.dumps(_rpc("ping", 2)).encode()
            + b"]",
            json.dumps(
                [{"jsonrpc": "2.0", "method": "notifications/initialized"}]
            ).encode(),
        ]
    )
    assert replies == [
        {
            "jsonrpc": "2.0",
            "id": None,
            "error": {"code": -32700, "message": "Parse error"},
        },
        [
            {"jsonrpc": "2.0", "id": 1, "result": {}},
            {"jsonrpc": "2.0", "id": 2, "result": {}},
        ],
    ]


def test_claim_stdout_keeps_json_apart_from_everything_else(capfd):
    saved = os.dup(1)
    try:
        out = agent_client.claim_stdout()
        os.write(1, b"banner noise\n")
        out.write('{"ok": true}\n')
        out.close()
    finally:
        os.dup2(saved, 1)
        os.close(saved)
    captured = capfd.readouterr()
    assert captured.out == '{"ok": true}\n'
    assert "banner noise" in captured.err
