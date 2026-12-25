"""Client side of a running clipgen server: find it and drive it from another process.

Three callers: ``--transcript-mark`` (``find_server``), ``--agent`` (``run_call``,
one tool call as JSON on stdout) and ``--mcp`` (``serve_stdio``, the same tools
as an MCP server over stdin/stdout). All of them reach the tool registry over
HTTP, so the server process stays the only writer. ``cli._warn_open_app`` only
asks ``find_server`` whether an app has the project open.

Stdlib plus start_settings only, so a CLI call pays no heavy import.
"""

from __future__ import annotations

import base64
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any, TextIO

import start_settings
import utils

EXIT_OK, EXIT_TOOL_ERROR, EXIT_USAGE, EXIT_NO_SERVER, EXIT_REFUSED = 0, 1, 2, 3, 4
# The server's own reasons for refusing an agent, as opposed to a failed tool.
_REFUSALS = ("agent_access_off", "unauthorized")

# A booting server answers 503; cold native libraries can take this long.
_BOOT_PATIENCE = 90.0
# make_clips and get_scan hold the request open while they work.
_CALL_TIMEOUT = 600.0

# Newest first; an unknown request gets the newest.
_MCP_VERSIONS = ("2025-06-18", "2025-03-26", "2024-11-05")
_MCP_INSTRUCTIONS = (
    "clipgen holds a user-research study: session videos, their transcripts, and "
    "a sheet of observations. Start with get_project. All times are video "
    "seconds. To find something on screen, read describe_detector, tune the "
    "parameters on single frames with read_frame, then start_scan and get_scan. "
    "find_evidence returns what was seen, said and noted in one time window. "
    "You can write the summary, citations, friction moments and report "
    "yourself: read get_transcript, then save_analysis, and no local model "
    "has to start. If a tool refuses an unchecked transcript, the researcher "
    "decides in Settings; tell them, and do not retry. "
    "What you create is tagged with your name, and you cannot replace a "
    "researcher's regions or marks."
)


def claim_stdout() -> TextIO:
    """Return the real stdout for JSON and point fd 1 at stderr for all else.

    Styled output, stray prints and native libraries then land on stderr, so the
    protocol stream stays clean whatever the rest of the process prints.
    """
    sys.stdout.flush()
    kept = os.dup(1)
    os.dup2(2, 1)
    return os.fdopen(kept, "w", encoding="utf-8", newline="\n")


def _request(
    port: int,
    path: str,
    token: str = "",
    body: Any = None,
    actor: str = "",
    timeout: float = 5.0,
) -> dict[str, Any]:
    """One JSON request to a local server; waits out the boot page's 503.

    Returns the envelope, also for an HTTP error that carries one. Raises
    ``OSError`` when nothing answers.
    """
    headers: dict[str, str] = {}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    # Headers are Latin-1: a name with a dash or accent must not sink the call.
    actor = re.sub(r"[^A-Za-z0-9._-]+", "-", actor).strip("-")
    if actor:
        headers["X-Clipgen-Actor"] = actor
    data = None
    if body is not None:
        data = json.dumps(body).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(
        f"http://{_host_for(port)}:{port}{path}", data=data, headers=headers
    )
    deadline = time.monotonic() + _BOOT_PATIENCE
    while True:
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read()
        except urllib.error.HTTPError as exc:
            if exc.code == 503 and time.monotonic() < deadline:
                time.sleep(0.2)
                continue
            raw = exc.read()
        try:
            reply = json.loads(raw.decode("utf-8"))
        except ValueError as exc:
            raise OSError(f"port {port} did not answer JSON") from exc
        if not isinstance(reply, dict):
            raise OSError(f"port {port} did not answer a JSON object")
        return reply


def _host_for(port: int) -> str:
    """The address the server on *port* recorded; loopback when unrecorded."""
    for record in start_settings.load_server_records():
        if record["port"] == port:
            return str(record.get("host") or "127.0.0.1")
    return "127.0.0.1"


def live_servers() -> list[dict[str, Any]]:
    """Every recorded server that answers, each with its ``output_dir``.

    Liveness and the output dir come from each server's ``/api/status``, so a
    stale record or a project switch cannot mislead. A record whose port
    refuses connections outlived a killed server and is removed.
    """
    servers: list[dict[str, Any]] = []
    for record in start_settings.load_server_records():
        try:
            status = _request(record["port"], "/api/status", timeout=2.0)
        except urllib.error.URLError as exc:
            if isinstance(exc.reason, ConnectionRefusedError):
                start_settings.remove_server_record(record["port"])
            continue
        except OSError:
            continue
        if status.get("output_dir"):
            servers.append({**record, "output_dir": str(status["output_dir"])})
    return servers


def find_server(output_dir: str) -> dict[str, Any] | None:
    """Return the live server record whose project writes to *output_dir*."""
    wanted = os.path.realpath(output_dir)
    for server in live_servers():
        if os.path.realpath(server["output_dir"]) == wanted:
            return server
    return None


def pick_server(output_dir: str | None) -> tuple[dict[str, Any] | None, int, dict]:
    """The one server an agent call should reach, else an exit code and why.

    With *output_dir* the server must have that folder open; without it, there
    must be exactly one live server.
    """
    servers = live_servers()
    if output_dir:
        wanted = os.path.realpath(output_dir)
        servers = [s for s in servers if os.path.realpath(s["output_dir"]) == wanted]
    if not servers:
        where = " for that output folder" if output_dir else ""
        return (
            None,
            EXIT_NO_SERVER,
            {
                "ok": False,
                "error": f"No clipgen server is running{where}.",
                "reason": "no_server",
                "hint": "Start one: clipgen --serve -i INPUT_DIR -o OUTPUT_DIR",
            },
        )
    if len(servers) > 1:
        return (
            None,
            EXIT_USAGE,
            {
                "ok": False,
                "error": "Several clipgen servers are running; pass -o OUTPUT_DIR.",
                "reason": "usage",
                "output_dirs": [s["output_dir"] for s in servers],
            },
        )
    if not servers[0].get("token"):
        return (
            None,
            EXIT_REFUSED,
            {
                "ok": False,
                "error": "That server runs without agent access.",
                "reason": "agent_access_off",
                "hint": "Turn on Agent access in its Settings, or restart it with --serve.",
            },
        )
    return servers[0], EXIT_OK, {}


def run_call(call: list[str], output_dir: str | None, actor: str, out: TextIO) -> int:
    """Run ``TOOL [JSON]`` on the live server; print one JSON object; return the exit code.

    ``tools`` in place of a tool name prints the catalog. ``-`` reads the
    arguments from stdin.
    """

    def finish(code: int, payload: dict[str, Any]) -> int:
        out.write(json.dumps(payload, ensure_ascii=False) + "\n")
        out.flush()
        return code

    def usage(text: str) -> int:
        return finish(EXIT_USAGE, {"ok": False, "error": text, "reason": "usage"})

    if len(call) > 2:
        return usage('Usage: --agent TOOL [\'{"json": "arguments"}\']')
    raw = call[1] if len(call) > 1 else "{}"
    try:
        arguments = json.loads(sys.stdin.read() if raw == "-" else raw)
    except ValueError as exc:
        return usage(f"The arguments are not valid JSON: {exc}")

    server, code, problem = pick_server(output_dir)
    if server is None:
        return finish(code, problem)
    try:
        if call[0] == "tools":
            reply = _request(server["port"], "/agent/api/tools", server["token"])
        else:
            reply = _request(
                server["port"],
                f"/agent/api/call/{urllib.parse.quote(call[0], safe='')}",
                server["token"],
                arguments,
                actor,
                _CALL_TIMEOUT,
            )
    except OSError as exc:
        lost = {"ok": False, "error": f"The server stopped answering: {exc}"}
        return finish(EXIT_NO_SERVER, {**lost, "reason": "no_server"})
    if reply.get("ok"):
        return finish(EXIT_OK, reply)
    # Access turned off, or the token changed, after the record was read.
    if reply.get("reason") in _REFUSALS:
        return finish(EXIT_REFUSED, reply)
    return finish(EXIT_TOOL_ERROR, reply)


def _mcp_tool_result(result: Any) -> dict[str, Any]:
    """A tool's result as MCP content; a frame travels as an image too."""
    content: list[dict[str, Any]] = []
    if isinstance(result, dict) and str(result.get("mime", "")).startswith("image/"):
        try:
            data = Path(str(result.get("path", ""))).read_bytes()
        except OSError:
            data = b""
        if data:
            content.append(
                {
                    "type": "image",
                    "data": base64.b64encode(data).decode("ascii"),
                    "mimeType": result["mime"],
                }
            )
    content.append({"type": "text", "text": json.dumps(result, ensure_ascii=False)})
    return {"content": content, "isError": False}


def _mcp_reply(message: Any, session: dict[str, Any]) -> dict[str, Any] | None:
    """Answer one JSON-RPC message; ``None`` for notifications and stray replies."""
    if not isinstance(message, dict) or not isinstance(message.get("method"), str):
        return None
    method, params = message["method"], message.get("params") or {}
    if "id" not in message:
        return None

    def reply(result: dict[str, Any]) -> dict[str, Any]:
        return {"jsonrpc": "2.0", "id": message["id"], "result": result}

    def fail(code: int, text: str) -> dict[str, Any]:
        error = {"code": code, "message": text}
        return {"jsonrpc": "2.0", "id": message["id"], "error": error}

    if not isinstance(params, dict):
        return fail(-32602, "params must be an object")
    port, token = session["port"], session["token"]
    try:
        if method == "initialize":
            client = params.get("clientInfo")
            if not isinstance(client, dict):
                client = {}
            # The server credits this name on everything the client creates.
            session["actor"] = str(client.get("name") or "mcp")
            asked = params.get("protocolVersion")
            return reply(
                {
                    "protocolVersion": asked
                    if asked in _MCP_VERSIONS
                    else _MCP_VERSIONS[0],
                    "capabilities": {"tools": {}},
                    "serverInfo": {"name": "clipgen", "version": utils.get_version()},
                    "instructions": _MCP_INSTRUCTIONS,
                }
            )
        if method == "ping":
            return reply({})
        if method == "tools/list":
            catalog = _request(port, "/agent/api/tools", token)
            if not catalog.get("ok"):
                return fail(-32603, str(catalog.get("error")))
            tools = [
                {
                    "name": tool["name"],
                    "description": tool["description"],
                    "inputSchema": tool["params"],
                    "annotations": {"readOnlyHint": not tool["writes"]},
                }
                for tool in catalog["tools"]
            ]
            return reply({"tools": tools})
        if method == "tools/call":
            name = urllib.parse.quote(str(params.get("name", "")), safe="")
            answer = _request(
                port,
                f"/agent/api/call/{name}",
                token,
                params.get("arguments") or {},
                session["actor"],
                _CALL_TIMEOUT,
            )
            if answer.get("ok"):
                return reply(_mcp_tool_result(answer.get("result")))
            if answer.get("reason") == "unknown_tool":
                return fail(-32602, str(answer.get("error")))
            # A refused or failed call is a tool result the model can read.
            answer.pop("ok", None)
            text = json.dumps(answer, ensure_ascii=False)
            content = [{"type": "text", "text": text}]
            return reply({"content": content, "isError": True})
    except OSError as exc:
        return fail(-32603, f"The clipgen server stopped answering: {exc}")
    return fail(-32601, f"Method not found: {method}")


def serve_stdio(port: int, token: str, stdin: Any, out: TextIO) -> None:
    """Serve MCP over newline-delimited JSON-RPC until *stdin* closes.

    *stdin* yields bytes lines. Tool listing and calls go to the server on
    *port*; nothing else is ever written to *out*.
    """
    session: dict[str, Any] = {"port": port, "token": token, "actor": "mcp"}
    for raw in stdin:
        text = raw.decode("utf-8", "replace").strip()
        if not text:
            continue
        answer: Any
        try:
            message = json.loads(text)
        except ValueError:
            error = {"code": -32700, "message": "Parse error"}
            answer = {"jsonrpc": "2.0", "id": None, "error": error}
        else:
            if isinstance(message, list):
                # 2025-03-26 clients may batch; answer in kind.
                answers = [_mcp_reply(item, session) for item in message]
                answer = [item for item in answers if item is not None] or None
            else:
                answer = _mcp_reply(message, session)
        if answer is not None:
            out.write(json.dumps(answer, ensure_ascii=False) + "\n")
            out.flush()
