"""Agent blueprint: the tool registry over HTTP, at /agent/.

Every route needs the bearer token that exists while agent access is on (the
Settings switch, or a ``--serve`` / ``--mcp`` run); the token lives in this
server's record under the config dir.
"""

from __future__ import annotations

import hmac
import re
import secrets
from typing import Any

from flask import Blueprint, request

from server_utils import err, json_endpoint, ok

import agent_tools
import collab
import start_settings
import utils

agent_bp = Blueprint("agent", __name__)

_token = ""
_port = 0


def sync_access(port: int = 0) -> str:
    """Make the token and the server record match the access switch.

    On mints a token once; off forgets it, so a copied token stops working.
    *port* is given once, when the server binds. Returns the token, ``""``
    while access is off.
    """
    global _token, _port
    if port:
        _port = port
    if not utils.agent_access_on():
        _token = ""
    elif not _token:
        _token = secrets.token_urlsafe(32)
    if _port:
        start_settings.save_server_record(_port, _token, collab.local_host())
    return _token


@agent_bp.before_request
def _require_access() -> Any:
    if not utils.agent_access_on() or not _token:
        return err("Agent access is off.", 403, reason="agent_access_off")
    sent = request.headers.get("Authorization", "").encode("utf-8")
    if not hmac.compare_digest(sent, f"Bearer {_token}".encode()):
        return err("Missing or wrong agent token.", 401, reason="unauthorized")
    return None


def http_error(exc: Any) -> Any:
    """App-level handler: JSON for HTTP errors under /agent/, untouched elsewhere."""
    if not request.path.startswith("/agent/"):
        return exc
    return err(exc.description or exc.name, exc.code or 500, reason="http_error")


@agent_bp.route("/api/tools")
def api_tools() -> Any:
    """The tool catalog; ``?tier=core`` drops the extended tools."""
    return ok(tools=agent_tools.list_tools(request.args.get("tier", "")))


@agent_bp.route("/api/call/<name>", methods=["POST"])
@json_endpoint
def api_call(name: str) -> Any:
    """Run one tool; the JSON body is its arguments."""
    args = request.get_json(silent=True)
    # The actor names who to credit; never trust it for access.
    raw = request.headers.get("X-Clipgen-Actor", "").strip().lower()
    actor = re.sub(r"[^a-z0-9._-]+", "-", raw).strip("-")[:40]
    result = agent_tools.call_tool(
        name, {} if args is None else args, f"agent:{actor or 'unknown'}"
    )
    return ok(result=result)


@agent_bp.route("/api/activity")
def api_activity() -> Any:
    """Recent tool calls after the ``since`` sequence number."""
    since = request.args.get("since", 0, type=int)
    return ok(activity=agent_tools.recent_activity(since))
