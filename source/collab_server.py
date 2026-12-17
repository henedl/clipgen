"""Collaboration blueprint at ``/collab/``: the live channel between browsers.

Every route answers 404 while collaboration is off. ``/collab/ws`` upgrades to a
WebSocket (one per browser tab) that carries presence both ways and change
notices from the server; the state lives in ``collab``, which stays Flask-free.

The WSGI server here is Werkzeug's threaded dev server, so each socket holds its
request thread for the read loop, plus one writer thread that drains a bounded
queue. Only that writer sends, which keeps frames from interleaving.
"""

from __future__ import annotations

import json
import queue
import threading
from pathlib import Path
from typing import Any
from urllib.parse import urlsplit

import simple_websocket
from flask import Blueprint, Response, request

import agent_tools
import collab
import collab_comments
import config
import server_utils
import start_settings
from server_utils import ApiError, err, json_endpoint, ok

collab_bp = Blueprint("collab", __name__)

_OUTBOX_SIZE = 256
_MAX_MESSAGE_BYTES = 64 * 1024
# Idle sockets are pinged so a dead peer is noticed and dropped.
_PING_SECONDS = 25


@collab_bp.before_request
def _require_active() -> Any:
    if not collab.active():
        return err("Not found", 404)
    return None


class _SocketDone(Response):
    """The reply after a socket closed: Werkzeug writes it to nobody."""


def _make_sink(outbox: queue.Queue) -> collab.Sink:
    def sink(message: dict[str, Any]) -> None:
        try:
            outbox.put_nowait(message)
        except queue.Full:
            # A stalled tab loses its oldest frame; a reconnect resyncs it.
            try:
                outbox.get_nowait()
                outbox.put_nowait(message)
            except (queue.Empty, queue.Full):
                pass

    return sink


def _coalesce(messages: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Fold each sender's peer frames into one; everything else stays in order.

    A peer frame carries only the fields of one patch (`cur`, or `play`, ...),
    so the frames are merged, newest value per field, never dropped: a pause is
    sent once and must survive a cursor move queued behind it.
    """
    merged: dict[tuple[Any, Any], dict[str, Any]] = {}
    last: dict[tuple[Any, Any], int] = {}
    for index, message in enumerate(messages):
        if message.get("type") == "peer":
            key = (message.get("id"), message.get("tab"))
            # A new dict: the queued one is shared with other tabs' writers.
            merged[key] = {**merged.get(key, {}), **message}
            last[key] = index
    out: list[dict[str, Any]] = []
    for index, message in enumerate(messages):
        if message.get("type") != "peer":
            out.append(message)
            continue
        key = (message.get("id"), message.get("tab"))
        if last[key] == index:
            out.append(merged[key])
    return out


def _write(ws: simple_websocket.Server, outbox: queue.Queue) -> None:
    """Writer thread: send queued frames until the sentinel or a closed socket."""
    while True:
        batch = [outbox.get()]
        while True:
            try:
                batch.append(outbox.get_nowait())
            except queue.Empty:
                break
        done = None in batch
        try:
            for message in _coalesce([m for m in batch if m is not None]):
                ws.send(json.dumps(message, separators=(",", ":")))
                if message.get("type") == "stop":
                    done = True
        except (simple_websocket.ConnectionClosed, OSError):
            return
        if done:
            return


@collab_bp.route("/api/folders")
def api_folders() -> Any:
    """Folders a guest may open: the shared roots, or one shared folder's children."""
    path = (request.args.get("path") or "").strip()
    if not path:
        return ok(path="", parent="", folders=list(config.COLLAB_SHARED_FOLDERS))
    if not server_utils.path_is_shared(path):
        return err("That folder is not shared.", 403, reason="not_shared")
    target = Path(path).expanduser().resolve()
    try:
        children = sorted(
            str(child)
            for child in target.iterdir()
            if child.is_dir() and not child.name.startswith(".")
        )
    except OSError:
        return err("Could not read that folder.", 404)
    # Above a shared root there is only the list of roots.
    parent = str(target.parent) if server_utils.path_is_shared(target.parent) else ""
    return ok(path=str(target), parent=parent, folders=children)


_USERS_FILE = "collab_users.json"
_FEED_LIMIT = 60
_SNIPPET = 140


def _remember_user(user: dict[str, Any]) -> None:
    """Keep everyone who ever joined this host, for mentions and offline colours."""
    known = start_settings.load_config_json(_USERS_FILE, default={})
    known = known if isinstance(known, dict) else {}
    if known.get(user["id"]) == {"name": user["name"], "hue": user["hue"]}:
        return
    known[user["id"]] = {"name": user["name"], "hue": user["hue"]}
    start_settings.save_config_json(_USERS_FILE, known)


@collab_bp.route("/api/users")
def api_users() -> Any:
    """Everyone who has joined this host, online or not."""
    known = start_settings.load_config_json(_USERS_FILE, default={})
    known = known if isinstance(known, dict) else {}
    online = {user["id"] for user in collab.users()}
    return ok(
        users=[
            {
                "id": uid,
                "name": info.get("name", ""),
                "hue": info.get("hue", 0),
                "online": uid in online,
            }
            for uid, info in known.items()
            if isinstance(info, dict)
        ]
    )


@collab_bp.route("/api/activity")
def api_activity() -> Any:
    """What happened lately, newest first: comments, finished jobs, agent calls.

    Comment items come from the stored comments at read time, so they survive a
    restart and follow redaction and deletion; the rest is in memory.
    """
    items: list[dict[str, Any]] = []
    comments = collab_comments.load_comments()
    # Text and target are filled in below, for the rows that make the cut.
    for comment in comments:
        author_id = str(comment.get("created_by") or "").removeprefix("user:")
        items.append(
            {
                "id": comment["id"],
                "ts": comment.get("created", ""),
                "kind": "comment" if comment.get("root") == comment["id"] else "reply",
                "actor": comment.get("author", ""),
                "actor_id": author_id,
                "comment": comment["id"],
                "mentions": comment.get("mentions") or [],
            }
        )
        resolved = comment.get("resolved")
        if resolved:
            items.append(
                {
                    "id": comment["id"] + ":resolved",
                    "ts": resolved.get("at", ""),
                    "kind": "resolve",
                    "actor": resolved.get("by", ""),
                    "actor_id": resolved.get("by_id", ""),
                    "comment": comment["id"],
                }
            )
    items.extend(collab.recent_activity())
    for call in agent_tools.recent_activity(0):
        items.append(
            {
                "id": f"agent_{call['seq']}",
                "ts": call.get("at", ""),
                "kind": "agent",
                "actor": str(call.get("actor", "")).removeprefix("agent:"),
                "actor_id": "",
                "text": call.get("tool", ""),
                "failed": not call.get("ok", True),
                "target": {"participant": call.get("participant", "")},
            }
        )
    items.sort(key=lambda item: str(item.get("ts") or ""), reverse=True)
    items = items[:_FEED_LIMIT]
    # Placeholders cost a transcript pass per participant: only for shown rows.
    wanted = {item["comment"] for item in items if "comment" in item}
    shown = {
        comment["id"]: comment
        for comment in collab_comments.read_view(
            [c for c in comments if c["id"] in wanted], orphans=False
        )
    }
    for item in items:
        comment = shown.get(item.get("comment", ""))
        if comment is not None:
            item["text"] = str(comment.get("body") or "")[:_SNIPPET]
            item["target"] = comment.get("target")
    return ok(items=items)


def _commenter() -> dict[str, Any]:
    user = server_utils.current_user()
    if user is None:
        raise ApiError("Pick a name first.", 400, reason="no_identity")
    return user


@collab_bp.route("/api/comments")
def api_comments() -> Any:
    """Comments as shown; ``?participant=`` and ``?kind=`` narrow the list."""
    participant = request.args.get("participant", "")
    kind = request.args.get("kind", "")
    comments = [
        c
        for c in collab_comments.load_comments()
        if (
            not participant or (c.get("target") or {}).get("participant") == participant
        )
        and (not kind or (c.get("target") or {}).get("kind") == kind)
    ]
    return ok(comments=collab_comments.read_view(comments))


@collab_bp.route("/api/comments", methods=["POST"])
@json_endpoint
def api_comments_add() -> Any:
    """Start a thread (``target`` + ``body``) or reply to one (``root`` + ``body``)."""
    data = request.get_json(silent=True) or {}
    comment = collab_comments.add_comment(
        _commenter(),
        data.get("target"),
        data.get("body"),
        root=str(data.get("root") or ""),
        mentions=data.get("mentions"),
    )
    return ok(comment=collab_comments.read_view([comment])[0])


@collab_bp.route("/api/comments/<comment_id>", methods=["PATCH"])
@json_endpoint
def api_comments_edit(comment_id: str) -> Any:
    data = request.get_json(silent=True) or {}
    comment = collab_comments.edit_comment(
        comment_id, _commenter(), data.get("body"), data.get("mentions")
    )
    return ok(comment=collab_comments.read_view([comment])[0])


@collab_bp.route("/api/comments/<comment_id>", methods=["DELETE"])
@json_endpoint
def api_comments_delete(comment_id: str) -> Any:
    collab_comments.delete_comment(comment_id, _commenter())
    return ok()


@collab_bp.route("/api/comments/<comment_id>/resolve", methods=["POST"])
@json_endpoint
def api_comments_resolve(comment_id: str) -> Any:
    """Resolve or reopen a thread: ``{"resolved": bool}``."""
    data = request.get_json(silent=True) or {}
    comment = collab_comments.set_resolved(
        comment_id, _commenter(), bool(data.get("resolved", True))
    )
    return ok(comment=collab_comments.read_view([comment])[0])


# websocket=True: Werkzeug refuses an upgrade request on any other rule.
@collab_bp.route("/ws", websocket=True)
def ws_channel() -> Any:
    """Upgrade to the live channel; ``?tab=`` names the browser tab."""
    # The cross-origin hook covers writes only, so the handshake checks itself.
    origin = request.headers.get("Origin")
    if origin and urlsplit(origin).netloc != request.host:
        return err("Cross-origin request refused", 403)
    user = server_utils.current_user()
    if user is None:
        return err("Pick a name first.", 400, reason="no_identity")
    tab = request.args.get("tab", "")
    if not collab.valid_tab(tab):
        return err("Bad tab id", 400)
    try:
        ws = simple_websocket.Server.accept(
            request.environ,
            ping_interval=_PING_SECONDS,
            max_message_size=_MAX_MESSAGE_BYTES,
        )
    except (RuntimeError, simple_websocket.ConnectionError):
        return err("Expected a WebSocket upgrade", 400)

    outbox: queue.Queue = queue.Queue(maxsize=_OUTBOX_SIZE)
    sink = _make_sink(outbox)
    _remember_user(user)
    conn = collab.join(user, tab, sink)
    sink(collab.state_frame(server_utils.is_local_request(), user))
    writer = threading.Thread(
        target=_write, args=(ws, outbox), daemon=True, name="clipgen-collab-writer"
    )
    writer.start()
    try:
        while True:
            raw = ws.receive()
            try:
                patch = json.loads(raw)
            except (TypeError, ValueError):
                continue
            if isinstance(patch, dict):
                collab.update(conn, patch)
    except (simple_websocket.ConnectionClosed, OSError):
        pass
    finally:
        collab.leave(conn)
        sink_done(outbox)
        try:
            ws.close()
        except (simple_websocket.ConnectionClosed, OSError):
            pass
    return _SocketDone()


def sink_done(outbox: queue.Queue) -> None:
    """Wake the writer with its stop sentinel, making room if the queue is full."""
    while True:
        try:
            outbox.put_nowait(None)
            return
        except queue.Full:
            try:
                outbox.get_nowait()
            except queue.Empty:
                pass
