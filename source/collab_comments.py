"""Comment threads on transcript lines and Screenspace, Studio, Composer and Workflows items.

The ``comments`` section of ``clipgen.json`` holds ``{"items": [comment, ...]}``.
Every call loads, changes and saves the section under one lock; nothing is kept
in memory, so another process or a permanent redaction never meets a stale copy.

A comment::

    {"id": "cmt_ab12cd34", "root": "cmt_ab12cd34", "target": {...},
     "created_by": "user:<id>", "author": "Anna", "body": "...",
     "mentions": ["<user id>"], "created": "<iso>", "edited": "<iso>",
     "resolved": {"by": "Ben", "by_id": "<id>", "at": "<iso>"}}

Threads are one level deep: a reply's ``root`` is the first comment's id, and
``resolved`` lives on the root only. Targets::

    {"kind": "transcript-segment", "id": "P07:42", "participant": "P07",
     "start": 81.2, "end": 84.0, "quote": "...", "transcribed_at": "<iso>"}
    {"kind": "screenspace-task", "id": "ss_1a2b3c4d", "participant": "P07",
     "name": "color: toolbar"}
    {"kind": "screenspace-result", "id": "ss_1a2b3c4d#3", "task": "ss_1a2b3c4d",
     "participant": "P07", "name": "...", "start": 12.5}
    {"kind": "screenspace-heatmap", "id": "ss_1a2b3c4d:static", "task": "ss_1a2b3c4d",
     "view": "static", "participant": "P07", "name": "..."}
    {"kind": "screenspace-moment", "id": "mo_ab12cd34", "participant": "P07",
     "start": 40.0, "x": 0.25, "y": 0.6}            # x/y only on a frame point
    {"kind": "studio-clip", "id": "sheet:12:P07:0", "participant": "P07",
     "start": 81.0, "end": 89.0, "quote": "P07.12"}
    {"kind": "studio-stash", "id": "stash_ab12cd34", "list": "reels", "name": "..."}
    {"kind": "composer-cut", "id": "cut_ab12cd34", "participant": "P07",
     "start": 12.0, "end": 18.5, "quote": "export hunt"}
    {"kind": "composer-moment", "id": "mo_ab12cd34", "participant": "P07",
     "start": 40.0, "x": 0.25, "y": 0.6}            # x/y only on a frame point
    {"kind": "workflow-node", "id": "bp_ab12cd34:n_x1y2", "blueprint": "bp_ab12cd34",
     "name": "Video source"}

Every target that has a time keeps it as ``start``, so export and labels share
one field. A studio clip is named by the client: queues live in the browser.

Segment ids are positional, so a re-transcription reuses ``P07:42`` for other
speech. ``transcribed_at`` pins the anchor to one transcription;
:func:`reanchor_segments` moves it by time overlap, and an anchor it cannot move
is an orphan that still shows its ``quote``.

Lock order: the transcripts manifest lock, then this module's lock. Readers that
need placeholders load the comments first and release the lock before asking.
"""

from __future__ import annotations

import math
import re
import threading
import uuid
from collections.abc import Callable, Iterable
from datetime import UTC, datetime
from typing import Any

import manifest
import redact
from server_utils import ApiError

_SECTION = "comments"
KINDS = (
    "transcript-segment",
    "screenspace-task",
    "screenspace-result",
    "screenspace-heatmap",
    "screenspace-moment",
    "studio-clip",
    "studio-stash",
    "composer-cut",
    "composer-moment",
    "workflow-node",
)
HEATMAP_VIEWS = ("static", "heatmap_gif", "heatmap_rolling_gif")
MAX_BODY = 4000
_MAX_QUOTE = 300
_USER_ID = re.compile(r"^[0-9a-f]{16}$")
_PARTICIPANT = re.compile(r"^[A-Za-z][\w-]{0,63}$")
# The Studio queue key: a sheet cell segment, or an intake event, mark or cut.
_CLIP_ID = re.compile(
    r"^(sheet:\d+:[A-Za-z][\w-]*:\d+|(screenspace|transcript-mark|composer):[\w:.-]{1,80})$"
)
_STASH_ID = re.compile(r"^a?stash_[0-9a-f]{1,32}$")

# Kinds that hang off a Screenspace task, and turn orphan when it is dismissed.
_ON_TASK = ("screenspace-task", "screenspace-result", "screenspace-heatmap")

_lock = threading.Lock()

# Set by server.py: lines by id, one task, stash, Composer cut or Workflows node.
_segment_lookup: Callable[[str], dict[str, dict[str, Any]]] | None = None
_task_lookup: Callable[..., dict[str, Any] | None] | None = None
_stash_lookup: Callable[[str], dict[str, Any] | None] | None = None
_cut_lookup: Callable[[str], dict[str, Any] | None] | None = None
_node_lookup: Callable[[str, str], dict[str, Any] | None] | None = None
_placeholders: Callable[[str], dict[str, str]] | None = None


def configure(
    *,
    segments: Callable[[str], dict[str, dict[str, Any]]],
    task: Callable[..., dict[str, Any] | None],
    stash: Callable[[str], dict[str, Any] | None],
    cut: Callable[[str], dict[str, Any] | None],
    node: Callable[[str, str], dict[str, Any] | None],
    placeholders: Callable[[str], dict[str, str]],
) -> None:
    """Wire the lookups that live in each tool's server code."""
    global _segment_lookup, _task_lookup, _stash_lookup, _cut_lookup, _node_lookup
    global _placeholders
    _segment_lookup = segments
    _task_lookup = task
    _stash_lookup = stash
    _cut_lookup = cut
    _node_lookup = node
    _placeholders = placeholders


def _now() -> str:
    return datetime.now(UTC).isoformat()


def _load() -> list[dict[str, Any]]:
    data = manifest.load_manifest_section(_SECTION, default={})
    items = data.get("items") if isinstance(data, dict) else None
    return [item for item in items or [] if isinstance(item, dict)]


def _save(items: list[dict[str, Any]]) -> None:
    manifest.save_manifest_section(_SECTION, {"items": items} if items else None)


def load_comments() -> list[dict[str, Any]]:
    """Every stored comment, oldest first."""
    with _lock:
        return _load()


def _clean_body(body: Any) -> str:
    text = str(body or "").strip()
    if not text:
        raise ApiError("Write something first.")
    if len(text) > MAX_BODY:
        raise ApiError(f"A comment holds at most {MAX_BODY} characters.")
    return text


def _clean_mentions(mentions: Any) -> list[str]:
    if not isinstance(mentions, list):
        return []
    seen: list[str] = []
    for item in mentions:
        if isinstance(item, str) and _USER_ID.match(item) and item not in seen:
            seen.append(item)
    return seen


def _time(value: Any, what: str) -> float:
    """A finite, non-negative number of seconds."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ApiError(f"The {what} needs a time.")
    if not math.isfinite(value) or value < 0:
        raise ApiError(f"The {what} needs a time.")
    return round(float(value), 3)


def _participant(target: dict[str, Any]) -> str:
    participant = str(target.get("participant") or "")
    if not _PARTICIPANT.match(participant):
        raise ApiError("Unknown participant.")
    return participant


def _line_target(target: dict[str, Any], target_id: str) -> dict[str, Any]:
    participant = str(target.get("participant") or "")
    lines = _segment_lookup(participant) if _segment_lookup else {}
    found = lines.get(target_id)
    if found is None:
        raise ApiError("That line no longer exists.", 404)
    return {
        "kind": "transcript-segment",
        "id": target_id,
        "participant": participant,
        "start": found["start"],
        "end": found["end"],
        "quote": str(found.get("text") or "")[:_MAX_QUOTE],
        "transcribed_at": str(found.get("transcribed_at") or ""),
    }


def _task_target(target: dict[str, Any], target_id: str) -> dict[str, Any]:
    task = _task_lookup(target_id) if _task_lookup else None
    if task is None:
        raise ApiError("That scan no longer exists.", 404)
    return {
        "kind": "screenspace-task",
        "id": target_id,
        "participant": str(task.get("participant") or ""),
        "name": str(task.get("name") or ""),
    }


def _result_target(target: dict[str, Any], target_id: str) -> dict[str, Any]:
    task_id, _, index = target_id.rpartition("#")
    if not task_id or not index.isdigit():
        raise ApiError("Unknown comment target.")
    found = _task_lookup(task_id, int(index)) if _task_lookup else None
    if found is None or "start" not in found:
        raise ApiError("That result no longer exists.", 404)
    return {
        "kind": "screenspace-result",
        "id": target_id,
        "task": task_id,
        "participant": str(found.get("participant") or ""),
        "name": str(found.get("name") or ""),
        "start": found["start"],
    }


def _heatmap_target(target: dict[str, Any], target_id: str) -> dict[str, Any]:
    task_id, _, view = target_id.rpartition(":")
    if not task_id or view not in HEATMAP_VIEWS:
        raise ApiError("Unknown comment target.")
    task = _task_lookup(task_id) if _task_lookup else None
    if task is None:
        raise ApiError("That scan no longer exists.", 404)
    return {
        "kind": "screenspace-heatmap",
        "id": target_id,
        "task": task_id,
        "view": view,
        "participant": str(task.get("participant") or ""),
        "name": str(task.get("name") or ""),
    }


def _moment_target(target: dict[str, Any], _target_id: str) -> dict[str, Any]:
    """A time on the timeline, or a point on the frame at that time."""
    stored: dict[str, Any] = {
        "kind": target["kind"],
        "id": f"mo_{uuid.uuid4().hex[:8]}",
        "participant": _participant(target),
        "start": _time(target.get("start"), "comment"),
    }
    if target.get("x") is None and target.get("y") is None:
        return stored
    for axis in ("x", "y"):
        value = target.get(axis)
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ApiError("A frame point needs x and y.")
        if not math.isfinite(value):
            raise ApiError("A frame point needs x and y.")
        stored[axis] = round(min(max(float(value), 0.0), 1.0), 4)
    return stored


def _clip_target(target: dict[str, Any], target_id: str) -> dict[str, Any]:
    if not _CLIP_ID.match(target_id):
        raise ApiError("Unknown comment target.")
    start = _time(target.get("start"), "clip")
    end = _time(target.get("end"), "clip")
    if end < start:
        raise ApiError("The clip ends before it starts.")
    return {
        "kind": "studio-clip",
        "id": target_id,
        "participant": _participant(target),
        "start": start,
        "end": end,
        "quote": str(target.get("label") or "")[:_MAX_QUOTE],
    }


def _stash_target(target: dict[str, Any], target_id: str) -> dict[str, Any]:
    stash = (
        _stash_lookup(target_id)
        if _stash_lookup and _STASH_ID.match(target_id)
        else None
    )
    if stash is None:
        raise ApiError("That stash no longer exists.", 404)
    return {
        "kind": "studio-stash",
        "id": target_id,
        "list": str(stash.get("list") or ""),
        "name": str(stash.get("name") or ""),
    }


def _cut_target(target: dict[str, Any], target_id: str) -> dict[str, Any]:
    cut = _cut_lookup(target_id) if _cut_lookup and target_id else None
    if cut is None:
        raise ApiError("That cut no longer exists.", 404)
    return {
        "kind": "composer-cut",
        "id": target_id,
        "participant": str(cut.get("participant") or ""),
        "start": cut["start"],
        "end": cut["end"],
        "quote": str(cut.get("label") or "")[:_MAX_QUOTE],
    }


def _split_node_id(target_id: str) -> tuple[str, str]:
    blueprint, _, node = target_id.partition(":")
    return blueprint, node


def _node_target(target: dict[str, Any], target_id: str) -> dict[str, Any]:
    blueprint, node_id = _split_node_id(target_id)
    if not blueprint or not node_id:
        raise ApiError("Unknown comment target.")
    node = _node_lookup(blueprint, node_id) if _node_lookup else None
    if node is None:
        raise ApiError("That node no longer exists.", 404)
    return {
        "kind": "workflow-node",
        "id": target_id,
        "blueprint": blueprint,
        "name": str(node.get("name") or ""),
    }


_RESOLVERS: dict[str, Callable[[dict[str, Any], str], dict[str, Any]]] = {
    "transcript-segment": _line_target,
    "screenspace-task": _task_target,
    "screenspace-result": _result_target,
    "screenspace-heatmap": _heatmap_target,
    "screenspace-moment": _moment_target,
    "studio-clip": _clip_target,
    "studio-stash": _stash_target,
    "composer-cut": _cut_target,
    "composer-moment": _moment_target,
    "workflow-node": _node_target,
}


def _resolve_target(target: Any) -> dict[str, Any]:
    """Build the stored target from the server's own view of the thing named."""
    if not isinstance(target, dict) or target.get("kind") not in KINDS:
        raise ApiError("Unknown comment target.")
    return _RESOLVERS[target["kind"]](target, str(target.get("id") or ""))


def _find(items: list[dict[str, Any]], comment_id: str) -> dict[str, Any]:
    for item in items:
        if item.get("id") == comment_id:
            return item
    raise ApiError("That comment no longer exists.", 404)


def _own(comment: dict[str, Any], user: dict[str, Any]) -> None:
    if comment.get("created_by") != f"user:{user['id']}":
        raise ApiError("Only its author can change a comment.", 403)


def add_comment(
    user: dict[str, Any],
    target: Any,
    body: Any,
    root: str = "",
    mentions: Any = None,
) -> dict[str, Any]:
    """Start a thread on *target*, or reply in the thread whose first comment is *root*."""
    text = _clean_body(body)
    comment: dict[str, Any] = {
        "id": f"cmt_{uuid.uuid4().hex[:8]}",
        "created_by": f"user:{user['id']}",
        "author": user["name"],
        "body": text,
        "mentions": _clean_mentions(mentions),
        "created": _now(),
    }
    # Resolved before the lock: the lookups take other blueprints' locks.
    fresh_target = None if root else _resolve_target(target)
    with _lock:
        items = _load()
        if root:
            first = _find(items, root)
            if first.get("root") != first.get("id"):
                raise ApiError("Reply to the first comment of a thread.")
            comment["root"] = root
            comment["target"] = dict(first["target"])
            # A reply reopens a resolved thread.
            first.pop("resolved", None)
        else:
            comment["root"] = comment["id"]
            comment["target"] = fresh_target
        items.append(comment)
        _save(items)
    return comment


def edit_comment(
    comment_id: str, user: dict[str, Any], body: Any, mentions: Any = None
) -> dict[str, Any]:
    """Replace a comment's text; only its author may."""
    text = _clean_body(body)
    with _lock:
        items = _load()
        comment = _find(items, comment_id)
        _own(comment, user)
        comment["body"] = text
        comment["mentions"] = _clean_mentions(mentions)
        comment["edited"] = _now()
        _save(items)
        return comment


def delete_comment(comment_id: str, user: dict[str, Any]) -> None:
    """Remove a comment; a thread's first comment must have no replies left."""
    with _lock:
        items = _load()
        comment = _find(items, comment_id)
        _own(comment, user)
        replies = [
            c
            for c in items
            if c.get("root") == comment_id and c.get("id") != comment_id
        ]
        if replies:
            raise ApiError("Others replied here. Resolve it instead.", 409)
        _save([c for c in items if c.get("id") != comment_id])


def set_resolved(
    comment_id: str, user: dict[str, Any], resolved: bool
) -> dict[str, Any]:
    """Resolve or reopen a thread; anyone may, on its first comment."""
    with _lock:
        items = _load()
        comment = _find(items, comment_id)
        if comment.get("root") != comment.get("id"):
            raise ApiError("Resolve the first comment of a thread.")
        if resolved:
            comment["resolved"] = {
                "by": user["name"],
                "by_id": user["id"],
                "at": _now(),
            }
        else:
            comment.pop("resolved", None)
        _save(items)
        return comment


def reanchor_segments(
    participant: str, segments: Iterable[tuple[str, float, float]], transcribed_at: str
) -> int:
    """Move a participant's line anchors onto a new transcription by time overlap.

    *segments* are the new ``(id, start, end)`` triples. An anchor moves to the
    line covering most of its old span when that is at least half of it;
    otherwise it keeps its old stamp and reads as an orphan. Returns the count moved.
    """
    fresh = list(segments)
    moved = 0
    with _lock:
        items = _load()
        for comment in items:
            target = comment.get("target") or {}
            if (
                target.get("kind") != "transcript-segment"
                or target.get("participant") != participant
                or target.get("transcribed_at") == transcribed_at
            ):
                continue
            start = float(target.get("start") or 0.0)
            end = float(target.get("end") or start)
            span = max(end - start, 0.001)
            best_id, best_overlap = "", 0.0
            for seg_id, seg_start, seg_end in fresh:
                overlap = min(end, seg_end) - max(start, seg_start)
                if overlap > best_overlap:
                    best_id, best_overlap = seg_id, overlap
            if best_id and best_overlap >= span / 2:
                target["id"] = best_id
                target["transcribed_at"] = transcribed_at
                moved += 1
        if moved:
            _save(items)
    return moved


def scrub_strings(sub: Callable[[str], str]) -> int:
    """Permanent redaction: rewrite stored comment text under this module's lock."""
    with _lock:
        items = _load()
        changed = redact.scrub_in_place(items, sub)
        if changed:
            _save(items)
        return changed


def read_view(
    comments: list[dict[str, Any]], orphans: bool = True
) -> list[dict[str, Any]]:
    """Comments as a page shows them: placeholders applied, orphans flagged.

    A body is free text written by someone who saw the real names, so it gets
    the same read-time placeholders as agent output. ``redacted`` marks a comment
    whose shown text differs from the stored one; editing that is refused.
    Placeholders and lines are fetched once per participant. ``orphans=False``
    skips the orphan flag for readers that never show it.
    """
    by_participant: dict[str, dict[str, str]] = {}
    lines_by_participant: dict[str, dict[str, dict[str, Any]]] = {}
    tasks_alive: dict[str, bool] = {}
    view: list[dict[str, Any]] = []
    for comment in comments:
        shown = dict(comment)
        target = dict(comment.get("target") or {})
        shown["target"] = target
        participant = str(target.get("participant") or "")
        if participant and _placeholders is not None:
            if participant not in by_participant:
                by_participant[participant] = _placeholders(participant)
            placeholders = by_participant[participant]
            if placeholders:
                body = redact.scrub_text(str(comment.get("body") or ""), placeholders)
                quote = redact.scrub_text(str(target.get("quote") or ""), placeholders)
                shown["redacted"] = body != comment.get("body") or quote != target.get(
                    "quote", ""
                )
                shown["body"] = body
                if "quote" in target:
                    target["quote"] = quote
        if not orphans:
            view.append(shown)
            continue
        kind = target.get("kind")
        if kind == "transcript-segment" and _segment_lookup is not None:
            if participant not in lines_by_participant:
                lines_by_participant[participant] = _segment_lookup(participant)
            live = lines_by_participant[participant].get(str(target.get("id") or ""))
            shown["orphan"] = live is None or str(
                live.get("transcribed_at") or ""
            ) != str(target.get("transcribed_at") or "")
        elif kind in _ON_TASK and _task_lookup is not None:
            task_id = str(target.get("task") or target.get("id") or "")
            if task_id not in tasks_alive:
                tasks_alive[task_id] = _task_lookup(task_id) is not None
            shown["orphan"] = not tasks_alive[task_id]
        elif kind == "studio-stash" and _stash_lookup is not None:
            shown["orphan"] = _stash_lookup(str(target.get("id") or "")) is None
        elif kind == "composer-cut" and _cut_lookup is not None:
            shown["orphan"] = _cut_lookup(str(target.get("id") or "")) is None
        elif kind == "workflow-node" and _node_lookup is not None:
            node_ref = _split_node_id(str(target.get("id") or ""))
            shown["orphan"] = _node_lookup(*node_ref) is None
        else:
            shown["orphan"] = False
        view.append(shown)
    return view
