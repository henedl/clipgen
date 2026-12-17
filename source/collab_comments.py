"""Comment threads on transcript lines and Screenspace tasks.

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

Segment ids are positional, so a re-transcription reuses ``P07:42`` for other
speech. ``transcribed_at`` pins the anchor to one transcription;
:func:`reanchor_segments` moves it by time overlap, and an anchor it cannot move
is an orphan that still shows its ``quote``.

Lock order: the transcripts manifest lock, then this module's lock. Readers that
need placeholders load the comments first and release the lock before asking.
"""

from __future__ import annotations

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
KINDS = ("transcript-segment", "screenspace-task")
MAX_BODY = 4000
_MAX_QUOTE = 300
_USER_ID = re.compile(r"^[0-9a-f]{16}$")

_lock = threading.Lock()

# Set by server.py: a participant's lines by id, and one task or None when gone.
_segment_lookup: Callable[[str], dict[str, dict[str, Any]]] | None = None
_task_lookup: Callable[[str], dict[str, Any] | None] | None = None
_placeholders: Callable[[str], dict[str, str]] | None = None


def configure(
    *,
    segments: Callable[[str], dict[str, dict[str, Any]]],
    task: Callable[[str], dict[str, Any] | None],
    placeholders: Callable[[str], dict[str, str]],
) -> None:
    """Wire the lookups that live in the Transcripts and Screenspace blueprints."""
    global _segment_lookup, _task_lookup, _placeholders
    _segment_lookup = segments
    _task_lookup = task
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


def _resolve_target(target: Any) -> dict[str, Any]:
    """Build the stored target from the server's own view of the thing named."""
    if not isinstance(target, dict) or target.get("kind") not in KINDS:
        raise ApiError("Unknown comment target.")
    target_id = str(target.get("id") or "")
    if target["kind"] == "transcript-segment":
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
    task = _task_lookup(target_id) if _task_lookup else None
    if task is None:
        raise ApiError("That scan no longer exists.", 404)
    return {
        "kind": "screenspace-task",
        "id": target_id,
        "participant": str(task.get("participant") or ""),
        "name": str(task.get("name") or ""),
    }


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
        if target.get("kind") == "transcript-segment" and _segment_lookup is not None:
            if participant not in lines_by_participant:
                lines_by_participant[participant] = _segment_lookup(participant)
            live = lines_by_participant[participant].get(str(target.get("id") or ""))
            shown["orphan"] = live is None or str(
                live.get("transcribed_at") or ""
            ) != str(target.get("transcribed_at") or "")
        elif target.get("kind") == "screenspace-task" and _task_lookup is not None:
            shown["orphan"] = _task_lookup(str(target.get("id") or "")) is None
        view.append(shown)
    return view
