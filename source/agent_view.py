"""Tool results as the in-app loop's local model reads them.

Outside agents get a handler's result as it is. A local model has a small
window, so ``render`` turns the same result into columns and rows, drops what
the model already knows, puts totals and paging first, and cuts between rows
instead of mid-JSON. It only rearranges what the handler returned: redaction
and placeholder scrubbing have already happened there.
"""

from __future__ import annotations

import json
from collections.abc import Callable
from typing import Any

# Column name -> where a row keeps it.
_EVENT = {
    "id": "id",
    "start": "time_in",
    "end": "time_out",
    "detector": "detector",
    "type": "event_type",
    "confidence": "confidence",
    "region": "region",
    "task_id": "task_id",
}
# Times lead and line ids close a row: small models take P01:40 for a time.
_LINE = {
    "start": "start",
    "end": "end",
    "speaker": "speaker_name",
    "text": "text",
    "line_id": "segment_id",
}
_HIT = {"participant": "participant", **_LINE, "before": "before", "after": "after"}
_MARK = {
    "start": "start",
    "end": "end",
    "category": "category",
    "severity": "severity",
    "label": "label",
    "text": "text",
    "line_id": "segment_id",
    "id": "id",
}
_OBSERVATION = {
    "row": "row",
    "spans": "spans",
    "category": "category",
    "severity": "severity",
    "text": "text",
}
_MOMENT = {
    "start": "start",
    "end": "end",
    "category": "category",
    "why": "rationale",
    "score": "score",
    "line_ids": "segment_ids",
}
_PASSES = ("summary", "citations", "friction")


def cost(text: str) -> int:
    """*text*'s size in characters, a digit counted as three.

    Qwen spends a token on every digit, so plain length would let a table of
    times take twice the window that prose of the same length does. Weighted,
    every result measured 2.4 to 4.2 characters a token.
    """
    return len(text) + 2 * sum(map(text.count, "0123456789"))


def _rounded(value: Any) -> Any:
    """*value* with floats cut to three decimals: long digit runs cost tokens."""
    if isinstance(value, float):
        return int(value) if value.is_integer() else round(value, 3)
    if isinstance(value, dict):
        return {key: _rounded(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_rounded(item) for item in value]
    return value


def _text(value: Any) -> str:
    return json.dumps(
        _rounded(value), ensure_ascii=False, default=str, separators=(",", ":")
    )


def _table(rows: list[dict[str, Any]], columns: dict[str, str]) -> dict[str, Any]:
    """*rows* as columns; one empty throughout goes, a shared value is said once."""
    cells = {name: [row.get(key) for row in rows] for name, key in columns.items()}
    cells = {
        name: column
        for name, column in cells.items()
        if any(value not in (None, "", []) for value in column)
    }
    # An id or a time stays a column even when every row shares it.
    same = {
        name: column[0]
        for name, column in cells.items()
        if len(rows) > 1
        and name not in ("id", "line_id", "start", "text")
        and all(value == column[0] for value in column)
    }
    shown = [name for name in cells if name not in same]
    table: dict[str, Any] = {"every_row": same} if same else {}
    table["cols"] = shown
    table["rows"] = [[cells[name][i] for name in shown] for i in range(len(rows))]
    return table


def _missing(table: dict[str, Any], kept: int, total: int) -> dict[str, Any]:
    """How many rows are not shown, and the start or id of the first one."""
    note: dict[str, Any] = {"rows": total - kept}
    if kept < len(table["rows"]):
        for name in ("start", "id"):
            if name in table["cols"]:
                note["from"] = table["rows"][kept][table["cols"].index(name)]
                break
    return note


def _fit(
    head: dict[str, Any],
    tables: dict[str, dict[str, Any]],
    limit: int,
    totals: dict[str, int] | None = None,
    offset: int | None = None,
) -> str:
    """*head*, then *tables* with as many whole rows as fit *limit* (see ``cost``).

    The longest table gives up its last rows first. ``not_shown`` counts what
    is missing against *totals* (rows the handler left out count too). With
    *offset* the answer is one page, and ``next_offset`` names the next.
    """
    sizes = {
        name: [cost(_text(row)) + 1 for row in table["rows"]]
        for name, table in tables.items()
    }
    while True:
        answer = dict(head)
        missing = {}
        for name, table in tables.items():
            kept, total = len(sizes[name]), (totals or {}).get(name)
            total = len(table["rows"]) if total is None else total
            if kept >= total:
                continue
            if offset is not None:
                # Always moves on, even past a line too long to show.
                answer["next_offset"] = offset + max(kept, 1)
                answer["rows_left"] = total - max(kept, 1)
            else:
                missing[name] = _missing(table, kept, total)
        if missing:
            answer["not_shown"] = missing
        for name, table in tables.items():
            answer[name] = {**table, "rows": table["rows"][: len(sizes[name])]}
        text = _text(answer)
        excess = cost(text) - limit
        if excess <= 0 or not any(sizes.values()):
            return _cut(text, limit)
        while excess > 0 and any(sizes.values()):
            longest = max(sizes, key=lambda name: sum(sizes[name]))
            excess -= sizes[longest].pop()


def _head(text: str, limit: int) -> str:
    """As much of *text* from its start as costs *limit*."""
    size = len(text)
    while cost(text[:size]) > limit:
        # Aim by the average, and always shrink.
        size = min(size - 1, size * limit // cost(text[:size]))
    return text[:size]


def _cut(text: str, limit: int) -> str:
    """The last resort for a result with no rows to drop."""
    shown = _head(text, limit)
    if len(shown) == len(text):
        return text
    more = len(text) - len(shown)
    return f"{shown}… [{more} more characters cut; narrow the request]"


def _line_names(ids: list[str]) -> list[str]:
    """Line ids as the model sees them: ``P01:40`` reads as a time, ``P01#40`` not."""
    return [line_id.replace(":", "#") for line_id in ids]


def _named(row: dict[str, Any]) -> dict[str, Any]:
    """*row* with its line id as the model sees it."""
    return {**row, "segment_id": str(row.get("segment_id") or "").replace(":", "#")}


def _picked(result: dict[str, Any], *keys: str) -> dict[str, Any]:
    """The *keys* of *result* that say something."""
    return {k: result[k] for k in keys if result.get(k) not in (None, "", [], {})}


# ---- One view per tool ----


def _transcript_word(participant: dict[str, Any]) -> str:
    """One word on whether the participant's transcript can be read."""
    transcript = participant["transcript"]
    if transcript is None:
        return "transcribing" if participant.get("transcribing") else "none"
    if transcript["readable"]:
        return "readable"
    return "redacting" if transcript.get("redacting") else "unchecked"


def _project(result: dict[str, Any], args: dict[str, Any], limit: int) -> str:
    del args
    described = [d for d in result["detectors"] if d["described"]]
    head: dict[str, Any] = {
        "detectors": [d["name"] for d in described],
        "sheet_loaded": result["sheet"]["loaded"],
        "regions": {
            name: [region[key] for key in "xywh"]
            for name, region in result["regions"].items()
        },
        "mark_categories": result["mark_categories"],
    }
    if blind := [d["name"] for d in described if not d["readable"]]:
        head["not_for_read_frame"] = blind
    if not result["transcription_enabled"]:
        head["transcription_enabled"] = False
    rows = [
        {
            "id": p["id"],
            "video_seconds": p.get("duration") if p["has_video"] else None,
            "in_sheet": p["in_sheet"],
            "transcript": _transcript_word(p),
            "lines": (p["transcript"] or {}).get("segments"),
            "analyses": list((p["transcript"] or {}).get("analyses") or {}),
        }
        for p in result["participants"]
    ]
    columns = {key: key for key in rows[0]} if rows else {"id": "id"}
    return _fit(head, {"participants": _table(rows, columns)}, limit)


def _evidence(result: dict[str, Any], args: dict[str, Any], limit: int) -> str:
    del args
    head = {"totals": result["totals"], **_picked(result, "untranscribed", "hint")}
    columns = {
        "events": _EVENT,
        "transcript": _LINE,
        "marks": _MARK,
        "observations": _OBSERVATION,
    }
    tables = {
        kind: _table(
            [_named(row) for row in result[kind]]
            if kind in ("transcript", "marks")
            else result[kind],
            columns[kind],
        )
        for kind in columns
        if result.get(kind)
    }
    return _fit(head, tables, limit, result["totals"])


def _search(result: dict[str, Any], args: dict[str, Any], limit: int) -> str:
    del args
    head = {
        "total_count": result["total_count"],
        **_picked(
            result, "counts_by_participant", "unchecked", "untranscribed", "hint"
        ),
    }
    hits = [
        {
            **_named(hit),
            **{
                side: [line["text"] for line in hit[side]]
                for side in ("before", "after")
                if hit.get(side)
            },
        }
        for hit in result["results"]
    ]
    if not hits:
        return _cut(_text(head), limit)
    totals = {"results": result["matching_lines"]}
    return _fit(head, {"results": _table(hits, _HIT)}, limit, totals)


def _scan(result: dict[str, Any], args: dict[str, Any], limit: int) -> str:
    del args
    head = {k: v for k, v in result.items() if k != "events" and v != ""}
    events = result.get("events")
    if not events:
        return _cut(_text(head), limit)
    # The head already names the scan's detector, region and id.
    columns = {k: v for k, v in _EVENT.items() if k not in head}
    totals = {"events": result["events_total"]}
    return _fit(head, {"events": _table(events, columns)}, limit, totals)


def _transcript(result: dict[str, Any], args: dict[str, Any], limit: int) -> str:
    offset = args.get("offset") or 0
    return _fit(
        {"total": result["total"]},
        {"segments": _table([_named(row) for row in result["segments"]], _LINE)},
        limit,
        {"segments": max(0, result["total"] - offset)},
        offset,
    )


def _analysis(result: dict[str, Any], args: dict[str, Any], limit: int) -> str:
    kind = args.get("kind")
    made_by = result["made_by"]
    head: dict[str, Any] = {"participant": result["participant"]}
    if others := {k: maker for k, maker in made_by.items() if maker != "app"}:
        head["made_by"] = others
    pair = kind == "summary"
    asked = _PASSES[:2] if pair else [kind] if kind else _PASSES
    if absent := [k for k in asked if k not in made_by]:
        head["not_stored"] = absent
    head.update(_picked(result, "running", "queued", "failed"))
    tables: dict[str, dict[str, Any]] = {}
    if result.get("claims"):
        cited = {c["claim"]: c for c in result.get("citations") or []}
        claims = [
            {
                "claim": claim,
                "said_at": cited.get(n, {}).get("starts", []),
                "line_ids": _line_names(cited.get(n, {}).get("segment_ids", [])),
            }
            for n, claim in enumerate(result["claims"], start=1)
        ]
        columns = {key: key for key in ("claim", "said_at", "line_ids")}
        tables["summary"] = _table(claims, columns)
    if friction := result.get("friction"):
        moments = [
            {**moment, "segment_ids": _line_names(moment.get("segment_ids") or [])}
            for moment in friction["moments"]
        ]
        tables["friction"] = _table(moments, _MOMENT)
        if friction["stale"]:
            head["friction_is_older_than_the_summary"] = True
    report = result.get("report")
    if not report:
        return _fit(head, tables, limit)
    # The report takes what the rows leave, and never less than its name.
    body = _fit(head, tables, limit - len('"report":"",') - 60)
    shown = _head(report, max(0, limit - cost(body) - 60))
    if len(shown) < len(report):
        shown += f"… [{len(report) - len(shown)} more characters]"
    return body[:-1] + ',"report":' + _text(shown) + "}"


def _findings(result: dict[str, Any], args: dict[str, Any], limit: int) -> str:
    offset = args.get("offset") or 0
    rows = [
        {
            "id": item["id"],
            "date": item["created_at"][:10],
            "turns": [
                {
                    "question": turn["question"],
                    "answer": turn["answer"],
                    **_picked({"evidence": _moments(turn)}, "evidence"),
                }
                for turn in item["turns"]
                # The running turn is the one asking.
                if turn.get("answer")
            ],
        }
        for item in result["items"]
    ]
    # A whole row that never fits would vanish from every page.
    rows = [_shortened(row, limit * 3 // 4) for row in rows]
    columns = {key: key for key in ("id", "date", "turns", "shortened")}
    return _fit(
        {"total": result["total"]},
        {"findings": _table(rows, columns)},
        limit,
        {"findings": max(0, result["total"] - offset)},
        offset,
    )


def _shortened(thread: dict[str, Any], limit: int) -> dict[str, Any]:
    """*thread* within *limit*: without its evidence, then with answers cut."""
    if cost(_text(thread)) <= limit:
        return thread
    turns = [
        {"question": turn["question"], "answer": turn["answer"]}
        for turn in thread["turns"]
    ]
    room = limit // max(1, 2 * len(turns))
    if cost(_text(turns)) > limit:
        turns = [
            {key: _head(text, room - 10) + "…" for key, text in turn.items()}
            for turn in turns
        ]
    return {**thread, "turns": turns, "shortened": True}


def _moments(turn: dict[str, Any]) -> list[str]:
    """A finding's evidence, one short line per moment."""
    return [
        f"{e['participant']} {e['start']:g}-{e['end']:g}s {e.get('note', '')}".strip()
        for e in turn.get("evidence") or []
    ]


_VIEWS: dict[str, Callable[[dict[str, Any], dict[str, Any], int], str]] = {
    "get_project": _project,
    "find_evidence": _evidence,
    "search_transcript": _search,
    "get_scan": _scan,
    "get_transcript": _transcript,
    "get_analysis": _analysis,
    "list_findings": _findings,
}


def sent_args(name: str, args: dict[str, Any]) -> dict[str, Any]:
    """*args* as the handler gets them.

    A summary and its citations are read together, so asking for one fetches
    both; the view then shows only those. Line ids go back to their real form.
    """
    if name == "add_marks" and isinstance(args.get("segment_ids"), list):
        ids = [str(line_id).replace("#", ":") for line_id in args["segment_ids"]]
        return {**args, "segment_ids": ids}
    if name == "get_analysis" and args.get("kind") in ("summary", "citations"):
        return {key: value for key, value in args.items() if key != "kind"}
    return dict(args)


def render(name: str, args: dict[str, Any] | None, result: Any, limit: int) -> str:
    """*result* of tool *name* as text for the model, costing about *limit*."""
    view = _VIEWS.get(name)
    if view is None or not isinstance(result, dict) or "error" in result:
        return _cut(_text(result), limit)
    args = args or {}
    if name == "get_analysis" and args.get("kind") in ("summary", "citations"):
        args = {**args, "kind": "summary"}
        result = {k: v for k, v in result.items() if k not in ("friction", "report")}
    return view(result, args, limit)
