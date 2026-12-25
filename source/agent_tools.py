"""Agent tool registry: what an AI agent can do in clipgen, described once.

Handlers run inside the server process and call the functions the routes call,
so the blueprints' in-memory manifests stay the only writers. Every transport
(HTTP, CLI, MCP, the in-app loop) goes through ``call_tool``. Blueprints are
imported inside handlers, which keeps this module cheap to import.

Transcript text always leaves through the strict redaction view: every known
detection and study term is a placeholder, whatever the participant's switch.
Whether an unchecked transcript leaves at all is the researcher's setting
(``REQUIRE_REDACTION_FOR_AGENTS``); no agent can agree on their behalf.
"""

from __future__ import annotations

import collections
import functools
import math
import re
import threading
import time
import traceback
from datetime import UTC, datetime
from typing import Any

from server_utils import ApiError, mtime_or_zero

import agent_loop
import collab
import config
import llm_client
import start_settings
import utils

_KINDS = ("events", "transcript", "marks", "observations")
_FRAME_CACHE_FILES = 50
_SCAN_ENDED = ("completed", "failed", "cancelled")
_EVENT_KEYS = (
    "id",
    "detector",
    "event_type",
    "time_in",
    "time_out",
    "confidence",
    "region",
    "task_id",
)
_FINDING_KEYS = (
    "question",
    "status",
    "answer",
    "evidence",
    "artifacts",
    "model",
    "created_by",
    "error",
    "created_at",
    "finished_at",
)
_LINE_KEYS = ("segment_id", "start", "end", "text", "speaker_name")
_ANALYSIS_KINDS = ("summary", "citations", "friction", "report")

_activity: collections.deque[dict[str, Any]] = collections.deque(maxlen=200)
_activity_lock = threading.Lock()
_activity_seq = 0

_JSON_TYPES: dict[str, Any] = {
    "object": dict,
    "array": list,
    "string": str,
    "boolean": bool,
    "number": (int, float),
    "integer": int,
}


def check_args(schema: dict[str, Any], value: Any, where: str = "arguments") -> None:
    """Validate *value* against the JSON Schema subset the registry uses."""

    def fail(text: str) -> ApiError:
        return ApiError(f"{where} {text}", reason="bad_args")

    kind = schema.get("type", "")
    if kind:
        # bool is an int in Python; never read it as a number.
        numeric = kind in ("number", "integer")
        if not isinstance(value, _JSON_TYPES[kind]) or (
            numeric and isinstance(value, bool)
        ):
            raise fail(f"must be of type {kind}")
        # JSON lets NaN and 1e999 through; neither is a usable time or count.
        if numeric and not math.isfinite(value):
            raise fail("must be a finite number")
    if "enum" in schema and value not in schema["enum"]:
        raise fail(f"must be one of {schema['enum']}")
    if "minimum" in schema and value < schema["minimum"]:
        raise fail(f"must be at least {schema['minimum']}")
    if "maximum" in schema and value > schema["maximum"]:
        raise fail(f"must be at most {schema['maximum']}")
    if "exclusiveMinimum" in schema and value <= schema["exclusiveMinimum"]:
        raise fail(f"must be greater than {schema['exclusiveMinimum']}")
    if "minLength" in schema and len(value) < schema["minLength"]:
        raise fail("must not be empty")
    if "minItems" in schema and len(value) < schema["minItems"]:
        raise fail(f"needs at least {schema['minItems']} item(s)")
    if "maxItems" in schema and len(value) > schema["maxItems"]:
        raise fail(f"takes at most {schema['maxItems']} items")
    if kind == "array" and "items" in schema:
        for i, item in enumerate(value):
            check_args(schema["items"], item, f"{where}[{i}]")
    if kind == "object":
        properties = schema.get("properties", {})
        for name in schema.get("required", []):
            if name not in value:
                raise fail(f"needs '{name}'")
        for name, item in value.items():
            if name in properties:
                check_args(properties[name], item, f"{where}.{name}")
            elif schema.get("additionalProperties") is False:
                known = ", ".join(sorted(properties))
                raise fail(f"has no field '{name}'; known fields: {known}")


def _detector_schema(name: str) -> dict[str, Any]:
    """Parameter schema of a described detector; ApiError otherwise."""
    import screenspace

    tool = screenspace.TOOLS.get(name)
    schema = screenspace.tool_param_schema(tool) if tool else None
    if schema is None:
        described = sorted(n for n, t in screenspace.TOOLS.items() if t.param_schema)
        raise ApiError(
            f"Unknown detector '{name}'; choose one of {described}",
            reason="bad_args",
        )
    return schema


@functools.lru_cache(maxsize=256)
def _video_props(path: str, mtime_ns: int) -> dict[str, Any]:
    """Probed width, height and duration; *mtime_ns* only keys the cache."""
    import video

    del mtime_ns
    return video.probe_video_properties(path) or {}


def _get_project(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace
    import screenspace_server
    import server
    import transcripts_server

    del args, actor
    transcripts = transcripts_server.transcript_states()
    pending = transcripts_server.untranscribed()
    screenspace_server._refresh_participants()
    participants: list[dict[str, Any]] = []
    for record in list(screenspace_server._participants):
        pid = record["id"]
        entry: dict[str, Any] = {
            "id": pid,
            "has_video": bool(record.get("has_video")),
            "in_sheet": bool(record.get("in_sheet")),
            "transcript": (
                {**transcripts[pid], "readable": not _screen_needed(transcripts[pid])}
                if pid in transcripts
                else None
            ),
        }
        if pending.get(pid, "none") != "none":
            entry["transcribing"] = True
        if entry["has_video"]:
            paths = screenspace_server._participant_video_paths(pid)
            entry["duration"] = round(
                sum(
                    float(_video_props(p, mtime_or_zero(p)).get("duration") or 0.0)
                    for p in paths
                ),
                3,
            )
        participants.append(entry)
    regions: dict[str, dict[str, Any]] = {}
    with screenspace_server._manifest_lock:
        for name, region in screenspace_server._manifest.get("regions", {}).items():
            regions[name] = {k: round(float(region.get(k, 0.0)), 4) for k in "xywh"}
            # Agents may only replace regions that carry their own tag.
            if region.get("created_by"):
                regions[name]["created_by"] = region["created_by"]
    return {
        "input_dir": str(utils.get_effective_input_dir()),
        "output_dir": str(utils.get_effective_output_dir()),
        "sheet": {
            "loaded": server._sheet_context is not None,
            "label": server._spreadsheet_label(),
        },
        "participants": participants,
        "regions": regions,
        "mark_categories": {
            key: spec.get("label", key) for key, spec in config.MARK_CATEGORIES.items()
        },
        "detectors": [
            {
                "name": name,
                "described": bool(tool.param_schema),
                "readable": bool(tool.score_key),
                "ai": tool.uses_ai,
            }
            for name, tool in screenspace.TOOLS.items()
        ],
        "ai_enabled": not utils.ai_blocked("ai"),
        "transcription_enabled": not utils.ai_blocked("transcription"),
    }


def _describe_detector(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace

    del actor
    name = args["detector"]
    schema = _detector_schema(name)
    tool = screenspace.TOOLS[name]
    return {
        "name": name,
        "readable": bool(tool.score_key),
        "ai": tool.uses_ai,
        "fast_scan": tool.fast_scan_description,
        "params": schema,
    }


def _read_frame(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace_server

    del actor
    parameters = args.get("parameters") or {}
    # A read needs no target yet: the reading is how an agent picks one.
    schema = {**_detector_schema(args["detector"]), "required": []}
    check_args(schema, parameters, "parameters")
    body: dict[str, Any] = {"tool": args["detector"], "parameters": parameters}
    rect = args.get("rect")
    if rect:
        body["rect"] = ",".join(str(rect[k]) for k in "xywh")
    elif args.get("region"):
        body["region"] = args["region"]
    else:
        body["region_ref"] = {"source": "full_frame"}
    return screenspace_server.read_frame(args["participant"], args["timestamp"], body)


def _get_frame(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace_server

    del actor
    participant, ts = args["participant"], args["timestamp"]
    width = args.get("width", 1280)
    rect = args.get("rect")
    if rect and (rect["w"] <= 0 or rect["h"] <= 0):
        raise ApiError("arguments.rect needs a width and a height", reason="bad_args")
    if rect and (rect["x"] + rect["w"] > 1 or rect["y"] + rect["h"] > 1):
        raise ApiError("arguments.rect reaches past the frame", reason="bad_args")
    crop = tuple(rect[key] for key in "xywh") if rect else None
    data = screenspace_server.frame_jpeg(participant, ts, width, crop)
    folder = start_settings.config_dir() / "agent_frames"
    folder.mkdir(parents=True, exist_ok=True)
    safe = re.sub(r"[^A-Za-z0-9_-]+", "_", participant)
    # A crop gets its own file, named by its rect.
    zoom = "_" + "-".join(str(round(value * 1000)) for value in crop) if crop else ""
    path = folder / f"{safe}_{round(ts * 1000)}_{width}{zoom}.jpg"
    path.write_bytes(data)
    # Keep the folder small: the newest frames only.
    kept = sorted(folder.glob("*.jpg"), key=lambda p: p.stat().st_mtime, reverse=True)
    for old in kept[_FRAME_CACHE_FILES:]:
        old.unlink(missing_ok=True)
    return {"path": str(path), "mime": "image/jpeg", "bytes": len(data)}


def _find_evidence(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import overview
    import redact
    import screenspace_server
    import server
    import transcripts_server

    del actor
    pid, start, end = args["participant"], args["start"], args["end"]
    if end <= start:
        raise ApiError("arguments.end must be greater than start", reason="bad_args")
    kinds = args.get("kinds") or list(_KINDS)
    limit = args.get("limit", 50)
    offsets = overview.lane_offsets().get(pid, {})
    base = offsets.get("screenspace", 0.0)

    def window(lane: str) -> tuple[float, float]:
        """The asked window in *lane*'s own time; the window is video time."""
        shift = offsets.get(lane, 0.0) - base
        return start - shift, end - shift

    found: dict[str, list[dict[str, Any]]] = {}
    if "events" in kinds:
        _version, events = screenspace_server._events_payload(
            {"participant": pid, "excluded": "false"}, None
        )
        found["events"] = [
            {key: event.get(key) for key in _EVENT_KEYS}
            for event in events or []
            # Point events have time_out == time_in; one at start belongs.
            if event.get("time_in", 0.0) < end
            and (event.get("time_out") or event.get("time_in", 0.0)) >= start
        ]
    lo, hi = window("transcript")
    # Lines and the marks that quote them carry transcript text.
    state = transcripts_server.transcript_states().get(pid) or {}
    if state and {"transcript", "marks"} & set(kinds):
        _require_screened(pid, state)
    rows = transcripts_server.segments_between(pid, lo, hi, strict=True)
    if "transcript" in kinds:
        found["transcript"] = [{key: row[key] for key in _LINE_KEYS} for row in rows]
    if "marks" in kinds:
        # A mark quotes its line: take the strict text, not the page's.
        shown = {row["segment_id"]: row["text"] for row in rows}
        # Its label is the researcher's free text; hide known names there too.
        hidden = transcripts_server._agent_placeholders(pid, strict=True)
        found["marks"] = [
            {
                **{
                    key: mark.get(key)
                    for key in (
                        "id",
                        "segment_id",
                        "category",
                        "severity",
                        "start",
                        "end",
                    )
                },
                "label": redact.scrub_text(mark.get("label") or "", hidden) or None,
                "text": shown.get(mark.get("segment_id"), ""),
            }
            for mark in transcripts_server.marks_for_participant(pid)
            if mark.get("start", 0.0) < hi and mark.get("end", 0.0) > lo
        ]
    if "observations" in kinds:
        lo, hi = window("sheet")
        found["observations"] = [
            {key: row[key] for key in ("row", "category", "severity", "text", "spans")}
            for row in server._sheet_observation_rows()
            if row["participant"] == pid
            and any(s < hi and e > lo for s, e in row["spans"])
        ]
    result: dict[str, Any] = {
        "participant": pid,
        "start": start,
        "end": end,
        "redacted": bool(state.get("redacted")),
        "totals": {kind: len(rows) for kind, rows in found.items()},
    }
    if offsets:
        result["lane_offsets"] = offsets
    if not state and {"transcript", "marks"} & set(kinds):
        result.update(_transcript_hint([pid]))
    for kind, rows in found.items():
        result[kind] = rows[:limit]
    return utils.sanitize_floats(result)


def _search_transcript(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import transcripts_server

    del actor
    # An empty needle would match every line.
    if not args["query"].strip():
        raise ApiError("arguments.query is blank", reason="bad_args")
    states = transcripts_server.transcript_states()
    only = args.get("participant", "")
    if only in states:
        _require_screened(only, states[only])
    results, counts = transcripts_server.search_segments(
        args["query"].strip(), only, args.get("context", 0), strict=True
    )
    # A study-wide search leaves these out; naming only hits would leak them.
    unchecked = [] if only else sorted(p for p in states if _screen_needed(states[p]))
    counts = {pid: n for pid, n in counts.items() if pid not in unchecked}
    results = [row for row in results if row["participant"] not in unchecked]
    answer: dict[str, Any] = {
        "query": args["query"].strip(),
        "total_count": sum(counts.values()),
        "counts_by_participant": counts,
        "redacted": {pid: bool(states.get(pid, {}).get("redacted")) for pid in counts},
        "matching_lines": len(results),
        "results": results[: args.get("limit", 50)],
    }
    if only not in states:
        answer.update(_transcript_hint([only] if only else None))
    if unchecked:
        answer["unchecked"] = unchecked
        left_out = f"Not searched: Redact has not checked {', '.join(unchecked)}."
        hint = f"{left_out} Tell the researcher. {answer.get('hint', '')}"
        answer["hint"] = hint.strip()
    return answer


def _transcript_hint(pids: list[str] | None = None) -> dict[str, Any]:
    """Which of *pids* (all when None) lack a transcript, and what to do."""
    import transcripts_server

    missing = {
        pid: status
        for pid, status in transcripts_server.untranscribed().items()
        if pids is None or pid in pids
    }
    if not missing:
        return {}
    busy = ", ".join(sorted(p for p, s in missing.items() if s != "none"))
    idle = ", ".join(sorted(p for p, s in missing.items() if s == "none"))
    hints = []
    if busy:
        hints.append(f"Transcribing {busy}; check get_project later.")
    if idle and utils.ai_blocked("transcription"):
        hints.append(
            f"No transcript for {idle}. Transcription is off; ask the researcher."
        )
    elif idle:
        hints.append(f"No transcript for {idle}. Call start_transcription to make one.")
    return {"untranscribed": missing, "hint": " ".join(hints)}


def _transcript_state(pid: str) -> dict[str, Any]:
    """The participant's transcript state; ApiError when there is none."""
    import transcripts_server

    state = transcripts_server.transcript_states().get(pid)
    if state is None:
        hint = _transcript_hint([pid]).get("hint") or f"No transcript for {pid}."
        raise ApiError(hint, 404, reason="not_found")
    return state


def _screen_needed(state: dict[str, Any]) -> bool:
    """True when the setting requires a Redact pass this transcript lacks."""
    return config.REQUIRE_REDACTION_FOR_AGENTS and not state.get("screened")


def _redact_blocker() -> str:
    """Why no Redact pass can run now; empty when one can."""
    import transcripts_server

    if utils.ai_blocked("ai"):
        return "AI is off in Settings, so Redact cannot run."
    if not transcripts_server._redact_model_ready():
        return "The Redact model is not downloaded."
    return ""


def _require_screened(pid: str, state: dict[str, Any]) -> None:
    """Refuse transcript text the Redact pass has not checked, while required."""
    if not _screen_needed(state):
        return
    if state.get("redacting"):
        raise ApiError(
            f"Redact is checking {pid}'s transcript; try again in a minute.",
            403,
            reason="redacting",
        )
    cause = _redact_blocker()
    raise ApiError(
        f"Redact has not checked {pid}'s transcript for personal data."
        f"{' ' + cause if cause else ''} Ask the researcher to run Redact in "
        "Transcripts, or to turn off Agents read only redacted transcripts "
        "in Settings.",
        403,
        reason="unredacted",
    )


def _start_transcription(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import transcripts_server

    if utils.ai_blocked("transcription"):
        raise ApiError(
            "Transcription is off in Settings; ask the researcher.",
            403,
            reason="ai_disabled",
        )
    pids = list(dict.fromkeys(args["participants"]))
    try:
        tasks = transcripts_server.queue_transcription(pids, created_by=actor)
    except ApiError as exc:
        if exc.fields.get("reason") != "model_not_cached":
            raise
        raise ApiError(
            "The Whisper model is not downloaded. Ask the researcher to "
            "transcribe in Transcripts.",
            409,
            reason="model_not_cached",
        ) from exc
    queued = [task["participant"] for task in tasks]
    skipped = [pid for pid in pids if pid not in queued]
    active = {p for p, s in transcripts_server.untranscribed().items() if s != "none"}
    # A Redact pass the agent must wait for counts as running too.
    states = transcripts_server.transcript_states()
    active |= {p for p, s in states.items() if s["redacting"] and _screen_needed(s)}
    result: dict[str, Any] = {
        "queued": queued,
        "skipped": skipped,
        "running": [pid for pid in skipped if pid in active],
        "writes": [
            {"kind": "transcription", "id": task["id"], "participant": pid}
            for task, pid in zip(tasks, queued, strict=True)
        ],
    }
    hints = []
    if queued:
        hints.append("It takes minutes; get_project shows each transcript when done.")
    if queued and config.REQUIRE_REDACTION_FOR_AGENTS:
        with transcripts_server._manifest_lock:
            src = transcripts_server._manifest.get("source_transcripts", {})
            off = [
                pid for pid in queued if transcripts_server._redact_off(src.get(pid))
            ]
        cause = _redact_blocker() or (
            f"Redaction is off for {', '.join(off)}." if off else ""
        )
        if cause:
            hints.append(
                f"{cause} You cannot read these until the researcher runs Redact."
            )
        else:
            hints.append("Redact then checks each one; read once readable is true.")
    if result["skipped"]:
        hints.append("Skipped ones have a transcript, a queued task, or no video.")
    result["hint"] = " ".join(hints)
    return result


def _get_transcript(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import transcripts_server

    del actor
    pid = args["participant"]
    state = _transcript_state(pid)
    _require_screened(pid, state)
    rows = transcripts_server.segments_between(
        pid, args.get("start", 0.0), args.get("end", float("inf")), strict=True
    )
    offset, limit = args.get("offset", 0), args.get("limit", 200)
    page = rows[offset : offset + limit]
    result: dict[str, Any] = {
        "participant": pid,
        "total": len(rows),
        "redacted": state["redacted"],
        "screened": state["screened"],
        "segments": [{key: row[key] for key in _LINE_KEYS} for row in page],
    }
    if offset + limit < len(rows):
        result["next_offset"] = offset + limit
    return utils.sanitize_floats(result)


def _get_analysis(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import redact
    import thinking_agents
    import transcripts_server

    del actor
    pid = args["participant"]
    # Read ahead of the results: a pass ending meanwhile shows as both, never neither.
    orchestrator = transcripts_server._orchestrator
    queued = orchestrator.queued(pid)
    running = [
        agent["key"]
        for agent in thinking_agents.AGENTS
        if orchestrator.is_generating(pid, agent["key"])
    ]
    errors = orchestrator.errors_for(pid)
    state = _transcript_state(pid)
    # The local model wrote it from the real text.
    _require_screened(pid, state)
    made_by = state["analyses"]
    if args.get("kind"):
        made_by = {k: v for k, v in made_by.items() if k == args["kind"]}
    with transcripts_server._manifest_lock:
        entry = transcripts_server._manifest["source_transcripts"][pid]
        ids = [seg.get("id", "") for seg in entry["segments"]]
        spans = {seg.get("id"): (seg["start"], seg["end"]) for seg in entry["segments"]}
        stored = {kind: entry.get(kind) for kind in made_by}
    # The local model wrote real names; hide them as the transcript does.
    placeholders = transcripts_server._agent_placeholders(pid, strict=True)
    stored = redact.scrub_value(stored, placeholders)
    result: dict[str, Any] = {"participant": pid, "made_by": made_by}
    if stored.get("summary"):
        result["summary"] = stored["summary"]
        # Citations name claims by these numbers, from 1.
        result["claims"] = thinking_agents._split_summary_sentences(stored["summary"])
    if stored.get("citations"):
        result["citations"] = [
            {
                "claim": n,
                "segment_ids": [ids[ref["segment_index"]] for ref in claim["refs"]],
                "starts": [ref["start"] for ref in claim["refs"]],
            }
            for n, claim in enumerate(stored["citations"], start=1)
            if claim["refs"]
        ]
    if stored.get("friction"):
        moments = []
        for moment in stored["friction"].get("moments", []):
            # Seconds let an agent cite the moment without another lookup.
            times = [spans[s] for s in moment.get("segment_ids", []) if s in spans]
            if times:
                start = min(t[0] for t in times)
                moment = {**moment, "start": start, "end": max(t[1] for t in times)}
            moments.append(moment)
        result["friction"] = {
            "moments": moments,
            "stale": bool(stored["friction"].get("stale")),
        }
    if stored.get("report"):
        result["report"] = stored["report"].get("text", "")
    failed = {
        key: reason
        for key, reason in errors.items()
        if key not in (*running, *queued) and args.get("kind") in (None, key)
    }
    if stored.get("friction") and stored["friction"].get("llm_ok") is False:
        # The phrase scores are kept, so it counts as stored without moments.
        failed.setdefault("friction", "The model call failed; no moments were picked.")
    for key, found in (("running", running), ("queued", queued)):
        if found:
            result[key] = found
    if failed:
        result["failed"] = redact.scrub_value(failed, placeholders)
    return result


def _run_analysis(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import transcripts_server

    pid, kind = args["participant"], args.get("kind")
    if args.get("cancel"):
        # Ahead of the AI check: switching AI off must not block a cancel.
        stopped = transcripts_server._orchestrator.stop_asked(pid, actor)
        return {"participant": pid, "cancelled": stopped, "writes": []}
    if utils.ai_blocked("ai"):
        raise ApiError(
            "AI is off in Settings; ask the researcher.", 403, reason="ai_disabled"
        )
    state = _transcript_state(pid)
    if kind is None:
        return _write_missing(args, state, actor)
    answer: dict[str, Any] = {"participant": pid, "kind": kind}
    busy = transcripts_server._orchestrator.is_generating(pid, kind)
    # A stored result may be a person's edit; replace it only when asked.
    if not busy and kind in state["analyses"] and not args.get("regenerate"):
        hint = "Already stored. Read it with get_analysis, or pass regenerate."
        return {**answer, "status": "done", "hint": hint, "writes": []}
    transcripts_server.start_analysis(kind, pid, actor)
    return {
        **answer,
        "status": "running",
        "hint": "The local model is writing it. Call get_analysis later.",
        "writes": [{"kind": "analysis", "id": kind, "participant": pid}],
    }


def _write_missing(
    args: dict[str, Any], state: dict[str, Any], actor: str
) -> dict[str, Any]:
    """``run_analysis`` without a kind: every pass the participant lacks."""
    import transcripts_server

    pid = args["participant"]
    if args.get("regenerate"):
        raise ApiError("arguments.regenerate needs a kind", reason="bad_args")
    # Minutes of model time for a result the caller may not read help nobody.
    _require_screened(pid, state)
    kinds = list(_ANALYSIS_KINDS if args.get("report") else _ANALYSIS_KINDS[:3])
    passes = transcripts_server.write_missing_analyses(pid, kinds, actor)
    busy = bool(passes["queued"] or passes["running"])
    hint = (
        "The local model writes them in turn. Call get_analysis later."
        if busy
        else "All stored. Read them with get_analysis."
    )
    return {
        "participant": pid,
        "status": "running" if busy else "done",
        **{key: found for key, found in passes.items() if found},
        "hint": hint,
        "writes": [
            {"kind": "analysis", "id": key, "participant": pid}
            for key in passes["queued"]
        ],
    }


def _save_analysis(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import thinking_agents
    import transcripts_server

    pid, kind = args["participant"], args["kind"]
    saved = transcripts_server.save_analysis(
        pid, kind, args, args.get("model", "").strip(), actor
    )
    result: dict[str, Any] = {
        "participant": pid,
        "kind": kind,
        "writes": [{"kind": "analysis", "id": kind, "participant": pid}],
    }
    if kind == "summary":
        # Numbered as citations must name them.
        result["claims"] = thinking_agents._split_summary_sentences(saved)
    return result


def _save_finding(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import server

    ids = list(dict.fromkeys(args.get("artifacts") or []))
    refs, unknown = server.artifact_refs(ids)
    if unknown:
        raise ApiError(
            f"No such clips or reels: {', '.join(unknown[:5])}", reason="bad_args"
        )
    record = agent_loop.save_finding(
        args["question"],
        args["answer"],
        args.get("evidence"),
        actor,
        args.get("model", "").strip(),
        refs,
    )
    return {
        "id": record["id"],
        "evidence": len(record["turns"][0]["evidence"]),
        "artifacts": len(refs),
        "writes": [{"kind": "finding", "id": record["id"]}],
    }


def _list_findings(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import redact
    import transcripts_server

    del actor
    items = list(reversed(agent_loop.list_investigations()))
    offset, limit = args.get("offset", 0), args.get("limit", 20)
    # A finding may quote anyone, so every participant's known names are hidden.
    hidden: dict[str, str] = {}
    for pid in transcripts_server.transcript_states():
        hidden.update(transcripts_server._agent_placeholders(pid, strict=True))
    page = redact.scrub_value(items[offset : offset + limit], hidden)
    result: dict[str, Any] = {
        "total": len(items),
        "running": agent_loop.running_id(),
        "items": [
            {
                "id": item["id"],
                "created_at": item.get("created_at", ""),
                "turns": [
                    {
                        **{key: turn.get(key) for key in _FINDING_KEYS if key in turn},
                        "steps": len(turn.get("steps") or []),
                    }
                    for turn in item["turns"]
                ],
            }
            for item in page
        ],
    }
    if offset + limit < len(items):
        result["next_offset"] = offset + limit
    return result


def _start_scan(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace_server

    parameters = args.get("parameters") or {}
    check_args(_detector_schema(args["detector"]), parameters, "parameters")
    body: dict[str, Any] = {
        "type": args["detector"],
        "participant": args["participant"],
        "parameters": parameters,
    }
    if args.get("region"):
        body["region"] = args["region"]
    else:
        body["region_ref"] = {"source": "full_frame"}
    task = screenspace_server.enqueue_task(body, actor)
    return {
        "task_id": task["id"],
        "status": task["status"],
        "name": task["name"],
        "writes": [
            {"kind": "task", "id": task["id"], "participant": task["participant"]}
        ],
    }


def _scan_task(task_id: str) -> dict[str, Any]:
    """The task as the worker holds it; ApiError when it is unknown."""
    import screenspace_server

    worker = screenspace_server._worker
    task = worker.get_task(task_id) if worker else None
    if task is None:
        raise ApiError(f"No scan '{task_id}'", 404, reason="not_found")
    return task


def _get_scan(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace_server

    del actor
    task_id = args["task_id"]
    deadline = time.monotonic() + args.get("wait_seconds", 0)
    while True:
        task = _scan_task(task_id)
        if task["status"] in _SCAN_ENDED or time.monotonic() >= deadline:
            break
        time.sleep(0.1)
    result: dict[str, Any] = {
        "task_id": task_id,
        "status": task["status"],
        "progress": round(float(task.get("progress") or 0.0), 3),
        "detector": task["type"],
        "participant": task["participant"],
        "region": task.get("region", ""),
    }
    if task.get("error"):
        result["error"] = task["error"]
    # Pausing the queue leaves its waiting tasks "queued".
    worker = screenspace_server._worker
    if task["status"] == "queued" and worker and worker.is_paused:
        result["status"] = "paused"
    if result["status"] == "paused":
        result["hint"] = "The scan queue is paused. Tell the researcher."
    if task["status"] == "completed":
        # Events reach the manifest on a persist; do not race the worker's own.
        screenspace_server._persist_manifest()
        _version, events = screenspace_server._events_payload(
            {"task_id": task_id}, None
        )
        events = events or []
        result["events_total"] = len(events)
        result["events"] = [
            {key: event.get(key) for key in _EVENT_KEYS}
            for event in events[: args.get("limit", 50)]
        ]
    return utils.sanitize_floats(result)


def _cancel_scan(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace_server

    task_id = args["task_id"]
    task = _scan_task(task_id)
    if task.get("created_by") != actor:
        raise ApiError(
            "Someone else started that scan; leave it running",
            403,
            reason="not_owner",
        )
    if not screenspace_server.cancel_task(task_id):
        raise ApiError("That scan already ended", 409, reason="already_ended")
    return {
        "task_id": task_id,
        "writes": [{"kind": "task", "id": task_id, "participant": task["participant"]}],
    }


def _exclude_events(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace_server

    ids, task_id = args.get("event_ids"), args.get("task_id", "")
    participant = args.get("participant", "")
    start, end = args.get("start"), args.get("end")
    if not (ids or task_id or participant):
        raise ApiError("Name event_ids, a task_id or a participant", reason="bad_args")
    if start is not None and end is not None and end <= start:
        raise ApiError("arguments.end must be greater than start", reason="bad_args")
    picked = screenspace_server.select_event_ids(
        set(ids) if ids else None, task_id, participant, start, end
    )
    excluded = args.get("excluded", True)
    changed = screenspace_server.set_events_excluded(picked, excluded, actor)
    result: dict[str, Any] = {
        "updated": len(changed),
        "writes": [{"kind": "event", "id": event_id} for event_id in sorted(changed)],
    }
    if not picked:
        result["hint"] = "No event matched. find_evidence and get_scan list ids."
    elif len(changed) < len(picked):
        result["hint"] = "Someone else hid some of these; they were left alone."
    return result


def _save_region(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace_server

    pid, rect = args["participant"], args["rect"]
    if rect["w"] <= 0 or rect["h"] <= 0:
        raise ApiError("arguments.rect needs a width and a height", reason="bad_args")
    if rect["x"] + rect["w"] > 1 or rect["y"] + rect["h"] > 1:
        raise ApiError("arguments.rect reaches past the frame", reason="bad_args")
    paths = screenspace_server._participant_video_paths(pid)
    if not paths:
        raise ApiError(f"No video for participant {pid}", 404)
    props = _video_props(paths[0], mtime_or_zero(paths[0]))
    width, height = props.get("width") or 0, props.get("height") or 0
    if not width or not height:
        raise ApiError(f"Could not read the video size for {pid}", 500)
    data: dict[str, Any] = {
        "name": args["name"],
        "x": rect["x"] * width,
        "y": rect["y"] * height,
        "w": rect["w"] * width,
        "h": rect["h"] * height,
        "canvas_width": width,
        "canvas_height": height,
    }
    if args.get("description"):
        data["description"] = args["description"]
    region = screenspace_server.save_region(data, actor)
    return {
        "name": args["name"].strip(),
        "region": {k: round(float(region[k]), 4) for k in "xywh"},
        "writes": [{"kind": "region", "id": args["name"].strip()}],
    }


def _add_marks(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import transcripts_server

    ids = list(dict.fromkeys(args["segment_ids"]))
    category = args.get("category") or None
    if category and category not in config.MARK_CATEGORIES:
        raise ApiError(
            f"arguments.category must be one of {sorted(config.MARK_CATEGORIES)}",
            reason="bad_args",
        )
    known: set[str] = set()
    for pid in {segment_id.split(":", 1)[0] for segment_id in ids}:
        rows = transcripts_server.segments_between(pid, -1.0, float("inf"), True)
        known.update(row["segment_id"] for row in rows)
    unknown = [segment_id for segment_id in ids if segment_id not in known]
    if unknown:
        raise ApiError(
            f"No such transcript lines: {', '.join(unknown[:5])}", reason="bad_args"
        )
    marks = transcripts_server.add_marks(
        ids, category, args.get("label") or None, None, actor
    )
    marked = {mark["segment_id"] for mark in marks}
    return {
        "marked": [
            {"id": mark["id"], "segment_id": mark["segment_id"]} for mark in marks
        ],
        # Someone else marked these lines first; their marks stay as they are.
        "skipped": [segment_id for segment_id in ids if segment_id not in marked],
        "writes": [
            {
                "kind": "mark",
                "id": mark["id"],
                "participant": mark["segment_id"].split(":", 1)[0],
            }
            for mark in marks
        ],
    }


def _make_clips(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import server

    items: list[dict[str, Any]] = []
    for i, clip in enumerate(args["clips"]):
        if clip["end"] <= clip["start"]:
            raise ApiError(
                f"arguments.clips[{i}].end must be greater than start",
                reason="bad_args",
            )
        marks = clip.get("mark_ids") or []
        label = clip.get("label", "").strip()
        items.append(
            {
                "participant": clip["participant"],
                "start": clip["start"],
                "end": clip["end"],
                "event_type": label,
                "label": label,
                "event_ids": clip.get("event_ids") or [],
                "mark_ids": marks,
                # Marked lines bring their transcript text along.
                "source": "transcript" if marks else "screenspace",
            }
        )
    results = server.cut_intake_items(items, args.get("format", "clip"), actor)
    clips: list[dict[str, Any]] = []
    failed: list[dict[str, Any]] = []
    for i, made in enumerate(results):
        if not made.get("_ok"):
            failed.append({"index": i, "error": made.get("_error") or "failed"})
            continue
        clips.append(
            {
                "id": made["id"],
                "type": made["type"],
                "path": str(utils.resolve_output_path(made["file"])),
                "participant": made["participant"],
                "start": made["start"],
                "end": made["end"],
            }
        )
    return {
        "clips": clips,
        "failed": failed,
        "writes": [
            {"kind": "clip", "id": clip["id"], "participant": clip["participant"]}
            for clip in clips
        ],
    }


def _make_reel(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import server

    segments: list[dict[str, Any]] = []
    for i, segment in enumerate(args["segments"]):
        if segment["end"] <= segment["start"]:
            raise ApiError(
                f"arguments.segments[{i}].end must be greater than start",
                reason="bad_args",
            )
        segments.append(
            {
                "participant": segment["participant"],
                "start": segment["start"],
                "end": segment["end"],
                # Titlecards read the segment's text from here.
                "desc": segment.get("label", "").strip(),
            }
        )
    reel = server.make_segment_reel(segments, args.get("titlecards"), actor)
    return {
        "id": reel["id"],
        "path": str(utils.resolve_output_path(reel["file"])),
        "segments": len(segments),
        "writes": [{"kind": "reel", "id": reel["id"]}],
    }


_PARTICIPANT = {"type": "string", "minLength": 1, "description": "Participant id."}
_SECONDS = {"type": "number", "minimum": 0}
# Rows a tool may return; the loop asks for all and agent_view cuts.
_MAX_ROWS = 500
_LIMIT = {
    "type": "integer",
    "minimum": 1,
    "maximum": _MAX_ROWS,
    "default": 50,
    "description": "Most rows returned per list.",
}
_DETECTOR = {
    "type": "string",
    "minLength": 1,
    "description": "Detector name from get_project.",
}
_TASK_ID = {"type": "string", "minLength": 1, "description": "Id from start_scan."}
_RECT = {
    "type": "object",
    "description": "Region as fractions of the frame.",
    "properties": {
        key: {"type": "number", "minimum": 0, "maximum": 1} for key in "xywh"
    },
    "required": list("xywh"),
    "additionalProperties": False,
}
_ID_LIST = {"type": "array", "items": {"type": "string", "minLength": 1}}


def _params(properties: dict[str, Any], *required: str) -> dict[str, Any]:
    return {
        "type": "object",
        "properties": properties,
        "required": list(required),
        "additionalProperties": False,
    }


# ``loop`` is the local model's cut of a tool: params it lacks stay hidden.
TOOLS: list[dict[str, Any]] = [
    {
        "name": "get_project",
        "description": (
            "Start here. Lists participants with video length and transcript "
            "state, saved regions, detectors, and the open folders."
        ),
        "params": _params({}),
        "handler": _get_project,
        "writes": False,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": (
                "Lists participants, video lengths, transcript states, regions and detectors. Call it first."
            ),
            "params": {},
        },
    },
    {
        "name": "describe_detector",
        "description": "Returns one detector's parameter schema with defaults and bounds.",
        "params": _params({"detector": _DETECTOR}, "detector"),
        "handler": _describe_detector,
        "writes": False,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": "One detector's parameters with defaults and limits.",
            "params": {
                "detector": "Name from get_project.",
            },
        },
    },
    {
        "name": "read_frame",
        "description": (
            "Scores one video frame with a detector and reports what it measured "
            "(OCR lines, mean color, scores). Use it to tune parameters before a scan."
        ),
        "params": _params(
            {
                "participant": _PARTICIPANT,
                "timestamp": {**_SECONDS, "description": "Video second to read."},
                "detector": _DETECTOR,
                "parameters": {
                    "type": "object",
                    "description": "Detector parameters; all optional for a read.",
                },
                "region": {
                    "type": "string",
                    "description": "Saved region name; omit for the full frame.",
                },
                "rect": {**_RECT, "description": "Unsaved region, as frame fractions."},
            },
            "participant",
            "timestamp",
            "detector",
        ),
        "handler": _read_frame,
        "writes": False,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": (
                "Measures one frame with a detector (text lines, mean color, scores). Use it to tune a scan."
            ),
            "params": {
                "participant": "",
                "timestamp": "",
                "detector": "Name from get_project.",
                "parameters": "Detector parameters, all optional here.",
                "region": "Saved region; omit for the full frame.",
                "rect": "Unsaved region, as frame fractions.",
            },
        },
    },
    {
        "name": "start_scan",
        "description": (
            "Queues a detector scan over one participant's video and returns its "
            "task id. Tune the parameters with read_frame first."
        ),
        "params": _params(
            {
                "participant": _PARTICIPANT,
                "detector": _DETECTOR,
                "parameters": {
                    "type": "object",
                    "description": "Detector parameters; see describe_detector.",
                },
                "region": {
                    "type": "string",
                    "description": "Saved region name; omit for the full frame.",
                },
            },
            "participant",
            "detector",
        ),
        "handler": _start_scan,
        "writes": True,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": (
                "Starts a detector scan of one participant's video and returns its task_id. Tune with read_frame first."
            ),
            "params": {
                "participant": "",
                "detector": "",
                "parameters": "See describe_detector.",
                "region": "Saved region; omit for the full frame.",
            },
        },
    },
    {
        "name": "get_scan",
        "description": (
            "Reports a scan's status and progress, and its events once it "
            "completes. Pass wait_seconds to wait for the end."
        ),
        "params": _params(
            {
                "task_id": _TASK_ID,
                "wait_seconds": {
                    "type": "number",
                    "minimum": 0,
                    "maximum": 25,
                    "default": 0,
                    "description": "Longest wait for the scan to end.",
                },
                "limit": _LIMIT,
            },
            "task_id",
        ),
        "handler": _get_scan,
        "writes": False,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": "Waits for a scan to end; returns its status and events.",
            "params": {
                "task_id": "",
            },
            "args": {"limit": _MAX_ROWS},
        },
    },
    {
        "name": "find_evidence",
        "description": (
            "Everything known about a time window of one participant: Screenspace "
            "events, transcript lines, marks, and sheet observations."
        ),
        "params": _params(
            {
                "participant": _PARTICIPANT,
                "start": {**_SECONDS, "description": "Window start, video seconds."},
                "end": {**_SECONDS, "description": "Window end, video seconds."},
                "kinds": {
                    "type": "array",
                    "items": {"type": "string", "enum": list(_KINDS)},
                    "description": "Limit the answer to these kinds.",
                },
                "limit": _LIMIT,
            },
            "participant",
            "start",
            "end",
        ),
        "handler": _find_evidence,
        "writes": False,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": (
                "Everything known about one participant's time window: events, transcript lines, marks and sheet observations."
            ),
            "params": {
                "participant": "",
                "start": "",
                "end": "",
                "kinds": "Only these kinds.",
            },
            "args": {"limit": _MAX_ROWS},
        },
    },
    {
        "name": "search_transcript",
        "description": "Finds transcript lines containing a phrase, in the text as shown.",
        "params": _params(
            {
                "query": {"type": "string", "minLength": 1, "description": "Phrase."},
                "participant": {
                    "type": "string",
                    "description": "Limit to one participant.",
                },
                "context": {
                    "type": "integer",
                    "minimum": 0,
                    "maximum": 5,
                    "default": 0,
                    "description": "Neighbouring lines to add around each hit.",
                },
                "limit": _LIMIT,
            },
            "query",
        ),
        "handler": _search_transcript,
        "writes": False,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": (
                "Finds the lines with a word or phrase, in every transcript."
            ),
            "params": {
                "query": "",
                "participant": "Omit to search everyone.",
                "context": "Lines to add around each hit, 0 to 5.",
            },
            "args": {"limit": _MAX_ROWS},
        },
    },
    {
        "name": "get_analysis",
        "description": (
            "Returns a participant's stored summary with numbered claims, "
            "citations, friction moments and report, who made each, what "
            "run_analysis is still writing, and why a pass failed."
        ),
        "params": _params(
            {
                "participant": _PARTICIPANT,
                "kind": {
                    "type": "string",
                    "enum": list(_ANALYSIS_KINDS),
                    "description": "Return only this one.",
                },
            },
            "participant",
        ),
        "handler": _get_analysis,
        "writes": False,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": (
                "A participant's stored summary with numbered claims, citations, friction moments and report."
            ),
            "params": {
                "participant": "",
                "kind": "Only this one.",
            },
        },
    },
    {
        "name": "start_transcription",
        "description": (
            "Transcribes participants that have no transcript yet. Takes "
            "minutes per video."
        ),
        "params": _params(
            {
                "participants": {
                    **_ID_LIST,
                    "minItems": 1,
                    "description": "Participant ids from get_project.",
                }
            },
            "participants",
        ),
        "handler": _start_transcription,
        "writes": True,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": "Transcribes participants that have no transcript yet.",
            "params": {
                "participants": "",
            },
        },
    },
    {
        "name": "get_transcript",
        "description": (
            "Reads a participant's transcript lines in order, in pages. Personal "
            "data found by redaction comes as placeholders."
        ),
        "params": _params(
            {
                "participant": _PARTICIPANT,
                "start": {**_SECONDS, "description": "Only lines after this second."},
                "end": {**_SECONDS, "description": "Only lines before this second."},
                "offset": {
                    "type": "integer",
                    "minimum": 0,
                    "default": 0,
                    "description": "Lines to skip; use next_offset.",
                },
                "limit": {**_LIMIT, "default": 200},
            },
            "participant",
        ),
        "handler": _get_transcript,
        "writes": False,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": "Reads a participant's transcript in order, in pages.",
            "params": {
                "participant": "",
                "start": "",
                "end": "",
                "offset": "next_offset of the page before.",
            },
            "args": {"limit": _MAX_ROWS},
        },
    },
    {
        "name": "run_analysis",
        "description": (
            "Asks the app's local model to write a participant's summary, "
            "citations, friction moments or report. Without a kind it writes "
            "all of them that are missing. Runs in the background; read the "
            "result with get_analysis."
        ),
        "params": _params(
            {
                "participant": _PARTICIPANT,
                "kind": {
                    "type": "string",
                    "enum": list(_ANALYSIS_KINDS),
                    "description": (
                        "What to write; all but summary need a summary. Omit it "
                        "to write a missing summary, citations and friction in "
                        "one call."
                    ),
                },
                "report": {
                    "type": "boolean",
                    "default": False,
                    "description": "Without a kind: write a missing report too.",
                },
                "cancel": {
                    "type": "boolean",
                    "default": False,
                    "description": "Stop the passes you asked for instead.",
                },
                "regenerate": {
                    "type": "boolean",
                    "default": False,
                    "description": "Replace a stored result.",
                },
            },
            "participant",
        ),
        "handler": _run_analysis,
        "writes": True,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": (
                "Writes the summary, citations and friction moments a participant "
                "lacks. Takes minutes."
            ),
            "params": {"participant": "", "report": "True for a report too."},
        },
    },
    {
        "name": "save_analysis",
        "description": (
            "Stores a summary, citations, friction moments or a report you wrote "
            "from the transcript, so no local model has to run. Summary first. "
            "To have the app write one, use run_analysis."
        ),
        "params": _params(
            {
                "participant": _PARTICIPANT,
                "kind": {
                    "type": "string",
                    "enum": list(_ANALYSIS_KINDS),
                    "description": "What you are saving.",
                },
                "text": {
                    "type": "string",
                    "description": (
                        "Summary: a short paragraph, then '- ' bullets. "
                        "Report: Markdown."
                    ),
                },
                "citations": {
                    "type": "array",
                    "description": "Lines that support each summary claim.",
                    "items": _params(
                        {
                            "claim": {
                                "type": "integer",
                                "minimum": 1,
                                "description": "Claim number from get_analysis.",
                            },
                            "segment_ids": {
                                **_ID_LIST,
                                "minItems": 1,
                                "description": "Up to four supporting lines.",
                            },
                        },
                        "claim",
                        "segment_ids",
                    ),
                },
                "moments": {
                    "type": "array",
                    "description": "Friction moments, strongest first; at most five.",
                    "items": _params(
                        {
                            "segment_ids": {
                                **_ID_LIST,
                                "minItems": 1,
                                "description": "The lines of the moment.",
                            },
                            "category": {
                                "type": "string",
                                "description": (
                                    "hesitation, confusion, frustration, surprise, "
                                    "self_correction or help_seeking."
                                ),
                            },
                            "rationale": {
                                "type": "string",
                                "description": "One sentence on why.",
                            },
                            "score": {
                                "type": "number",
                                "minimum": 0,
                                "maximum": 1,
                                "description": "Strength, 0 to 1.",
                            },
                        },
                        "segment_ids",
                        "category",
                    ),
                },
                "model": {
                    "type": "string",
                    "description": "Your model's name, shown beside the result.",
                },
            },
            "participant",
            "kind",
        ),
        "handler": _save_analysis,
        "writes": True,
    },
    {
        "name": "save_finding",
        "description": (
            "Records a finding in the app's Investigate tab: the question, your "
            "answer, the moments that support it, and the clips or reels you made."
        ),
        "params": _params(
            {
                "question": {
                    "type": "string",
                    "minLength": 1,
                    "description": "What was asked.",
                },
                "answer": {
                    "type": "string",
                    "minLength": 1,
                    "description": "The answer, in a few sentences.",
                },
                "evidence": {
                    "type": "array",
                    "description": "Moments that support the answer.",
                    "items": _params(
                        {
                            "participant": _PARTICIPANT,
                            "start": {**_SECONDS, "description": "Video second."},
                            "end": {**_SECONDS, "description": "Video second."},
                            "note": {
                                "type": "string",
                                "description": "What the moment shows.",
                            },
                        },
                        "participant",
                        "start",
                    ),
                },
                "artifacts": {
                    **_ID_LIST,
                    "maxItems": 40,
                    "description": "Clip and reel ids from make_clips or make_reel.",
                },
                "model": {
                    "type": "string",
                    "description": "Your model's name, shown beside the finding.",
                },
            },
            "question",
            "answer",
        ),
        "handler": _save_finding,
        "writes": True,
    },
    {
        "name": "list_findings",
        "description": (
            "Lists the Investigate tab's findings, newest first: each question, "
            "its answer and evidence, who made it, and the run still going."
        ),
        "params": _params(
            {
                "offset": {
                    "type": "integer",
                    "minimum": 0,
                    "default": 0,
                    "description": "Findings to skip; use next_offset.",
                },
                "limit": {**_LIMIT, "default": 20},
            }
        ),
        "handler": _list_findings,
        "writes": False,
        "loop": {
            "window": 2 * llm_client.MIN_CONTEXT,
            "description": "What earlier investigations found, newest first.",
            "params": {"offset": "next_offset of the page before."},
        },
    },
    {
        "name": "add_marks",
        "description": (
            "Marks transcript lines as evidence. Lines someone else marked are "
            "skipped and reported."
        ),
        "params": _params(
            {
                "segment_ids": {
                    **_ID_LIST,
                    "minItems": 1,
                    "description": "Transcript line ids, such as P01:12.",
                },
                "category": {
                    "type": "string",
                    "description": "Category key from get_project's mark_categories.",
                },
                "label": {"type": "string", "description": "Short note on the mark."},
            },
            "segment_ids",
        ),
        "handler": _add_marks,
        "writes": True,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": "Marks transcript lines as evidence.",
            "params": {
                "segment_ids": "Line ids, such as P01#12.",
                "category": "Key from get_project's mark_categories.",
                "label": "Short note.",
            },
        },
    },
    {
        "name": "get_frame",
        "description": (
            "Grabs one video frame as an image to look at. Pass rect to zoom "
            "into part of it."
        ),
        "params": _params(
            {
                "participant": _PARTICIPANT,
                "timestamp": {**_SECONDS, "description": "Video second to grab."},
                "rect": {**_RECT, "description": "Part to zoom into, as fractions."},
                "width": {
                    "type": "integer",
                    "minimum": 0,
                    "maximum": 3840,
                    "default": 1280,
                    "description": "Pixel width; 0 keeps the source size.",
                },
            },
            "participant",
            "timestamp",
        ),
        "handler": _get_frame,
        "writes": False,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "vision": True,
            "description": "Shows you one video frame.",
            "params": {
                "participant": "",
                "timestamp": "",
                "rect": "Part to zoom into, as frame fractions.",
            },
            "args": {"width": agent_loop.FRAME_WIDTH},
        },
    },
    {
        "name": "save_region",
        "description": (
            "Saves a named region for scans. A name someone else holds is refused."
        ),
        "params": _params(
            {
                "name": {
                    "type": "string",
                    "minLength": 1,
                    "description": "Region name.",
                },
                "participant": {
                    **_PARTICIPANT,
                    "description": "Participant whose video the region was read on.",
                },
                "rect": _RECT,
                "description": {"type": "string", "description": "What it frames."},
            },
            "name",
            "participant",
            "rect",
        ),
        "handler": _save_region,
        "writes": True,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": "Saves a named screen region for scans.",
            "params": {
                "name": "",
                "participant": "Whose video it was read on.",
                "rect": "Frame fractions.",
            },
        },
    },
    {
        "name": "cancel_scan",
        "description": "Cancels a scan this agent started.",
        "params": _params({"task_id": _TASK_ID}, "task_id"),
        "handler": _cancel_scan,
        "writes": True,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": "Stops a scan you started.",
            "params": {
                "task_id": "",
            },
        },
    },
    {
        "name": "exclude_events",
        "description": (
            "Hides false-positive events from clips and exports, or restores them. "
            "Pick them by id, scan or participant; start and end narrow it."
        ),
        "params": _params(
            {
                "event_ids": {
                    **_ID_LIST,
                    "description": "Event ids from get_scan or find_evidence.",
                },
                "task_id": {**_TASK_ID, "description": "Every event of this scan."},
                "participant": {
                    **_PARTICIPANT,
                    "description": "Every event of this participant.",
                },
                "start": {**_SECONDS, "description": "Only events from this second."},
                "end": {**_SECONDS, "description": "Only events before this second."},
                "excluded": {
                    "type": "boolean",
                    "default": True,
                    "description": "False restores the events.",
                },
            },
        ),
        "handler": _exclude_events,
        "writes": True,
        "loop": {
            "window": llm_client.MIN_CONTEXT,
            "description": (
                "Hides false-positive events, or restores them. Pick them by event_ids, task_id or participant; start and end narrow it."
            ),
            "params": {
                "event_ids": "Ids from find_evidence or get_scan.",
                "task_id": "A scan's task_id.",
                "participant": "",
                "start": "",
                "end": "",
                "excluded": "False restores them.",
            },
        },
    },
    {
        "name": "make_clips",
        "description": (
            "Cuts clips, screenshots or GIFs from time spans into the output folder."
        ),
        "params": _params(
            {
                "clips": {
                    "type": "array",
                    "minItems": 1,
                    "maxItems": 20,
                    "description": "Spans to cut.",
                    "items": _params(
                        {
                            "participant": _PARTICIPANT,
                            "start": {**_SECONDS, "description": "Video seconds."},
                            "end": {**_SECONDS, "description": "Video seconds."},
                            "label": {"type": "string", "description": "Title."},
                            "event_ids": {
                                **_ID_LIST,
                                "description": "Events the clip shows.",
                            },
                            "mark_ids": {
                                **_ID_LIST,
                                "description": "Marks the clip shows.",
                            },
                        },
                        "participant",
                        "start",
                        "end",
                    ),
                },
                "format": {
                    "type": "string",
                    "enum": ["clip", "screen", "gif"],
                    "default": "clip",
                    "description": "Video clip, screenshot, or GIF.",
                },
            },
            "clips",
        ),
        "handler": _make_clips,
        "writes": True,
    },
    {
        "name": "make_reel",
        "description": (
            "Cuts time spans in order and joins them into one reel video in the "
            "output folder."
        ),
        "params": _params(
            {
                "segments": {
                    "type": "array",
                    "minItems": 1,
                    "maxItems": 30,
                    "description": "Spans, in reel order.",
                    "items": _params(
                        {
                            "participant": _PARTICIPANT,
                            "start": {**_SECONDS, "description": "Video seconds."},
                            "end": {**_SECONDS, "description": "Video seconds."},
                            "label": {
                                "type": "string",
                                "description": "Title card text.",
                            },
                        },
                        "participant",
                        "start",
                        "end",
                    ),
                },
                "titlecards": {
                    "type": "boolean",
                    "description": "Title cards between spans; omit to follow Settings.",
                },
            },
            "segments",
        ),
        "handler": _make_reel,
        "writes": True,
    },
]


def _tier(tool: dict[str, Any]) -> str:
    """``core`` when every local model gets *tool*, else ``extended``."""
    loop = tool.get("loop") or {}
    everywhere = loop.get("window") == llm_client.MIN_CONTEXT
    return "core" if everywhere and not loop.get("vision") else "extended"


def list_tools(tier: str = "") -> list[dict[str, Any]]:
    """The public catalog; *tier* ``"core"`` drops the extended tools."""
    return [
        {
            **{key: tool[key] for key in ("name", "description", "params", "writes")},
            "tier": _tier(tool),
        }
        for tool in TOOLS
        if tier in ("", _tier(tool))
    ]


def loop_offer(model: str) -> dict[str, Any]:
    """What the in-app loop hands *model*.

    ``window`` in tokens, the ``tools`` in chat shape, the ``args`` the loop
    adds to each, the ``hidden`` parameters each is offered without, and
    ``withheld``: tools that need a larger window.
    """
    window = llm_client.context_tokens(model)
    sees = llm_client.can_see(model)
    fits = [
        tool
        for tool in TOOLS
        if tool.get("loop") and (sees or not tool["loop"].get("vision"))
    ]
    offered = [tool for tool in fits if tool["loop"]["window"] <= window]
    return {
        "window": window,
        "tools": agent_loop.openai_tools([agent_loop.local_tool(t) for t in offered]),
        "args": {t["name"]: t["loop"].get("args", {}) for t in offered},
        "hidden": {
            t["name"]: sorted(set(t["params"]["properties"]) - set(t["loop"]["params"]))
            for t in offered
        },
        "withheld": [t["name"] for t in fits if t["loop"]["window"] > window],
    }


def activity_seq() -> int:
    """The newest activity number; it restarts at 0 with the server."""
    with _activity_lock:
        return _activity_seq


def recent_activity(since: int = 0) -> list[dict[str, Any]]:
    """Tool calls with a sequence number above *since*, oldest first."""
    with _activity_lock:
        return [dict(entry) for entry in _activity if entry["seq"] > since]


def call_tool(name: str, args: Any, actor: str) -> Any:
    """Validate and run one tool; every failure surfaces as ``ApiError``."""
    global _activity_seq
    tool = next((t for t in TOOLS if t["name"] == name), None)
    if tool is None:
        known = ", ".join(t["name"] for t in TOOLS)
        raise ApiError(
            f"Unknown tool '{name}'; tools: {known}", 404, reason="unknown_tool"
        )
    started = time.monotonic()
    error = ""
    writes: list[dict[str, Any]] = []
    try:
        check_args(tool["params"], args)
        result = tool["handler"](args, actor)
        # Write handlers name what they made; the activity feed keeps it.
        if tool["writes"]:
            writes = result.pop("writes")
        return result
    except ApiError as exc:
        error = exc.message
        # Reused route errors name no reason; agents branch on one.
        exc.fields.setdefault("reason", "refused")
        raise
    except Exception as exc:
        error = f"{type(exc).__name__}: {exc}"
        utils.warning_print(
            f"Agent tool {name} failed: {error}",
            traceback.format_exc().strip().splitlines(),
        )
        raise ApiError(f"{name} failed: {error}", 500, reason="tool_failed") from exc
    finally:
        entry = {
            "at": datetime.now(UTC).isoformat(),
            "actor": actor,
            "tool": name,
            "ok": not error,
            "ms": round((time.monotonic() - started) * 1000),
        }
        if isinstance(args, dict) and isinstance(args.get("participant"), str):
            entry["participant"] = args["participant"]
        if error:
            entry["error"] = error
        if writes:
            entry["writes"] = writes
            # Browsers refetch what the agent changed.
            for topic in {
                collab.WRITE_TOPICS.get(w.get("kind", ""), "") for w in writes
            }:
                if topic:
                    collab.bump(topic)
        # The loop polls while it waits; one entry covers a run of reads.
        repeat = actor == agent_loop.ACTOR and not (error or tool["writes"])
        with _activity_lock:
            last = _activity[-1] if _activity else {}
            for key in ("actor", "tool", "participant", "ok"):
                repeat = repeat and last.get(key) == entry.get(key)
            if not repeat:
                _activity_seq += 1
                _activity.append({"seq": _activity_seq, **entry})
        # The collaboration feed lists agent calls too.
        if not repeat:
            collab.bump("activity")
