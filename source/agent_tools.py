"""Agent tool registry: what an AI agent can do in clipgen, described once.

Handlers run inside the server process and call the functions the routes call,
so the blueprints' in-memory manifests stay the only writers. Every transport
(HTTP, CLI, MCP, the in-app loop) goes through ``call_tool``. Blueprints are
imported inside handlers, which keeps this module cheap to import.
"""

from __future__ import annotations

import collections
import functools
import re
import threading
import time
import traceback
from datetime import UTC, datetime
from typing import Any

from server_utils import ApiError, mtime_or_zero

import start_settings
import utils

_KINDS = ("events", "transcript", "marks", "observations")
_FRAME_CACHE_FILES = 50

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
def _video_duration(path: str, mtime_ns: int) -> float:
    """Probed duration in seconds; *mtime_ns* only keys the cache."""
    import video

    del mtime_ns
    return float((video.probe_video_properties(path) or {}).get("duration") or 0.0)


def _get_project(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import screenspace
    import screenspace_server
    import server
    import transcripts_server

    del args, actor
    transcripts = transcripts_server.transcript_states()
    screenspace_server._refresh_participants()
    participants: list[dict[str, Any]] = []
    for record in list(screenspace_server._participants):
        pid = record["id"]
        entry: dict[str, Any] = {
            "id": pid,
            "has_video": bool(record.get("has_video")),
            "in_sheet": bool(record.get("in_sheet")),
            "transcript": transcripts.get(pid),
        }
        if entry["has_video"]:
            paths = screenspace_server._participant_video_paths(pid)
            entry["duration"] = round(
                sum(_video_duration(p, mtime_or_zero(p)) for p in paths), 3
            )
        participants.append(entry)
    with screenspace_server._manifest_lock:
        regions = {
            name: {k: round(float(region.get(k, 0.0)), 4) for k in "xywh"}
            for name, region in screenspace_server._manifest.get("regions", {}).items()
        }
    return {
        "input_dir": str(utils.get_effective_input_dir()),
        "output_dir": str(utils.get_effective_output_dir()),
        "sheet": {
            "loaded": server._sheet_context is not None,
            "label": server._spreadsheet_label(),
        },
        "participants": participants,
        "regions": regions,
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
    data = screenspace_server.frame_jpeg(participant, ts, width)
    folder = start_settings.config_dir() / "agent_frames"
    folder.mkdir(parents=True, exist_ok=True)
    safe = re.sub(r"[^A-Za-z0-9_-]+", "_", participant)
    path = folder / f"{safe}_{round(ts * 1000)}_{width}.jpg"
    path.write_bytes(data)
    # Keep the folder small: the newest frames only.
    kept = sorted(folder.glob("*.jpg"), key=lambda p: p.stat().st_mtime, reverse=True)
    for old in kept[_FRAME_CACHE_FILES:]:
        old.unlink(missing_ok=True)
    return {"path": str(path), "mime": "image/jpeg", "bytes": len(data)}


def _find_evidence(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import overview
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
            {
                key: event.get(key)
                for key in (
                    "id",
                    "detector",
                    "event_type",
                    "time_in",
                    "time_out",
                    "confidence",
                    "region",
                    "task_id",
                )
            }
            for event in events or []
            # Point events have time_out == time_in; one at start belongs.
            if event.get("time_in", 0.0) < end
            and (event.get("time_out") or event.get("time_in", 0.0)) >= start
        ]
    lo, hi = window("transcript")
    if "transcript" in kinds:
        found["transcript"] = [
            {
                key: row[key]
                for key in ("segment_id", "start", "end", "text", "speaker_name")
            }
            for row in transcripts_server.segments_between(pid, lo, hi)
        ]
    if "marks" in kinds:
        found["marks"] = [
            {
                key: mark.get(key)
                for key in (
                    "id",
                    "segment_id",
                    "category",
                    "label",
                    "severity",
                    "start",
                    "end",
                    "text",
                )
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
    state = transcripts_server.transcript_states().get(pid) or {}
    result: dict[str, Any] = {
        "participant": pid,
        "start": start,
        "end": end,
        "redacted": bool(state.get("redacted")),
        "totals": {kind: len(rows) for kind, rows in found.items()},
    }
    if offsets:
        result["lane_offsets"] = offsets
    for kind, rows in found.items():
        result[kind] = rows[:limit]
    return utils.sanitize_floats(result)


def _search_transcript(args: dict[str, Any], actor: str) -> dict[str, Any]:
    import transcripts_server

    del actor
    results, counts = transcripts_server.search_segments(
        args["query"].strip(), args.get("participant", ""), args.get("context", 0)
    )
    states = transcripts_server.transcript_states()
    return {
        "query": args["query"].strip(),
        "total_count": sum(counts.values()),
        "counts_by_participant": counts,
        "redacted": {pid: bool(states.get(pid, {}).get("redacted")) for pid in counts},
        "results": results[: args.get("limit", 50)],
    }


_PARTICIPANT = {"type": "string", "minLength": 1, "description": "Participant id."}
_SECONDS = {"type": "number", "minimum": 0}
_LIMIT = {
    "type": "integer",
    "minimum": 1,
    "maximum": 500,
    "default": 50,
    "description": "Most rows returned per list.",
}
_DETECTOR = {
    "type": "string",
    "minLength": 1,
    "description": "Detector name from get_project.",
}


def _params(properties: dict[str, Any], *required: str) -> dict[str, Any]:
    return {
        "type": "object",
        "properties": properties,
        "required": list(required),
        "additionalProperties": False,
    }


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
        "tier": "core",
    },
    {
        "name": "describe_detector",
        "description": "Returns one detector's parameter schema with defaults and bounds.",
        "params": _params({"detector": _DETECTOR}, "detector"),
        "handler": _describe_detector,
        "writes": False,
        "tier": "core",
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
                "rect": {
                    "type": "object",
                    "description": "Unsaved region as fractions of the frame.",
                    "properties": {
                        key: {"type": "number", "minimum": 0, "maximum": 1}
                        for key in "xywh"
                    },
                    "required": list("xywh"),
                    "additionalProperties": False,
                },
            },
            "participant",
            "timestamp",
            "detector",
        ),
        "handler": _read_frame,
        "writes": False,
        "tier": "core",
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
        "tier": "core",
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
        "tier": "core",
    },
    {
        "name": "get_frame",
        "description": "Saves one video frame as a JPEG and returns its path.",
        "params": _params(
            {
                "participant": _PARTICIPANT,
                "timestamp": {**_SECONDS, "description": "Video second to grab."},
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
        "tier": "extended",
    },
]


def list_tools(tier: str = "") -> list[dict[str, Any]]:
    """The public catalog; *tier* ``"core"`` drops the extended tools."""
    return [
        {key: tool[key] for key in ("name", "description", "params", "writes", "tier")}
        for tool in TOOLS
        if tier in ("", tool["tier"])
    ]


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
    try:
        check_args(tool["params"], args)
        return tool["handler"](args, actor)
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
        with _activity_lock:
            _activity_seq += 1
            _activity.append({"seq": _activity_seq, **entry})
