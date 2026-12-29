"""In-app investigations: the local model answers a research question with tools.

``run_investigation`` is the loop: the model sees the agent tools it is handed,
calls them, reads the clipped results, and ends by calling ``finish`` with an
answer and the moments that support it. The loop owns no clipgen data; the
caller passes the tool catalog and ``call_tool`` (the registry's, in the app),
which keeps this module below the registry and testable with fakes.

An investigation is a thread of turns: a question, then follow-ups, each with
its own answer. Follow-ups see the earlier questions and answers, not their
tool results. Finished threads live in the ``investigations`` section of
``clipgen.json``. The running turn lives in memory only, so a crash leaves no
half-written record. Outside agents add findings to the same section through
``save_finding``.
"""

from __future__ import annotations

import base64
import json
import math
import threading
import time
import uuid
from collections.abc import Callable
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import agent_view
import collab
import config
import llm_client
import manifest
import utils

ACTOR = "agent:local"

# Model turns per investigation, and tool calls honoured per turn.
MAX_TURNS = 12
MAX_CALLS_PER_TURN = 4
# One result's share of the smallest window, as agent_view.cost counts it.
RESULT_CHARS = 3000
# Conversation budget at the smallest window; tool schemas come on top.
HISTORY_CHARS = 11000
# History each extra token of window buys; event tables measured 2.4 a token.
HISTORY_CHARS_PER_TOKEN = 2.2
# Tokens left for the model's reply.
REPLY_TOKENS = 1024
# Most frames kept, however large the window.
MAX_FRAMES_KEPT = 6
MAX_EVIDENCE = 20
# Earlier turns a follow-up sees.
MAX_HISTORY_TURNS = 4
# Length of a cut made from a moment that names no end.
SPAN_SECONDS = 10
# What finish may ask the loop to cut from the evidence.
MAKE_KINDS = ("clip", "screen", "gif", "reel")
# Pixel width of a frame the model looks at; about 340 tokens at 16:9.
FRAME_WIDTH = 768
# Frames per step, and frames kept at the smallest window.
MAX_IMAGES = 2
# What one frame costs in history; the router caps a frame at 400 tokens.
IMAGE_CHARS = 1400
# How to read agent_view's tables.
_TABLES_NOTE = (
    "Tool results are tables: each row follows cols, every_row holds values "
    "all rows share, and not_shown counts rows left out, from the first one."
)
# Only one of these is true of a model, depending on its window.
_FINDINGS_NOTE = "list_findings shows what earlier investigations found."
_NO_FINDINGS_NOTE = (
    "You cannot read earlier investigations or findings here. If the question "
    "needs them, say so in finish."
)
# Small models forget the cut they were asked for once they have the answer.
_MAKE_REMINDER = " If the researcher asked for clips or images, set make."
_FRAME_DROPPED = "(older frame dropped; call get_frame again to see it)"
# How long a turn waits for work it started, and how often it looks.
WAIT_SECONDS = 3600
POLL_SECONDS = 5.0
# llama.cpp's wording when a request does not fit the window.
_OVERFLOW = "exceeds the available context size"


def budgets(context: int) -> dict[str, int]:
    """Result, history and kept-frame limits for a *context*-token window.

    Extra tokens go to history. A step's unread results must fit in history
    together, so one result gets a quarter. Sizes are ``agent_view.cost``.
    """
    scale = context / llm_client.MIN_CONTEXT
    extra = max(0, context - llm_client.MIN_CONTEXT)
    history = HISTORY_CHARS + int(HISTORY_CHARS_PER_TOKEN * extra)
    return {
        "result": max(RESULT_CHARS, history // MAX_CALLS_PER_TURN),
        "history": history,
        "frames": min(MAX_FRAMES_KEPT, int(MAX_IMAGES * scale)),
    }


_FINISH_TOOL: dict[str, Any] = {
    "type": "function",
    "function": {
        "name": "finish",
        "description": (
            "End the investigation. Give the answer and the moments that support it."
        ),
        "parameters": {
            "type": "object",
            "properties": {
                "answer": {
                    "type": "string",
                    "description": "The answer for the researcher, in a few sentences.",
                },
                "evidence": {
                    "type": "array",
                    "description": "Moments that support the answer.",
                    "items": {
                        "type": "object",
                        "properties": {
                            "participant": {"type": "string"},
                            "start": {"type": "number", "description": "Video second."},
                            "end": {"type": "number", "description": "Video second."},
                            "note": {
                                "type": "string",
                                "description": "What this moment shows.",
                            },
                        },
                        "required": ["participant", "start"],
                    },
                },
                "make": {
                    "type": "array",
                    "items": {"type": "string", "enum": list(MAKE_KINDS)},
                    "description": (
                        "Cuts the evidence moments into these. Set it whenever the "
                        "researcher asks for clips, screenshots, GIFs or a reel, "
                        "and never otherwise."
                    ),
                },
            },
            "required": ["answer"],
        },
    },
}


def openai_tools(catalog: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """The registry's catalog in the shape ``llm_client.chat`` sends, plus ``finish``."""
    tools = [
        {
            "type": "function",
            "function": {
                "name": tool["name"],
                "description": tool["description"],
                "parameters": tool["params"],
            },
        }
        for tool in catalog
    ]
    return [*tools, _FINISH_TOOL]


# What a schema keeps for the local model; call_tool still checks the rest.
_SCHEMA_KEYS = ("type", "enum", "items", "properties", "required")


def _trimmed(schema: dict[str, Any], text: str = "") -> dict[str, Any]:
    """*schema* without limits, defaults and long text; *text* describes it."""
    kept = {key: schema[key] for key in _SCHEMA_KEYS if schema.get(key) is not None}
    if "items" in kept:
        kept["items"] = _trimmed(kept["items"])
    if "properties" in kept:
        kept["properties"] = {k: _trimmed(v) for k, v in kept["properties"].items()}
    if not kept.get("required", True):
        del kept["required"]
    if text:
        kept["description"] = text
    return kept


def local_tool(tool: dict[str, Any]) -> dict[str, Any]:
    """A registry tool as the local model is offered it, cut by its ``loop`` block."""
    loop = tool["loop"]
    known = tool["params"]["properties"]
    params = _trimmed({**tool["params"], "properties": {}})
    params["properties"] = {
        name: _trimmed(known[name], text) for name, text in loop["params"].items()
    }
    return {
        "name": tool["name"],
        "description": loop["description"],
        "params": params,
    }


def investigate_model() -> str:
    """Blank ``LLM_INVESTIGATE_MODEL`` follows the summary model."""
    return config.LLM_INVESTIGATE_MODEL or config.LLM_SUMMARY_MODEL


def _is_image(part: Any) -> bool:
    return isinstance(part, dict) and part.get("type") == "image_url"


def _chars(messages: list[dict[str, Any]]) -> int:
    """The conversation's cost as JSON, each frame counted as ``IMAGE_CHARS``."""
    total = 2 * len(messages)
    for message in messages:
        content = message.get("content")
        if isinstance(content, list):
            text = [part for part in content if not _is_image(part)]
            total += IMAGE_CHARS * (len(content) - len(text))
            message = {**message, "content": text}
        total += agent_view.cost(json.dumps(message, ensure_ascii=False))
    return total


def _last_turn(messages: list[dict[str, Any]]) -> int:
    """Index of the newest assistant message; what follows is unread."""
    return max(
        (i for i, m in enumerate(messages) if m.get("role") == "assistant"),
        default=-1,
    )


def _images(messages: list[dict[str, Any]]) -> int:
    """How many frames *messages* carry."""
    parts = [m["content"] for m in messages if isinstance(m.get("content"), list)]
    return sum(_is_image(part) for content in parts for part in content)


def _drop_frames(messages: list[dict[str, Any]], keep: int) -> None:
    """Keep the newest *keep* frames; an older one becomes a short note."""
    for message in reversed(messages):
        content = message.get("content")
        if not isinstance(content, list):
            continue
        for index in range(len(content) - 1, -1, -1):
            if not _is_image(content[index]):
                continue
            if keep > 0:
                keep -= 1
            else:
                content[index] = {"type": "text", "text": _FRAME_DROPPED}


def _compact(
    messages: list[dict[str, Any]],
    budget: int = HISTORY_CHARS,
    frames: int = MAX_IMAGES,
    target: int | None = None,
) -> None:
    """Once the conversation outgrows *budget*, drop old results down to *target*.

    Any change to an earlier message makes llama.cpp read the prompt again
    from there (Qwen can rewind only to saved points), so results go rarely
    and many at once: *target* is half the budget unless given. Frames
    likewise: past *frames*, half of them stay. Unread results and frames
    stay; only the overflow retry (budget 0) drops those, down to the newest.
    """
    unread = messages[_last_turn(messages) + 1 :]
    if not budget:
        _drop_frames(messages, 1)
    elif _images(messages) > frames:
        _drop_frames(messages, max(frames // 2, _images(unread)))
    if _chars(messages) <= budget:
        return
    target = budget // 2 if target is None else target
    results = [m for m in messages if m.get("role") == "tool"]
    keep = max(1, sum(m.get("role") == "tool" for m in unread)) if budget else 1
    for message in results[: len(results) - keep]:
        if _chars(messages) <= target:
            return
        if not message.get("dropped"):
            message["content"] = '{"note": "older result dropped to save space"}'
            message["dropped"] = True


def _frame_part(result: Any) -> dict[str, Any] | None:
    """A ``get_frame`` result's JPEG as an image content part; None if unreadable."""
    try:
        data = Path(str(result["path"])).read_bytes()
    except (KeyError, TypeError, OSError):
        return None
    if not data:
        return None
    url = "data:image/jpeg;base64," + base64.b64encode(data).decode("ascii")
    return {"type": "image_url", "image_url": {"url": url}}


def _frame_label(arguments: dict[str, Any]) -> str:
    """What a frame shows, in words the model can cite."""
    label = f"{arguments.get('participant')} at {arguments.get('timestamp')}s"
    return label + (", zoomed in" if arguments.get("rect") else "")


def _run_tool(
    name: str,
    arguments: dict[str, Any],
    call_tool: Callable[[str, dict[str, Any], str], Any],
    frames: list[dict[str, Any]],
    fixed: dict[str, Any],
    hidden: list[str],
) -> Any:
    """Run one offered tool; a refusal comes back as ``{"error": ...}``.

    *fixed* holds arguments the loop sets, such as a frame's width; *hidden*
    names parameters it does not offer, dropped when the model sends one anyway.

    A frame ``get_frame`` grabbed joins *frames* as a label and an image part,
    and the model reads a short note in its place.
    """
    looking = name == "get_frame"
    if looking and len(frames) >= 2 * MAX_IMAGES:
        return {"error": f"Only {MAX_IMAGES} frames per step."}
    # A copy: handlers load media into their arguments, the step must not.
    offered = {k: v for k, v in arguments.items() if k not in hidden}
    asked = agent_view.sent_args(name, offered)
    sent = {**json.loads(json.dumps(asked)), **fixed}
    try:
        result = call_tool(name, sent, ACTOR)
    except Exception as exc:
        # The registry's refusals are instructions for the next try.
        return {"error": str(getattr(exc, "message", exc))}
    if not looking:
        return result
    part = _frame_part(result)
    if part is None:
        return {"error": "The frame could not be read."}
    label = _frame_label(arguments)
    frames += [{"type": "text", "text": f"Frame {label}:"}, part]
    return {"frame": label, "note": "The image follows."}


def _wait(done: Callable[[], bool], cancel_event: threading.Event | None) -> None:
    """Poll *done* until it is true, the wait is too long, or Stop."""
    deadline = time.monotonic() + WAIT_SECONDS
    while not done() and time.monotonic() < deadline:
        if cancel_event is None:
            time.sleep(POLL_SECONDS)
        elif cancel_event.wait(POLL_SECONDS):
            return


def _await_transcripts(
    started: dict[str, Any],
    call_tool: Callable[[str, dict[str, Any], str], Any],
    cancel_event: threading.Event | None,
) -> dict[str, Any]:
    """*started* plus how each transcript it queued, or found running, ended.

    The step shows on the page meanwhile. A transcript stops the wait once it
    is readable, or once nothing more is coming: no transcription or Redact
    pass left to run.
    """
    waiting = [*started["queued"], *started.get("running", [])]
    ready: list[str] = []
    stuck: dict[str, str] = {}

    def done() -> bool:
        rows = {p["id"]: p for p in call_tool("get_project", {}, ACTOR)["participants"]}
        for pid in list(waiting):
            row = rows.get(pid) or {}
            transcript = row.get("transcript")
            if transcript and transcript.get("readable"):
                ready.append(pid)
            elif row.get("transcribing") or (transcript or {}).get("redacting"):
                continue
            elif transcript:
                stuck[pid] = "Transcribed, but Redact has not checked it."
            else:
                stuck[pid] = "Transcription did not finish."
            waiting.remove(pid)
        return not waiting

    _wait(done, cancel_event)
    stuck.update(dict.fromkeys(waiting, "Still transcribing."))
    answer: dict[str, Any] = {**started, "ready": ready}
    if stuck:
        answer["not_ready"] = stuck
    hints = []
    if ready:
        hints.append("Read the ready transcripts now.")
    if stuck:
        hints.append("Tell the researcher which ones are not ready.")
    answer["hint"] = " ".join(hints)
    return answer


def _await_analyses(
    started: dict[str, Any],
    call_tool: Callable[[str, dict[str, Any], str], Any],
    cancel_event: threading.Event | None,
) -> dict[str, Any]:
    """How each pass ``run_analysis`` *started*, or found running, ended."""
    pid = started["participant"]
    asked = [*started.get("queued", []), *started.get("running", [])]
    seen: dict[str, Any] = {}

    def left() -> list[str]:
        live = [*seen.get("running", []), *seen.get("queued", [])]
        return [kind for kind in asked if kind in live]

    def done() -> bool:
        seen.clear()
        seen.update(call_tool("get_analysis", {"participant": pid}, ACTOR))
        return not left()

    _wait(done, cancel_event)
    failed = seen.get("failed", {})
    unwritten = {
        kind: failed.get(kind)
        or ("Still being written." if kind in left() else "It was not written.")
        for kind in asked
        if kind in failed or kind not in seen["made_by"]
    }
    written = [kind for kind in asked if kind not in unwritten]
    answer: dict[str, Any] = {"participant": pid, "written": written}
    hints = []
    if written:
        hints.append("Read them with get_analysis now.")
    if unwritten:
        answer["not_written"] = unwritten
        hints.append("Tell the researcher what was not written, and why.")
    answer["hint"] = " ".join(hints)
    return answer


def _await_work(
    name: str,
    result: Any,
    fixed: dict[str, Any],
    call_tool: Callable[[str, dict[str, Any], str], Any],
    cancel_event: threading.Event | None,
) -> Any:
    """*result*, once the work *name* started or reports on has ended."""
    if not isinstance(result, dict):
        return result
    # A paused scan is not waited for.
    live = ("queued", "running")
    try:
        if name == "start_transcription" and (
            result.get("queued") or result.get("running")
        ):
            return _await_transcripts(result, call_tool, cancel_event)
        if name == "get_scan" and result.get("status") in live:
            asked = {"task_id": result["task_id"], **fixed}

            def ended() -> bool:
                result.update(call_tool(name, asked, ACTOR))
                return result["status"] not in live

            _wait(ended, cancel_event)
        if name == "run_analysis" and result.get("status") == "running":
            return _await_analyses(result, call_tool, cancel_event)
    except Exception as exc:
        # The study changed meanwhile, such as a setting that now refuses.
        return {"error": str(getattr(exc, "message", exc))}
    return result


def _evidence(raw: Any) -> list[dict[str, Any]]:
    """The model's evidence list, kept only where it names a moment."""
    kept: list[dict[str, Any]] = []
    for item in raw if isinstance(raw, list) else []:
        if not isinstance(item, dict) or not item.get("participant"):
            continue
        try:
            raw_start = float(item.get("start"))
            raw_end = float(item.get("end") or raw_start)
        except (TypeError, ValueError):
            continue
        # A NaN or infinite time breaks the JSON the Investigate tab reads.
        if not (math.isfinite(raw_start) and math.isfinite(raw_end)):
            continue
        start = max(0.0, raw_start)
        end = max(start, raw_end)
        kept.append(
            {
                "participant": str(item["participant"]),
                "start": round(start, 2),
                "end": round(end, 2),
                "note": str(item.get("note") or "").strip(),
            }
        )
    return kept[:MAX_EVIDENCE]


def _make_artifacts(
    evidence: list[dict[str, Any]],
    make: Any,
    call_tool: Callable[[str, dict[str, Any], str], Any],
    on_step: Callable[[dict[str, Any]], None] | None,
    cancel_event: threading.Event | None,
) -> list[dict[str, str]]:
    """Cut *evidence* into the kinds *make* names; returns ``{id, type}`` refs.

    Each cut is a registry call reported as a step. A failed cut is a failed
    step; the answer stands.
    """
    kinds = [k for k in MAKE_KINDS if isinstance(make, list) and k in make]
    spans = [
        {
            "participant": e["participant"],
            "start": e["start"],
            "end": e["end"] if e["end"] > e["start"] else e["start"] + SPAN_SECONDS,
            "label": e["note"],
        }
        for e in evidence
    ]
    refs: list[dict[str, str]] = []
    for kind in kinds if spans else []:
        if cancel_event is not None and cancel_event.is_set():
            break
        if kind == "reel":
            name, arguments = "make_reel", {"segments": spans}
        else:
            name, arguments = "make_clips", {"clips": spans, "format": kind}
        step: dict[str, Any] = {"tool": name, "arguments": arguments, "ok": True}
        started = time.monotonic()
        try:
            result = call_tool(name, arguments, ACTOR)
        except Exception as exc:
            result = None
            step.update(ok=False, error=str(getattr(exc, "message", exc)))
        if isinstance(result, dict) and kind == "reel":
            refs.append({"id": result["id"], "type": "reel"})
        elif isinstance(result, dict):
            refs.extend({"id": c["id"], "type": kind} for c in result["clips"])
            if result.get("failed"):
                step.update(ok=False, error=f"{len(result['failed'])} cuts failed")
        step["ms"] = round((time.monotonic() - started) * 1000)
        if on_step is not None:
            on_step(step)
    return refs


def _ask(
    messages: list[dict[str, Any]],
    tools: list[dict[str, Any]],
    model: str | None,
    cancel_event: threading.Event | None,
    history: int = HISTORY_CHARS,
    must_call: bool = False,
) -> dict[str, Any] | str:
    """One model turn, or the reason there was none; *must_call* bars prose.

    A request the window cannot hold is retried at half the *history* budget,
    then with every older result dropped: token counts vary by model and text.
    """
    for budget in (None, history // 2, 0):
        if budget is not None:
            _compact(messages, budget, target=budget)
        sent = [{k: v for k, v in m.items() if k != "dropped"} for m in messages]
        turn = llm_client.chat(
            sent,
            tools=tools,
            model=model,
            cancel_event=cancel_event,
            must_call=must_call,
        )
        if turn is not None:
            return turn
        reason = llm_client.take_last_error() or "The local model gave no answer."
        if _OVERFLOW not in reason:
            return reason
    return reason


def _history(
    turns: list[dict[str, Any]] | None, limit: int = RESULT_CHARS
) -> list[dict[str, Any]]:
    """Earlier answered turns as user and assistant messages, newest kept."""
    answered = [t for t in turns or [] if t.get("status") == "done" and t.get("answer")]
    messages: list[dict[str, Any]] = []
    for turn in answered[-MAX_HISTORY_TURNS:]:
        answer = turn["answer"]
        moments = [
            f"{e['participant']} {e['start']:g}-{e['end']:g}s"
            + (f" ({e['note']})" if e.get("note") else "")
            for e in turn.get("evidence") or []
        ]
        if moments:
            answer += "\nEvidence: " + "; ".join(moments)
        if len(answer) > limit:
            answer = answer[:limit] + "…"
        messages.append({"role": "user", "content": turn["question"]})
        messages.append({"role": "assistant", "content": answer})
    return messages


def _cancel_started(
    started: list[tuple[str, dict[str, Any]]],
    call_tool: Callable[[str, dict[str, Any], str], Any],
    on_step: Callable[[dict[str, Any]], None] | None,
) -> None:
    """Cancel the scans and analyses a stopped turn *started*.

    Each is the call that cancels it. One that already ended leaves no step.
    """
    for name, arguments in started:
        step: dict[str, Any] = {"tool": name, "arguments": arguments, "ok": True}
        began = time.monotonic()
        try:
            result = call_tool(name, arguments, ACTOR)
        except Exception as exc:
            if getattr(exc, "fields", {}).get("reason") == "already_ended":
                continue
            step.update(ok=False, error=str(getattr(exc, "message", exc)))
        else:
            if isinstance(result, dict) and result.get("cancelled") == []:
                continue
        step["ms"] = round((time.monotonic() - began) * 1000)
        if on_step is not None:
            on_step(step)


def _cancel_call(name: str, result: Any) -> tuple[str, dict[str, Any]] | None:
    """The call that cancels what *name* just started; None when nothing runs on."""
    if not isinstance(result, dict):
        return None
    if name == "start_scan" and result.get("task_id"):
        return "cancel_scan", {"task_id": result["task_id"]}
    if name == "run_analysis" and result.get("queued"):
        return name, {"participant": result["participant"], "cancel": True}
    return None


def _call_message(turn: dict[str, Any], calls: list[dict[str, Any]]) -> dict[str, Any]:
    """The model's turn as the assistant message the next request carries."""
    return {
        "role": "assistant",
        "content": turn["content"],
        "tool_calls": [
            {
                "id": call["id"],
                "type": "function",
                "function": {
                    "name": call["name"],
                    "arguments": json.dumps(call["arguments"] or {}),
                },
            }
            for call in calls
        ],
    }


def _system(offered: set[str], withheld: list[str]) -> str:
    """The system prompt, with a line for each thing only some models can do."""
    lines = [config.LLM_INVESTIGATE_SYSTEM, _TABLES_NOTE]
    if "list_findings" in offered:
        lines.append(_FINDINGS_NOTE)
    elif "list_findings" in withheld:
        lines.append(_NO_FINDINGS_NOTE)
    if "get_frame" in offered:
        # Only a model that can see is told about looking.
        lines.append(config.LLM_INVESTIGATE_VISION)
    return "\n".join(lines)


def _refusal(name: str, withheld: list[str]) -> str:
    """Why a tool the model was not offered will not run; small models invent some."""
    if name in withheld:
        return f"{name} needs a model with a larger window."
    if name in ("make_clips", "make_reel"):
        return "Cuts are made by finish: list the moments and set make."
    return f"No tool named {name} here."


def run_investigation(
    question: str,
    offer: dict[str, Any],
    call_tool: Callable[[str, dict[str, Any], str], Any],
    cancel_event: threading.Event | None = None,
    on_step: Callable[[dict[str, Any]], None] | None = None,
    model: str | None = None,
    history: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Let the local model work *question* out with the tools in *offer*.

    *offer* is ``agent_tools.loop_offer``'s answer: the model's ``window``, its
    ``tools`` in the chat shape, the ``args`` the loop adds to a call, the
    ``hidden`` parameters it drops from one, and the ``withheld`` tools that need a larger window. *call_tool* runs one by name
    and raises on refusal (its message goes back to the model). *on_step*
    receives each tool call as it finishes. *history* is the thread's earlier
    turns.
    Returns ``{status, answer, evidence, artifacts, error}`` with status
    ``done``, ``failed`` or ``cancelled``. ``finish`` may ask for the evidence
    to be cut into clips, stills or a reel; ``artifacts`` names them. A
    cancelled turn cancels the scans and analyses it started.
    """
    tools = offer["tools"]
    limits = budgets(offer["window"])
    offered = {tool["function"]["name"] for tool in tools}
    messages: list[dict[str, Any]] = [
        {"role": "system", "content": _system(offered, offer["withheld"])},
        *_history(history, limits["result"]),
        {"role": "user", "content": question},
    ]

    def outcome(status: str, answer: str = "", evidence: Any = None, error: str = ""):
        return {
            "status": status,
            "answer": answer.strip(),
            "evidence": _evidence(evidence),
            "artifacts": [],
            "error": error,
        }

    # Calls that cancel what this turn started; Stop makes them.
    undo: list[tuple[str, dict[str, Any]]] = []

    def cancelled() -> dict[str, Any]:
        _cancel_started(undo, call_tool, on_step)
        return outcome("cancelled")

    # A prose reply: the answer, unless the model then calls another tool.
    prose = ""
    # Calls other than finish, made once only finish is left.
    strays = 0
    # One extra try after the last step. A changed tool list would empty the cache.
    for turn_number in range(1, MAX_TURNS + 2):
        if turn_number == MAX_TURNS:
            nudge = "You are out of steps. Call finish now with what you found."
            nudge += _MAKE_REMINDER
            messages.append({"role": "user", "content": nudge})
        closing = turn_number >= MAX_TURNS
        must_call = bool(prose) or closing
        _compact(messages, limits["history"], limits["frames"])
        turn = _ask(messages, tools, model, cancel_event, limits["history"], must_call)
        if cancel_event is not None and cancel_event.is_set():
            return cancelled()
        if isinstance(turn, str):
            # The prose answer stands if the follow-up turn went wrong.
            return outcome("done", prose) if prose else outcome("failed", error=turn)
        calls = turn["tool_calls"][:MAX_CALLS_PER_TURN]
        if not calls:
            if must_call:
                # Plain text again: take it as the answer, without evidence.
                return outcome("done", turn["content"] or prose)
            # Small models often answer, or plan, in prose; ask which it was.
            prose = turn["content"]
            messages.append({"role": "assistant", "content": prose})
            nudge = (
                "If that is your answer, call finish with it and the moments that "
                "support it. If not, call the next tool."
            )
            nudge += _MAKE_REMINDER
            messages.append({"role": "user", "content": nudge})
            continue
        messages.append(_call_message(turn, calls))
        # Frames this step grabbed; they follow the tool results as one message.
        frames: list[dict[str, Any]] = []
        for call in calls:
            arguments = call["arguments"]
            fixed = offer["args"].get(call["name"], {})
            if call["name"] == "finish" and arguments is not None:
                answer = str(arguments.get("answer") or turn["content"] or prose)
                done = outcome("done", answer, arguments.get("evidence"))
                done["artifacts"] = _make_artifacts(
                    done["evidence"],
                    arguments.get("make"),
                    call_tool,
                    on_step,
                    cancel_event,
                )
                return done
            step: dict[str, Any] = {"tool": call["name"], "arguments": arguments}
            started = time.monotonic()
            if arguments is None:
                result: Any = {"error": "The arguments were not a JSON object."}
            elif closing:
                result = {"error": "Only finish is left. Call finish now."}
            elif call["name"] not in offered:
                result = {"error": _refusal(call["name"], offer["withheld"])}
            else:
                result = _run_tool(
                    call["name"],
                    arguments,
                    call_tool,
                    frames,
                    fixed,
                    offer["hidden"].get(call["name"], []),
                )
            step["ok"] = not (isinstance(result, dict) and "error" in result)
            if step["ok"] and (cancel := _cancel_call(call["name"], result)):
                undo.append(cancel)
            if not step["ok"]:
                step["error"] = str(result["error"])
            step["ms"] = round((time.monotonic() - started) * 1000)
            if on_step is not None:
                on_step(step)
            result = _await_work(call["name"], result, fixed, call_tool, cancel_event)
            text = agent_view.render(call["name"], arguments, result, limits["result"])
            messages.append(
                {"role": "tool", "tool_call_id": call["id"], "content": text}
            )
            if cancel_event is not None and cancel_event.is_set():
                return cancelled()
        if frames:
            messages.append({"role": "user", "content": frames})
        # A finish that did not parse is still an answer.
        if not closing and any(call["name"] != "finish" for call in calls):
            prose = ""
        strays += closing
        if strays > 1:
            break
    if prose:
        return outcome("done", prose)
    return outcome("failed", error="The model did not finish within its steps.")


# ---------------------------------------------------------------------------
# Records: the ``investigations`` manifest section, and the one live run
# ---------------------------------------------------------------------------

_SECTION = "investigations"
_lock = threading.Lock()
# The running investigation: {"record": dict, "cancel": Event}; one at a time.
_live: dict[str, Any] = {}


def _stored() -> list[dict[str, Any]]:
    data = manifest.load_manifest_section(_SECTION, default={})
    items = data.get("items") if isinstance(data, dict) else None
    return [
        item
        for item in items or []
        if isinstance(item, dict) and isinstance(item.get("turns"), list)
    ]


def _store(items: list[dict[str, Any]]) -> None:
    manifest.save_manifest_section(_SECTION, {"items": items} if items else None)
    collab.bump("investigations")


def _now() -> str:
    return datetime.now(UTC).isoformat()


def list_investigations() -> list[dict[str, Any]]:
    """Every thread, oldest first; the running one carries its live turn."""
    with _lock:
        items = _stored()
        if _live:
            record = dict(_live["record"])
            record["turns"] = [
                {**turn, "steps": list(turn["steps"])} for turn in record["turns"]
            ]
            ids = [item["id"] for item in items]
            if record["id"] in ids:
                items[ids.index(record["id"])] = record
            else:
                items.append(record)
    return items


def running_id() -> str:
    """The id of the thread with a running turn; "" when none runs."""
    with _lock:
        return _live["record"]["id"] if _live else ""


def save_finding(
    question: str,
    answer: str,
    evidence: Any = None,
    created_by: str = "",
    model: str = "",
    artifacts: list[dict[str, str]] | None = None,
) -> dict[str, Any]:
    """Store a finished finding; outside agents record theirs through this."""
    turn: dict[str, Any] = {
        "question": question.strip(),
        "status": "done",
        "model": model,
        "steps": [],
        "answer": answer.strip(),
        "evidence": _evidence(evidence),
        "artifacts": list(artifacts or []),
        "error": "",
        "created_at": _now(),
        "finished_at": _now(),
    }
    if created_by:
        turn["created_by"] = created_by
    record = {
        "id": f"inv_{uuid.uuid4().hex[:8]}",
        "created_at": _now(),
        "turns": [turn],
    }
    with _lock:
        _store([*_stored(), record])
    return record


def delete_investigation(investigation_id: str) -> bool:
    """Remove a finished thread; False when there is none."""
    with _lock:
        items = _stored()
        kept = [item for item in items if item.get("id") != investigation_id]
        if len(kept) == len(items):
            return False
        _store(kept)
    return True


def start_investigation(
    question: str,
    offer: dict[str, Any],
    call_tool: Callable[[str, dict[str, Any], str], Any],
    thread_id: str = "",
    read_turns: Callable[[list[dict[str, Any]]], list[dict[str, Any]]] = list,
) -> dict[str, Any] | None:
    """Start a turn on a daemon thread; ``None`` while another one runs.

    *thread_id* continues that thread with a follow-up; ``LookupError`` when
    there is no such thread. *read_turns* redacts the earlier turns it reads.
    """
    model = investigate_model()
    turn: dict[str, Any] = {
        "question": question.strip(),
        "status": "running",
        "model": llm_client.model_label(model),
        "steps": [],
        "answer": "",
        "evidence": [],
        "artifacts": [],
        "error": "",
        "created_at": _now(),
    }
    cancel = threading.Event()
    with _lock:
        if _live:
            return None
        record: dict[str, Any] | None
        if thread_id:
            record = next((i for i in _stored() if i["id"] == thread_id), None)
            if record is None:
                raise LookupError(thread_id)
        else:
            record = {
                "id": f"inv_{uuid.uuid4().hex[:8]}",
                "created_at": _now(),
                "turns": [],
            }
        turns: list[dict[str, Any]] = record["turns"]
        history = list(turns)
        turns.append(turn)
        _live.update(record=record, cancel=cancel)

    def run() -> None:
        try:
            result = run_investigation(
                turn["question"],
                offer,
                call_tool,
                cancel,
                turn["steps"].append,
                model,
                read_turns(history),
            )
        except Exception as exc:
            utils.warning_print(f"Investigation failed: {exc}")
            result = {
                "status": "failed",
                "answer": "",
                "evidence": [],
                "artifacts": [],
                "error": str(exc),
            }
        with _lock:
            turn.update(result, finished_at=_now())
            _live.clear()
            # A stopped turn that found nothing is not worth keeping.
            if turn["status"] == "cancelled" and not turn["steps"]:
                turns.remove(turn)
            items = _stored()
            ids = [item["id"] for item in items]
            if record["id"] in ids:
                items[ids.index(record["id"])] = record
            elif turns:
                items.append(record)
            else:
                return
            _store(items)

    threading.Thread(target=run, daemon=True, name="investigation").start()
    return {**record, "turns": [dict(t) for t in turns]}


def stop_investigation() -> bool:
    """Ask the running investigation to stop; False when none runs."""
    with _lock:
        cancel = _live.get("cancel")
    if cancel is None:
        return False
    cancel.set()
    return True
