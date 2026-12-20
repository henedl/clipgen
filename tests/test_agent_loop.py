"""The in-app investigation loop and its records, with a scripted model."""

import json
import threading

import pytest
from flask import Flask

import agent_loop
import agent_tools
import config
import llm_client
import overview
import server_utils
import transcripts_server

_CATALOG = [
    {"name": "get_project", "description": "Start here.", "params": {"type": "object"}},
    {
        "name": "search_transcript",
        "description": "Finds.",
        "params": {"type": "object"},
    },
]
TOOLS = agent_loop.openai_tools(_CATALOG)
SCAN_TOOLS = agent_loop.openai_tools(
    [{"name": "start_scan", "description": "Scans.", "params": {"type": "object"}}]
)


def _call(name, call_id="c1", **arguments):
    return {"id": call_id, "name": name, "arguments": arguments}


def _turn(*calls, content=""):
    return {"content": content, "tool_calls": list(calls)}


def _finish(answer="Done.", **extra):
    return _turn(_call("finish", "f", answer=answer, **extra))


@pytest.fixture(autouse=True)
def window(monkeypatch):
    """Every model gets the smallest window unless a test sets another."""
    seen: list = []
    size = {"tokens": llm_client.MIN_CONTEXT}

    def fake_context(model):
        seen.append(model)
        return size["tokens"]

    monkeypatch.setattr(agent_loop.llm_client, "context_tokens", fake_context)
    return size, seen


def _fits_smallest_window(tools) -> bool:
    """Schemas plus the smallest window's history leave room for a reply."""
    chars = (
        len(json.dumps(tools)) + agent_loop.budgets(llm_client.MIN_CONTEXT)["history"]
    )
    tokens = chars / llm_client.CHARS_PER_TOKEN + agent_loop.REPLY_TOKENS
    return tokens < llm_client.MIN_CONTEXT


@pytest.fixture
def model(monkeypatch):
    """Scripts ``llm_client.chat``: queue turns, read back what it was sent."""
    script: list = []
    sent: list = []

    def fake_chat(
        messages, *, tools=None, model=None, cancel_event=None, on_token=None
    ):
        sent.append({"messages": json.loads(json.dumps(messages)), "tools": tools})
        turn = script.pop(0)
        if callable(turn):
            turn = turn()
        return turn

    monkeypatch.setattr(agent_loop.llm_client, "chat", fake_chat)
    monkeypatch.setattr(
        agent_loop.llm_client, "take_last_error", lambda: "model said no"
    )
    return script, sent


def _run(model, call_tool=None, tools=TOOLS, **kwargs):
    steps: list = []

    def default_tool(name, arguments, actor):
        return {"tool": name, "actor": actor, **arguments}

    result = agent_loop.run_investigation(
        "What happened?",
        tools,
        call_tool or default_tool,
        on_step=steps.append,
        **kwargs,
    )
    return result, steps


# ---- The loop ----


def test_tools_reach_the_model_in_the_chat_shape_with_finish():
    names = [tool["function"]["name"] for tool in TOOLS]
    assert names == ["get_project", "search_transcript", "finish"]
    assert TOOLS[0] == {
        "type": "function",
        "function": {
            "name": "get_project",
            "description": "Start here.",
            "parameters": {"type": "object"},
        },
    }
    assert TOOLS[-1]["function"]["parameters"]["required"] == ["answer"]


def test_a_tool_it_was_not_offered_does_not_run(model):
    script, _sent = model
    script += [_turn(_call("make_clips", participant="P01")), _finish()]
    ran: list = []

    result, steps = _run(model, lambda name, args, actor: ran.append(name))

    assert result["status"] == "done"
    assert ran == []
    assert steps[0]["ok"] is False
    assert "make_clips" in steps[0]["error"]


def test_a_run_calls_tools_then_finishes_with_evidence(model):
    script, sent = model
    script += [
        _turn(_call("get_project")),
        _turn(_call("search_transcript", "c2", query="export"), content="Looking."),
        _finish(
            "P01 could not find export.",
            evidence=[
                {"participant": "P01", "start": 1, "end": 4.126, "note": " asked "},
                {"participant": "", "start": 2},
                {"participant": "P01", "start": "soon"},
                "not a moment",
            ],
        ),
    ]

    result, steps = _run(model)

    assert result == {
        "status": "done",
        "answer": "P01 could not find export.",
        "evidence": [
            {"participant": "P01", "start": 1.0, "end": 4.13, "note": "asked"}
        ],
        "artifacts": [],
        "error": "",
    }
    assert [(s["tool"], s["arguments"], s["ok"]) for s in steps] == [
        ("get_project", {}, True),
        ("search_transcript", {"query": "export"}, True),
    ]
    # The first request: the system prompt and the question, with every tool.
    first = sent[0]["messages"]
    assert first[0] == {"role": "system", "content": config.LLM_INVESTIGATE_SYSTEM}
    assert first[1] == {"role": "user", "content": "What happened?"}
    assert sent[0]["tools"] == TOOLS
    # The last request carries each call and its result, credited to the local agent.
    last = sent[-1]["messages"]
    assert last[2]["tool_calls"][0]["function"] == {
        "name": "get_project",
        "arguments": "{}",
    }
    assert json.loads(last[3]["content"]) == {
        "tool": "get_project",
        "actor": "agent:local",
    }
    assert last[3]["tool_call_id"] == "c1"
    assert (last[4]["content"], last[5]["role"]) == ("Looking.", "tool")


def test_finish_can_ask_for_the_evidence_to_be_cut(model):
    script, _sent = model
    script += [
        _finish(
            "P01 got lost.",
            evidence=[
                {"participant": "P01", "start": 4, "note": "lost"},
                {"participant": "P02", "start": 9, "end": 12},
            ],
            make=["reel", "clip", "poster"],
        )
    ]
    calls: list = []

    def cut(name, arguments, actor):
        calls.append((name, arguments, actor))
        if name == "make_reel":
            raise server_utils.ApiError("A reel build is already in progress", 409)
        return {"clips": [{"id": "c1"}, {"id": "c2"}], "failed": []}

    result, steps = _run(model, cut)

    spans = [
        {"participant": "P01", "start": 4.0, "end": 14.0, "label": "lost"},
        {"participant": "P02", "start": 9.0, "end": 12.0, "label": ""},
    ]
    # Kinds run in a fixed order; an unknown kind is ignored.
    assert calls == [
        ("make_clips", {"clips": spans, "format": "clip"}, "agent:local"),
        ("make_reel", {"segments": spans}, "agent:local"),
    ]
    assert result["status"] == "done"
    assert result["artifacts"] == [
        {"id": "c1", "type": "clip"},
        {"id": "c2", "type": "clip"},
    ]
    assert [(s["tool"], s["ok"]) for s in steps] == [
        ("make_clips", True),
        ("make_reel", False),
    ]
    assert steps[1]["error"] == "A reel build is already in progress"


def test_finish_without_evidence_cuts_nothing(model):
    script, _sent = model
    script += [_finish("Nothing found.", make=["clip"])]

    result, steps = _run(model, lambda *a: pytest.fail("nothing to cut"))

    assert (result["artifacts"], steps) == ([], [])


def test_a_refused_tool_call_goes_back_to_the_model_as_an_error(model):
    script, sent = model
    script += [
        _turn(_call("search_transcript", query="")),
        _turn(_call("search_transcript", "c2", query=None) | {"arguments": None}),
        _finish(),
    ]

    def refusing(name, arguments, actor):
        raise server_utils.ApiError("arguments.query must not be empty")

    result, steps = _run(model, refusing)

    assert result["status"] == "done"
    assert steps[0]["ok"] is False
    assert steps[0]["error"] == "arguments.query must not be empty"
    assert json.loads(sent[1]["messages"][-1]["content"]) == {
        "error": "arguments.query must not be empty"
    }
    # Unparsable arguments never reach the tool.
    assert steps[1]["error"] == "The arguments were not a JSON object."


def test_a_tool_that_changes_its_arguments_leaves_the_step_as_asked(model):
    script, _sent = model
    script += [_turn(_call("get_project", parameters={"threshold": 3})), _finish()]

    def call_tool(name, arguments, actor):
        # Screenspace handlers load reference images into the parameters.
        arguments["parameters"]["template_image"] = object()
        return {"ok": True}

    _result, steps = _run(model, call_tool)

    assert steps[0]["arguments"] == {"parameters": {"threshold": 3}}


def test_only_a_few_calls_per_turn_are_honoured(model):
    script, _sent = model
    many = [
        _call("get_project", f"c{n}") for n in range(agent_loop.MAX_CALLS_PER_TURN + 3)
    ]
    script += [_turn(*many), _finish()]
    _result, steps = _run(model)
    assert len(steps) == agent_loop.MAX_CALLS_PER_TURN


def test_a_prose_answer_is_asked_once_for_its_evidence(model):
    script, sent = model
    script += [
        _turn(content="P01 struggled."),
        _finish("P01 struggled.", evidence=[{"participant": "P01", "start": 3}]),
    ]

    result, _steps = _run(model)

    assert result["answer"] == "P01 struggled."
    assert result["evidence"] == [
        {"participant": "P01", "start": 3.0, "end": 3.0, "note": ""}
    ]
    follow_up = sent[1]
    assert follow_up["messages"][-2] == {
        "role": "assistant",
        "content": "P01 struggled.",
    }
    assert "call finish" in follow_up["messages"][-1]["content"]
    assert [t["function"]["name"] for t in follow_up["tools"]] == ["finish"]


@pytest.mark.parametrize("second", [_turn(content="Still prose."), None])
def test_a_prose_answer_stands_when_the_follow_up_goes_nowhere(model, second):
    script, _sent = model
    script += [_turn(content="P01 struggled."), second]
    result, _steps = _run(model)
    assert result["status"] == "done"
    assert result["answer"] == ("Still prose." if second else "P01 struggled.")
    assert result["evidence"] == []


def test_the_last_turn_offers_only_finish(model, monkeypatch):
    monkeypatch.setattr(agent_loop, "MAX_TURNS", 3)
    script, sent = model
    script += [
        _turn(_call("get_project")),
        _turn(_call("get_project")),
        _finish("Late."),
    ]

    result, _steps = _run(model)

    assert result["answer"] == "Late."
    assert [t["function"]["name"] for t in sent[2]["tools"]] == ["finish"]
    assert "out of steps" in sent[2]["messages"][-1]["content"]

    script += [_turn(_call("get_project"))] * 3
    wandering, _steps = _run(model)
    assert wandering["status"] == "failed"
    assert "did not finish" in wandering["error"]


def test_a_model_failure_ends_the_run_with_its_reason(model):
    script, _sent = model
    script += [_turn(_call("get_project")), None]
    result, steps = _run(model)
    assert (result["status"], result["error"]) == ("failed", "model said no")
    assert len(steps) == 1


def test_stop_ends_the_run_between_tool_calls(model):
    script, _sent = model
    cancel = threading.Event()
    script += [_turn(_call("get_project"), _call("get_project", "c2")), _finish()]

    def stopping(name, arguments, actor):
        cancel.set()
        return {}

    result, steps = _run(model, stopping, cancel_event=cancel)
    assert result["status"] == "cancelled"
    assert len(steps) == 1


def _scanning_tool(cancel, refuse=None):
    """Queues scans t1, t2; stops on the second; *refuse* maps ids to reasons."""
    calls: list = []

    def call_tool(name, arguments, actor):
        calls.append((name, arguments, actor))
        if name == "start_scan":
            task_id = f"t{sum(1 for c in calls if c[0] == 'start_scan')}"
            if task_id == "t2":
                cancel.set()
            return {"task_id": task_id, "status": "queued"}
        reason = (refuse or {}).get(arguments.get("task_id"))
        if reason:
            raise server_utils.ApiError("No", 409, reason=reason)
        return {"task_id": arguments["task_id"]}

    return call_tool, calls


def test_stop_cancels_the_scans_the_turn_started(model):
    script, _sent = model
    cancel = threading.Event()
    script += [_turn(_call("start_scan"), _call("start_scan", "c2")), _finish()]
    call_tool, calls = _scanning_tool(cancel, {"t1": "already_ended"})
    result, steps = _run(model, call_tool, SCAN_TOOLS, cancel_event=cancel)
    assert result["status"] == "cancelled"
    cancels = [c for c in calls if c[0] == "cancel_scan"]
    assert cancels == [
        ("cancel_scan", {"task_id": "t1"}, "agent:local"),
        ("cancel_scan", {"task_id": "t2"}, "agent:local"),
    ]
    # A scan that already ended needs no step.
    assert [s["tool"] for s in steps] == ["start_scan", "start_scan", "cancel_scan"]
    assert steps[-1]["ok"] and steps[-1]["arguments"] == {"task_id": "t2"}


def test_a_failed_cancel_is_a_failed_step(model):
    script, _sent = model
    cancel = threading.Event()
    script += [_turn(_call("start_scan"), _call("start_scan", "c2")), _finish()]
    call_tool, _calls = _scanning_tool(cancel, {"t1": "not_owner"})
    _result, steps = _run(model, call_tool, SCAN_TOOLS, cancel_event=cancel)
    failed = [s for s in steps if s["tool"] == "cancel_scan" and not s["ok"]]
    assert [s["arguments"] for s in failed] == [{"task_id": "t1"}]
    assert failed[0]["error"] == "No"


def test_a_finished_turn_leaves_its_scans_running(model):
    script, _sent = model
    script += [_turn(_call("start_scan")), _finish()]
    call_tool, calls = _scanning_tool(threading.Event())
    result, _steps = _run(model, call_tool, SCAN_TOOLS)
    assert result["status"] == "done"
    assert [c[0] for c in calls] == ["start_scan"]


def test_an_overfull_request_is_retried_with_older_results_dropped(model, monkeypatch):
    script, sent = model
    overflow = "request (8529 tokens) exceeds the available context size"
    errors = iter([overflow, overflow, "x"])
    monkeypatch.setattr(agent_loop.llm_client, "take_last_error", lambda: next(errors))
    script += [
        _turn(_call("get_project")),
        _turn(_call("get_project", "c2")),
        None,
        None,
        _finish("Fits now."),
    ]

    result, _steps = _run(model)

    assert result["answer"] == "Fits now."
    # Half the budget still holds this small conversation, so it fails again.
    overfull, retried = sent[2]["messages"], sent[4]["messages"]
    assert sent[3]["messages"] == overfull
    assert "dropped" not in overfull[3]["content"]
    # The oldest result went; the newest, which the model must act on, stayed.
    assert "dropped to save space" in retried[3]["content"]
    assert "dropped" not in retried[5]["content"]
    assert all("dropped" not in message for message in retried)


def test_an_overfull_request_first_keeps_half_the_history(model, monkeypatch):
    script, sent = model
    overflow = "request (9100 tokens) exceeds the available context size"
    errors = iter([overflow, "x"])
    monkeypatch.setattr(agent_loop.llm_client, "take_last_error", lambda: next(errors))
    script += [_turn(_call("get_project", f"c{n}")) for n in range(4)]
    script += [None, _finish("Fits now.")]

    result, _steps = _run(model, lambda name, arguments, actor: {"text": "x" * 1000})

    assert result["answer"] == "Fits now."
    results = [m["content"] for m in sent[5]["messages"] if m["role"] == "tool"]
    # Only the oldest goes; a full drop would keep just the newest.
    assert ["dropped" in text for text in results] == [True, False, False, False]


def test_results_are_rounded_and_cut_to_fit_the_window():
    text = agent_loop._clip({"mean": {"h": 88.00911458333333}, "spans": [(1.23456, 2)]})
    assert json.loads(text) == {"mean": {"h": 88.009}, "spans": [[1.235, 2]]}
    long = agent_loop._clip({"rows": ["line"] * 2000})
    assert len(long) < agent_loop.RESULT_CHARS + 80
    assert "more characters cut; narrow the request" in long


def test_budgets_grow_with_the_window():
    assert agent_loop.budgets(8192) == {"result": 3000, "history": 11000, "frames": 2}
    # Extra tokens count as numeric JSON; a result is a quarter of history.
    history = 11000 + int(1.4 * 8192)
    assert agent_loop.budgets(16384) == {
        "result": history // 4,
        "history": history,
        "frames": 4,
    }
    history = 11000 + int(1.4 * 24576)
    assert agent_loop.budgets(32768) == {
        "result": history // 4,
        "history": history,
        "frames": 6,
    }


def test_history_fits_the_window_even_as_numeric_json():
    # Event JSON measured 1.9 characters a token on the 2B tokenizer.
    schemas = 10500 / 3.5
    for context in (16384, 32768):
        history = agent_loop.budgets(context)["history"]
        assert history / 1.9 + schemas + agent_loop.REPLY_TOKENS < context


def test_a_larger_window_keeps_more_of_each_result(model, window):
    script, sent = model
    size, seen = window
    size["tokens"] = 32768
    script += [_turn(_call("get_project")), _finish()]
    _run(model, lambda name, arguments, actor: {"rows": ["line"] * 3000})
    result = sent[1]["messages"][-1]["content"]
    limit = agent_loop.budgets(32768)["result"]
    assert limit <= len(result) < limit + 80
    # The investigate model sets the window when the run names none.
    assert seen == [agent_loop.investigate_model()]


def test_the_named_model_sets_the_window(model, window):
    script, _sent = model
    _size, seen = window
    script += [_finish()]
    agent_loop.run_investigation("Q?", TOOLS, lambda *_a: {}, model="acme/tiny:Q8_0")
    assert seen == ["acme/tiny:Q8_0"]


def test_history_compaction_drops_oldest_results_first():
    def result(n):
        return {"role": "tool", "tool_call_id": f"c{n}", "content": "x" * 5000}

    turn = {"role": "assistant", "content": ""}
    messages = [{"role": "user", "content": "q"}, turn, result(1), result(2)]
    messages += [dict(turn), result(3), result(4)]
    tools = [m for m in messages if m["role"] == "tool"]
    agent_loop._compact(messages)
    # Results 3 and 4 are unread: the model has not seen them yet.
    assert [len(m["content"]) < 100 for m in tools] == [True, True, False, False]
    agent_loop._compact(messages, 0)
    assert [len(m["content"]) < 100 for m in tools] == [True, True, True, False]


# ---- Frames ----

FRAME_TOOLS = agent_loop.openai_tools(
    [
        *_CATALOG,
        {"name": "get_frame", "description": "Looks.", "params": {"type": "object"}},
    ]
)


@pytest.fixture
def frames(tmp_path):
    """A ``get_frame`` that writes a small file per call and records the call."""
    calls: list = []

    def call_tool(name, arguments, actor):
        calls.append((name, arguments))
        path = tmp_path / f"frame{len(calls)}.jpg"
        path.write_bytes(b"jpeg%d" % len(calls))
        return {"path": str(path), "mime": "image/jpeg", "bytes": 5}

    return call_tool, calls


def _look(call_id="c1", **arguments):
    arguments = {"participant": "P01", "timestamp": 12, **arguments}
    return _call("get_frame", call_id, **arguments)


def _images(messages):
    return [
        part["image_url"]["url"]
        for message in messages
        if isinstance(message["content"], list)
        for part in message["content"]
        if part["type"] == "image_url"
    ]


def test_a_frame_follows_its_tool_result_as_an_image(model, frames):
    script, sent = model
    call_tool, calls = frames
    script += [_turn(_look()), _finish("A settings page.")]

    result, steps = _run(model, call_tool, FRAME_TOOLS)

    assert result["answer"] == "A settings page."
    # The loop sets the width; the step keeps what the model asked for.
    assert calls == [
        (
            "get_frame",
            {"participant": "P01", "timestamp": 12, "width": agent_loop.FRAME_WIDTH},
        )
    ]
    assert steps[0]["arguments"] == {"participant": "P01", "timestamp": 12}
    seen = sent[1]["messages"]
    assert config.LLM_INVESTIGATE_VISION in seen[0]["content"]
    note, picture = seen[-2], seen[-1]
    assert note["role"] == "tool" and "image follows" in note["content"]
    assert "path" not in note["content"]
    assert picture["role"] == "user"
    assert picture["content"][0] == {"type": "text", "text": "Frame P01 at 12s:"}
    assert _images(seen) == ["data:image/jpeg;base64,anBlZzE="]


def test_a_model_that_cannot_see_is_not_told_about_frames(model):
    script, sent = model
    script += [_finish()]
    _run(model)
    assert sent[0]["messages"][0]["content"] == config.LLM_INVESTIGATE_SYSTEM


def test_a_zoom_reaches_the_tool_and_is_named(model, frames):
    script, sent = model
    call_tool, calls = frames
    rect = {"x": 0.5, "y": 0, "w": 0.5, "h": 0.5}
    script += [_turn(_look(rect=rect)), _finish()]

    _run(model, call_tool, FRAME_TOOLS)

    assert calls[0][1]["rect"] == rect
    assert calls[0][1]["width"] == agent_loop.FRAME_WIDTH
    label = sent[1]["messages"][-1]["content"][0]["text"]
    assert label == "Frame P01 at 12s, zoomed in:"


def test_a_step_looks_at_two_frames_at_most(model, frames):
    script, sent = model
    call_tool, calls = frames
    script += [_turn(_look("a"), _look("b"), _look("c")), _finish()]

    _result, steps = _run(model, call_tool, FRAME_TOOLS)

    assert len(calls) == agent_loop.MAX_IMAGES == 2
    assert [step["ok"] for step in steps] == [True, True, False]
    assert steps[2]["error"] == "Only 2 frames per step."
    assert len(_images(sent[1]["messages"])) == 2


def test_only_the_newest_frames_stay_in_the_conversation(model, frames):
    script, sent = model
    call_tool, _calls = frames
    script += [_turn(_look("a")), _turn(_look("b")), _turn(_look("c")), _finish()]

    _run(model, call_tool, FRAME_TOOLS)

    last = sent[3]["messages"]
    assert _images(last) == [
        "data:image/jpeg;base64,anBlZzI=",
        "data:image/jpeg;base64,anBlZzM=",
    ]
    oldest = next(m for m in last if isinstance(m["content"], list))
    assert oldest["content"][1] == {"type": "text", "text": agent_loop._FRAME_DROPPED}


def test_a_frame_costs_a_fixed_share_of_the_budget():
    def picture(size):
        url = "data:image/jpeg;base64," + "A" * size
        return {"type": "image_url", "image_url": {"url": url}}

    text = {"type": "text", "text": "Frame P01 at 12s:"}
    small = [{"role": "user", "content": [text, picture(10)]}]
    large = [{"role": "user", "content": [text, picture(200_000)]}]
    plain = [{"role": "user", "content": [text]}]
    assert agent_loop._chars(small) == agent_loop._chars(large)
    assert agent_loop._chars(large) == agent_loop._chars(plain) + agent_loop.IMAGE_CHARS
    # Without frames the count is the JSON length, as before.
    words = [{"role": "user", "content": "q"}, {"role": "tool", "content": "x" * 9}]
    assert agent_loop._chars(words) == len(json.dumps(words))


def test_the_overflow_retry_keeps_only_the_newest_frame(model, frames, monkeypatch):
    script, sent = model
    call_tool, _calls = frames
    overflow = "request (8529 tokens) exceeds the available context size"
    errors = iter([overflow, overflow, "x"])
    monkeypatch.setattr(agent_loop.llm_client, "take_last_error", lambda: next(errors))
    script += [_turn(_look("a")), _turn(_look("b")), None, None, _finish("Fits now.")]

    result, _steps = _run(model, call_tool, FRAME_TOOLS)

    assert result["answer"] == "Fits now."
    assert len(_images(sent[2]["messages"])) == 2
    assert _images(sent[4]["messages"]) == ["data:image/jpeg;base64,anBlZzI="]


def test_a_frame_that_cannot_be_read_is_an_error(model):
    script, sent = model
    script += [_turn(_look()), _finish()]

    def call_tool(name, arguments, actor):
        return {"path": "/nowhere/frame.jpg", "mime": "image/jpeg"}

    _result, steps = _run(model, call_tool, FRAME_TOOLS)

    assert steps[0]["ok"] is False
    assert steps[0]["error"] == "The frame could not be read."
    assert _images(sent[1]["messages"]) == []
    assert sent[1]["messages"][-1]["role"] == "tool"


def test_the_local_model_never_picks_a_frame_width():
    registry = next(t for t in agent_tools.list_tools() if t["name"] == "get_frame")
    offered = agent_loop.local_tool(registry)
    assert "width" in registry["params"]["properties"]
    assert sorted(offered["params"]["properties"]) == [
        "participant",
        "rect",
        "timestamp",
    ]


TRANSCRIBE_TOOLS = agent_loop.openai_tools(
    [
        {
            "name": "start_transcription",
            "description": "Transcribes.",
            "params": {"type": "object"},
        }
    ]
)


def _transcribing_project(states):
    """A call_tool whose get_project walks P03 through *states*, one per poll."""
    polls: list = []

    def call_tool(name, arguments, actor):
        if name == "start_transcription":
            return {"queued": ["P03"], "skipped": [], "hint": "It takes minutes."}
        polls.append(actor)
        return {
            "participants": [{"id": "P03", **states[min(len(polls), len(states)) - 1]}]
        }

    return call_tool, polls


@pytest.mark.parametrize(
    ("states", "ready", "not_ready"),
    [
        (
            [
                {"transcript": None, "transcribing": True},
                {"transcript": {"readable": False, "redacting": True}},
                {"transcript": {"readable": True}},
            ],
            ["P03"],
            None,
        ),
        (
            [{"transcript": None, "transcribing": True}, {"transcript": None}],
            [],
            {"P03": "Transcription did not finish."},
        ),
        (
            [{"transcript": {"readable": False, "redacting": False}}],
            [],
            {"P03": "Transcribed, but Redact has not checked it."},
        ),
    ],
)
def test_the_turn_waits_for_a_transcription_it_started(
    model, monkeypatch, states, ready, not_ready
):
    monkeypatch.setattr(agent_loop, "TRANSCRIBE_POLL_SECONDS", 0)
    call_tool, polls = _transcribing_project(states)
    script, sent = model
    script += [_turn(_call("start_transcription", participants=["P03"])), _finish()]

    result, steps = _run(model, call_tool, tools=TRANSCRIBE_TOOLS)

    assert result["status"] == "done"
    assert [s["tool"] for s in steps] == ["start_transcription"]
    assert len(polls) == len(states) and set(polls) == {agent_loop.ACTOR}
    told = json.loads(sent[1]["messages"][-1]["content"])
    assert told["ready"] == ready
    assert told.get("not_ready") == not_ready


def test_the_wait_gives_up_after_its_limit(model, monkeypatch):
    monkeypatch.setattr(agent_loop, "TRANSCRIBE_POLL_SECONDS", 0)
    monkeypatch.setattr(agent_loop, "TRANSCRIBE_WAIT_SECONDS", 0)
    call_tool, _polls = _transcribing_project([{"transcribing": True}])
    script, sent = model
    script += [_turn(_call("start_transcription", participants=["P03"])), _finish()]

    _run(model, call_tool, tools=TRANSCRIBE_TOOLS)

    told = json.loads(sent[1]["messages"][-1]["content"])
    assert told["not_ready"] == {"P03": "Still transcribing."}


def test_stop_ends_the_wait(model, monkeypatch):
    cancel = threading.Event()
    call_tool, _polls = _transcribing_project([{"transcribing": True}])

    def stop_on_poll(name, arguments, actor):
        if name == "get_project":
            cancel.set()
        return call_tool(name, arguments, actor)

    script, _sent = model
    script += [_turn(_call("start_transcription", participants=["P03"]))]

    result, _steps = _run(
        model, stop_on_poll, tools=TRANSCRIBE_TOOLS, cancel_event=cancel
    )

    assert result["status"] == "cancelled"


def test_a_refused_transcription_is_not_waited_for(model):
    def refuse(name, arguments, actor):
        assert name == "start_transcription"
        raise RuntimeError("Transcription is off in Settings; ask the researcher.")

    script, sent = model
    script += [_turn(_call("start_transcription", participants=["P03"])), _finish()]

    _run(model, refuse, tools=TRANSCRIBE_TOOLS)

    told = json.loads(sent[1]["messages"][-1]["content"])
    assert "Transcription is off" in told["error"]


def test_the_local_model_is_offered_no_consent_flag(model):
    tools = [agent_loop.local_tool(t) for t in agent_tools.list_tools()]
    assert "allow_unredacted" not in json.dumps(tools)
    # An invented flag reaches the registry, which refuses it as unknown.
    script, _sent = model
    script += [
        _turn(_call("search_transcript", query="save", allow_unredacted=True)),
        _finish(),
    ]
    seen: list = []

    _run(model, lambda name, args, actor: seen.append(args) or {})

    assert seen == [{"query": "save", "allow_unredacted": True}]


# ---- Records ----


@pytest.fixture
def study(tmp_path, monkeypatch):
    """An output dir for the investigations section, and no leftover live run."""
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(agent_loop, "_live", {})
    return tmp_path


def _saved(study):
    return json.loads((study / "clipgen.json").read_text())["investigations"]["items"]


def test_a_finding_is_stored_with_its_maker(study):
    record = agent_loop.save_finding(
        " Why? ",
        " Because. ",
        [{"participant": "P01", "start": 2, "end": 5, "note": "said so"}],
        "agent:scout",
        "scout-1",
    )

    (stored,) = _saved(study)
    assert stored == record
    (turn,) = stored["turns"]
    assert (turn["question"], turn["answer"]) == ("Why?", "Because.")
    assert (turn["status"], turn["created_by"], turn["model"]) == (
        "done",
        "agent:scout",
        "scout-1",
    )
    assert turn["evidence"] == [
        {"participant": "P01", "start": 2.0, "end": 5.0, "note": "said so"}
    ]
    assert agent_loop.list_investigations() == [record]

    assert agent_loop.delete_investigation(record["id"]) is True
    assert agent_loop.delete_investigation(record["id"]) is False
    # The section goes with its last record.
    assert not (study / "clipgen.json").exists()


def test_an_investigation_runs_on_a_thread_and_is_stored_when_done(study, monkeypatch):
    release = threading.Event()
    seen = {}

    def fake_run(question, tools, call_tool, cancel, on_step, model, history):
        seen.update(question=question, tools=tools, model=model, history=history)
        on_step({"tool": "get_project", "arguments": {}, "ok": True, "ms": 1})
        release.wait(timeout=10)
        return {"status": "done", "answer": "Yes.", "evidence": [], "error": ""}

    monkeypatch.setattr(agent_loop, "run_investigation", fake_run)
    monkeypatch.setattr(config, "LLM_INVESTIGATE_MODEL", "")
    monkeypatch.setattr(config, "LLM_SUMMARY_MODEL", "acme/tiny:Q8_0")

    started = agent_loop.start_investigation(" Did it? ", TOOLS, lambda *_a: {})
    assert started is not None
    (turn,) = started["turns"]
    assert (turn["status"], turn["question"]) == ("running", "Did it?")
    # One at a time: the local model serves one conversation.
    assert agent_loop.start_investigation("Another?", TOOLS, lambda *_a: {}) is None
    assert agent_loop.running_id() == started["id"]
    (live,) = agent_loop.list_investigations()
    (turn,) = live["turns"]
    assert (turn["status"], len(turn["steps"])) == ("running", 1)
    assert not (study / "clipgen.json").exists()

    release.set()
    _wait_until_idle()

    (stored,) = _saved(study)
    (turn,) = stored["turns"]
    assert (stored["id"], turn["status"], turn["answer"]) == (
        started["id"],
        "done",
        "Yes.",
    )
    assert turn["finished_at"] and "created_by" not in turn
    assert seen == {
        "question": "Did it?",
        "tools": TOOLS,
        "model": "acme/tiny:Q8_0",
        "history": [],
    }


def test_a_follow_up_continues_the_thread_with_its_history(study, monkeypatch):
    seen = []

    def fake_run(question, tools, call_tool, cancel, on_step, model, history):
        seen.append([t["question"] for t in history])
        return {
            "status": "done",
            "answer": f"A to {question}",
            "evidence": [],
            "error": "",
        }

    monkeypatch.setattr(agent_loop, "run_investigation", fake_run)
    first = agent_loop.save_finding("Who?", "P01.", None, "agent:scout")
    other = agent_loop.save_finding("Other?", "No.")

    agent_loop.start_investigation("Why?", TOOLS, lambda *_a: {}, first["id"])
    _wait_until_idle()

    stored = _saved(study)
    # The thread keeps its place in the list.
    assert [item["id"] for item in stored] == [first["id"], other["id"]]
    turns = stored[0]["turns"]
    assert [t["question"] for t in turns] == ["Who?", "Why?"]
    assert (turns[1]["answer"], "created_by" in turns[1]) == ("A to Why?", False)
    assert seen == [["Who?"]]
    with pytest.raises(LookupError):
        agent_loop.start_investigation("Q?", TOOLS, lambda *_a: {}, "inv_gone")


def test_a_stopped_empty_follow_up_leaves_the_thread_as_it_was(study, monkeypatch):
    def fake_run(question, tools, call_tool, cancel, on_step, model, history):
        assert cancel.wait(timeout=10)
        return {"status": "cancelled", "answer": "", "evidence": [], "error": ""}

    monkeypatch.setattr(agent_loop, "run_investigation", fake_run)
    first = agent_loop.save_finding("Who?", "P01.")
    agent_loop.start_investigation("Why?", TOOLS, lambda *_a: {}, first["id"])
    agent_loop.stop_investigation()
    _wait_until_idle()
    assert _saved(study) == [first]


def test_history_reaches_the_model_before_the_question(model):
    script, sent = model
    script.append(_finish())
    history = [
        {
            "question": f"Q{n}?",
            "status": "done",
            "answer": f"A{n}.",
            "evidence": [{"participant": "P01", "start": 2.0, "end": 5.5, "note": "x"}],
        }
        for n in range(6)
    ]
    history.append({"question": "Failed?", "status": "failed", "answer": ""})

    _run(model, history=history)

    messages = sent[0]["messages"]
    asked = [m["content"] for m in messages if m["role"] == "user"]
    # The newest answered turns only, then the new question.
    assert asked == ["Q2?", "Q3?", "Q4?", "Q5?", "What happened?"]
    assert messages[2] == {
        "role": "assistant",
        "content": "A2.\nEvidence: P01 2-5.5s (x)",
    }


def _wait_until_idle():
    for thread in threading.enumerate():
        if thread.name == "investigation":
            thread.join(timeout=10)
    assert agent_loop.running_id() == ""


@pytest.mark.parametrize(("steps", "kept"), [(0, False), (1, True)])
def test_a_stopped_run_is_kept_only_if_it_did_something(
    study, monkeypatch, steps, kept
):
    def fake_run(question, tools, call_tool, cancel, on_step, model, history):
        for _ in range(steps):
            on_step({"tool": "get_project", "arguments": {}, "ok": True, "ms": 1})
        assert cancel.wait(timeout=10)
        return {"status": "cancelled", "answer": "", "evidence": [], "error": ""}

    monkeypatch.setattr(agent_loop, "run_investigation", fake_run)
    assert agent_loop.stop_investigation() is False
    agent_loop.start_investigation("Q?", TOOLS, lambda *_a: {})

    assert agent_loop.stop_investigation() is True
    _wait_until_idle()

    assert (study / "clipgen.json").exists() is kept
    if kept:
        assert _saved(study)[0]["turns"][0]["status"] == "cancelled"


def test_a_crashing_run_is_recorded_as_failed(study, monkeypatch):
    def boom(*_a):
        raise RuntimeError("lost the model")

    monkeypatch.setattr(agent_loop, "run_investigation", boom)
    monkeypatch.setattr(agent_loop.utils, "warning_print", lambda *_a, **_k: None)
    agent_loop.start_investigation("Q?", TOOLS, lambda *_a: {})
    _wait_until_idle()
    (stored,) = _saved(study)
    (turn,) = stored["turns"]
    assert (turn["status"], turn["error"]) == ("failed", "lost the model")


def test_turning_ai_off_stops_the_investigation(study, monkeypatch):
    stopped = []
    monkeypatch.setattr(agent_loop, "stop_investigation", lambda: stopped.append(1))
    monkeypatch.setattr(transcripts_server._orchestrator, "stop_all", lambda: None)
    monkeypatch.setattr(transcripts_server.llm_client, "stop_server", lambda: None)
    monkeypatch.setattr(transcripts_server, "_active_tasks", lambda _kind: [])
    transcripts_server.stop_ai_work("ai")
    assert stopped == [1]


# ---- Routes and the save_finding tool ----


@pytest.fixture(scope="module")
def overview_app():
    app = Flask(__name__)
    app.register_blueprint(overview.overview_bp, url_prefix="/overview")
    return app


@pytest.fixture
def client(overview_app, study, monkeypatch):
    started = []

    def fake_start(question, tools, call_tool, thread_id=""):
        started.append((question, tools, call_tool, thread_id))
        if thread_id == "inv_gone":
            raise LookupError(thread_id)
        return {"id": "inv_1", "question": question, "status": "running"}

    monkeypatch.setattr(agent_loop, "start_investigation", fake_start)
    return overview_app.test_client(), started


def test_start_route_hands_the_local_model_the_core_tools(client):
    http, started = client
    resp = http.post("/overview/api/investigations", json={"question": " Why? "})
    assert resp.get_json() == {
        "ok": True,
        "item": {"id": "inv_1", "question": "Why?", "status": "running"},
    }
    _question, tools, call_tool, thread = started[0]
    assert thread == ""
    names = [tool["function"]["name"] for tool in tools]
    assert names == [t["name"] for t in agent_tools.list_tools("core")] + ["finish"]
    assert "get_frame" not in names and "save_analysis" not in names
    assert {"exclude_events", "cancel_scan"} <= set(names)
    assert "allow_unredacted" not in json.dumps(tools)
    assert call_tool is agent_tools.call_tool
    # The tool set must still fit the smallest window.
    assert _fits_smallest_window(tools)


def test_start_route_adds_frames_for_a_model_that_can_see(client, monkeypatch):
    http, started = client
    monkeypatch.setattr(overview.llm_client, "can_see", lambda model: True)
    http.post("/overview/api/investigations", json={"question": "What is on screen?"})
    tools = started[0][1]
    names = [tool["function"]["name"] for tool in tools]
    assert names[-2:] == ["get_frame", "finish"]
    frame = tools[-2]["function"]["parameters"]["properties"]
    assert "rect" in frame and "width" not in frame
    # Schemas plus get_frame must still fit the smallest window.
    assert _fits_smallest_window(tools)


def test_start_route_refusals(client, monkeypatch):
    http, started = client
    assert (
        http.post("/overview/api/investigations", json={"question": " "}).status_code
        == 400
    )
    monkeypatch.setattr(agent_loop, "start_investigation", lambda *_a: None)
    busy = http.post("/overview/api/investigations", json={"question": "Q?"})
    assert busy.status_code == 409
    monkeypatch.setattr(config, "AI_ENABLED", False)
    off = http.post("/overview/api/investigations", json={"question": "Q?"})
    assert (off.status_code, off.get_json()["ai_disabled"]) == (403, "ai")
    assert started == []


def test_start_route_takes_a_follow_up(client):
    http, started = client
    ok = http.post(
        "/overview/api/investigations", json={"question": "Why?", "thread": "inv_1"}
    )
    assert ok.status_code == 200 and started[-1][3] == "inv_1"
    gone = http.post(
        "/overview/api/investigations", json={"question": "Why?", "thread": "inv_gone"}
    )
    assert gone.status_code == 404


def test_list_stop_and_delete_routes(client):
    http, _started = client
    record = agent_loop.save_finding("Why?", "Because.", None, "agent:scout")

    listed = http.get("/overview/api/investigations").get_json()
    assert listed == {"ok": True, "items": [record], "running": ""}
    assert http.post("/overview/api/investigations/stop").get_json() == {
        "ok": True,
        "stopped": False,
    }
    assert (
        http.delete(f"/overview/api/investigations/{record['id']}").status_code == 200
    )
    assert (
        http.delete(f"/overview/api/investigations/{record['id']}").status_code == 404
    )


def test_the_running_thread_cannot_be_deleted(client, monkeypatch):
    http, _started = client
    monkeypatch.setattr(agent_loop, "running_id", lambda: "inv_live")
    assert http.delete("/overview/api/investigations/inv_live").status_code == 409


def test_save_finding_tool_records_an_outside_agents_finding(study):
    result = agent_tools.call_tool(
        "save_finding",
        {
            "question": "Why?",
            "answer": "Because.",
            "evidence": [{"participant": "P01", "start": 2}],
            "model": "scout-1",
        },
        "agent:scout",
    )
    (stored,) = _saved(study)
    assert result == {"id": stored["id"], "evidence": 1, "artifacts": 0}
    (turn,) = stored["turns"]
    assert (turn["created_by"], turn["model"]) == ("agent:scout", "scout-1")
    assert agent_tools.recent_activity()[-1]["writes"] == [
        {"kind": "finding", "id": stored["id"]}
    ]


def test_a_finding_names_the_clips_and_reels_it_made(study, monkeypatch):
    import server

    monkeypatch.setattr(
        server, "_generated_artifacts", [{"id": "a1", "type": "gif"}, {"id": "a2"}]
    )
    monkeypatch.setattr(server, "_generated_reels", [{"id": "r1"}])
    finding = {"question": "Why?", "answer": "Because."}

    result = agent_tools.call_tool(
        "save_finding", {**finding, "artifacts": ["r1", "a1", "a2", "r1"]}, "agent:x"
    )

    assert result["artifacts"] == 3
    (stored,) = _saved(study)
    assert stored["turns"][0]["artifacts"] == [
        {"id": "r1", "type": "reel"},
        {"id": "a1", "type": "gif"},
        {"id": "a2", "type": "clip"},
    ]
    with pytest.raises(server_utils.ApiError) as refused:
        agent_tools.call_tool(
            "save_finding", {**finding, "artifacts": ["gone"]}, "agent:x"
        )
    assert refused.value.fields["reason"] == "bad_args"
    assert len(_saved(study)) == 1


def test_evidence_drops_non_finite_times():
    raw = [
        {"participant": "P01", "start": 1e999, "end": 2},
        {"participant": "P01", "start": "nan", "end": 2},
        {"participant": "P01", "start": 3, "end": float("inf")},
        {"participant": "P02", "start": 4, "end": 5},
    ]
    assert [e["participant"] for e in agent_loop._evidence(raw)] == ["P02"]
