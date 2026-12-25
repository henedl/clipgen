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

# Two tools without a view of their own, so results pass through as JSON.
_CATALOG = [
    {
        "name": "describe_detector",
        "description": "Start here.",
        "params": {"type": "object"},
    },
    {
        "name": "read_frame",
        "description": "Finds.",
        "params": {"type": "object"},
    },
]
TOOLS = agent_loop.openai_tools(_CATALOG)
SCAN_TOOLS = agent_loop.openai_tools(
    [{"name": "start_scan", "description": "Scans.", "params": {"type": "object"}}]
)


def _offer(tools=TOOLS, window=llm_client.MIN_CONTEXT, withheld=(), **args):
    """What ``agent_tools.loop_offer`` returns, over a hand-made tool list."""
    return {
        "window": window,
        "tools": tools,
        "args": args,
        "hidden": {},
        "withheld": list(withheld),
    }


def _call(name, call_id="c1", **arguments):
    return {"id": call_id, "name": name, "arguments": arguments}


def _turn(*calls, content=""):
    return {"content": content, "tool_calls": list(calls)}


def _finish(answer="Done.", **extra):
    return _turn(_call("finish", "f", answer=answer, **extra))


@pytest.fixture
def model(monkeypatch):
    """Scripts ``llm_client.chat``: queue turns, read back what it was sent."""
    script: list = []
    sent: list = []

    def fake_chat(
        messages,
        *,
        tools=None,
        model=None,
        cancel_event=None,
        on_token=None,
        must_call=False,
    ):
        sent.append(
            {
                "messages": json.loads(json.dumps(messages)),
                "tools": tools,
                "must_call": must_call,
            }
        )
        turn = script.pop(0)
        if callable(turn):
            turn = turn()
        return turn

    monkeypatch.setattr(agent_loop.llm_client, "chat", fake_chat)
    monkeypatch.setattr(
        agent_loop.llm_client, "take_last_error", lambda: "model said no"
    )
    return script, sent


def _run(model, call_tool=None, offer=None, **kwargs):
    steps: list = []

    def default_tool(name, arguments, actor):
        return {"tool": name, "actor": actor, **arguments}

    result = agent_loop.run_investigation(
        "What happened?",
        offer or _offer(),
        call_tool or default_tool,
        on_step=steps.append,
        **kwargs,
    )
    return result, steps


# ---- The loop ----


def test_tools_reach_the_model_in_the_chat_shape_with_finish():
    names = [tool["function"]["name"] for tool in TOOLS]
    assert names == ["describe_detector", "read_frame", "finish"]
    assert TOOLS[0] == {
        "type": "function",
        "function": {
            "name": "describe_detector",
            "description": "Start here.",
            "parameters": {"type": "object"},
        },
    }
    assert TOOLS[-1]["function"]["parameters"]["required"] == ["answer"]


@pytest.mark.parametrize(
    ("name", "told"),
    [
        ("list_findings", "list_findings needs a model with a larger window."),
        ("make_reel", "Cuts are made by finish: list the moments and set make."),
        ("save_finding", "No tool named save_finding here."),
    ],
)
def test_a_tool_it_lacks_is_refused_with_what_to_do_instead(model, name, told):
    script, _sent = model
    script += [_turn(_call(name)), _finish()]
    ran: list = []

    result, steps = _run(
        model, lambda *call: ran.append(call), _offer(withheld=["list_findings"])
    )

    assert (result["status"], ran) == ("done", [])
    assert (steps[0]["ok"], steps[0]["error"]) == (False, told)


def test_the_prompt_says_whether_earlier_findings_can_be_read(model):
    script, sent = model
    reads = agent_loop.openai_tools(
        [{"name": "list_findings", "description": "Reads.", "params": {}}]
    )
    script += [_finish()] * 3
    _run(model, offer=_offer(withheld=["list_findings"]))
    _run(model, offer=_offer(reads))
    _run(model)
    small, large, neither = (r["messages"][0]["content"] for r in sent)
    assert agent_loop._NO_FINDINGS_NOTE in small
    assert agent_loop._FINDINGS_NOTE in large
    assert "earlier investigations" not in neither


def test_a_run_calls_tools_then_finishes_with_evidence(model):
    script, sent = model
    script += [
        _turn(_call("describe_detector")),
        _turn(_call("read_frame", "c2", query="export"), content="Looking."),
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
        ("describe_detector", {}, True),
        ("read_frame", {"query": "export"}, True),
    ]
    # The first request: the system prompt and the question, with every tool.
    first = sent[0]["messages"]
    assert first[0]["role"] == "system"
    assert first[0]["content"].startswith(config.LLM_INVESTIGATE_SYSTEM)
    assert first[1] == {"role": "user", "content": "What happened?"}
    assert sent[0]["tools"] == TOOLS
    # The last request carries each call and its result, credited to the local agent.
    last = sent[-1]["messages"]
    assert last[2]["tool_calls"][0]["function"] == {
        "name": "describe_detector",
        "arguments": "{}",
    }
    assert json.loads(last[3]["content"]) == {
        "tool": "describe_detector",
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
        _turn(_call("read_frame", query="")),
        _turn(_call("read_frame", "c2", query=None) | {"arguments": None}),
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
    script += [
        _turn(_call("describe_detector", parameters={"threshold": 3})),
        _finish(),
    ]

    def call_tool(name, arguments, actor):
        # Screenspace handlers load reference images into the parameters.
        arguments["parameters"]["template_image"] = object()
        return {"ok": True}

    _result, steps = _run(model, call_tool)

    assert steps[0]["arguments"] == {"parameters": {"threshold": 3}}


def test_only_a_few_calls_per_turn_are_honoured(model):
    script, _sent = model
    many = [
        _call("describe_detector", f"c{n}")
        for n in range(agent_loop.MAX_CALLS_PER_TURN + 3)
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
    assert follow_up["tools"] == TOOLS


@pytest.mark.parametrize("second", [_turn(content="Still prose."), None])
def test_a_prose_answer_stands_when_the_follow_up_goes_nowhere(model, second):
    script, _sent = model
    script += [_turn(content="P01 struggled."), second]
    result, _steps = _run(model)
    assert result["status"] == "done"
    assert result["answer"] == ("Still prose." if second else "P01 struggled.")
    assert result["evidence"] == []


def test_the_last_step_asks_for_finish_with_the_same_tools(model, monkeypatch):
    monkeypatch.setattr(agent_loop, "MAX_TURNS", 3)
    script, sent = model
    script += [_turn(_call("describe_detector"))] * 2 + [_finish("Late.")]

    result, _steps = _run(model)

    assert result["answer"] == "Late."
    assert "out of steps" in sent[2]["messages"][-1]["content"]
    # A changed tool list would make the model read the whole prompt again.
    assert all(request["tools"] == TOOLS for request in sent)
    # Instead the reply must be a call, so an answer brings its evidence.
    assert [request["must_call"] for request in sent] == [False, False, True]


def test_a_stray_call_on_the_last_step_gets_one_more_try(model, monkeypatch):
    monkeypatch.setattr(agent_loop, "MAX_TURNS", 2)
    script, sent = model
    ran: list = []

    def call_tool(name, arguments, actor):
        ran.append(name)
        return {}

    script += [_turn(_call("describe_detector"))] * 2 + [_finish("Late.")]
    result, steps = _run(model, call_tool)
    assert (result["answer"], ran) == ("Late.", ["describe_detector"])
    assert [s["ok"] for s in steps] == [True, False]
    assert "Call finish now" in sent[2]["messages"][-1]["content"]

    script += [_turn(_call("describe_detector"))] * 3
    wandering, _steps = _run(model, call_tool)
    assert wandering["status"] == "failed"
    assert "did not finish" in wandering["error"]
    assert script == []


def test_a_plan_in_prose_is_not_the_answer(model):
    script, sent = model
    script += [
        _turn(content="I'll start by looking at P01."),
        _turn(_call("describe_detector")),
        _finish("P01 struggled."),
    ]

    result, steps = _run(model)

    assert (result["status"], result["answer"]) == ("done", "P01 struggled.")
    assert [(s["tool"], s["ok"]) for s in steps] == [("describe_detector", True)]
    # A reply after prose must be a call; once it is, prose is allowed again.
    assert [request["must_call"] for request in sent] == [False, True, False]


def test_a_malformed_finish_keeps_the_prose_answer(model):
    script, _sent = model
    broken = {"id": "f", "name": "finish", "arguments": None}
    script += [_turn(content="P01 struggled."), _turn(broken), None]
    result, _steps = _run(model)
    assert (result["status"], result["answer"]) == ("done", "P01 struggled.")


def test_a_prose_answer_stands_when_the_steps_run_out(model, monkeypatch):
    monkeypatch.setattr(agent_loop, "MAX_TURNS", 2)
    script, _sent = model
    script += [_turn(content="P01 struggled.")]
    script += [_turn(_call("describe_detector"))] * 2
    ran: list = []

    result, _steps = _run(model, lambda *call: ran.append(call))

    assert (result["status"], result["answer"]) == ("done", "P01 struggled.")
    assert (ran, script) == ([], [])


def test_a_model_failure_ends_the_run_with_its_reason(model):
    script, _sent = model
    script += [_turn(_call("describe_detector")), None]
    result, steps = _run(model)
    assert (result["status"], result["error"]) == ("failed", "model said no")
    assert len(steps) == 1


def test_stop_ends_the_run_between_tool_calls(model):
    script, _sent = model
    cancel = threading.Event()
    script += [
        _turn(_call("describe_detector"), _call("describe_detector", "c2")),
        _finish(),
    ]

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
    result, steps = _run(model, call_tool, _offer(SCAN_TOOLS), cancel_event=cancel)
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
    _result, steps = _run(model, call_tool, _offer(SCAN_TOOLS), cancel_event=cancel)
    failed = [s for s in steps if s["tool"] == "cancel_scan" and not s["ok"]]
    assert [s["arguments"] for s in failed] == [{"task_id": "t1"}]
    assert failed[0]["error"] == "No"


def test_a_finished_turn_leaves_its_scans_running(model):
    script, _sent = model
    script += [_turn(_call("start_scan")), _finish()]
    call_tool, calls = _scanning_tool(threading.Event())
    result, _steps = _run(model, call_tool, _offer(SCAN_TOOLS))
    assert result["status"] == "done"
    assert [c[0] for c in calls] == ["start_scan"]


def test_an_overfull_request_is_retried_with_older_results_dropped(model, monkeypatch):
    script, sent = model
    overflow = "request (8529 tokens) exceeds the available context size"
    errors = iter([overflow, overflow, "x"])
    monkeypatch.setattr(agent_loop.llm_client, "take_last_error", lambda: next(errors))
    script += [
        _turn(_call("describe_detector")),
        _turn(_call("describe_detector", "c2")),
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
    script += [_turn(_call("describe_detector", f"c{n}")) for n in range(4)]
    script += [None, _finish("Fits now.")]

    result, _steps = _run(model, lambda name, arguments, actor: {"text": "x" * 850})

    assert result["answer"] == "Fits now."
    results = [m["content"] for m in sent[5]["messages"] if m["role"] == "tool"]
    # Only the oldest goes; a full drop would keep just the newest.
    assert ["dropped" in text for text in results] == [True, False, False, False]


def test_budgets_grow_with_the_window():
    assert agent_loop.budgets(8192) == {"result": 3000, "history": 11000, "frames": 2}
    for window, frames in ((16384, 4), (32768, 6)):
        history = 11000 + int(2.2 * (window - 8192))
        assert agent_loop.budgets(window) == {
            "result": history // 4,
            "history": history,
            "frames": frames,
        }


def test_a_larger_window_keeps_more_of_each_result(model):
    script, sent = model
    script += [_turn(_call("describe_detector")), _finish()]
    offer = _offer(window=32768)
    _run(model, lambda name, arguments, actor: {"rows": ["line"] * 3000}, offer)
    result = sent[1]["messages"][-1]["content"]
    limit = agent_loop.budgets(32768)["result"]
    assert limit <= len(result) < limit + 80


def _exchange(*sizes):
    """One model turn and its results, of the given sizes."""
    return [
        {"role": "assistant", "content": ""},
        *({"role": "tool", "tool_call_id": "c", "content": "x" * n} for n in sizes),
    ]


def _dropped(messages):
    return [len(m["content"]) < 100 for m in messages if m["role"] == "tool"]


def test_compaction_waits_for_the_budget_then_drops_to_half():
    messages = [{"role": "user", "content": "q"}]
    for _n in range(5):
        messages += _exchange(2000)
    agent_loop._compact(messages)
    assert _dropped(messages) == [False] * 5
    messages += _exchange(2000)
    agent_loop._compact(messages)
    # Down to half of 11000, so the next steps only add to the prompt.
    assert _dropped(messages) == [True] * 4 + [False] * 2
    before = json.dumps(messages)
    messages += _exchange(2000)
    agent_loop._compact(messages)
    assert json.dumps(messages).startswith(before[:-1])


def test_compaction_never_drops_unread_results():
    messages = [{"role": "user", "content": "q"}, *_exchange(5000, 5000)]
    messages += _exchange(5000, 5000)
    agent_loop._compact(messages)
    # Results 3 and 4 are unread: the model has not seen them yet.
    assert _dropped(messages) == [True, True, False, False]
    agent_loop._compact(messages, 0)
    assert _dropped(messages) == [True, True, True, False]


# ---- Frames ----

FRAME_TOOLS = agent_loop.openai_tools(
    [
        *_CATALOG,
        {"name": "get_frame", "description": "Looks.", "params": {"type": "object"}},
    ]
)
LOOKING = _offer(FRAME_TOOLS, get_frame={"width": agent_loop.FRAME_WIDTH})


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

    result, steps = _run(model, call_tool, LOOKING)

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
    system = sent[0]["messages"][0]["content"]
    assert system.startswith(config.LLM_INVESTIGATE_SYSTEM)
    assert config.LLM_INVESTIGATE_VISION not in system


def test_a_zoom_reaches_the_tool_and_is_named(model, frames):
    script, sent = model
    call_tool, calls = frames
    rect = {"x": 0.5, "y": 0, "w": 0.5, "h": 0.5}
    script += [_turn(_look(rect=rect)), _finish()]

    _run(model, call_tool, LOOKING)

    assert calls[0][1]["rect"] == rect
    assert calls[0][1]["width"] == agent_loop.FRAME_WIDTH
    label = sent[1]["messages"][-1]["content"][0]["text"]
    assert label == "Frame P01 at 12s, zoomed in:"


def test_a_step_looks_at_two_frames_at_most(model, frames):
    script, sent = model
    call_tool, calls = frames
    script += [_turn(_look("a"), _look("b"), _look("c")), _finish()]

    _result, steps = _run(model, call_tool, LOOKING)

    assert len(calls) == agent_loop.MAX_IMAGES == 2
    assert [step["ok"] for step in steps] == [True, True, False]
    assert steps[2]["error"] == "Only 2 frames per step."
    assert len(_images(sent[1]["messages"])) == 2


def test_old_frames_go_in_batches(model, frames):
    script, sent = model
    call_tool, _calls = frames
    script += [_turn(_look(str(n))) for n in range(4)] + [_finish()]

    _run(model, call_tool, LOOKING)

    # Two fit; the third drops both older ones, so the fourth changes nothing.
    assert [len(_images(request["messages"])) for request in sent] == [0, 1, 2, 1, 2]
    oldest = next(m for m in sent[4]["messages"] if isinstance(m["content"], list))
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

    result, _steps = _run(model, call_tool, LOOKING)

    assert result["answer"] == "Fits now."
    assert len(_images(sent[2]["messages"])) == 2
    assert _images(sent[4]["messages"]) == ["data:image/jpeg;base64,anBlZzI="]


def test_a_frame_that_cannot_be_read_is_an_error(model):
    script, sent = model
    script += [_turn(_look()), _finish()]

    def call_tool(name, arguments, actor):
        return {"path": "/nowhere/frame.jpg", "mime": "image/jpeg"}

    _result, steps = _run(model, call_tool, LOOKING)

    assert steps[0]["ok"] is False
    assert steps[0]["error"] == "The frame could not be read."
    assert _images(sent[1]["messages"]) == []
    assert sent[1]["messages"][-1]["role"] == "tool"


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
    monkeypatch.setattr(agent_loop, "POLL_SECONDS", 0)
    call_tool, polls = _transcribing_project(states)
    script, sent = model
    script += [_turn(_call("start_transcription", participants=["P03"])), _finish()]

    result, steps = _run(model, call_tool, offer=_offer(TRANSCRIBE_TOOLS))

    assert result["status"] == "done"
    assert [s["tool"] for s in steps] == ["start_transcription"]
    assert len(polls) == len(states) and set(polls) == {agent_loop.ACTOR}
    told = json.loads(sent[1]["messages"][-1]["content"])
    assert told["ready"] == ready
    assert told.get("not_ready") == not_ready


def test_the_turn_waits_for_a_transcription_already_running(model, monkeypatch):
    monkeypatch.setattr(agent_loop, "POLL_SECONDS", 0)
    states = [{"transcript": None, "transcribing": True}] * 2
    project, polls = _transcribing_project(
        [*states, {"transcript": {"readable": True}}]
    )

    def call_tool(name, arguments, actor):
        if name == "start_transcription":
            return {"queued": [], "skipped": ["P03"], "running": ["P03"]}
        return project(name, arguments, actor)

    script, sent = model
    script += [_turn(_call("start_transcription", participants=["P03"])), _finish()]

    _run(model, call_tool, offer=_offer(TRANSCRIBE_TOOLS))

    assert len(polls) == 3
    assert json.loads(sent[1]["messages"][-1]["content"])["ready"] == ["P03"]


@pytest.mark.parametrize("stop", [False, True])
def test_the_turn_waits_for_a_scan(model, monkeypatch, stop):
    monkeypatch.setattr(agent_loop, "POLL_SECONDS", 0)
    cancel = threading.Event()
    calls: list = []

    def call_tool(name, arguments, actor):
        calls.append((name, arguments))
        if name != "get_scan":
            return {"task_id": "t1", "status": "queued"}
        reads = sum(n == "get_scan" for n, _a in calls)
        if stop and reads == 2:
            cancel.set()
        done = {"status": "completed", "events_total": 0, "events": []}
        return {"task_id": "t1", "status": "running"} | (done if reads == 4 else {})

    tools = agent_loop.openai_tools(
        [
            {"name": name, "description": "", "params": {"type": "object"}}
            for name in ("start_scan", "get_scan")
        ]
    )
    script, sent = model
    script += [_turn(_call("start_scan")), _turn(_call("get_scan", task_id="t1"))]
    script += [_finish()]

    result, steps = _run(
        model, call_tool, _offer(tools, get_scan={"limit": 200}), cancel_event=cancel
    )

    if stop:
        assert result["status"] == "cancelled"
        assert calls[-1] == ("cancel_scan", {"task_id": "t1"})
        return
    assert (result["status"], len(sent)) == ("done", 3)
    assert [s["tool"] for s in steps] == ["start_scan", "get_scan"]
    assert calls[1:] == [("get_scan", {"task_id": "t1", "limit": 200})] * 4
    assert json.loads(sent[2]["messages"][-1]["content"])["status"] == "completed"


def test_the_wait_gives_up_after_its_limit(model, monkeypatch):
    monkeypatch.setattr(agent_loop, "POLL_SECONDS", 0)
    monkeypatch.setattr(agent_loop, "WAIT_SECONDS", 0)
    call_tool, _polls = _transcribing_project([{"transcribing": True}])
    script, sent = model
    script += [_turn(_call("start_transcription", participants=["P03"])), _finish()]

    _run(model, call_tool, offer=_offer(TRANSCRIBE_TOOLS))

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
        model, stop_on_poll, offer=_offer(TRANSCRIBE_TOOLS), cancel_event=cancel
    )

    assert result["status"] == "cancelled"


def test_a_refused_transcription_is_not_waited_for(model):
    def refuse(name, arguments, actor):
        assert name == "start_transcription"
        raise RuntimeError("Transcription is off in Settings; ask the researcher.")

    script, sent = model
    script += [_turn(_call("start_transcription", participants=["P03"])), _finish()]

    _run(model, refuse, offer=_offer(TRANSCRIBE_TOOLS))

    told = json.loads(sent[1]["messages"][-1]["content"])
    assert "Transcription is off" in told["error"]


ANALYSIS_OFFER = _offer(
    agent_loop.openai_tools(
        [{"name": "run_analysis", "description": "Writes.", "params": {}}]
    )
)


def _writing(states, cancel=None, **started):
    """A call_tool whose get_analysis walks P02 through *states*, one per poll."""
    calls: list = []

    def call_tool(name, arguments, actor):
        calls.append((name, arguments))
        if name == "run_analysis" and arguments.get("cancel"):
            return {"participant": "P02", "cancelled": ["friction"]}
        if name == "run_analysis":
            return {"participant": "P02", "status": "running", **started}
        if cancel is not None:
            cancel.set()
        polls = sum(n == "get_analysis" for n, _a in calls)
        return {"participant": "P02", "made_by": {}} | states[
            min(polls, len(states)) - 1
        ]

    return call_tool, calls


@pytest.mark.parametrize(
    ("states", "written", "not_written"),
    [
        (
            [
                {"running": ["summary"], "queued": ["citations", "friction"]},
                {"made_by": {"summary": "app"}, "running": ["friction"]},
                {"made_by": {"summary": "app", "citations": "app", "friction": "app"}},
            ],
            ["citations", "friction", "summary"],
            None,
        ),
        (
            [
                {
                    "made_by": {"summary": "app", "friction": "app"},
                    "failed": {"friction": "The model call failed."},
                }
            ],
            ["summary"],
            {"citations": "It was not written.", "friction": "The model call failed."},
        ),
    ],
)
def test_the_turn_waits_for_the_analyses_it_started(
    model, monkeypatch, states, written, not_written
):
    monkeypatch.setattr(agent_loop, "POLL_SECONDS", 0)
    call_tool, calls = _writing(
        states, queued=["citations", "friction"], running=["summary"]
    )
    script, sent = model
    script += [_turn(_call("run_analysis", participant="P02")), _finish()]

    result, steps = _run(model, call_tool, ANALYSIS_OFFER)

    assert (result["status"], len(steps)) == ("done", 1)
    assert [n for n, _a in calls].count("get_analysis") == len(states)
    told = json.loads(sent[1]["messages"][-1]["content"])
    assert (told["written"], told.get("not_written")) == (written, not_written)


def test_stored_analyses_are_not_waited_for(model):
    def call_tool(name, arguments, actor):
        assert name == "run_analysis"
        return {"participant": "P02", "status": "done", "stored": ["summary"]}

    script, _sent = model
    script += [_turn(_call("run_analysis", participant="P02")), _finish()]
    assert _run(model, call_tool, ANALYSIS_OFFER)[0]["status"] == "done"


def test_a_refusal_during_the_wait_reaches_the_model(model):
    def call_tool(name, arguments, actor):
        if name == "get_analysis":
            raise RuntimeError("Redact has not checked it.")
        return {"participant": "P02", "status": "running", "queued": ["summary"]}

    script, sent = model
    script += [_turn(_call("run_analysis", participant="P02")), _finish()]
    result, _steps = _run(model, call_tool, ANALYSIS_OFFER)
    assert result["status"] == "done"
    assert "has not checked" in sent[1]["messages"][-1]["content"]


@pytest.mark.parametrize("queued", [["friction"], []])
def test_stop_cancels_only_the_analyses_the_turn_started(model, queued):
    cancel = threading.Event()
    call_tool, calls = _writing(
        [{"running": ["summary"]}], cancel, queued=queued, running=["summary"]
    )
    script, _sent = model
    script += [_turn(_call("run_analysis", participant="P02"))]

    result, steps = _run(model, call_tool, ANALYSIS_OFFER, cancel_event=cancel)

    assert result["status"] == "cancelled"
    undo = ("run_analysis", {"participant": "P02", "cancel": True})
    # A pass that was already running is not this turn's to stop.
    assert (undo in calls) is bool(queued)
    assert len(steps) == (2 if queued else 1)


def test_an_invented_flag_reaches_the_registry(model):
    # An invented flag reaches the registry, which refuses it as unknown.
    script, _sent = model
    script += [
        _turn(_call("read_frame", query="save", allow_unredacted=True)),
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

    def fake_run(question, offer, call_tool, cancel, on_step, model, history):
        seen.update(question=question, offer=offer, model=model, history=history)
        on_step({"tool": "get_project", "arguments": {}, "ok": True, "ms": 1})
        release.wait(timeout=10)
        return {"status": "done", "answer": "Yes.", "evidence": [], "error": ""}

    monkeypatch.setattr(agent_loop, "run_investigation", fake_run)
    monkeypatch.setattr(config, "LLM_INVESTIGATE_MODEL", "")
    monkeypatch.setattr(config, "LLM_SUMMARY_MODEL", "acme/tiny:Q8_0")

    started = agent_loop.start_investigation(" Did it? ", _offer(), lambda *_a: {})
    assert started is not None
    (turn,) = started["turns"]
    assert (turn["status"], turn["question"]) == ("running", "Did it?")
    # One at a time: the local model serves one conversation.
    assert agent_loop.start_investigation("Another?", _offer(), lambda *_a: {}) is None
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
        "offer": _offer(),
        "model": "acme/tiny:Q8_0",
        "history": [],
    }


def test_a_follow_up_continues_the_thread_with_its_history(study, monkeypatch):
    seen = []

    def fake_run(question, offer, call_tool, cancel, on_step, model, history):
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

    agent_loop.start_investigation("Why?", _offer(), lambda *_a: {}, first["id"])
    _wait_until_idle()

    stored = _saved(study)
    # The thread keeps its place in the list.
    assert [item["id"] for item in stored] == [first["id"], other["id"]]
    turns = stored[0]["turns"]
    assert [t["question"] for t in turns] == ["Who?", "Why?"]
    assert (turns[1]["answer"], "created_by" in turns[1]) == ("A to Why?", False)
    assert seen == [["Who?"]]
    with pytest.raises(LookupError):
        agent_loop.start_investigation("Q?", _offer(), lambda *_a: {}, "inv_gone")


def test_a_stopped_empty_follow_up_leaves_the_thread_as_it_was(study, monkeypatch):
    def fake_run(question, offer, call_tool, cancel, on_step, model, history):
        assert cancel.wait(timeout=10)
        return {"status": "cancelled", "answer": "", "evidence": [], "error": ""}

    monkeypatch.setattr(agent_loop, "run_investigation", fake_run)
    first = agent_loop.save_finding("Who?", "P01.")
    agent_loop.start_investigation("Why?", _offer(), lambda *_a: {}, first["id"])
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
    def fake_run(question, offer, call_tool, cancel, on_step, model, history):
        for _ in range(steps):
            on_step({"tool": "get_project", "arguments": {}, "ok": True, "ms": 1})
        assert cancel.wait(timeout=10)
        return {"status": "cancelled", "answer": "", "evidence": [], "error": ""}

    monkeypatch.setattr(agent_loop, "run_investigation", fake_run)
    assert agent_loop.stop_investigation() is False
    agent_loop.start_investigation("Q?", _offer(), lambda *_a: {})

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
    agent_loop.start_investigation("Q?", _offer(), lambda *_a: {})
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

    def fake_start(question, offer, call_tool, thread_id=""):
        started.append((question, offer, call_tool, thread_id))
        if thread_id == "inv_gone":
            raise LookupError(thread_id)
        return {"id": "inv_1", "question": question, "status": "running"}

    monkeypatch.setattr(agent_loop, "start_investigation", fake_start)
    return overview_app.test_client(), started


def test_start_route_hands_the_model_its_offer(client, monkeypatch):
    http, started = client
    monkeypatch.setattr(config, "LLM_INVESTIGATE_MODEL", "acme/tiny:Q8_0")
    monkeypatch.setattr(agent_tools, "loop_offer", lambda model: {"for": model})
    resp = http.post("/overview/api/investigations", json={"question": " Why? "})
    assert resp.get_json() == {
        "ok": True,
        "item": {"id": "inv_1", "question": "Why?", "status": "running"},
    }
    _question, offer, call_tool, thread = started[0]
    assert (offer, thread) == ({"for": "acme/tiny:Q8_0"}, "")
    assert call_tool is agent_tools.call_tool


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
