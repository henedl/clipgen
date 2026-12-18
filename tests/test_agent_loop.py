"""The in-app investigation loop and its records, with a scripted model."""

import json
import threading

import pytest
from flask import Flask

import agent_loop
import agent_tools
import config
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
    errors = iter(["request (8529 tokens) exceeds the available context size", "x"])
    monkeypatch.setattr(agent_loop.llm_client, "take_last_error", lambda: next(errors))
    script += [
        _turn(_call("get_project")),
        _turn(_call("get_project", "c2")),
        None,
        _finish("Fits now."),
    ]

    result, _steps = _run(model)

    assert result["answer"] == "Fits now."
    overfull, retried = sent[2]["messages"], sent[3]["messages"]
    assert "dropped" not in overfull[3]["content"]
    # The oldest result went; the newest, which the model must act on, stayed.
    assert "dropped to save space" in retried[3]["content"]
    assert "dropped" not in retried[5]["content"]
    assert all("dropped" not in message for message in retried)


def test_results_are_rounded_and_cut_to_fit_the_window():
    text = agent_loop._clip({"mean": {"h": 88.00911458333333}, "spans": [(1.23456, 2)]})
    assert json.loads(text) == {"mean": {"h": 88.009}, "spans": [[1.235, 2]]}
    long = agent_loop._clip({"rows": ["line"] * 2000})
    assert len(long) < agent_loop.RESULT_CHARS + 80
    assert "more characters cut; narrow the request" in long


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
