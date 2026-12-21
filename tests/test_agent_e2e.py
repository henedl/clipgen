"""An agent drives a real headless server through the whole research loop.

One subprocess ``clipgen.py --mcp`` hosts the server over a generated project
and speaks MCP on its pipes: tune a color query on a frame, scan, join the
finding with transcript and sheet evidence, mark it, cut it. ``--agent`` then
reaches the same server from a second process. Everything the agent made must
carry its name on disk.

Kept to one run (about 2 s, mostly server boot and ffmpeg); a new tool gets
its unit test in ``test_agent_tools.py``, not a step here.
"""

import importlib.util
import json
import os
import queue
import shutil
import subprocess
import sys
import threading
from pathlib import Path

import pytest
import redact

ROOT = Path(__file__).resolve().parent.parent
ACTOR = "agent:e2e-client"

pytestmark = pytest.mark.skipif(
    shutil.which("ffmpeg") is None or shutil.which("ffprobe") is None,
    reason="needs real ffmpeg/ffprobe to scan and cut media",
)

_TRANSCRIPTS = {
    "source_transcripts": {
        "P01": {
            "segments": [
                {"id": "P01:0", "start": 0.0, "end": 2.5, "text": "Where is export."},
                {
                    "id": "P01:1",
                    "start": 2.5,
                    "end": 6.0,
                    "text": "Not in the toolbar.",
                },
                {
                    "id": "P01:2",
                    "start": 11.0,
                    "end": 14.0,
                    "text": "Anna said to wait.",
                },
            ],
            "redaction": {"enabled": True},
        }
    },
    "corrections": [],
    # P01:0 already carries a researcher's mark.
    "marks": [{"id": "m_human", "segment_id": "P01:0", "category": "quote"}],
    "redact_terms": ["anna"],
}
# The Redact pass checked every line; agents read only checked transcripts.
for _seg in _TRANSCRIPTS["source_transcripts"]["P01"]["segments"]:
    _seg["pii_crc"] = redact.text_crc(str(_seg["text"]))


def _ui_fixtures():
    """Load ``tests/ui/_ui_fixtures.py`` by path; that directory is never collected."""
    path = Path(__file__).resolve().parent / "ui" / "_ui_fixtures.py"
    spec = importlib.util.spec_from_file_location("_agent_e2e_ui_fixtures", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.fixture
def served(tmp_path):
    """A hosting ``--mcp`` process over the fixture study, and ways to reach it."""
    fixtures = _ui_fixtures()
    home, inputs, out = tmp_path / "home", tmp_path / "in", tmp_path / "out"
    for folder in (home, inputs, out):
        folder.mkdir()
    # P01 only: P02 stays a sheet column without a video, and saves an encode.
    fixtures._make_testsrc_video(inputs / f"{fixtures.STUDY}_P01.mp4")
    fixtures._make_workbook(inputs / f"{fixtures.STUDY}.xlsx")
    (out / "clipgen.json").write_text(
        json.dumps({"transcripts": _TRANSCRIPTS}), encoding="utf-8"
    )

    launcher = [sys.executable, str(ROOT / "clipgen.py")]
    # Relative paths on purpose: they resolve against this cwd.
    hosting = [*launcher, "--mcp", "-s", f"in/{fixtures.STUDY}.xlsx"]
    hosting += ["-i", "in", "-o", "out"]
    env = {
        **os.environ,
        # Keep the child's config dir, and its server record, out of the real home.
        "HOME": str(home),
        "USERPROFILE": str(home),
        "LOCALAPPDATA": str(home / "Local"),
    }
    log = (tmp_path / "server.log").open("w", encoding="utf-8")
    process = subprocess.Popen(
        hosting,
        cwd=tmp_path,
        env=env,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=log,
    )
    assert process.stdin is not None and process.stdout is not None
    stdin, stdout = process.stdin, process.stdout
    lines: queue.Queue = queue.Queue()

    def pump():
        for raw in stdout:
            lines.put(raw)
        lines.put(None)

    threading.Thread(target=pump, daemon=True).start()
    sent = 0

    def rpc(method, **params):
        """One JSON-RPC round trip; every stdout line must be a reply."""
        nonlocal sent
        sent += 1
        message = {"jsonrpc": "2.0", "id": sent, "method": method, "params": params}
        stdin.write(json.dumps(message).encode("utf-8") + b"\n")
        stdin.flush()
        try:
            raw = lines.get(timeout=120)
        except queue.Empty:
            pytest.fail("no MCP reply:\n" + (tmp_path / "server.log").read_text())
        assert raw is not None, (tmp_path / "server.log").read_text()
        reply = json.loads(raw)
        assert (reply["jsonrpc"], reply["id"]) == ("2.0", sent)
        return reply

    def tool(name, /, **arguments):
        reply = rpc("tools/call", name=name, arguments=arguments)
        result = reply["result"]
        return result["isError"], json.loads(result["content"][-1]["text"]), result

    def call(name, /, **arguments):
        failed, payload, _result = tool(name, **arguments)
        assert not failed, f"{name}: {payload}"
        return payload

    def refusal(name, /, **arguments):
        failed, payload, _result = tool(name, **arguments)
        assert failed, f"{name} should have been refused: {payload}"
        return payload

    def cli(*args):
        """A second process: ``--agent`` finds the hosted server by its record."""
        done = subprocess.run(
            [*launcher, "--agent", *args, "-o", "out"],
            cwd=tmp_path,
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=120,
            check=False,
        )
        assert done.stderr == ""
        return done.returncode, json.loads(done.stdout)

    def stop():
        # Closing the pipe is how an MCP client ends the session.
        stdin.close()
        process.wait(timeout=30)
        assert lines.get(timeout=30) is None
        return process.returncode

    try:
        yield {
            "rpc": rpc,
            "call": call,
            "refusal": refusal,
            "tool": tool,
            "cli": cli,
            "stop": stop,
            "out": out,
            "records": lambda: list(home.rglob("servers/*.json")),
        }
    finally:
        if process.poll() is None:
            process.kill()
            process.wait(timeout=30)
        log.close()


def test_agent_finds_supports_and_records_a_finding(served):
    rpc, call, refusal, out = (served[k] for k in ("rpc", "call", "refusal", "out"))

    # 0. The MCP handshake; the client's name becomes the actor.
    hello = rpc(
        "initialize",
        protocolVersion="2025-06-18",
        capabilities={},
        clientInfo={"name": "E2E Client", "version": "1"},
    )["result"]
    assert hello["protocolVersion"] == "2025-06-18"
    assert hello["serverInfo"]["name"] == "clipgen"
    listed = {t["name"]: t for t in rpc("tools/list")["result"]["tools"]}
    assert listed["find_evidence"]["annotations"] == {"readOnlyHint": True}
    assert listed["make_clips"]["annotations"] == {"readOnlyHint": False}
    assert listed["start_scan"]["inputSchema"]["required"] == [
        "participant",
        "detector",
    ]

    # 1. Orient.
    project = call("get_project")
    assert [(p["id"], p["has_video"]) for p in project["participants"]] == [
        ("P01", True),
        ("P02", False),
    ]
    assert project["sheet"]["loaded"] is True
    assert project["participants"][0]["duration"] == pytest.approx(20, abs=0.5)
    assert project["participants"][0]["transcript"] == {
        "segments": 3,
        "redacted": True,
        "screened": True,
        "redacting": False,
        "analyses": {},
        "readable": True,
    }

    # 2. Tune a color query on one frame: read, then aim at the reading.
    rect = {"x": 0.12, "y": 0.12, "w": 0.16, "h": 0.16}
    schema = call("describe_detector", detector="color")["params"]
    assert "target_color" in schema["required"]
    blind = call(
        "read_frame", participant="P01", timestamp=2, detector="color", rect=rect
    )
    assert blind["passed"] is False
    mean = {key: round(value) for key, value in blind["facts"]["mean"].items()}
    tuned = {"target_color": mean, "tolerance": {"h": 4, "s": 20, "v": 20}}
    aimed = call(
        "read_frame",
        participant="P01",
        timestamp=2,
        detector="color",
        rect=rect,
        parameters=tuned,
    )
    assert aimed["passed"] is True

    # 3. Save the region, scan with the tuned query, wait for the end.
    call("save_region", name="agent-bar", participant="P01", rect=rect)
    assert call("get_project")["regions"]["agent-bar"]["created_by"] == ACTOR
    # A frame arrives as an image the model can look at.
    _failed, frame, raw_frame = served["tool"](
        "get_frame", participant="P01", timestamp=2, width=64
    )
    assert raw_frame["content"][0]["type"] == "image"
    assert raw_frame["content"][0]["mimeType"] == frame["mime"] == "image/jpeg"
    scan = call(
        "start_scan",
        participant="P01",
        detector="color",
        region="agent-bar",
        parameters={**tuned, "interval": 1, "event_label": "bar visible"},
    )
    done = call("get_scan", task_id=scan["task_id"], wait_seconds=25)
    assert done["status"] == "completed", done
    assert done["events_total"] >= 1
    event = done["events"][0]
    assert event["event_type"] == "bar visible"

    # 4. One window, every lane: the event, what was said, what was observed.
    at = event["time_in"]
    evidence = call("find_evidence", participant="P01", start=at, end=at + 5)
    assert event["id"] in [e["id"] for e in evidence["events"]]
    assert evidence["transcript"], evidence
    assert evidence["observations"], evidence
    whole = call("find_evidence", participant="P01", start=0, end=20)
    assert "Could not find the export button" in [
        row["text"] for row in whole["observations"]
    ]
    assert whole["observations"][0]["spans"] == [[1.0, 4.0]]

    # 5. Hidden names stay hidden.
    assert whole["redacted"] is True
    assert whole["transcript"][2]["text"] == "[REDACTED_1] said to wait."
    assert call("search_transcript", query="anna")["total_count"] == 0
    assert "Anna" not in json.dumps(whole)

    # 6. Mark the supporting lines; the researcher's own mark is left alone.
    marks = call(
        "add_marks",
        segment_ids=["P01:0", "P01:1"],
        category="pain_point",
        label="export hunt",
    )
    assert [m["segment_id"] for m in marks["marked"]] == ["P01:1"]
    assert marks["skipped"] == ["P01:0"]
    assert refusal("add_marks", segment_ids=["P01:99"])["reason"] == "bad_args"
    clip = call(
        "make_clips",
        clips=[
            {
                "participant": "P01",
                "start": 1,
                "end": 5,
                "label": "export hunt",
                "event_ids": [event["id"]],
            }
        ],
    )
    assert clip["failed"] == []
    clip_path = Path(clip["clips"][0]["path"])
    assert clip_path.is_file() and clip_path.stat().st_size > 0
    assert clip_path.parent == out.resolve()

    # A reel joins spans; the finding names both, and Investigate shows them.
    reel = call(
        "make_reel",
        segments=[
            {"participant": "P01", "start": 1, "end": 3, "label": "first"},
            {"participant": "P01", "start": 4, "end": 6},
        ],
        titlecards=False,
    )
    reel_path = Path(reel["path"])
    assert reel_path.is_file() and reel_path.stat().st_size > 0
    clip_id = clip["clips"][0]["id"]
    finding = call(
        "save_finding",
        question="Where did P01 look?",
        answer="In the toolbar.",
        artifacts=[clip_id, reel["id"]],
    )
    assert finding["artifacts"] == 2
    assert (
        refusal("save_finding", question="Q", answer="A", artifacts=["nope"])["reason"]
        == "bad_args"
    )

    # False positives can be hidden, and the activity feed names every write.
    assert call("exclude_events", event_ids=[event["id"]])["updated"] == 1
    hidden = call("find_evidence", participant="P01", start=at, end=at + 5)
    assert event["id"] not in [e["id"] for e in hidden["events"]]

    # The agent writes the summary itself: no local model starts.
    lines = call("get_transcript", participant="P01")
    assert [s["segment_id"] for s in lines["segments"]] == ["P01:0", "P01:1", "P01:2"]
    assert lines["segments"][2]["text"] == "[REDACTED_1] said to wait."
    summary = (
        "Could not find export. [REDACTED_1] said to wait.\n- Looked in the toolbar"
    )
    written = call(
        "save_analysis", participant="P01", kind="summary", text=summary, model="e2e-1"
    )
    assert len(written["claims"]) == 3
    call(
        "save_analysis",
        participant="P01",
        kind="citations",
        citations=[{"claim": 3, "segment_ids": ["P01:1"]}],
    )
    assert call("get_analysis", participant="P01")["made_by"] == {
        "summary": ACTOR,
        "citations": ACTOR,
    }

    # A second process reaches the same server through --agent.
    code, project = served["cli"]("get_project")
    assert (
        code == 0 and project["result"]["regions"]["agent-bar"]["created_by"] == ACTOR
    )
    code, listing = served["cli"]("tools")
    assert code == 0 and len(listing["tools"]) == len(listed)
    code, bad = served["cli"]("find_evidence", '{"participant": "P01"}')
    assert (code, bad["reason"]) == (1, "bad_args")

    # 7. Close the pipe; the hosted server goes, its record too, the work stays.
    assert served["stop"]() == 0
    assert served["records"]() == []
    code, gone = served["cli"]("get_project")
    assert (code, gone["reason"]) == (3, "no_server")
    saved = json.loads((out / "clipgen.json").read_text(encoding="utf-8"))
    screenspace = saved["screenspace"]
    assert screenspace["regions"]["agent-bar"]["created_by"] == ACTOR
    (task,) = screenspace["tasks"]
    assert task["created_by"] == ACTOR
    assert screenspace["events"]
    assert all(e["created_by"] == ACTOR for e in screenspace["events"])
    by_segment = {m["segment_id"]: m for m in saved["transcripts"]["marks"]}
    assert by_segment["P01:1"]["created_by"] == ACTOR
    (stored_reel,) = saved["clips"]["reels"]
    assert stored_reel["created_by"] == ACTOR
    (found,) = saved["investigations"]["items"]
    assert found["turns"][0]["artifacts"] == [
        {"id": clip_id, "type": "clip"},
        {"id": reel["id"], "type": "reel"},
    ]
    assert by_segment["P01:1"]["label"] == "export hunt"
    assert by_segment["P01:0"] == {
        "id": "m_human",
        "segment_id": "P01:0",
        "category": "quote",
    }
    transcript = saved["transcripts"]["source_transcripts"]["P01"]
    assert transcript["summary"] == summary
    assert transcript["citations"][2]["refs"][0]["segment_index"] == 1
    assert transcript["agent_analyses"]["summary"]["created_by"] == ACTOR
    assert transcript["agent_analyses"]["summary"]["model"] == "e2e-1"
    (artifact,) = saved["clips"]["artifacts"]
    assert artifact["created_by"] == ACTOR
    assert artifact["file"] == clip_path.name
    assert artifact["event_ids"] == [event["id"]]
