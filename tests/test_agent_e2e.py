"""An agent drives a real headless server through the whole research loop.

One subprocess ``clipgen.py --serve`` over a generated project: tune a color
query on a frame, scan, join the finding with transcript and sheet evidence,
mark it, cut it. Everything the agent made must carry its name on disk.

Kept to one run (about 1.6 s, mostly server boot and ffmpeg); a new tool gets
its unit test in ``test_agent_tools.py``, not a step here.
"""

import importlib.util
import json
import os
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
ACTOR = "agent:e2e"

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


def _ui_fixtures():
    """Load ``tests/ui/_ui_fixtures.py`` by path; that directory is never collected."""
    path = Path(__file__).resolve().parent / "ui" / "_ui_fixtures.py"
    spec = importlib.util.spec_from_file_location("_agent_e2e_ui_fixtures", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _request(port, token, path, body=None, actor="e2e"):
    headers = {"Authorization": f"Bearer {token}", "X-Clipgen-Actor": actor}
    data = None
    if body is not None:
        data = json.dumps(body).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(
        f"http://127.0.0.1:{port}/agent/api/{path}", data=data, headers=headers
    )
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        return json.loads(exc.read().decode("utf-8"))


@pytest.fixture
def served(tmp_path):
    """A headless server over the fixture study; yields (call, out dir, stop)."""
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

    # Relative paths on purpose: --serve resolves them against this cwd.
    command = [sys.executable, str(ROOT / "clipgen.py"), "--serve"]
    command += ["-s", f"in/{fixtures.STUDY}.xlsx", "-i", "in", "-o", "out"]
    env = {
        **os.environ,
        # Keep the child's config dir, and its server record, out of the real home.
        "HOME": str(home),
        "USERPROFILE": str(home),
        "LOCALAPPDATA": str(home / "Local"),
    }
    log = (tmp_path / "server.log").open("w", encoding="utf-8")
    process = subprocess.Popen(
        command, cwd=tmp_path, env=env, stdout=log, stderr=subprocess.STDOUT
    )

    def records():
        return list(home.rglob("servers/*.json"))

    def stop():
        process.terminate()
        process.wait(timeout=30)

    try:
        record = None
        deadline = time.monotonic() + 90
        while record is None:
            assert process.poll() is None, (tmp_path / "server.log").read_text()
            assert time.monotonic() < deadline, "server never came up"
            if records():
                candidate = json.loads(records()[0].read_text(encoding="utf-8"))
                # The boot page answers first; tools work once the app is built.
                ready = _request(candidate["port"], candidate["token"], "tools")
                if ready.get("ok"):
                    record = candidate
                    break
            time.sleep(0.1)

        def call(tool, /, **args):
            reply = _request(record["port"], record["token"], f"call/{tool}", args)
            assert reply["ok"], f"{tool}: {reply}"
            return reply["result"]

        def refusal(tool, /, **args):
            reply = _request(record["port"], record["token"], f"call/{tool}", args)
            assert not reply["ok"], f"{tool} should have been refused: {reply}"
            return reply

        yield call, refusal, out, stop, records
    finally:
        if process.poll() is None:
            process.kill()
            process.wait(timeout=30)
        log.close()


def test_agent_finds_supports_and_records_a_finding(served):
    call, refusal, out, stop, records = served

    # 1. Orient.
    project = call("get_project")
    assert [(p["id"], p["has_video"]) for p in project["participants"]] == [
        ("P01", True),
        ("P02", False),
    ]
    assert project["sheet"]["loaded"] is True
    assert project["participants"][0]["duration"] == pytest.approx(20, abs=0.5)
    assert project["participants"][0]["transcript"] == {"segments": 3, "redacted": True}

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

    # False positives can be hidden, and the activity feed names every write.
    assert call("exclude_events", event_ids=[event["id"]])["updated"] == 1
    hidden = call("find_evidence", participant="P01", start=at, end=at + 5)
    assert event["id"] not in [e["id"] for e in hidden["events"]]

    # 7. Stop the server as a harness would; its record goes, the work stays.
    stop()
    if sys.platform != "win32":
        assert records() == []
    saved = json.loads((out / "clipgen.json").read_text(encoding="utf-8"))
    screenspace = saved["screenspace"]
    assert screenspace["regions"]["agent-bar"]["created_by"] == ACTOR
    (task,) = screenspace["tasks"]
    assert task["created_by"] == ACTOR
    assert screenspace["events"]
    assert all(e["created_by"] == ACTOR for e in screenspace["events"])
    by_segment = {m["segment_id"]: m for m in saved["transcripts"]["marks"]}
    assert by_segment["P01:1"]["created_by"] == ACTOR
    assert by_segment["P01:1"]["label"] == "export hunt"
    assert by_segment["P01:0"] == {
        "id": "m_human",
        "segment_id": "P01:0",
        "category": "quote",
    }
    (artifact,) = saved["clips"]["artifacts"]
    assert artifact["created_by"] == ACTOR
    assert artifact["file"] == clip_path.name
    assert artifact["event_ids"] == [event["id"]]
