"""The automatic summary runs after a transcript's Redact pass, not beside it."""

from typing import Any, cast

import pytest

pytest.importorskip("flask")

import config
import redact
import settings
import thinking_agents
import transcripts
import transcripts_server
from server_utils import ApiError

_DONE = transcripts.TASK_STATUS_COMPLETED


class _Worker:
    """Holds tasks the way the worker reports them; queued ones stay queued."""

    def __init__(self) -> None:
        self.tasks: list[dict[str, Any]] = []

    def get_all_tasks(self, include_partials: bool = True) -> list[dict[str, Any]]:
        return self.tasks

    def enqueue(self, task: dict[str, Any]) -> None:
        self.tasks.append(task)

    def cancel(self, task_id: str) -> bool:
        return True


def _transcribed(pid: str) -> dict[str, Any]:
    return {
        "id": f"tx_{pid}",
        "kind": "transcribe",
        "participant": pid,
        "status": _DONE,
        "created_at": "1",
        "result": {
            "segments": [{"start": 0, "end": 1, "text": "Call Anna"}],
            "transcribed_at": "now",
        },
    }


@pytest.fixture
def study(monkeypatch):
    """Two fresh transcripts, a stub worker and a record of started chains."""
    monkeypatch.setattr(config, "DEBUGGING", True)
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    manifest: dict[str, Any] = {
        "source_transcripts": {"P01": {}, "P02": {}},
        "marks": [],
        "corrections": [],
    }
    monkeypatch.setattr(transcripts_server, "_manifest", manifest, raising=False)
    worker = _Worker()
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", worker),
        raising=False,
    )
    monkeypatch.setattr(transcripts_server, "_merged_task_ids", set())
    monkeypatch.setattr(transcripts_server, "_pending_chain_pids", [])
    monkeypatch.setattr(transcripts_server, "_awaiting_redact", set())
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)
    chained: list[str] = []
    monkeypatch.setattr(
        transcripts_server._orchestrator,
        "run_chain",
        lambda pid, **kwargs: chained.append(pid),
    )
    return manifest["source_transcripts"], worker, chained


def _finish(worker: _Worker, pid: str, status: str = _DONE) -> None:
    """End *pid*'s queued Redact pass the way the worker would."""
    task = next(
        t for t in worker.tasks if t["kind"] == "redact" and t["participant"] == pid
    )
    task["status"] = status
    if status == _DONE:
        line = {"id": f"{pid}:0", "pii": [], "pii_crc": redact.text_crc("Call Anna")}
        task["result"] = {"segments": [line]}
    else:
        task["error"] = "Redaction failed."
    transcripts_server._on_task_complete()


def test_summary_waits_for_redact(study):
    _src, worker, chained = study
    worker.tasks.append(_transcribed("P01"))

    transcripts_server._on_task_complete()

    assert [t["kind"] for t in worker.tasks] == ["transcribe", "redact"]
    assert chained == []
    _finish(worker, "P01")
    assert chained == ["P01"]
    # A later Redact pass on the same transcript starts nothing more.
    transcripts_server._on_task_complete()
    assert chained == ["P01"]


def test_each_transcript_waits_only_for_its_own_redact(study):
    _src, worker, chained = study
    worker.tasks += [_transcribed("P01"), _transcribed("P02")]
    transcripts_server._on_task_complete()

    _finish(worker, "P02")

    assert chained == ["P02"]
    _finish(worker, "P01")
    assert chained == ["P02", "P01"]


def test_summary_starts_at_once_with_redact_off(study, monkeypatch):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", False)
    _src, worker, chained = study
    worker.tasks.append(_transcribed("P01"))

    transcripts_server._on_task_complete()

    assert chained == ["P01"]
    assert [t["kind"] for t in worker.tasks] == ["transcribe"]


def test_participant_switch_off_starts_summary_at_once(study):
    src, worker, chained = study
    src["P01"]["redaction"] = {"enabled": False}
    worker.tasks.append(_transcribed("P01"))

    transcripts_server._on_task_complete()

    assert chained == ["P01"]


@pytest.mark.parametrize(
    "status", [transcripts.TASK_STATUS_FAILED, transcripts.TASK_STATUS_CANCELLED]
)
def test_failed_or_stopped_redact_starts_no_summary(study, status):
    _src, worker, chained = study
    worker.tasks.append(_transcribed("P01"))
    transcripts_server._on_task_complete()

    _finish(worker, "P01", status)

    assert chained == []
    # The status poll says so, where the Redact failure shows.
    assert transcripts_server._task_info(_poll_shape(worker.tasks[1]))["holds_summary"]
    # Running Redact again, with success, starts the summary after all.
    worker.tasks[1]["status"] = transcripts.TASK_STATUS_QUEUED
    _finish(worker, "P01")
    assert chained == ["P01"]


def _poll_shape(task: dict[str, Any]) -> dict[str, Any]:
    """Fill the fields a real task carries, for ``_task_info``."""
    base = {
        "phase": "",
        "progress": 0,
        "error": "",
        "created_at": "",
        "completed_at": "",
        "start_seconds": 0,
        "end_seconds": 0,
    }
    return {**base, **task}


def test_switching_redact_off_releases_the_wait(study):
    src, worker, chained = study
    worker.tasks.append(_transcribed("P01"))
    transcripts_server._on_task_complete()
    assert chained == []

    src["P01"]["redaction"] = {"enabled": False}
    transcripts_server._start_redacted_chains()

    assert chained == ["P01"]


def test_start_by_hand_is_refused_while_redact_runs(study):
    _src, worker, _chained = study
    worker.tasks.append(_transcribed("P01"))
    transcripts_server._on_task_complete()
    worker.tasks[1]["status"] = transcripts.TASK_STATUS_RUNNING

    with pytest.raises(ApiError) as refused:
        transcripts_server.start_analysis("summary", "P01")
    assert refused.value.code == 409
    assert refused.value.fields == {"reason": "redacting"}
    with pytest.raises(ApiError):
        transcripts_server.write_missing_analyses("P01", ["summary"], "agent:test")


def test_steps_row_dependencies_match_the_agents():
    meta = config.STUDIO_SETTINGS["LLM_AUTO_RUN"]
    assert meta["kind"] == "steps"
    expected = {
        a["key"]: a["depends_on"][0] for a in thinking_agents.AGENTS if a["depends_on"]
    }
    assert meta["needs"] == expected
    # One dependency each is all the row can draw.
    assert all(len(a["depends_on"]) <= 1 for a in thinking_agents.AGENTS)
    record = next(r for r in settings.records() if r["name"] == "LLM_AUTO_RUN")
    assert record["needs"] == expected
    assert record["kind"] == "steps"
