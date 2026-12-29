"""Smoke tests for Transcripts Flask API (prewarm + model status)."""

import json
import threading
import time
from types import SimpleNamespace
from pathlib import Path
from typing import Any, cast

import pytest

Flask = pytest.importorskip("flask").Flask

import config
import redact
import start_settings
import thinking_agents
import transcripts
import transcripts_server
import video
import viewer


def _auto_run(monkeypatch, kind, on):
    """Add *kind* to, or drop it from, ``LLM_AUTO_RUN`` for one test."""
    current = [k for k in config.LLM_AUTO_RUN if k != kind]
    monkeypatch.setattr(config, "LLM_AUTO_RUN", current + ([kind] if on else []))


@pytest.fixture(scope="module")
def tr_app():
    """The Flask app, built once for the module.

    Registering the blueprint compiles ~35 Werkzeug URL rules, which dominates
    this fixture's cost — and the app object holds no per-test state: everything
    these tests touch lives in ``transcripts_server`` module globals, re-pinned
    per test by the function-scoped ``tr_client`` below.
    """
    app = Flask(__name__)
    app.register_blueprint(transcripts_server.transcripts_bp, url_prefix="/transcripts")
    return app


@pytest.fixture(autouse=True)
def _no_chain_waits_for_redact(monkeypatch):
    """Each test starts with no summary waiting for a Redact pass."""
    monkeypatch.setattr(transcripts_server, "_awaiting_redact", set())


@pytest.fixture(autouse=True)
def _agent_threads_end_with_their_test(monkeypatch):
    """Wait for every agent thread a test started before the next test begins.

    Agent tests return once their stub has fired, which is before the thread
    clears its in-flight entry and deregisters. One still winding down made a
    later test's permanent redaction answer 409 "busy": an intermittent failure
    under shuffled xdist runs. A chain may start a successor, hence the loop.

    Depends on ``monkeypatch`` so it tears down first: the thread finishes
    against the test's stubs, not the restored real agents.
    """
    yield
    orchestrator = transcripts_server._orchestrator
    deadline = time.monotonic() + 5
    while True:
        with orchestrator._lock:
            agents = [t for group in orchestrator._threads.values() for t in group]
        if not agents:
            return
        names = [t.name for t in agents]
        assert time.monotonic() < deadline, f"agent threads outlived the test: {names}"
        if agents[0].is_alive():
            agents[0].join(0.5)
        else:
            # Registered but not yet started, or finished and about to deregister.
            time.sleep(0.001)


@pytest.fixture
def tr_client(tr_app, tmp_path, monkeypatch):
    # Seed module globals via monkeypatch so they auto-restore on teardown —
    # otherwise a later test that reads these globals without the fixture would
    # inherit this test's state (matters under random ordering).
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {
            "source_transcripts": {},
            "corrections": [],
            "marks": [],
            "known_terms": [],
        },
    )
    monkeypatch.setattr(
        transcripts_server,
        "_participants",
        [
            {
                "id": "P01",
                "video_paths": [str(tmp_path / "study_P01.mp4")],
                "has_video": False,
            }
        ],
    )
    monkeypatch.setattr(transcripts_server, "_worker", None)
    # The media route reads the input dir live rather than from a module global,
    # so point config at tmp_path instead of pinning a snapshot.
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
    monkeypatch.setattr(transcripts_server, "_transcript_model_warming", False)
    # Fresh corrected-segments cache + merged-task set per test (auto-restored).
    monkeypatch.setattr(transcripts_server, "_corrected_cache", {})
    monkeypatch.setattr(transcripts_server, "_merged_task_ids", set())
    monkeypatch.setattr(transcripts_server, "_pending_chain_pids", [])

    monkeypatch.setattr(viewer, "load_manifest_artifacts", list)

    with tr_app.test_client() as c:
        yield c
    # Cancel any debounced manifest write armed during the test so a stray Timer
    # doesn't fire _do_persist into torn-down state after the fixture exits.
    transcripts_server._cancel_pending_persist_timer()


def test_participants_includes_transcribe_prewarm(tr_client):
    resp = tr_client.get("/transcripts/api/participants")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["transcribe_prewarm"] in ("off", "queue_open", "page_load")
    assert data["has_sheet"] is False


def test_participants_payload_reports_in_sheet(tr_client, monkeypatch):
    # The route builds its response dict field-by-field, so in_sheet only
    # survives if it is explicitly copied across.
    monkeypatch.setattr(
        transcripts_server,
        "_participants",
        [
            {
                "id": "P01",
                "video_paths": ["/tmp/clipgen-test_P01.mp4"],
                "has_video": False,
                "in_sheet": True,
            },
            {
                "id": "P13",
                "video_paths": ["/tmp/study_P13.mp4"],
                "has_video": False,
                "in_sheet": False,
            },
        ],
    )
    data = tr_client.get("/transcripts/api/participants").get_json()
    assert [p["in_sheet"] for p in data["participants"]] == [True, False]


def test_audio_info_reports_tracks(tr_client, monkeypatch):
    monkeypatch.setattr(
        video,
        "probe_video_properties",
        lambda p: {
            "audio_tracks": [
                {"index": 0, "label": "System"},
                {"index": 1, "label": "Microphone"},
            ],
            "audio_track_count": 2,
        },
    )
    data = tr_client.get("/transcripts/api/audio-info/P01").get_json()
    assert data["ok"] is True
    assert data["audio_track_count"] == 2
    assert [t["label"] for t in data["audio_tracks"]] == ["System", "Microphone"]
    # The picker labels its Auto option from this rather than re-deriving the
    # heuristic in JS.
    assert data["auto_index"] == 1


def test_audio_info_unknown_participant_404(tr_client):
    assert tr_client.get("/transcripts/api/audio-info/ZZ").status_code == 404


def test_audio_track_streams(tr_client, monkeypatch, tmp_path):
    track = tmp_path / "track.m4a"
    track.write_bytes(b"audio")
    monkeypatch.setattr(video, "extract_audio_track", lambda p, idx: track)

    resp = tr_client.get("/transcripts/api/audio-track/P01/0")
    assert resp.status_code == 200
    assert resp.mimetype == "audio/mp4"
    assert tr_client.get("/transcripts/api/audio-track/ZZ/0").status_code == 404


def test_prewarm_invalid_config_normalized_in_participants(tr_client, monkeypatch):
    monkeypatch.setattr(config, "TRANSCRIBE_PREWARM", "bogus")
    resp = tr_client.get("/transcripts/api/participants")
    assert resp.status_code == 200
    assert resp.get_json()["transcribe_prewarm"] == "queue_open"


def test_transcribe_status_slim_and_segments_tail(tr_client):
    """Status poll reports partial_count (not the array); the segments endpoint
    serves the tail from a cursor."""
    worker = transcripts.TranscriptWorker()
    task = transcripts.create_transcript_task("P01", ["/v.mp4"])
    worker.enqueue(task)
    with worker._lock:
        t = worker._tasks[task["id"]]
        t["status"] = transcripts.TASK_STATUS_RUNNING
        t["partial_segments"] = [
            {"start": float(i), "end": i + 1.0, "text": str(i)} for i in range(3)
        ]
    transcripts_server._worker = worker

    status = tr_client.get("/transcripts/api/transcribe/status").get_json()
    entry = next(x for x in status["tasks"] if x["id"] == task["id"])
    assert "partial_segments" not in entry
    assert entry["partial_count"] == 3
    # Running entries carry the phase sub-state ("queued" here: the test flips
    # status by hand, so _execute_task never advanced it).
    assert entry["phase"] == "queued"

    seg = tr_client.get(
        f"/transcripts/api/transcribe/{task['id']}/segments?since=1"
    ).get_json()
    assert [s["text"] for s in seg["segments"]] == ["1", "2"]
    assert seg["total"] == 3


def test_completion_side_effects_survive_debounced_merge_race(tr_client, monkeypatch):
    """A debounced _do_persist can win _manifest_lock and merge a completed
    transcription before _on_task_complete runs. The completion side effects —
    clearing stale agent fields and starting the thinking-agent chain — must
    still fire (they drain _pending_chain_pids, not the handler's own merge)."""
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)
    worker = transcripts.TranscriptWorker()
    task = transcripts.create_transcript_task("P01", ["/v.mp4"])
    worker.enqueue(task)
    new_segments = [{"start": 0.0, "end": 1.0, "text": "new words"}]
    with worker._lock:
        t = worker._tasks[task["id"]]
        t["status"] = transcripts.TASK_STATUS_COMPLETED
        t["result"] = {"segments": new_segments}
    monkeypatch.setattr(transcripts_server, "_worker", worker)

    # Stale AI output from a previous transcription of the same participant.
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"start": 0.0, "end": 1.0, "text": "old words"}],
        "summary": "stale summary",
    }

    chained: list[str] = []
    monkeypatch.setattr(
        transcripts_server._orchestrator,
        "run_chain",
        lambda pid: chained.append(pid),
    )

    # The debounce timer fires first and wins the merge...
    with transcripts_server._manifest_lock:
        transcripts_server._do_persist()
    # ...then the worker's completion callback runs.
    transcripts_server._on_task_complete()

    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    assert [s["text"] for s in entry["segments"]] == ["new words"]
    assert "summary" not in entry  # stale output cleared
    assert chained == ["P01"]  # chain still kicked off


def test_participants_includes_video_version(tr_client, tmp_path):
    """video_version (mtime_ns) drives the frontend's media/<file>?v=… cache-bust."""
    video_file = tmp_path / "study_P09.mp4"
    video_file.write_bytes(b"\x00data")
    transcripts_server._participants = [
        {"id": "P09", "video_paths": [str(video_file)], "has_video": True},
        {
            "id": "P10",
            "video_paths": [str(tmp_path / "missing.mp4")],
            "has_video": False,
        },
    ]
    resp = tr_client.get("/transcripts/api/participants")
    assert resp.status_code == 200
    by_id = {p["id"]: p for p in resp.get_json()["participants"]}
    assert by_id["P09"]["video_version"] == video_file.stat().st_mtime_ns
    assert by_id["P10"]["video_version"] is None


def test_participants_video_version_combines_all_parts(tr_client, tmp_path):
    """Cache-bust ?v= must change when ANY part (not just the first) is replaced."""
    a = tmp_path / "study_P11-1.mp4"
    b = tmp_path / "study_P11-2.mp4"
    a.write_bytes(b"\x00a")
    b.write_bytes(b"\x00b")
    transcripts_server._participants = [
        {"id": "P11", "video_paths": [str(a), str(b)], "has_video": True},
    ]
    resp = tr_client.get("/transcripts/api/participants")
    p = resp.get_json()["participants"][0]
    assert p["video_version"] == a.stat().st_mtime_ns + b.stat().st_mtime_ns


def test_participants_undated_transcript_is_never_stale(tr_client, monkeypatch):
    """No ``transcribed_at`` means nothing to compare an artifact against."""
    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["study_P01.mp4"], "has_video": True},
    ]
    transcripts_server._manifest = {
        "source_transcripts": {
            "P01": {"segments": [{"start": 0.0, "end": 1.0, "text": "hi"}]},
        },
        "corrections": [],
        "marks": [],
    }
    artifacts = [
        {"participant": "P01", "transcript": "clip_P01.srt", "transcript_version": ""}
    ]
    monkeypatch.setattr(viewer, "load_manifest_artifacts", lambda: artifacts)

    resp = tr_client.get("/transcripts/api/participants")
    participant = resp.get_json()["participants"][0]
    assert participant["has_transcript"] is True
    assert participant["has_stale_artifacts"] is False


def test_participants_stale_artifact_detection(tr_client, monkeypatch):
    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["study_P01.mp4"], "has_video": True},
        {"id": "P02", "video_paths": ["study_P02.mp4"], "has_video": True},
    ]
    transcripts_server._manifest = {
        "source_transcripts": {
            "P01": {
                "segments": [{"start": 0.0, "end": 1.0, "text": "hi"}],
                "transcribed_at": "2026-05-22T12:00:00Z",
            },
            "P02": {
                "segments": [{"start": 0.0, "end": 1.0, "text": "yo"}],
                "transcribed_at": "2026-05-22T12:00:00Z",
            },
        },
        "corrections": [],
        "marks": [],
    }
    artifacts = [
        # P01's artifact was transcribed before the current source transcript.
        {
            "participant": "P01",
            "transcript": "clip_P01.srt",
            "transcript_version": "2026-05-22T09:00:00Z",
        },
        # P02's artifact is current.
        {
            "participant": "P02",
            "transcript": "clip_P02.srt",
            "transcript_version": "2026-05-22T12:00:00Z",
        },
    ]
    monkeypatch.setattr(viewer, "load_manifest_artifacts", lambda: artifacts)

    resp = tr_client.get("/transcripts/api/participants")
    assert resp.status_code == 200
    by_id = {p["id"]: p for p in resp.get_json()["participants"]}
    # The per-participant index must not let P01's stale artifact bleed into P02.
    assert by_id["P01"]["has_stale_artifacts"] is True
    assert by_id["P02"]["has_stale_artifacts"] is False


def test_warmup_skipped_when_prewarm_off(tr_client, monkeypatch):
    monkeypatch.setattr(config, "TRANSCRIBE_PREWARM", "off")
    resp = tr_client.post("/transcripts/api/transcribe/warmup", json={})
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data.get("skipped") is True
    assert data.get("reason") == "prewarm_disabled"


def test_model_status_shape(tr_client):
    resp = tr_client.get("/transcripts/api/transcribe/model-status")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert "loaded" in data
    assert "warming" in data
    assert "model" in data
    assert data["prewarm"] in ("off", "queue_open", "page_load")


def test_model_status_warming_during_on_demand_load(tr_client, monkeypatch):
    """A load triggered by a transcription task (not the warmup endpoint) must
    read as warming — 'not loaded, not warming' renders as 'failed to load'."""
    monkeypatch.setattr(transcripts, "_model_loading", True)
    data = tr_client.get("/transcripts/api/transcribe/model-status").get_json()
    assert data["warming"] is True


def test_warmup_already_loaded_in_debugging(tr_client, monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", True)
    monkeypatch.setattr(config, "TRANSCRIBE_PREWARM", "queue_open")
    resp = tr_client.post("/transcripts/api/transcribe/warmup", json={})
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data.get("already_loaded") is True


def test_warmup_confirms_before_downloading_uncached_model(tr_client, monkeypatch):
    """Prewarm must never download silently — skip with model_not_cached."""
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(config, "TRANSCRIBE_PREWARM", "queue_open")
    monkeypatch.setattr(config, "TRANSCRIBE_MODEL", "medium")
    monkeypatch.setattr(transcripts, "is_transcription_model_loaded", lambda: False)
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: False)

    resp = tr_client.post("/transcripts/api/transcribe/warmup", json={})
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["skipped"] is True
    assert data["reason"] == "model_not_cached"
    assert data["model"] == "medium"
    assert data["size_mb"] == 1500


def test_warmup_force_downloads_uncached_model(tr_client, monkeypatch):
    """With force=true, prewarm proceeds even when the model isn't cached."""
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(config, "TRANSCRIBE_PREWARM", "queue_open")
    monkeypatch.setattr(transcripts, "is_transcription_model_loaded", lambda: False)
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: False)
    monkeypatch.setattr(transcripts, "warmup_transcription_model", lambda: True)

    resp = tr_client.post("/transcripts/api/transcribe/warmup", json={"force": True})
    assert resp.status_code == 200
    assert resp.get_json().get("started") is True


def test_warmup_proceeds_when_model_cached(tr_client, monkeypatch):
    """A cached model warms without any download confirmation."""
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(config, "TRANSCRIBE_PREWARM", "queue_open")
    monkeypatch.setattr(transcripts, "is_transcription_model_loaded", lambda: False)
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)
    monkeypatch.setattr(transcripts, "warmup_transcription_model", lambda: True)

    resp = tr_client.post("/transcripts/api/transcribe/warmup", json={})
    assert resp.status_code == 200
    assert resp.get_json().get("started") is True


def test_transcribe_returns_adoptable_task_records(tr_client, monkeypatch):
    """The enqueue response is the client's only view of a new task until the
    next 3 s status poll, and it gates the *next* enqueue on it.
    A record missing created_at loses the newest-task-per-participant reducer to
    the participant's older completed task, so a re-transcribe would read as
    still-eligible and the pill would keep painting the stale done state."""

    class _StubWorker:
        def enqueue(self, task):
            pass

        def get_all_tasks(self, include_partials=True):
            return []

    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["/tmp/P01.mp4"], "has_video": True}
    ]
    transcripts_server._worker = cast("transcripts.TranscriptWorker", _StubWorker())
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)

    resp = tr_client.post(
        "/transcripts/api/transcribe", json={"participants": ["P01"], "force": True}
    )
    assert resp.status_code == 200
    task = resp.get_json()["tasks"][0]
    # Same keys the status route serves, so the client can concat the two lists.
    assert set(task) == {
        "id",
        "kind",
        "participant",
        "status",
        "phase",
        "progress",
        "download_progress",
        "error",
        "created_at",
        "completed_at",
        "start_seconds",
        "end_seconds",
        "holds_summary",
    }
    assert task["participant"] == "P01"
    assert task["status"] == transcripts.TASK_STATUS_QUEUED
    assert task["created_at"], "the reducer sorts on this; it must not be null"


def test_transcribe_in_flight_reads_running_and_blocks_duplicate(
    tr_client, monkeypatch
):
    """A queued run shows as running and a second click enqueues nothing."""
    monkeypatch.setattr(
        transcripts_server,
        "_participants",
        [{"id": "P01", "video_paths": ["/tmp/P01.mp4"], "has_video": True}],
    )
    monkeypatch.setattr(transcripts_server, "_refresh_participants", lambda: None)
    monkeypatch.setattr(
        transcripts_server, "_worker", transcripts.TranscriptWorker()
    )  # never started: tasks stay queued
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)

    first = tr_client.post(
        "/transcripts/api/transcribe", json={"participants": ["P01"]}
    )
    assert len(first.get_json()["tasks"]) == 1
    rows = tr_client.get("/transcripts/api/participants").get_json()["participants"]
    assert rows[0]["agents"]["transcription"] == "running"
    again = tr_client.post(
        "/transcripts/api/transcribe", json={"participants": ["P01"]}
    )
    assert again.get_json()["tasks"] == []


def test_concurrent_transcribe_posts_enqueue_once(tr_app, tr_client, monkeypatch):
    """Two simultaneous POSTs for one participant must not both enqueue."""
    monkeypatch.setattr(
        transcripts_server,
        "_participants",
        [{"id": "P01", "video_paths": ["/tmp/P01.mp4"], "has_video": True}],
    )
    monkeypatch.setattr(transcripts_server, "_refresh_participants", lambda: None)
    worker = transcripts.TranscriptWorker()  # never started: tasks stay queued
    monkeypatch.setattr(transcripts_server, "_worker", worker)
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)

    real_active = transcripts_server._active_tasks
    other = threading.Thread(
        target=lambda: tr_app.test_client().post(
            "/transcripts/api/transcribe", json={"participants": ["P01"]}
        )
    )

    def racing_active(kind, pid=None):
        out = real_active(kind, pid)
        if kind == "transcribe" and not other.is_alive() and other.ident is None:
            other.start()  # the second POST lands between check and enqueue
            other.join(0.2)
        return out

    monkeypatch.setattr(transcripts_server, "_active_tasks", racing_active)
    tr_client.post("/transcripts/api/transcribe", json={"participants": ["P01"]})
    other.join(5.0)
    assert len(worker.get_all_tasks(include_partials=False)) == 1


def test_transcribe_applies_per_participant_overrides(tr_client, monkeypatch):
    """POST /api/transcribe threads {model, language} overrides onto the task."""

    captured: list[dict] = []

    class _StubWorker:
        def enqueue(self, task):
            captured.append(task)

        def get_all_tasks(self, include_partials=True):
            return []

    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["/tmp/P01.mp4"], "has_video": True}
    ]
    transcripts_server._worker = cast("transcripts.TranscriptWorker", _StubWorker())
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={
            "participants": ["P01"],
            "force": True,
            "overrides": {"P01": {"model": "tiny", "language": "sv"}},
        },
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert len(captured) == 1
    assert captured[0]["model"] == "tiny"
    assert captured[0]["language"] == "sv"


def test_transcribe_without_overrides_defaults_to_none(tr_client, monkeypatch):
    """Missing overrides → task uses None (worker falls back to config defaults)."""

    captured: list[dict] = []

    class _StubWorker:
        def enqueue(self, task):
            captured.append(task)

        def get_all_tasks(self, include_partials=True):
            return []

    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["/tmp/P01.mp4"], "has_video": True}
    ]
    transcripts_server._worker = cast("transcripts.TranscriptWorker", _StubWorker())
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={"participants": ["P01"], "force": True},
    )
    assert resp.status_code == 200
    assert len(captured) == 1
    assert captured[0]["model"] is None
    assert captured[0]["language"] is None
    assert captured[0]["audio_index"] is None


def _stub_transcribe_worker(monkeypatch) -> list[dict]:
    """Point the transcribe route at a capture-only worker with a cached model."""
    captured: list[dict] = []

    class _StubWorker:
        def enqueue(self, task):
            captured.append(task)

        def get_all_tasks(self, include_partials=True):
            return []

    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["/tmp/P01.mp4"], "has_video": True}
    ]
    transcripts_server._worker = cast("transcripts.TranscriptWorker", _StubWorker())
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)
    return captured


@pytest.mark.parametrize("sent", [0, "0"])
def test_transcribe_keeps_audio_track_zero(tr_client, monkeypatch, sent):
    """Track 0 is a real selection, not "no override" — a falsy test loses it."""
    captured = _stub_transcribe_worker(monkeypatch)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={
            "participants": ["P01"],
            "force": True,
            "overrides": {"P01": {"audio_index": sent}},
        },
    )
    assert resp.status_code == 200
    assert len(captured) == 1
    assert captured[0]["audio_index"] == 0


def test_transcribe_applies_audio_track_override(tr_client, monkeypatch):
    captured = _stub_transcribe_worker(monkeypatch)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={
            "participants": ["P01"],
            "force": True,
            "overrides": {"P01": {"audio_index": 2}},
        },
    )
    assert resp.status_code == 200
    assert captured[0]["audio_index"] == 2


@pytest.mark.parametrize("bad", ["x", -1])
def test_transcribe_rejects_invalid_audio_track(tr_client, monkeypatch, bad):
    captured = _stub_transcribe_worker(monkeypatch)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={
            "participants": ["P01"],
            "force": True,
            "overrides": {"P01": {"audio_index": bad}},
        },
    )
    assert resp.get_json()["ok"] is False
    assert captured == []


def test_transcribe_applies_marker_window_override(tr_client, monkeypatch):
    """start_seconds/end_seconds overrides (in/out markers) reach the task."""
    captured = _stub_transcribe_worker(monkeypatch)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={
            "participants": ["P01"],
            "force": True,
            "overrides": {"P01": {"start_seconds": 12.5, "end_seconds": 90}},
        },
    )
    assert resp.status_code == 200
    assert captured[0]["start_seconds"] == 12.5
    assert captured[0]["end_seconds"] == 90.0
    # And the adoptable record carries the window for the progress band.
    task = resp.get_json()["tasks"][0]
    assert task["start_seconds"] == 12.5
    assert task["end_seconds"] == 90.0


def test_transcribe_marker_start_zero_is_kept(tr_client, monkeypatch):
    """0.0 is a real window start, not "no override" — a falsy test loses it."""
    captured = _stub_transcribe_worker(monkeypatch)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={
            "participants": ["P01"],
            "force": True,
            "overrides": {"P01": {"start_seconds": 0, "end_seconds": 30}},
        },
    )
    assert resp.status_code == 200
    assert captured[0]["start_seconds"] == 0.0
    assert captured[0]["end_seconds"] == 30.0


@pytest.mark.parametrize(
    "window",
    [
        {"start_seconds": "x"},
        {"start_seconds": -1},
        {"end_seconds": float("nan")},
        {"start_seconds": 30, "end_seconds": 30},
        {"start_seconds": 30, "end_seconds": 10},
    ],
)
def test_transcribe_rejects_invalid_marker_window(tr_client, monkeypatch, window):
    captured = _stub_transcribe_worker(monkeypatch)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={"participants": ["P01"], "force": True, "overrides": {"P01": window}},
    )
    assert resp.get_json()["ok"] is False
    assert captured == []


def test_transcribe_rejects_uncached_model(tr_client, monkeypatch):
    """An uncached Whisper model is gated: no enqueue, model_not_cached reason."""

    captured: list[dict] = []

    class _StubWorker:
        def enqueue(self, task):
            captured.append(task)

        def get_all_tasks(self, include_partials=True):
            return []

    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["/tmp/P01.mp4"], "has_video": True}
    ]
    transcripts_server._worker = cast("transcripts.TranscriptWorker", _StubWorker())
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: False)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={
            "participants": ["P01"],
            "force": True,
            "overrides": {"P01": {"model": "large-v3"}},
        },
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is False
    assert data["reason"] == "model_not_cached"
    assert [u["model"] for u in data["uncached"]] == ["large-v3"]
    assert captured == []  # nothing enqueued


def test_transcribe_allows_uncached_with_allow_download(tr_client, monkeypatch):
    """allow_download bypasses the cache gate and enqueues normally."""

    captured: list[dict] = []

    class _StubWorker:
        def enqueue(self, task):
            captured.append(task)

        def get_all_tasks(self, include_partials=True):
            return []

    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["/tmp/P01.mp4"], "has_video": True}
    ]
    transcripts_server._worker = cast("transcripts.TranscriptWorker", _StubWorker())
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: False)

    resp = tr_client.post(
        "/transcripts/api/transcribe",
        json={
            "participants": ["P01"],
            "force": True,
            "overrides": {"P01": {"model": "large-v3"}},
            "allow_download": True,
        },
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert len(captured) == 1
    assert captured[0]["model"] == "large-v3"


# ---- Thinking-agent stop endpoints ----


@pytest.fixture
def _agent_state_clean():
    """Clear the agent in-flight / cancel-event registries before and after.

    Also cancels any pending model-unload timers so a previous test does not
    fire an unload during the next test's setup.
    """

    def _reset() -> None:
        for key in transcripts_server._orchestrator._in_flight:
            transcripts_server._orchestrator._in_flight[key].clear()
        for key in transcripts_server._orchestrator._cancel_events:
            transcripts_server._orchestrator._cancel_events[key].clear()
        for key in transcripts_server._orchestrator._started_at:
            transcripts_server._orchestrator._started_at[key].clear()
        for key in transcripts_server._orchestrator._partial:
            transcripts_server._orchestrator._partial[key].clear()
        transcripts_server._orchestrator._asked.clear()
        for errors in transcripts_server._orchestrator._errors.values():
            errors.clear()
        with transcripts_server._pending_model_unloads_lock:
            for timer in transcripts_server._pending_model_unloads.values():
                timer.cancel()
            transcripts_server._pending_model_unloads.clear()

    _reset()
    yield
    _reset()


def test_summary_stop_sets_cancel_event(tr_client, _agent_state_clean):
    """POST /api/agent/summary/<pid>/stop must set the registered event and remove
    the participant from the in-flight set so the UI flips to idle."""
    pid = "P01"
    evt = threading.Event()
    transcripts_server._orchestrator._in_flight["summary"].add(pid)
    transcripts_server._orchestrator._cancel_events["summary"][pid] = evt

    resp = tr_client.post(f"/transcripts/api/agent/summary/{pid}/stop")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["running"] is False
    assert evt.is_set()
    assert pid not in transcripts_server._orchestrator._in_flight["summary"]


def test_citations_stop_sets_cancel_event(tr_client, _agent_state_clean):
    """POST /api/agent/citations/<pid>/stop must set the registered event and
    remove the participant from the in-flight set."""
    pid = "P01"
    evt = threading.Event()
    transcripts_server._orchestrator._in_flight["citations"].add(pid)
    transcripts_server._orchestrator._cancel_events["citations"][pid] = evt

    resp = tr_client.post(f"/transcripts/api/agent/citations/{pid}/stop")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["running"] is False
    assert evt.is_set()
    assert pid not in transcripts_server._orchestrator._in_flight["citations"]


def test_summary_stop_when_not_running_is_noop(tr_client, _agent_state_clean):
    """When nothing is in flight, /stop is a no-op returning running: False."""
    resp = tr_client.post("/transcripts/api/agent/summary/P01/stop")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["running"] is False
    assert "P01" not in transcripts_server._orchestrator._cancel_events["summary"]


def test_citations_stop_when_not_running_is_noop(tr_client, _agent_state_clean):
    """When nothing is in flight, /stop is a no-op returning running: False."""
    resp = tr_client.post("/transcripts/api/agent/citations/P01/stop")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["running"] is False
    assert "P01" not in transcripts_server._orchestrator._cancel_events["citations"]


def test_agents_read_corrected_segments(_agent_state_clean, monkeypatch):
    """Agents must see what the reader sees.

    apply_corrections is a read-time transform, so the stored segments stay
    raw forever. Nothing re-applies them on the agent path, which left every
    summary quoting text the UI had already fixed. Ids must survive too:
    friction moments key on them.
    """
    orch = transcripts_server._orchestrator
    pid = "P01"
    transcripts_server._manifest = {
        "source_transcripts": {
            pid: {
                "segments": [
                    {"id": "P01:0", "start": 0.0, "end": 1.0, "text": "teh frobnicator"}
                ]
            }
        },
        "corrections": [{"id": "c1", "from": "teh", "to": "the"}],
        "marks": [],
        "known_terms": [],
    }
    # Swapping _manifest wholesale is what _init_transcripts_state does, and the
    # corrected-segments memo is keyed on (participant, version), not segments.
    transcripts_server._bump_corrections_version()

    seen: dict = {}
    done = threading.Event()

    # Returns None so no summary is committed: a committed one advances the
    # chain into a real citations pass, which outlives the test and its
    # monkeypatches.
    def capture(snapshot, cancel_event, on_token=None):
        seen["segments"] = snapshot["segments"]
        done.set()

    summary_agent = thinking_agents.get_agent("summary")
    assert summary_agent is not None
    monkeypatch.setitem(summary_agent, "run", capture)

    orch.run_agent("summary", pid, force=True)
    assert done.wait(timeout=5), "summary agent never ran"

    assert seen["segments"][0]["text"] == "the frobnicator"
    assert seen["segments"][0]["id"] == "P01:0"
    # The manifest keeps the raw text so corrections survive re-transcription.
    raw = transcripts_server._manifest["source_transcripts"][pid]["segments"][0]
    assert raw["text"] == "teh frobnicator"


def test_a_kept_result_and_its_dependents_change_only_at_commit(
    _agent_state_clean, monkeypatch
):
    """An agent's regenerate keeps the old summary; the commit clears citations."""
    orch = transcripts_server._orchestrator
    entry = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "x"}],
        "summary": "old",
        "citations": [{"claim": "old"}],
    }
    transcripts_server._manifest = {
        "source_transcripts": {"P01": entry},
        "corrections": [],
        "marks": [],
        "known_terms": [],
    }
    transcripts_server._bump_corrections_version()
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    monkeypatch.setattr(orch, "run_chain", lambda *a, **k: None)
    release = threading.Event()

    def run(snapshot, cancel_event, on_token=None):
        release.wait(5)
        return "new"

    summary_agent = thinking_agents.get_agent("summary")
    assert summary_agent is not None
    monkeypatch.setitem(summary_agent, "run", run)
    orch.run_agent("summary", "P01", force=True)
    assert (entry["summary"], entry["citations"]) == ("old", [{"claim": "old"}])
    release.set()
    for _ in range(100):
        if not orch.is_generating("P01", "summary"):
            break
        time.sleep(0.05)
    assert entry["summary"] == "new"
    assert "citations" not in entry


def test_orchestrator_stop_then_restart_isolates_run_state(
    _agent_state_clean, monkeypatch
):
    """Stop-then-Regenerate must not let the old daemon's ``finally`` clobber
    the successor run's slot.

    Repro: monkeypatch the summary agent's ``run`` to block on a
    ``threading.Event``. Spawn run_agent, call stop, spawn run_agent again
    (which claims the slot with a fresh cancel_event), then unblock the first
    thread. The first daemon's ``finally`` must detect that the slot is no
    longer its own and skip cleanup, leaving the successor visible and
    cancellable.
    """
    orch = transcripts_server._orchestrator
    pid = "P01"

    transcripts_server._manifest = {
        "source_transcripts": {pid: {"segments": [{"id": "s0", "text": "x"}]}},
        "corrections": [],
        "marks": [],
    }

    summary_agent = thinking_agents.get_agent("summary")
    assert summary_agent is not None

    started_first = threading.Event()
    release_first = threading.Event()

    def blocking_run_first(snapshot, cancel_event, on_token=None):
        started_first.set()
        release_first.wait(timeout=5)

    monkeypatch.setitem(summary_agent, "run", blocking_run_first)

    # T0: spawn run #1 — claims the slot, blocks inside the agent's run.
    threads_before = set(orch._threads["summary"])
    orch.run_agent("summary", pid, force=True)
    assert started_first.wait(timeout=2), "run #1 never entered blocking_run_first"
    new_threads = set(orch._threads["summary"]) - threads_before
    assert len(new_threads) == 1, "expected exactly one new daemon thread for run #1"
    thread_first = next(iter(new_threads))

    # T1: stop run #1 — releases _in_flight, fires event_1, leaves event_1
    # in _cancel_events for the daemon's finally to find.
    assert orch.stop("summary", pid) is True
    assert not orch.is_generating(pid, "summary")

    # T2: spawn run #2 — claims the slot, overwrites _cancel_events[..][pid]
    # with a fresh event_2.
    started_second = threading.Event()
    release_second = threading.Event()

    def blocking_run_second(snapshot, cancel_event, on_token=None):
        started_second.set()
        release_second.wait(timeout=5)

    monkeypatch.setitem(summary_agent, "run", blocking_run_second)
    orch.run_agent("summary", pid, force=True)
    assert started_second.wait(timeout=2), "run #2 never entered blocking_run_second"
    assert orch.is_generating(pid, "summary"), "run #2 did not claim the slot"

    # T3: unblock run #1 — its finally must NOT clobber run #2's slot. Without
    # the identity gate, the next two assertions would fail (run #2 would
    # become invisible and uncancellable).
    release_first.set()
    # Wait for thread #1 specifically to exit so its finally has definitely
    # fired (both daemons share the same thread name, so we must join by ref).
    thread_first.join(timeout=2.0)
    assert not thread_first.is_alive(), "run #1 daemon thread never exited"

    assert orch.is_generating(pid, "summary"), (
        "run #2 lost its slot to run #1's stale finally cleanup"
    )
    assert orch.stop("summary", pid) is True, (
        "run #2 became uncancellable after run #1's finally fired"
    )

    # Let the second daemon drain so it does not outlive the test.
    release_second.set()


def test_summary_partial_streams_via_sink_and_clears(
    tr_client, _agent_state_clean, monkeypatch
):
    """The orchestrator feeds a per-run token sink into the agent; the streamed
    text is exposed by partial_text() and the GET /api/agent/summary poll while the
    run is in flight, then cleared once the run finishes."""
    orch = transcripts_server._orchestrator
    pid = "P01"

    transcripts_server._manifest = {
        "source_transcripts": {pid: {"segments": [{"id": "s0", "text": "x"}]}},
        "corrections": [],
        "marks": [],
    }

    summary_agent = thinking_agents.get_agent("summary")
    assert summary_agent is not None

    streamed = threading.Event()
    release = threading.Event()

    def streaming_run(snapshot, cancel_event, on_token=None):
        assert on_token is not None, "orchestrator must supply a token sink"
        on_token("Hello")
        on_token(" world")
        streamed.set()
        release.wait(timeout=5)

    monkeypatch.setitem(summary_agent, "run", streaming_run)

    orch.run_agent("summary", pid, force=True)
    try:
        assert streamed.wait(timeout=2), "agent never streamed its tokens"
        assert orch.partial_text(pid, "summary") == "Hello world"

        # The GET poll surfaces the same partial while generating.
        resp = tr_client.get(f"/transcripts/api/agent/summary/{pid}")
        data = resp.get_json()
        assert data["generating"] is True
        assert data["partial"] == "Hello world"
    finally:
        release.set()

    _join_orchestrator_threads(orch)
    # Slot released → buffer cleared, poll no longer reports it.
    assert orch.partial_text(pid, "summary") == ""


def test_failed_agent_run_reports_its_reason(tr_client, monkeypatch):
    """A failed AI run must reach the page, not just the terminal.

    The run stores nothing, so the route 404s; without the reason riding along
    the user sees an empty panel and no hint that the model failed to load. It
    also rides on the participants payload, which is the only poll watching a
    participant whose run was started from the pill menu.
    """
    orch = transcripts_server._orchestrator
    pid = "P01"
    transcripts_server._manifest = {
        "source_transcripts": {pid: {"segments": [{"id": "s0", "text": "x"}]}},
        "corrections": [],
        "marks": [],
    }
    summary_agent = thinking_agents.get_agent("summary")
    assert summary_agent is not None

    def failing_run(snapshot, cancel_event, on_token=None):
        import llm_client

        llm_client._fail("AI generate failed: model name=tiny failed to load")

    monkeypatch.setitem(summary_agent, "run", failing_run)

    orch.run_agent("summary", pid, force=True)
    _join_orchestrator_threads(orch)

    resp = tr_client.get(f"/transcripts/api/agent/summary/{pid}")
    assert resp.status_code == 404
    assert "failed to load" in resp.get_json()["error"]
    # Peeked, not popped: a reload must still explain the empty panel. The
    # frontend dedupes; only the next run clears it.
    assert (
        "failed to load"
        in (tr_client.get(f"/transcripts/api/agent/summary/{pid}").get_json()["error"])
    )
    assert orch.error_for(pid, "summary") != ""


def test_participants_payload_carries_agent_failures(tr_client, monkeypatch):
    """The pill poll is the only surface watching every participant."""
    orch = transcripts_server._orchestrator
    pid = "P01"
    transcripts_server._manifest = {
        "source_transcripts": {pid: {"segments": [{"id": "s0", "text": "x"}]}},
        "corrections": [],
        "marks": [],
    }
    summary_agent = thinking_agents.get_agent("summary")
    assert summary_agent is not None

    def failing_run(snapshot, cancel_event, on_token=None):
        import llm_client

        llm_client._fail("AI generate failed: model name=tiny failed to load")

    monkeypatch.setitem(summary_agent, "run", failing_run)
    orch.run_agent("summary", pid, force=True)
    _join_orchestrator_threads(orch)

    body = tr_client.get("/transcripts/api/participants").get_json()
    entry = next(p for p in body["participants"] if p["id"] == pid)
    assert "failed to load" in entry["agent_errors"]["summary"]

    # A fresh run clears it, so an identical second failure toasts again.
    def slow_run(snapshot, cancel_event, on_token=None):
        return "ok"

    monkeypatch.setitem(summary_agent, "run", slow_run)
    orch.run_agent("summary", pid, force=True)
    _join_orchestrator_threads(orch)
    assert orch.error_for(pid, "summary") == ""


def test_summary_stream_emits_partial_then_done(
    tr_client, _agent_state_clean, monkeypatch
):
    """GET /api/agent/summary/<pid>/stream yields the accumulated partial text, then a
    done event once the run is no longer generating."""
    # Grace window only applies to the not-yet-started race; zero it so a
    # not-generating stream with buffered text returns immediately.
    monkeypatch.setattr(transcripts_server, "_SUMMARY_STREAM_START_GRACE", 0)
    pid = "P01"
    orch = transcripts_server._orchestrator
    # Buffer holds text but the run is not in flight → the generator emits the
    # partial once, sees not-generating, and finishes with done.
    with orch._partial_lock:
        orch._partial["summary"][pid] = ["Hello", " world"]

    resp = tr_client.get(f"/transcripts/api/agent/summary/{pid}/stream")
    assert resp.status_code == 200
    assert resp.mimetype == "text/event-stream"
    body = resp.get_data(as_text=True)
    assert '"partial": "Hello world"' in body
    assert '"done": true' in body


def test_summary_stream_done_when_idle(tr_client, _agent_state_clean, monkeypatch):
    """A stream opened when nothing is generating (empty buffer) ends with done
    after the start grace, without emitting a partial."""
    monkeypatch.setattr(transcripts_server, "_SUMMARY_STREAM_START_GRACE", 0)
    resp = tr_client.get("/transcripts/api/agent/summary/P01/stream")
    assert resp.status_code == 200
    body = resp.get_data(as_text=True)
    assert '"done": true' in body
    assert '"partial"' not in body


def test_summary_stop_clears_partial(tr_client, _agent_state_clean):
    """Stopping an in-flight summary run drops its partial buffer."""
    pid = "P01"
    orch = transcripts_server._orchestrator
    orch._in_flight["summary"].add(pid)
    orch._cancel_events["summary"][pid] = threading.Event()
    with orch._partial_lock:
        orch._partial["summary"][pid] = ["partial text"]

    assert orch.stop("summary", pid) is True
    assert orch.partial_text(pid, "summary") == ""


# ---- Model unload scheduling ----


def test_summary_stop_schedules_model_unload(
    tr_client, _agent_state_clean, monkeypatch
):
    """A successful summary /stop must schedule an unload timer for the
    summary model. We force a long delay so the timer is observable."""
    monkeypatch.setattr(config, "LLM_UNLOAD_DELAY_SECONDS", 30.0)
    pid = "P01"
    evt = threading.Event()
    transcripts_server._orchestrator._in_flight["summary"].add(pid)
    transcripts_server._orchestrator._cancel_events["summary"][pid] = evt

    tr_client.post(f"/transcripts/api/agent/summary/{pid}/stop")

    model = config.LLM_SUMMARY_MODEL
    assert model in transcripts_server._pending_model_unloads


def test_citations_stop_schedules_model_unload(
    tr_client, _agent_state_clean, monkeypatch
):
    """A successful citations /stop must schedule an unload timer."""
    monkeypatch.setattr(config, "LLM_UNLOAD_DELAY_SECONDS", 30.0)
    pid = "P01"
    evt = threading.Event()
    transcripts_server._orchestrator._in_flight["citations"].add(pid)
    transcripts_server._orchestrator._cancel_events["citations"][pid] = evt

    tr_client.post(f"/transcripts/api/agent/citations/{pid}/stop")

    model = config.LLM_SUMMARY_MODEL
    assert model in transcripts_server._pending_model_unloads


def test_starting_a_run_cancels_pending_unload(_agent_state_clean, monkeypatch):
    """When a new agent run starts, any pending unload for the same model is
    cancelled so we don't churn on rapid stop→run cycles."""
    monkeypatch.setattr(config, "LLM_UNLOAD_DELAY_SECONDS", 30.0)
    model = config.LLM_SUMMARY_MODEL
    transcripts_server._schedule_model_unload(model)
    assert model in transcripts_server._pending_model_unloads

    transcripts_server._cancel_pending_unload(model)
    assert model not in transcripts_server._pending_model_unloads


def test_unload_fires_after_delay(_agent_state_clean, monkeypatch):
    """With a tiny delay, the scheduled unload should actually fire and call
    llm_client.unload_model with the right model."""
    monkeypatch.setattr(config, "LLM_UNLOAD_DELAY_SECONDS", 0.05)
    calls: list[str] = []
    monkeypatch.setattr(
        transcripts_server.llm_client,
        "unload_model",
        lambda m: calls.append(m) or True,
    )

    transcripts_server._schedule_model_unload("test-model")

    import time

    # Poll rather than sleep: a busy runner can start the timer thread late.
    deadline = time.monotonic() + 5.0
    while not calls and time.monotonic() < deadline:
        time.sleep(0.01)
    assert calls == ["test-model"]


def test_unload_waits_for_model_in_use(_agent_state_clean, monkeypatch):
    """A Stop defers the unload while another run uses the model, then unloads."""
    monkeypatch.setattr(config, "LLM_UNLOAD_DELAY_SECONDS", 0.01)
    busy = {"test-model"}
    checks: list[None] = []

    def busy_models() -> set[str]:
        checks.append(None)
        return set(busy)

    monkeypatch.setattr(transcripts_server._orchestrator, "busy_models", busy_models)
    calls: list[str] = []
    monkeypatch.setattr(
        transcripts_server.llm_client,
        "unload_model",
        lambda m: calls.append(m) or True,
    )

    def wait_until(done) -> None:
        deadline = time.monotonic() + 5.0
        while not done():
            assert time.monotonic() < deadline
            time.sleep(0.001)

    transcripts_server._schedule_model_unload("test-model")
    wait_until(lambda: len(checks) >= 4)  # several retries while busy
    assert calls == []
    assert "test-model" in transcripts_server._pending_model_unloads
    busy.clear()  # the other run ends
    wait_until(lambda: calls)
    assert calls == ["test-model"]
    assert "test-model" not in transcripts_server._pending_model_unloads


# ---- Unload against runs the orchestrator does not track ----


class _Request:
    """A model request that stays open until ``release`` is set."""

    def __init__(self, monkeypatch) -> None:
        self.open = threading.Event()
        self.release = threading.Event()
        self.unloads: list[bool] = []  # was a request open when the unload went out?
        client = transcripts_server.llm_client
        monkeypatch.setattr(client, "context_tokens", lambda model: 8192)
        monkeypatch.setattr(client, "_materialize_external", lambda model: False)
        monkeypatch.setattr(client, "_ensure_registered", lambda model: None)
        monkeypatch.setattr(client, "_generate_attempt", self._answer)
        monkeypatch.setattr(client, "unload_model", self._unload)

    def _answer(self, *_args, **_kwargs) -> str:
        self.open.set()
        self.release.wait(5.0)
        self.open.clear()
        return "A summary.\n- A point."

    def _unload(self, _model: str) -> bool:
        self.unloads.append(self.open.is_set())
        return True

    def start(self) -> threading.Thread:
        """Summarize the way a Workflows node does, on its own thread."""
        thread = threading.Thread(
            target=thinking_agents.summarize_transcript,
            args=([{"start": 0.0, "end": 9.0, "text": "A long enough line. " * 5}],),
            daemon=True,
        )
        thread.start()
        return thread


def test_unload_misses_a_run_that_just_started(_agent_state_clean, monkeypatch):
    """A run that starts between the busy check and the unload keeps its model."""
    monkeypatch.setattr(config, "LLM_UNLOAD_DELAY_SECONDS", 0.01)
    request = _Request(monkeypatch)
    threads: list[threading.Thread] = []
    checked = threading.Event()

    def idle_then_run(_model: str) -> bool:
        if not threads:
            threads.append(request.start())
            assert request.open.wait(5.0)
        checked.set()
        return False  # what the check saw before the run started

    monkeypatch.setattr(transcripts_server, "_model_busy", idle_then_run)
    try:
        transcripts_server._schedule_model_unload(config.LLM_SUMMARY_MODEL)
        assert checked.wait(5.0)
        for timer in threading.enumerate():
            if isinstance(timer, threading.Timer):
                timer.join(0.5)
        assert True not in request.unloads
    finally:
        request.release.set()
        threads[0].join(5.0)


def test_workflows_run_keeps_its_model(_agent_state_clean, tr_client, monkeypatch):
    """The node's request blocks an unload until it is answered."""
    monkeypatch.setattr(config, "LLM_UNLOAD_DELAY_SECONDS", 0.01)
    request = _Request(monkeypatch)
    thread = request.start()
    try:
        assert request.open.wait(5.0)
        transcripts_server._schedule_model_unload(config.LLM_SUMMARY_MODEL)
        assert request.unloads == []
        assert transcripts_server._models_in_use("ai")
        name = transcripts_server.llm_client.model_name(config.LLM_SUMMARY_MODEL)
        directory = transcripts_server.llm_client.models_dir()
        directory.mkdir(parents=True, exist_ok=True)
        (directory / f"{name}.gguf").write_bytes(b"GGUF")
        resp = tr_client.delete(f"/transcripts/api/models/llm/{name}")
        assert "in use" in resp.get_json()["error"]
    finally:
        request.release.set()
        thread.join(5.0)
    deadline = time.monotonic() + 5.0
    while not request.unloads:
        assert time.monotonic() < deadline
        time.sleep(0.01)
    assert request.unloads == [False]


def test_investigation_keeps_its_model(_agent_state_clean, tmp_path, monkeypatch):
    """A Stop elsewhere waits for the live question, also between its requests."""
    import agent_loop

    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(config, "LLM_UNLOAD_DELAY_SECONDS", 0.01)
    request = _Request(monkeypatch)
    release = threading.Event()
    checks: list[bool] = []
    real_busy = transcripts_server._model_busy

    def busy(model: str) -> bool:
        checks.append(real_busy(model))
        return checks[-1]

    monkeypatch.setattr(transcripts_server, "_model_busy", busy)

    def investigate(*_args) -> dict[str, Any]:
        release.wait(5.0)
        return {"status": "done", "answer": "", "evidence": [], "error": ""}

    monkeypatch.setattr(agent_loop, "run_investigation", investigate)
    assert agent_loop.start_investigation("Why?", {}, lambda *_a: None)
    try:
        transcripts_server._schedule_model_unload(agent_loop.investigate_model())
        deadline = time.monotonic() + 5.0
        while len(checks) < 3:  # several retries
            assert time.monotonic() < deadline
            time.sleep(0.001)
        assert request.unloads == []
    finally:
        release.set()
        for thread in threading.enumerate():
            if thread.name == "investigation":
                thread.join(5.0)


# ---- Embed subtitle endpoints ----


def _seed_transcript(pid: str, video_path: str) -> None:
    """Insert a minimal transcript entry + participant for *pid*."""
    transcripts_server._manifest["source_transcripts"][pid] = {
        "segments": [{"id": "s1", "start": 0.0, "end": 1.0, "text": "hi"}],
        "language": "en",
        "model": "tiny",
        "source_file": video_path,
        "transcribed_at": "2026-01-01T00:00:00Z",
    }


def _ndjson(resp) -> list[dict]:
    """Parse a streamed NDJSON response body into its lines."""
    return [json.loads(line) for line in resp.data.decode().strip().split("\n")]


def _writing_mux(captured: dict):
    """A mux_subtitles stub that records its args and touches the output file."""

    def fake_mux(input_video, srt_path, output_video, **kwargs):
        captured.setdefault("calls", []).append(
            (input_video, srt_path, output_video, kwargs)
        )
        # Touch the output so files.get_unique_filename treats a second run as
        # needing a -1 suffix.
        Path(output_video).write_bytes(b"\x00")
        return True

    return fake_mux


def test_embed_subtitles_happy_path(tr_client, tmp_path, monkeypatch):
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    _seed_transcript("P01", str(video_path))
    monkeypatch.setattr(
        transcripts_server.utils, "get_effective_output_dir", lambda: tmp_path
    )

    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video, "mux_subtitles", _writing_mux(captured)
    )

    resp = tr_client.post(
        "/transcripts/api/embed-subtitles", json={"participants": ["P01"]}
    )
    assert resp.status_code == 200
    assert resp.mimetype == "application/x-ndjson"
    header, result, done = _ndjson(resp)
    assert done == {"done": True}
    assert header["total"] == 1
    assert header["output_dir"] == str(tmp_path)
    assert header["token"]  # echoed by the Stop button to scope the cancel
    assert result["index"] == 0
    assert result["participant"] == "P01"
    assert result["ok"] is True
    assert result["output_filename"] == "study_P01-subtitled.mp4"
    assert (tmp_path / "study_P01-subtitled.mp4").is_file()
    # mux helper received correct args
    assert captured["calls"][0][0] == str(video_path)
    assert captured["calls"][0][3]["track_language"] == "en"
    # Default disposition is on unless the request opts out.
    assert captured["calls"][0][3]["set_default"] is True


def test_embed_subtitles_forwards_default_track_false(tr_client, tmp_path, monkeypatch):
    """Unticking 'Set as default track' reaches mux_subtitles as set_default=False."""
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    _seed_transcript("P01", str(video_path))
    monkeypatch.setattr(
        transcripts_server.utils, "get_effective_output_dir", lambda: tmp_path
    )

    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video, "mux_subtitles", _writing_mux(captured)
    )

    resp = tr_client.post(
        "/transcripts/api/embed-subtitles",
        json={"participants": ["P01"], "default_track": False},
    )
    assert resp.status_code == 200
    _ndjson(resp)
    assert captured["calls"][0][3]["set_default"] is False


def test_embed_subtitles_400_without_participants(tr_client):
    resp = tr_client.post("/transcripts/api/embed-subtitles", json={"participants": []})
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False


def test_embed_subtitles_streams_failure_for_missing_transcript(
    tr_client, tmp_path, monkeypatch
):
    """A participant with no transcript is an ok=false line, not a failed request.

    One unusable id must not sink the rest of a whole-study batch.
    """
    v1 = tmp_path / "study_P01.mp4"
    v2 = tmp_path / "study_P02.mp4"
    v1.write_bytes(b"\x00")
    v2.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(v1)], "has_video": True},
        {"id": "P02", "video_paths": [str(v2)], "has_video": True},
    ]
    _seed_transcript("P01", str(v1))  # P02 deliberately left untranscribed
    monkeypatch.setattr(
        transcripts_server.utils, "get_effective_output_dir", lambda: tmp_path
    )
    monkeypatch.setattr(transcripts_server.video, "mux_subtitles", _writing_mux({}))

    resp = tr_client.post(
        "/transcripts/api/embed-subtitles", json={"participants": ["P01", "P02"]}
    )
    assert resp.status_code == 200
    lines = _ndjson(resp)
    assert lines[0]["total"] == 2
    assert [ln["participant"] for ln in lines[1:-1]] == ["P01", "P02"]
    assert lines[1]["ok"] is True
    assert lines[2]["ok"] is False
    assert lines[2]["error"] == "No transcript for participant"


def test_embed_subtitles_streams_failure_when_ffmpeg_fails(
    tr_client, tmp_path, monkeypatch
):
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    _seed_transcript("P01", str(video_path))
    monkeypatch.setattr(
        transcripts_server.utils, "get_effective_output_dir", lambda: tmp_path
    )
    monkeypatch.setattr(
        transcripts_server.video, "mux_subtitles", lambda *a, **kw: False
    )

    resp = tr_client.post(
        "/transcripts/api/embed-subtitles", json={"participants": ["P01"]}
    )
    assert resp.status_code == 200
    _, result, done = _ndjson(resp)
    assert done == {"done": True}
    assert result["ok"] is False
    assert result["error"] == "ffmpeg failed to mux subtitles"
    # get_unique_filename reserves by creating an empty file; a failed mux that
    # does not release it leaves a 0-byte artifact looking like a real export.
    assert not list(tmp_path.glob("*-subtitled.mp4"))


def test_embed_subtitles_truncated_stream_has_no_done_sentinel(
    tr_client, tmp_path, monkeypatch
):
    """A generator that dies mid-run just truncates the body, which the client's
    NDJSON reader cannot distinguish from a clean end — so the terminal
    sentinel's absence is what marks the run as incomplete."""
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    _seed_transcript("P01", str(video_path))
    monkeypatch.setattr(
        transcripts_server.utils, "get_effective_output_dir", lambda: tmp_path
    )

    def _explode(*_a, **_kw):
        raise RuntimeError("mux blew up")

    monkeypatch.setattr(transcripts_server, "_embed_subtitle_for_participant", _explode)

    resp = tr_client.post(
        "/transcripts/api/embed-subtitles", json={"participants": ["P01"]}
    )
    with pytest.raises(RuntimeError, match="mux blew up"):
        resp.get_data()
    # The slot must still be free — the generator's finally runs on teardown.
    assert transcripts_server._embed_slot.busy is False


def test_embed_subtitles_cancel_stops_before_the_next_file(
    tr_client, tmp_path, monkeypatch
):
    """A cancel mid-run skips the remaining participants and ends with the flag."""
    v1 = tmp_path / "study_P01.mp4"
    v2 = tmp_path / "study_P02.mp4"
    v1.write_bytes(b"\x00")
    v2.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(v1)], "has_video": True},
        {"id": "P02", "video_paths": [str(v2)], "has_video": True},
    ]
    _seed_transcript("P01", str(v1))
    _seed_transcript("P02", str(v2))
    monkeypatch.setattr(
        transcripts_server.utils, "get_effective_output_dir", lambda: tmp_path
    )

    def cancelling_mux(input_video, srt_path, output_video, **kwargs):
        Path(output_video).write_bytes(b"\x00")
        # Stand in for the user hitting Stop while the first file is muxing.
        transcripts_server._embed_slot.cancel_event.set()
        return True

    monkeypatch.setattr(transcripts_server.video, "mux_subtitles", cancelling_mux)

    resp = tr_client.post(
        "/transcripts/api/embed-subtitles", json={"participants": ["P01", "P02"]}
    )
    lines = _ndjson(resp)
    assert lines[0]["total"] == 2
    assert lines[1]["participant"] == "P01"
    assert lines[-2] == {"cancelled": True}
    assert lines[-1] == {"done": True}
    assert not any(ln.get("participant") == "P02" for ln in lines)
    # The slot is released even on the cancel path, so the next run can claim it.
    assert transcripts_server._embed_slot.busy is False


def test_embed_subtitles_409_while_a_run_holds_the_slot(tr_client, monkeypatch):
    """A second tab gets 409 rather than sharing the first run's cancel event."""
    monkeypatch.setattr(transcripts_server._embed_slot, "busy", True)
    resp = tr_client.post(
        "/transcripts/api/embed-subtitles", json={"participants": ["P01"]}
    )
    assert resp.status_code == 409
    assert resp.get_json()["ok"] is False


def test_embed_slot_is_freed_when_the_stream_is_never_consumed(tr_client, monkeypatch):
    """Closing a generator that was never *started* runs no body at all — not
    its finally — so a response discarded before the first read would have left
    the slot held and every later embed answering 409 until restart."""
    monkeypatch.setattr(transcripts_server._embed_slot, "busy", False)
    monkeypatch.setattr(transcripts_server._embed_slot, "owner", None)

    resp = tr_client.post(
        "/transcripts/api/embed-subtitles", json={"participants": ["P01"]}
    )
    assert resp.status_code == 200
    # Tear the response down without ever pulling a line from the body.
    resp.close()

    assert transcripts_server._embed_slot.busy is False
    assert transcripts_server._embed_slot.owner is None


def test_embed_slot_release_is_scoped_to_its_own_run(monkeypatch):
    """The release is attempted twice per run (the generator's finally and the
    response's call_on_close). An ungated release would let the late one clear
    a successor's claim — the 863edf8f pattern."""
    monkeypatch.setattr(transcripts_server._embed_slot, "busy", False)
    monkeypatch.setattr(transcripts_server._embed_slot, "owner", None)

    first = transcripts_server._embed_slot.claim()
    assert first is not None
    transcripts_server._embed_slot.release(first)

    second = transcripts_server._embed_slot.claim()
    assert second is not None and second != first

    # The first run's straggler release must not free the second run's slot.
    transcripts_server._embed_slot.release(first)
    assert transcripts_server._embed_slot.busy is True
    assert transcripts_server._embed_slot.claim() is None

    transcripts_server._embed_slot.release(second)
    assert transcripts_server._embed_slot.busy is False


def test_embed_subtitles_cancel_route_is_token_scoped(tr_client):
    """Cancel only takes effect with the in-flight run's token: a late cancel
    POST from a stopped run must not cancel its successor."""
    token = transcripts_server._embed_slot.claim()
    assert token is not None
    try:
        # Wrong (stale) token: ignored.
        resp = tr_client.post(
            "/transcripts/api/embed-subtitles/cancel", json={"token": "stale"}
        )
        assert resp.status_code == 200
        assert not transcripts_server._embed_slot.cancel_event.is_set()
        # Matching token: cancels.
        resp = tr_client.post(
            "/transcripts/api/embed-subtitles/cancel", json={"token": token}
        )
        assert resp.status_code == 200
        assert transcripts_server._embed_slot.cancel_event.is_set()
    finally:
        transcripts_server._embed_slot.cancel_event.clear()
        transcripts_server._embed_slot.release()


# ---- Normalize audio ----


def _audio_props(track_count: int) -> dict:
    """A probe_video_properties stub with *track_count* generic audio tracks."""
    return {
        "audio_track_count": track_count,
        "audio_tracks": [
            {"index": i, "codec": "aac", "channels": 2, "label": f"Track {i + 1}"}
            for i in range(track_count)
        ],
    }


def _capturing_normalize(captured: dict, results=None):
    """A normalize_audio_inplace stub recording (path, indices) per call.

    *results* maps a path's basename to a (ok, message) tuple; unlisted paths
    succeed.
    """
    captured["calls"] = []

    def stub(path, indices, **_kwargs):
        captured["calls"].append((path, indices))
        outcome = (results or {}).get(Path(path).name)
        return outcome if outcome else (True, "Audio normalized.")

    return stub


def test_normalize_audio_happy_path_auto_track(tr_client, tmp_path, monkeypatch):
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(2)
    )
    monkeypatch.setattr(
        transcripts_server.video, "pick_speech_audio_track", lambda _tracks: 1
    )
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio", json={"participants": ["P01"]}
    )
    assert resp.status_code == 200
    assert resp.mimetype == "application/x-ndjson"
    header, result, done = _ndjson(resp)
    assert header["total"] == 1
    assert header["token"]  # echoed by the Stop button to scope the cancel
    assert done == {"done": True}
    assert result["index"] == 0
    assert result["participant"] == "P01"
    assert result["ok"] is True
    assert result["parts"] == 1
    # The default "auto" spec resolves through the speech-track heuristic.
    assert captured["calls"] == [(str(video_path), [1])]


def test_normalize_audio_all_tracks(tr_client, tmp_path, monkeypatch):
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(3)
    )
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio",
        json={"participants": ["P01"], "tracks": "all"},
    )
    assert resp.status_code == 200
    _ndjson(resp)
    assert captured["calls"] == [(str(video_path), [0, 1, 2])]


def test_normalize_audio_explicit_list_is_intersected_per_file(
    tr_client, tmp_path, monkeypatch
):
    """Out-of-range indices are dropped, not fatal: on a multi-part participant
    part 2 may legitimately have fewer tracks than the part the dialog probed."""
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(2)
    )
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio",
        json={"participants": ["P01"], "tracks": [0, 5]},
    )
    assert resp.status_code == 200
    _ndjson(resp)
    assert captured["calls"] == [(str(video_path), [0])]


def test_normalize_audio_explicit_list_with_no_match_is_a_failure_line(
    tr_client, tmp_path, monkeypatch
):
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(2)
    )
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio",
        json={"participants": ["P01"], "tracks": [5]},
    )
    assert resp.status_code == 200
    _, result, done = _ndjson(resp)
    assert done == {"done": True}
    assert result["ok"] is False
    assert "None of the selected tracks" in result["error"]
    assert captured["calls"] == []


def test_normalize_audio_single_track_file_overrides_the_spec(
    tr_client, tmp_path, monkeypatch
):
    """A single-track file always normalizes track 0 — there is nothing to
    choose, so even an explicit index list must not fail it."""
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(1)
    )
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio",
        json={"participants": ["P01"], "tracks": [1]},
    )
    assert resp.status_code == 200
    _, result, _done = _ndjson(resp)
    assert result["ok"] is True
    assert captured["calls"] == [(str(video_path), [0])]


def test_normalize_audio_multi_part_normalizes_every_part(
    tr_client, tmp_path, monkeypatch
):
    """Unlike subtitle muxing, parts are independent files — each is rewritten,
    and the participant still gets exactly one aggregate NDJSON line."""
    p1 = tmp_path / "study_P01.mp4"
    p2 = tmp_path / "study_P01 2.mp4"
    p1.write_bytes(b"\x00")
    p2.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(p1), str(p2)], "has_video": True}
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(1)
    )
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio", json={"participants": ["P01"]}
    )
    assert resp.status_code == 200
    lines = _ndjson(resp)
    assert [c[0] for c in captured["calls"]] == [str(p1), str(p2)]
    results = [ln for ln in lines if "participant" in ln]
    assert len(results) == 1
    assert results[0]["ok"] is True
    assert results[0]["parts"] == 2


def test_normalize_audio_partial_part_failure_names_the_part(
    tr_client, tmp_path, monkeypatch
):
    p1 = tmp_path / "study_P01.mp4"
    p2 = tmp_path / "study_P01 2.mp4"
    p1.write_bytes(b"\x00")
    p2.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(p1), str(p2)], "has_video": True}
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(1)
    )
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured, results={p2.name: (False, "ffmpeg failed")}),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio", json={"participants": ["P01"]}
    )
    assert resp.status_code == 200
    _, result, _done = _ndjson(resp)
    # Both parts were attempted; the aggregate line names only the failed one.
    assert len(captured["calls"]) == 2
    assert result["ok"] is False
    assert p2.name in result["error"]
    assert p1.name not in result["error"]
    # Part 1 was swapped on disk despite the participant-level failure — the
    # client's post-run reload keys on this count, not on ok.
    assert result["parts_done"] == 1


def test_normalize_audio_retry_skips_parts_with_kept_originals(
    tr_client, tmp_path, monkeypatch
):
    """A retry of a half-finished multi-part participant must finish the
    remaining parts, not collect a 'still kept' refusal for the ones that
    already succeeded (which would read as a failure forever)."""
    p1 = tmp_path / "study_P01.mp4"
    p2 = tmp_path / "study_P01 2.mp4"
    p1.write_bytes(b"\x00")
    p2.write_bytes(b"\x00")
    # Part 1 already rewritten by the failed run: its backup slot is occupied.
    Path(str(p1) + ".orig").write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(p1), str(p2)], "has_video": True}
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(1)
    )
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio", json={"participants": ["P01"]}
    )
    assert resp.status_code == 200
    _, result, _done = _ndjson(resp)
    assert [c[0] for c in captured["calls"]] == [str(p2)]
    assert result["ok"] is True
    assert result["parts_done"] == 1
    assert "already-rewritten" in result["message"]


def test_normalize_audio_fully_kept_participant_is_a_clean_noop(
    tr_client, tmp_path, monkeypatch
):
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    Path(str(video_path) + ".orig").write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio", json={"participants": ["P01"]}
    )
    assert resp.status_code == 200
    _, result, _done = _ndjson(resp)
    assert captured["calls"] == []
    assert result["ok"] is True
    assert result["parts_done"] == 0
    assert "Already rewritten" in result["message"]


def test_normalize_audio_400_without_participants(tr_client):
    resp = tr_client.post("/transcripts/api/normalize-audio", json={"participants": []})
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False


@pytest.mark.parametrize("bad_tracks", ["bogus", [1.5], [True], [], {"a": 1}])
def test_normalize_audio_400_on_malformed_tracks(tr_client, bad_tracks):
    resp = tr_client.post(
        "/transcripts/api/normalize-audio",
        json={"participants": ["P01"], "tracks": bad_tracks},
    )
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False


def test_normalize_audio_missing_video_is_a_failure_line(
    tr_client, tmp_path, monkeypatch
):
    """An unknown participant is an ok=false line, not a failed request — one
    bad id must not sink the rest of the batch."""
    video_path = tmp_path / "study_P01.mp4"
    video_path.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(video_path)], "has_video": True}
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(1)
    )
    captured: dict = {}
    monkeypatch.setattr(
        transcripts_server.video,
        "normalize_audio_inplace",
        _capturing_normalize(captured),
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio", json={"participants": ["P99", "P01"]}
    )
    assert resp.status_code == 200
    lines = _ndjson(resp)
    assert lines[1]["participant"] == "P99"
    assert lines[1]["ok"] is False
    assert lines[1]["error"] == "Source video not found"
    assert lines[2]["participant"] == "P01"
    assert lines[2]["ok"] is True


def test_normalize_audio_cancel_stops_before_the_next_participant(
    tr_client, tmp_path, monkeypatch
):
    v1 = tmp_path / "study_P01.mp4"
    v2 = tmp_path / "study_P02.mp4"
    v1.write_bytes(b"\x00")
    v2.write_bytes(b"\x00")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": [str(v1)], "has_video": True},
        {"id": "P02", "video_paths": [str(v2)], "has_video": True},
    ]
    monkeypatch.setattr(
        transcripts_server.video, "probe_video_properties", lambda _p: _audio_props(1)
    )

    def cancelling_normalize(path, indices, **_kwargs):
        # Stand in for the user hitting Stop while the first file rewrites.
        transcripts_server._normalize_slot.cancel_event.set()
        return True, "Audio normalized."

    monkeypatch.setattr(
        transcripts_server.video, "normalize_audio_inplace", cancelling_normalize
    )

    resp = tr_client.post(
        "/transcripts/api/normalize-audio", json={"participants": ["P01", "P02"]}
    )
    lines = _ndjson(resp)
    assert lines[0]["total"] == 2
    assert lines[1]["participant"] == "P01"
    assert lines[-2] == {"cancelled": True}
    assert lines[-1] == {"done": True}
    assert not any(ln.get("participant") == "P02" for ln in lines)
    # The slot is released even on the cancel path, so the next run can claim it.
    assert transcripts_server._normalize_slot.busy is False


def test_normalize_audio_409_while_a_run_holds_the_slot(tr_client, monkeypatch):
    monkeypatch.setattr(transcripts_server._normalize_slot, "busy", True)
    resp = tr_client.post(
        "/transcripts/api/normalize-audio", json={"participants": ["P01"]}
    )
    assert resp.status_code == 409
    assert resp.get_json()["ok"] is False


def test_normalize_slot_is_freed_when_the_stream_is_never_consumed(
    tr_client, monkeypatch
):
    monkeypatch.setattr(transcripts_server._normalize_slot, "busy", False)
    monkeypatch.setattr(transcripts_server._normalize_slot, "owner", None)

    resp = tr_client.post(
        "/transcripts/api/normalize-audio", json={"participants": ["P01"]}
    )
    assert resp.status_code == 200
    # Tear the response down without ever pulling a line from the body.
    resp.close()

    assert transcripts_server._normalize_slot.busy is False
    assert transcripts_server._normalize_slot.owner is None


def test_normalize_slot_release_is_scoped_to_its_own_run(monkeypatch):
    monkeypatch.setattr(transcripts_server._normalize_slot, "busy", False)
    monkeypatch.setattr(transcripts_server._normalize_slot, "owner", None)

    first = transcripts_server._normalize_slot.claim()
    assert first is not None
    transcripts_server._normalize_slot.release(first)

    second = transcripts_server._normalize_slot.claim()
    assert second is not None and second != first

    # The first run's straggler release must not free the second run's slot.
    transcripts_server._normalize_slot.release(first)
    assert transcripts_server._normalize_slot.busy is True
    assert transcripts_server._normalize_slot.claim() is None

    transcripts_server._normalize_slot.release(second)
    assert transcripts_server._normalize_slot.busy is False


def test_normalize_audio_cancel_route_is_token_scoped(tr_client):
    """Token-scoped like the embed cancel: see that test for the rationale."""
    token = transcripts_server._normalize_slot.claim()
    assert token is not None
    try:
        resp = tr_client.post(
            "/transcripts/api/normalize-audio/cancel", json={"token": "stale"}
        )
        assert resp.status_code == 200
        assert not transcripts_server._normalize_slot.cancel_event.is_set()
        resp = tr_client.post(
            "/transcripts/api/normalize-audio/cancel", json={"token": token}
        )
        assert resp.status_code == 200
        assert transcripts_server._normalize_slot.cancel_event.is_set()
    finally:
        transcripts_server._normalize_slot.cancel_event.clear()
        transcripts_server._normalize_slot.release()


# ---- Friction endpoints ----


def _seed_friction_entry(pid="P01", **extra):
    """Insert a transcript entry with a summary for *pid* into the manifest.

    Bumps the corrections version: seeding replaces segments, and a stale
    corrected-segments cache entry would otherwise leak into any later test
    (even cross-module) that resolves this participant at the same version.
    """
    entry = {
        "segments": [{"id": f"{pid}:0", "start": 0.0, "end": 1.0, "text": "um where"}],
        "summary": "A session summary.",
    }
    entry.update(extra)
    transcripts_server._manifest["source_transcripts"][pid] = entry
    transcripts_server._bump_corrections_version()
    return entry


def _join_orchestrator_threads(orch, timeout=2.0):
    """Wait for all daemon agent threads (and any cascade they spawn) to finish.

    Two passes because a worker can spawn a cascade thread while we are mid-join;
    the second pass catches it.
    """
    for _ in range(2):
        for key in list(orch._threads):
            for t in list(orch._threads[key]):
                _join_started(t, timeout)


def _join_started(t, timeout):
    """Join *t*, waiting first if it is registered but not yet started."""
    deadline = time.monotonic() + timeout
    while True:
        try:
            t.join(max(0.0, deadline - time.monotonic()))
            return
        except RuntimeError:
            if time.monotonic() > deadline:
                return
            time.sleep(0.001)


def test_friction_get_deterministic_when_absent_and_idle(tr_client, _agent_state_clean):
    """With segments but no stored friction (and no run in flight), the endpoint
    surfaces the pure deterministic scorer so the heatmap/stats work before the
    summary-gated agent produces LLM moments."""
    _seed_friction_entry()  # segments present, no stored friction
    resp = tr_client.get("/transcripts/api/agent/friction/P01")
    assert resp.status_code == 200
    fr = resp.get_json()["friction"]
    assert fr["deterministic"] is True
    assert fr["moments"] == []
    assert len(fr["segments"]) == 1
    assert "score" in fr["segments"][0]
    assert "by_category" in fr["stats"]


def test_friction_deterministic_payload_cached_per_version(
    tr_client, _agent_state_clean
):
    """The agent poll refetches this every 3s for a whole LLM run; the scorer
    must not re-run per poll. Same version serves the cached payload object;
    a corrections/segments bump invalidates it."""
    _seed_friction_entry()
    transcripts_server._bump_corrections_version()
    segs = transcripts_server._manifest["source_transcripts"]["P01"]["segments"]
    try:
        first = transcripts_server._deterministic_friction(
            "friction", "P01", list(segs), []
        )
        second = transcripts_server._deterministic_friction(
            "friction", "P01", list(segs), []
        )
        assert first is second
        transcripts_server._bump_corrections_version()
        third = transcripts_server._deterministic_friction(
            "friction", "P01", list(segs), []
        )
        assert third is not second
        assert third == second
    finally:
        transcripts_server._bump_corrections_version()


def test_friction_get_keeps_deterministic_scores_while_the_agent_runs(
    tr_client, _agent_state_clean
):
    """Regenerate pops the stored friction before the run, so a mid-run refetch
    used to answer with nothing at all — blanking the histogram, chips, transcript
    tinting and timeline band for the whole run. The scores are pure and owe
    nothing to the LLM, so they ride along with the generating flag."""
    _seed_friction_entry()  # segments present, no stored friction
    transcripts_server._orchestrator._in_flight["friction"].add("P01")

    resp = tr_client.get("/transcripts/api/agent/friction/P01")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is False and data["generating"] is True
    fr = data["friction"]
    assert fr["deterministic"] is True, (
        "the mid-run payload must be flagged so the poll does not mistake it "
        "for a completed run"
    )
    assert len(fr["segments"]) == 1 and "score" in fr["segments"][0]
    assert fr["moments"] == [], "only the LLM half waits on the agent"


def test_friction_deterministic_scores_the_corrected_text(
    tr_client, _agent_state_clean
):
    """The pre-run scores must match what a run would produce.

    Stored segments stay raw so corrections can re-apply after a re-transcribe;
    the agent snapshot applies them, so scoring raw text here made the
    histogram, tinting and timeline band jump the moment a run landed.
    """
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "this is fine"}],
        "summary": "A session summary.",
    }
    transcripts_server._manifest["corrections"] = [
        {"id": "c_1", "from": "this is fine", "to": "this is annoying"}
    ]
    transcripts_server._bump_corrections_version()
    try:
        fr = tr_client.get("/transcripts/api/agent/friction/P01").get_json()["friction"]
    finally:
        transcripts_server._manifest["corrections"] = []
        transcripts_server._bump_corrections_version()
    assert fr["segments"][0]["categories"] == ["frustration"]
    assert fr["stats"]["total_markers"] == 1


def test_friction_generating_without_segments_carries_no_scores(
    tr_client, _agent_state_clean
):
    """Nothing to score → the generating response stays bare rather than
    shipping an empty friction object the client would render as a result."""
    transcripts_server._manifest["source_transcripts"]["P01"] = {"summary": "s"}
    transcripts_server._orchestrator._in_flight["friction"].add("P01")

    data = tr_client.get("/transcripts/api/agent/friction/P01").get_json()
    assert data["generating"] is True
    assert "friction" not in data


def test_summary_generating_never_carries_friction_scores(
    tr_client, _agent_state_clean
):
    """The deterministic ride-along is friction-only; it must not leak onto the
    other agents' generating responses."""
    # No stored summary, or the result branch would answer before the flag.
    _seed_friction_entry(summary="")
    transcripts_server._orchestrator._in_flight["summary"].add("P01")

    data = tr_client.get("/transcripts/api/agent/summary/P01").get_json()
    assert data["generating"] is True
    assert "friction" not in data


def test_friction_get_404_when_no_segments(tr_client, _agent_state_clean):
    """No segments → nothing to score → 404 (the deterministic fallback needs
    segments)."""
    transcripts_server._manifest["source_transcripts"]["P01"] = {"summary": "s"}
    resp = tr_client.get("/transcripts/api/agent/friction/P01")
    assert resp.status_code == 404
    assert resp.get_json()["ok"] is False


def test_friction_get_returns_cached(tr_client, _agent_state_clean):
    fr = {"segments": [], "moments": [], "stats": {}, "stale": False, "model": "m"}
    _seed_friction_entry(friction=fr)
    resp = tr_client.get("/transcripts/api/agent/friction/P01")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["friction"]["model"] == "m"
    assert data["friction"]["stale"] is False


def test_friction_get_generating_when_in_flight(tr_client, _agent_state_clean):
    _seed_friction_entry()
    transcripts_server._orchestrator._in_flight["friction"].add("P01")
    resp = tr_client.get("/transcripts/api/agent/friction/P01")
    assert resp.status_code == 200
    assert resp.get_json()["generating"] is True


def _claim_slot(agent_key: str, pid: str, started_at: float) -> None:
    """Mark *agent_key* in flight for *pid* with a known start time, mirroring
    what run_agent stamps when it claims the slot."""
    transcripts_server._orchestrator._in_flight[agent_key].add(pid)
    transcripts_server._orchestrator._started_at[agent_key][pid] = started_at


def test_summary_get_generating_includes_started_at(tr_client, _agent_state_clean):
    """A generating summary must surface its server start time so the frontend
    elapsed clock survives page navigation instead of resetting to zero."""
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "x"}],
    }
    _claim_slot("summary", "P01", 1000.0)
    resp = tr_client.get("/transcripts/api/agent/summary/P01")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["generating"] is True
    assert data["started_at"] == 1000.0


def test_citations_get_generating_includes_started_at(tr_client, _agent_state_clean):
    _seed_friction_entry()  # summary present, no citations yet
    _claim_slot("citations", "P01", 2000.0)
    resp = tr_client.get("/transcripts/api/agent/citations/P01")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["generating"] is True
    assert data["started_at"] == 2000.0


def test_summary_get_includes_citations_started_at(tr_client, _agent_state_clean):
    """On a fresh load with the summary done but citations still running, the
    citations start rides on the summary response, so the UI can seed the
    elapsed clock without waiting a poll interval. Only the *status* rides
    along; a settled load fetches the payload from the citations endpoint (see
    test_summary_get_omits_citations_payload)."""
    _seed_friction_entry()  # summary present, no citations yet
    _claim_slot("citations", "P01", 3000.0)
    resp = tr_client.get("/transcripts/api/agent/summary/P01")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["citations_generating"] is True
    assert data["citations_started_at"] == 3000.0


def test_summary_get_omits_citations_payload(tr_client, _agent_state_clean):
    """The summary response carries citations' status but not their payload —
    the generic agent GET returns only its own manifest field, and inlining the
    dependents would put the whole friction blob on the 1.2s summary poll.

    The frontend therefore re-fetches stored citations from their own endpoint
    after a settled summary load (_loadStoredCitations). Without that second
    call, every loadSummary renders the summary with its superscripts stripped.
    """
    cites = [
        {
            "sentence": "A session summary.",
            "refs": [{"start": 0.0, "end": 1.0, "segment_index": 0}],
        }
    ]
    _seed_friction_entry(citations=cites)

    summary = tr_client.get("/transcripts/api/agent/summary/P01").get_json()
    assert summary["ok"] is True
    assert summary["citations_generating"] is False
    assert "citations" not in summary

    stored = tr_client.get("/transcripts/api/agent/citations/P01").get_json()
    assert stored["ok"] is True
    assert stored["citations"] == cites


def test_friction_get_generating_includes_started_at(tr_client, _agent_state_clean):
    _seed_friction_entry()
    _claim_slot("friction", "P01", 4000.0)
    resp = tr_client.get("/transcripts/api/agent/friction/P01")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["generating"] is True
    assert data["started_at"] == 4000.0


def test_friction_regenerate_404_without_summary(tr_client, _agent_state_clean):
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "x"}],
    }
    resp = tr_client.post("/transcripts/api/agent/friction/P01/regenerate")
    assert resp.status_code == 404


def test_friction_regenerate_triggers(tr_client, _agent_state_clean, monkeypatch):
    # The stub stores nothing, so the chain advances — without this the seeded
    # entry (summary, no citations) would spawn the REAL citations agent, a
    # live LLM generation leaking past the end of the test.
    _auto_run(monkeypatch, "citations", False)
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    _seed_friction_entry(friction={"stale": False, "moments": []})

    done = threading.Event()

    def stub_run(snapshot, cancel_event, on_token=None):
        done.set()

    fr_agent = thinking_agents.get_agent("friction")
    assert fr_agent is not None
    monkeypatch.setitem(fr_agent, "run", stub_run)

    resp = tr_client.post("/transcripts/api/agent/friction/P01/regenerate")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["generating"] is True
    # friction was cleared before the re-trigger so the agent recomputes.
    assert "friction" not in transcripts_server._manifest["source_transcripts"]["P01"]
    done.wait(timeout=2)
    _join_orchestrator_threads(transcripts_server._orchestrator)


def test_friction_regenerate_returns_generating_when_in_flight(
    tr_client, _agent_state_clean
):
    _seed_friction_entry(friction={"stale": False})
    transcripts_server._orchestrator._in_flight["friction"].add("P01")
    resp = tr_client.post("/transcripts/api/agent/friction/P01/regenerate")
    assert resp.status_code == 200
    assert resp.get_json()["generating"] is True
    # In-flight short-circuit must not clear the existing friction.
    assert "friction" in transcripts_server._manifest["source_transcripts"]["P01"]


def test_report_regenerate_404_without_summary(tr_client, _agent_state_clean):
    """The report agent depends on summary; the regenerate route must refuse
    until one exists (the Overview tab offers the summary trigger first)."""
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "x"}],
    }
    resp = tr_client.post("/transcripts/api/agent/report/P01/regenerate")
    assert resp.status_code == 404


def test_report_regenerate_runs_when_disabled(
    tr_client, _agent_state_clean, monkeypatch
):
    """Manual-trigger contract: report missing from LLM_AUTO_RUN keeps it out of
    the auto-chain, but the regenerate route runs it anyway (force=True). The
    orchestrator's snapshot must also carry the participant id for the report
    agent's injected getters."""
    _auto_run(monkeypatch, "report", False)
    # The seeded entry has no citations, and the post-run chain advance would
    # otherwise spawn the REAL citations agent (enabled by default) — a live
    # LLM call in a daemon thread that outlives this test and corrupts the
    # shared orchestrator for whichever chain test runs next.
    _auto_run(monkeypatch, "citations", False)
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    _seed_friction_entry()

    done = threading.Event()
    seen: dict = {}

    def stub_run(snapshot, cancel_event, on_token=None):
        seen["participant"] = snapshot.get("participant")
        done.set()

    rp_agent = thinking_agents.get_agent("report")
    assert rp_agent is not None
    monkeypatch.setitem(rp_agent, "run", stub_run)

    resp = tr_client.post("/transcripts/api/agent/report/P01/regenerate")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["generating"] is True
    assert done.wait(timeout=2)
    assert seen["participant"] == "P01"
    _join_orchestrator_threads(transcripts_server._orchestrator)


def test_friction_stop_sets_cancel_event(tr_client, _agent_state_clean):
    pid = "P01"
    evt = threading.Event()
    transcripts_server._orchestrator._in_flight["friction"].add(pid)
    transcripts_server._orchestrator._cancel_events["friction"][pid] = evt
    resp = tr_client.post(f"/transcripts/api/agent/friction/{pid}/stop")
    assert resp.status_code == 200
    assert resp.get_json()["running"] is False
    assert evt.is_set()
    assert pid not in transcripts_server._orchestrator._in_flight["friction"]


def test_friction_stop_schedules_model_unload(
    tr_client, _agent_state_clean, monkeypatch
):
    monkeypatch.setattr(config, "LLM_UNLOAD_DELAY_SECONDS", 30.0)
    pid = "P01"
    evt = threading.Event()
    transcripts_server._orchestrator._in_flight["friction"].add(pid)
    transcripts_server._orchestrator._cancel_events["friction"][pid] = evt
    tr_client.post(f"/transcripts/api/agent/friction/{pid}/stop")
    # Friction inherits the summary model (LLM_FRICTION_MODEL is blank by
    # default), so the unload targets the resolved model.
    assert thinking_agents.friction_model() in transcripts_server._pending_model_unloads


def test_agent_get_unknown_key_404(tr_client, _agent_state_clean):
    """An unrecognized <agent_key> must return a JSON {ok: False} 404 (not Flask's
    HTML no-match) so the frontend's data.ok/.catch paths behave."""
    resp = tr_client.get("/transcripts/api/agent/bogus/P01")
    assert resp.status_code == 404
    assert resp.get_json()["ok"] is False


def test_agent_regenerate_unknown_key_404(tr_client, _agent_state_clean):
    resp = tr_client.post("/transcripts/api/agent/bogus/P01/regenerate")
    assert resp.status_code == 404
    assert resp.get_json()["ok"] is False


def test_agent_stop_unknown_key_404(tr_client, _agent_state_clean):
    resp = tr_client.post("/transcripts/api/agent/bogus/P01/stop")
    assert resp.status_code == 404
    assert resp.get_json()["ok"] is False


def test_friction_not_eligible_when_disabled(
    tr_client, _agent_state_clean, monkeypatch
):
    _auto_run(monkeypatch, "friction", False)
    # summary + citations present so those passes are skipped; friction is the
    # only remaining candidate.
    _seed_friction_entry(citations=[{"sentence": "s", "refs": []}])
    assert transcripts_server._orchestrator.next_eligible("P01") is None


def test_friction_eligible_when_enabled(tr_client, _agent_state_clean, monkeypatch):
    _auto_run(monkeypatch, "friction", True)
    _seed_friction_entry(citations=[{"sentence": "s", "refs": []}])
    agent = transcripts_server._orchestrator.next_eligible("P01")
    assert agent is not None and agent["key"] == "friction"


def test_friction_eligible_without_citations(
    tr_client, _agent_state_clean, monkeypatch
):
    """Friction depends only on summary — it runs even when citations is off."""
    _auto_run(monkeypatch, "friction", True)
    _auto_run(monkeypatch, "citations", False)
    _seed_friction_entry()  # summary present, no citations
    agent = transcripts_server._orchestrator.next_eligible("P01")
    assert agent is not None and agent["key"] == "friction"


def test_friction_force_eligible_regardless_of_flag(
    tr_client, _agent_state_clean, monkeypatch
):
    _auto_run(monkeypatch, "friction", False)
    _auto_run(monkeypatch, "summary", False)
    _auto_run(monkeypatch, "citations", False)
    _seed_friction_entry(citations=[{"sentence": "s", "refs": []}])
    agent = transcripts_server._orchestrator.next_eligible("P01", force=True)
    assert agent is not None and agent["key"] == "friction"


def test_next_eligible_honors_skip(tr_client, _agent_state_clean, monkeypatch):
    """skip lets the chain advance past an agent that stored nothing.

    Its manifest field is still empty, so without skip it is picked straight
    back and the chain spins on it instead of reaching its siblings.
    """
    _auto_run(monkeypatch, "friction", True)
    _auto_run(monkeypatch, "citations", True)
    _seed_friction_entry()  # summary present; citations + friction both pending

    agent = transcripts_server._orchestrator.next_eligible("P01")
    assert agent is not None and agent["key"] == "citations"

    agent = transcripts_server._orchestrator.next_eligible("P01", skip={"citations"})
    assert agent is not None and agent["key"] == "friction"


def test_failed_citations_still_chains_to_friction(
    tr_client, _agent_state_clean, monkeypatch
):
    """A citations run that stores nothing must not strand friction.

    find_citations returns None when the model call fails, so nothing is
    committed. Friction depends only on the summary, so the chain has to carry
    on past the failure rather than stopping at the uncommitted step.
    """
    _auto_run(monkeypatch, "friction", True)
    _auto_run(monkeypatch, "citations", True)
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    _seed_friction_entry()

    started: list[str] = []
    orch = transcripts_server._orchestrator
    real_run_agent = orch.run_agent

    def _spy(agent_key, participant, force=False, skip=None):
        started.append(agent_key)
        if agent_key == "citations":
            # Simulate the model-call failure: run for real, but with the agent's
            # run callable returning None so nothing is committed.
            monkeypatch.setitem(
                thinking_agents.get_agent("citations"),  # type: ignore[arg-type]
                "run",
                lambda entry, cancel, on_token=None: None,
            )
            real_run_agent(agent_key, participant, force=force, skip=skip)

    monkeypatch.setattr(orch, "run_agent", _spy)
    orch.run_chain("P01")
    _join_orchestrator_threads(orch)

    assert started[0] == "citations"
    assert "friction" in started, f"chain stalled after citations: {started}"
    assert "citations" not in transcripts_server._manifest["source_transcripts"]["P01"]


def test_raising_agent_still_chains_past_it(tr_client, _agent_state_clean, monkeypatch):
    """An agent that raises stores nothing, so the chain must route around it.

    Same stall as the uncommitted-result path — friction depends only on the
    summary and would otherwise never start after a citations exception.
    """
    _auto_run(monkeypatch, "friction", True)
    _auto_run(monkeypatch, "citations", True)
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    _seed_friction_entry()

    def _boom(entry, cancel, on_token=None):
        raise RuntimeError("model exploded")

    monkeypatch.setitem(
        thinking_agents.get_agent("citations"),  # type: ignore[arg-type]
        "run",
        _boom,
    )
    # The spy passes friction through to the real run_agent; without a stub
    # that is a REAL LLM generation on machines where the server runs. It
    # outlives the 2 s thread join, then commits into a later test's manifest
    # and squats the shared in-flight slot — the suite's flakiest interleaving.
    monkeypatch.setitem(
        thinking_agents.get_agent("friction"),  # type: ignore[arg-type]
        "run",
        lambda entry, cancel, on_token=None: None,
    )

    started: list[str] = []
    orch = transcripts_server._orchestrator
    real_run_agent = orch.run_agent

    def _spy(agent_key, participant, force=False, skip=None):
        started.append(agent_key)
        real_run_agent(agent_key, participant, force=force, skip=skip)

    monkeypatch.setattr(orch, "run_agent", _spy)
    orch.run_chain("P01")
    _join_orchestrator_threads(orch)

    assert started[0] == "citations"
    assert "friction" in started, f"chain stalled after the exception: {started}"


def test_chain_terminates_when_every_agent_stores_nothing(
    tr_client, _agent_state_clean, monkeypatch
):
    """Agents that all store nothing must not re-qualify each other forever.

    Their manifest fields stay empty and each leaves the in-flight set when its
    thread ends, so a skip set carrying only the *last* agent would let two of
    them take turns indefinitely — one live model call per lap. The skip set
    accumulates across the chain to make each agent run at most once.
    """
    _auto_run(monkeypatch, "friction", True)
    _auto_run(monkeypatch, "citations", True)
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    _seed_friction_entry()

    # Citations returns immediately; friction lingers. That ordering is what
    # makes the regression deterministic rather than a race: citations' thread
    # reaches its `finally` and frees its in-flight slot while friction is still
    # working, so by the time friction advances the chain, citations looks
    # eligible again (empty field, not in flight) to a skip set that only
    # remembers friction.
    monkeypatch.setitem(
        thinking_agents.get_agent("citations"),  # type: ignore[arg-type]
        "run",
        lambda entry, cancel, on_token=None: None,
    )

    orch = transcripts_server._orchestrator
    saw_citations_retire: list[bool] = []

    def _wait_out_citations(entry, cancel, on_token=None):
        # Falls off the end, i.e. returns None: "ran, stored nothing".
        #
        # Hold friction open until citations has actually left the in-flight set
        # — that overlap *is* the regression window, so wait on the real signal
        # rather than sleeping a fixed span past it. run_chain fires from inside
        # citations' `try` (transcripts_server.py:2011) while its slot is still
        # claimed, and the `finally` (:2026) releases it a moment later, so this
        # normally returns in well under a millisecond.
        deadline = time.monotonic() + 2.0
        while time.monotonic() < deadline:
            if not orch.is_generating("P01", "citations"):
                saw_citations_retire.append(True)
                return
            time.sleep(0.001)

    monkeypatch.setitem(
        thinking_agents.get_agent("friction"),  # type: ignore[arg-type]
        "run",
        _wait_out_citations,
    )

    started: list[str] = []
    real_run_agent = orch.run_agent

    def _spy(agent_key, participant, force=False, skip=None):
        started.append(agent_key)
        # Circuit-breaker so a regression fails the assert below instead of
        # spinning the test suite forever.
        if len(started) > 6:
            return
        real_run_agent(agent_key, participant, force=force, skip=skip)

    monkeypatch.setattr(orch, "run_agent", _spy)
    orch.run_chain("P01")
    _join_orchestrator_threads(orch)

    # Assert the window held before reading anything into the chain order. If
    # friction never observed citations retire, the state this test exists to
    # cover never occurred and `started` proves nothing about the skip set.
    assert saw_citations_retire, (
        "friction ran but never saw citations leave the in-flight set, so the "
        "re-qualification window never opened; this assertion is the only thing "
        "standing between a real regression check and a vacuous one"
    )
    assert started == ["citations", "friction"]


def test_segment_edit_marks_friction_stale(tr_client, _agent_state_clean, monkeypatch):
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    _seed_friction_entry(friction={"stale": False, "moments": []})
    resp = tr_client.put(
        "/transcripts/api/transcript/P01/segment",
        json={"segment_id": "P01:0", "text": "completely new text"},
    )
    assert resp.status_code == 200
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    assert entry["friction"]["stale"] is True


def test_summary_put_marks_friction_stale(tr_client, _agent_state_clean, monkeypatch):
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    _seed_friction_entry(
        citations=[{"sentence": "s", "refs": []}],
        friction={"stale": False},
    )
    resp = tr_client.put(
        "/transcripts/api/agent/summary/P01", json={"summary": "an edited summary"}
    )
    assert resp.status_code == 200
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    assert entry["friction"]["stale"] is True
    assert "citations" not in entry  # citations invalidated alongside friction


def test_summary_put_stops_running_dependents(
    tr_client, _agent_state_clean, monkeypatch
):
    """A dependent mid-run must not commit against the replaced summary."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    _seed_friction_entry()
    orch = transcripts_server._orchestrator
    events = {}
    for key in ("citations", "friction"):
        events[key] = threading.Event()
        orch._in_flight[key].add("P01")
        orch._cancel_events[key]["P01"] = events[key]
    # A rejected save leaves the runs alone.
    monkeypatch.setattr(transcripts_server.redact, "entry_applied", lambda *a: True)
    resp = tr_client.put(
        "/transcripts/api/agent/summary/P01", json={"summary": "an edited summary"}
    )
    assert resp.status_code == 409
    assert not any(evt.is_set() for evt in events.values())
    monkeypatch.setattr(transcripts_server.redact, "entry_applied", lambda *a: False)
    resp = tr_client.put(
        "/transcripts/api/agent/summary/P01", json={"summary": "an edited summary"}
    )
    assert resp.status_code == 200
    assert all(evt.is_set() for evt in events.values())
    assert not orch.any_generating()


def test_marks_add_debounces_persist_until_flush(tr_client, monkeypatch):
    """Rapid mark edits schedule a debounced write rather than blocking each
    request on disk; _flush_pending_persist forces the pending write to land
    exactly once."""
    saved = {"count": 0}

    def _spy_save(*args, **kwargs):
        saved["count"] += 1

    monkeypatch.setattr(transcripts, "save_transcripts_manifest", _spy_save)
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "x"}],
    }

    resp = tr_client.post(
        "/transcripts/api/marks",
        json={"segment_ids": ["P01:0"], "category": "friction"},
    )
    assert resp.status_code == 200
    # Debounced: the route armed a timer but has not written to disk yet.
    assert saved["count"] == 0
    # Flushing collapses the pending write into a single save.
    transcripts_server._flush_pending_persist()
    assert saved["count"] == 1
    # The flush cleared the dirty state: a second flush writes nothing.
    transcripts_server._flush_pending_persist()
    assert saved["count"] == 1


def test_marks_update_sets_severity(tr_client):
    """A mark's optional severity is settable via PUT and flows through to the
    resolved GET response. New marks start with no severity; an empty value clears it."""
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "x"}],
    }
    add = tr_client.post(
        "/transcripts/api/marks",
        json={"segment_ids": ["P01:0"], "category": "friction"},
    )
    assert add.status_code == 200
    mark_id = add.get_json()["marks"][0]["id"]
    # A freshly created mark carries no severity.
    assert transcripts_server._manifest["marks"][0].get("severity") is None

    upd = tr_client.put(
        f"/transcripts/api/marks/{mark_id}",
        json={"severity": "High"},
    )
    assert upd.status_code == 200
    assert upd.get_json()["mark"]["severity"] == "High"
    assert transcripts_server._manifest["marks"][0]["severity"] == "High"

    # _resolve_mark spreads **mark, so GET carries the new field through.
    listed = tr_client.get("/transcripts/api/marks")
    assert listed.status_code == 200
    assert listed.get_json()["marks"][0]["severity"] == "High"

    # An empty severity clears the value back to None.
    cleared = tr_client.put(
        f"/transcripts/api/marks/{mark_id}",
        json={"severity": ""},
    )
    assert cleared.status_code == 200
    assert transcripts_server._manifest["marks"][0]["severity"] is None


def test_intake_poll_combines_status_and_marks(tr_client, _agent_state_clean):
    """/api/intake-poll returns running-state booleans + resolved marks, collapsing
    the Studio intake client's four transcript polls into one request."""
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "hello"}],
    }
    transcripts_server._manifest["marks"] = [
        {"id": "m1", "segment_id": "P01:0", "category": "friction", "label": None}
    ]
    resp = tr_client.get("/transcripts/api/intake-poll")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["status"] == {
        "tasks_running": False,
        "model_warming": False,
        "agents_running": False,
    }
    assert data["marks"]["categories"] == config.MARK_CATEGORIES
    resolved = data["marks"]["marks"]
    assert len(resolved) == 1
    assert resolved[0]["segment_id"] == "P01:0"
    assert resolved[0]["valid"] is True


def test_intake_poll_agents_running_without_stat(
    tr_client, monkeypatch, _agent_state_clean
):
    """agents_running is read from the orchestrator's in-memory in-flight set, so the
    route must never stat() a video file (the expensive part of /api/participants)."""
    import pathlib

    def _boom(*_a, **_k):
        raise AssertionError("intake-poll must not stat video files")

    monkeypatch.setattr(pathlib.Path, "stat", _boom)
    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["/tmp/study_P01.mp4"], "has_video": True}
    ]
    transcripts_server._orchestrator._in_flight["summary"].add("P01")

    resp = tr_client.get("/transcripts/api/intake-poll")
    assert resp.status_code == 200
    assert resp.get_json()["status"]["agents_running"] is True


def test_transcript_includes_words_when_present(tr_client):
    words = [
        {"start": 0.4, "end": 0.7, "text": "the"},
        {"start": 0.75, "end": 1.0, "text": "cat"},
    ]
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [
            {
                "id": "P01:0",
                "start": 0.4,
                "end": 1.0,
                "text": "the cat",
                "words": words,
            },
            {"id": "P01:1", "start": 2.0, "end": 3.0, "text": "old shape"},
        ],
    }
    resp = tr_client.get("/transcripts/api/transcript/P01")
    assert resp.status_code == 200
    segments = resp.get_json()["segments"]
    assert segments[0]["words"] == words
    # Segments from manifests predating word timing degrade to an empty list.
    assert segments[1]["words"] == []


def test_corrected_segments_cached_and_invalidated_on_correction(
    tr_client, monkeypatch
):
    """api_transcript memoizes corrected segments and recomputes only after a
    corrections mutation bumps the version."""
    calls = {"n": 0}
    real_apply = transcripts.apply_corrections

    def _counting_apply(segments, corrections):
        calls["n"] += 1
        return real_apply(segments, corrections)

    monkeypatch.setattr(transcripts, "apply_corrections", _counting_apply)
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "teh cat"}],
    }

    # First read computes + caches; second read hits the cache (no recompute).
    assert tr_client.get("/transcripts/api/transcript/P01").status_code == 200
    assert calls["n"] == 1
    tr_client.get("/transcripts/api/transcript/P01")
    assert calls["n"] == 1

    # Adding a correction invalidates the cache, so the next read recomputes.
    resp = tr_client.post(
        "/transcripts/api/corrections", json={"from": "teh", "to": "the"}
    )
    assert resp.status_code == 200
    r3 = tr_client.get("/transcripts/api/transcript/P01")
    assert r3.status_code == 200
    assert calls["n"] == 2
    seg = r3.get_json()["segments"][0]
    assert seg["text"] == "the cat"
    assert seg["corrected"] is True


def test_known_terms_crud(tr_client, monkeypatch):
    """List, add, and remove the study vocabulary."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)

    assert tr_client.get("/transcripts/api/known-terms").get_json()["terms"] == []

    resp = tr_client.post(
        "/transcripts/api/known-terms", json={"term": "  Frobnicator  "}
    )
    assert resp.status_code == 200
    assert resp.get_json()["term"] == "Frobnicator"
    assert tr_client.get("/transcripts/api/known-terms").get_json()["terms"] == [
        "Frobnicator"
    ]

    resp = tr_client.delete("/transcripts/api/known-terms/Frobnicator")
    assert resp.status_code == 200
    assert tr_client.get("/transcripts/api/known-terms").get_json()["terms"] == []


def test_known_terms_reject_empty(tr_client):
    resp = tr_client.post("/transcripts/api/known-terms", json={"term": "   "})
    assert resp.status_code == 400


def test_known_terms_duplicate_is_not_an_error(tr_client, monkeypatch):
    """A repeat term reports duplicate rather than failing, and is not stored twice."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    tr_client.post("/transcripts/api/known-terms", json={"term": "Widget"})
    resp = tr_client.post("/transcripts/api/known-terms", json={"term": "widget"})
    assert resp.status_code == 200
    assert resp.get_json()["duplicate"] is True
    assert tr_client.get("/transcripts/api/known-terms").get_json()["terms"] == [
        "Widget"
    ]


def test_known_terms_delete_unknown_is_404(tr_client):
    assert tr_client.delete("/transcripts/api/known-terms/nope").status_code == 404


def test_known_term_does_not_invalidate_corrected_cache(tr_client, monkeypatch):
    """Terms bias the next transcription; they never rewrite stored text, so the
    corrected-segments cache must survive one (inverse of the corrections test)."""
    calls = {"n": 0}
    real_apply = transcripts.apply_corrections

    def _counting_apply(segments, corrections):
        calls["n"] += 1
        return real_apply(segments, corrections)

    monkeypatch.setattr(transcripts, "apply_corrections", _counting_apply)
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "teh cat"}],
    }

    assert tr_client.get("/transcripts/api/transcript/P01").status_code == 200
    assert calls["n"] == 1
    tr_client.post("/transcripts/api/known-terms", json={"term": "Frobnicator"})
    tr_client.get("/transcripts/api/transcript/P01")
    assert calls["n"] == 1


def test_dictionary_export_csv(tr_client, monkeypatch):
    """Both halves of the dictionary land in one CSV."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    tr_client.post("/transcripts/api/corrections", json={"from": "teh", "to": "the"})
    tr_client.post("/transcripts/api/known-terms", json={"term": "Frobnicator"})

    resp = tr_client.get("/transcripts/api/dictionary.csv")
    assert resp.status_code == 200
    assert resp.mimetype == "text/csv"
    body = resp.get_data(as_text=True)
    assert body.startswith("type,from,to")
    assert "correction,teh,the" in body
    assert "term,,Frobnicator" in body


def test_dictionary_import_merges_and_skips_duplicates(tr_client, monkeypatch):
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    tr_client.post("/transcripts/api/known-terms", json={"term": "Frobnicator"})

    csv_text = (
        "type,from,to\n"
        "correction,teh,the\n"
        "term,,Frobnicator\n"  # already present, case-insensitively
        "term,,Widget Bay\n"
    )
    resp = tr_client.post("/transcripts/api/dictionary/import", json={"csv": csv_text})
    assert resp.status_code == 200
    data = resp.get_json()
    assert (data["corrections"], data["terms"], data["skipped"]) == (1, 1, 1)

    terms = tr_client.get("/transcripts/api/known-terms").get_json()["terms"]
    assert terms == ["Frobnicator", "Widget Bay"]
    assert (
        len(tr_client.get("/transcripts/api/corrections").get_json()["corrections"])
        == 1
    )


def test_dictionary_import_is_idempotent(tr_client, monkeypatch):
    """Re-importing the same file adds nothing — merge never duplicates."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    csv_text = "type,from,to\ncorrection,teh,the\nterm,,Widget\n"
    tr_client.post("/transcripts/api/dictionary/import", json={"csv": csv_text})
    again = tr_client.post(
        "/transcripts/api/dictionary/import", json={"csv": csv_text}
    ).get_json()
    assert (again["corrections"], again["terms"]) == (0, 0)


def test_dictionary_import_rejects_empty_and_unusable(tr_client):
    assert (
        tr_client.post(
            "/transcripts/api/dictionary/import", json={"csv": ""}
        ).status_code
        == 400
    )
    resp = tr_client.post(
        "/transcripts/api/dictionary/import", json={"csv": "nothing,useful\n1,2\n"}
    )
    assert resp.status_code == 400


def test_dictionary_import_invalidates_corrected_cache(tr_client, monkeypatch):
    """Imported corrections rewrite displayed text, so the cache must drop."""
    calls = {"n": 0}
    real_apply = transcripts.apply_corrections

    def _counting_apply(segments, corrections):
        calls["n"] += 1
        return real_apply(segments, corrections)

    monkeypatch.setattr(transcripts, "apply_corrections", _counting_apply)
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "teh cat"}],
    }

    assert tr_client.get("/transcripts/api/transcript/P01").status_code == 200
    assert calls["n"] == 1
    tr_client.post(
        "/transcripts/api/dictionary/import",
        json={"csv": "type,from,to\ncorrection,teh,the\n"},
    )
    r = tr_client.get("/transcripts/api/transcript/P01")
    assert calls["n"] == 2
    assert r.get_json()["segments"][0]["text"] == "the cat"


def test_dictionary_import_of_terms_only_keeps_cache(tr_client, monkeypatch):
    """A terms-only import changes no text, so the cache survives."""
    calls = {"n": 0}
    real_apply = transcripts.apply_corrections

    def _counting_apply(segments, corrections):
        calls["n"] += 1
        return real_apply(segments, corrections)

    monkeypatch.setattr(transcripts, "apply_corrections", _counting_apply)
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "teh cat"}],
    }

    assert tr_client.get("/transcripts/api/transcript/P01").status_code == 200
    tr_client.post(
        "/transcripts/api/dictionary/import",
        json={"csv": "type,from,to\nterm,,Widget\n"},
    )
    tr_client.get("/transcripts/api/transcript/P01")
    assert calls["n"] == 1


def test_global_dictionary_save_and_load(tr_client, tmp_path, monkeypatch):
    """The global copy round-trips through the config dir and merges back in."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    monkeypatch.setattr(
        start_settings, "config_json_path", lambda name: tmp_path / name
    )

    assert (
        tr_client.get("/transcripts/api/dictionary/global").get_json()["exists"]
        is False
    )
    assert tr_client.post("/transcripts/api/dictionary/global").status_code == 400
    assert tr_client.post("/transcripts/api/dictionary/global/load").status_code == 404

    tr_client.post("/transcripts/api/corrections", json={"from": "teh", "to": "the"})
    tr_client.post("/transcripts/api/known-terms", json={"term": "Frobnicator"})
    saved = tr_client.post("/transcripts/api/dictionary/global").get_json()
    assert (saved["corrections"], saved["terms"]) == (1, 1)

    status = tr_client.get("/transcripts/api/dictionary/global").get_json()
    assert (status["exists"], status["corrections"], status["terms"]) == (True, 1, 1)

    # Loading into a study that already has them adds nothing...
    again = tr_client.post("/transcripts/api/dictionary/global/load").get_json()
    assert (again["corrections"], again["terms"]) == (0, 0)

    # ...but into an empty study it restores both halves.
    transcripts_server._manifest["corrections"] = []
    transcripts_server._manifest["known_terms"] = []
    restored = tr_client.post("/transcripts/api/dictionary/global/load").get_json()
    assert (restored["corrections"], restored["terms"]) == (1, 1)


def test_vtt_shares_corrected_segments_cache(tr_client, monkeypatch):
    """api_vtt routes through the memoized cache, so a second request for the
    same participant does not recompute corrections."""
    calls = {"n": 0}
    real_apply = transcripts.apply_corrections

    def _counting_apply(segments, corrections):
        calls["n"] += 1
        return real_apply(segments, corrections)

    monkeypatch.setattr(transcripts, "apply_corrections", _counting_apply)
    transcripts_server._bump_corrections_version()  # start from a cold cache
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "teh cat"}],
    }
    transcripts_server._manifest["corrections"] = [{"from": "teh", "to": "the"}]

    r1 = tr_client.get("/transcripts/api/vtt/P01")
    assert r1.status_code == 200
    assert "the cat" in r1.get_data(as_text=True)
    assert calls["n"] == 1

    # Second request hits the cache — no recompute.
    r2 = tr_client.get("/transcripts/api/vtt/P01")
    assert r2.status_code == 200
    assert calls["n"] == 1


def test_persist_keeps_corrected_cache_for_unchanged_transcription(
    tr_client, monkeypatch
):
    """The corrected cache is bumped when a task's segments are first merged,
    but a later persist of the same (already-merged) task must not bump it
    again — otherwise the memoization would clear on every debounced write."""
    import copy as _copy

    completed = {
        "id": "t1",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_COMPLETED,
        "result": {
            "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "hi"}],
            "transcribed_at": "2026-06-25T00:00:00+00:00",
        },
    }

    class _FakeWorker:
        def get_all_tasks(self, include_partials=True):
            return [_copy.deepcopy(completed)]  # mirror the real deepcopy contract

    monkeypatch.setattr(transcripts_server, "_worker", _FakeWorker())
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)

    # First persist merges the transcription (one expected invalidation).
    transcripts_server._persist_manifest()
    v1 = transcripts_server._corrections_version
    # A second persist with the same completed task must NOT bump again.
    transcripts_server._persist_manifest()
    assert transcripts_server._corrections_version == v1


def test_participants_includes_friction_step_state(tr_client):
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "x"}],
        "summary": "A summary.",
    }
    resp = tr_client.get("/transcripts/api/participants")
    assert resp.status_code == 200
    by_id = {p["id"]: p for p in resp.get_json()["participants"]}
    assert by_id["P01"]["agents"]["friction"] == "idle"


def test_participants_includes_report_step_state(tr_client):
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "x"}],
        "summary": "A summary.",
        "report": {"text": "## Overview\nFine.", "model": "m"},
    }
    resp = tr_client.get("/transcripts/api/participants")
    assert resp.status_code == 200
    by_id = {p["id"]: p for p in resp.get_json()["participants"]}
    assert by_id["P01"]["agents"]["report"] == "done"


def test_citations_regenerate_does_not_run_disabled_friction(
    tr_client, _agent_state_clean, monkeypatch
):
    """Regression (H1): a manual single-agent regenerate must not cascade into a
    disabled sibling. The post-success chain advance is force=False, so with
    friction off, regenerating citations recomputes only citations."""
    _auto_run(monkeypatch, "friction", False)
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    # summary + citations present, friction absent — friction is the only empty field.
    _seed_friction_entry(citations=[{"sentence": "s", "refs": []}])

    friction_ran = threading.Event()

    def cit_stub(snapshot, cancel_event, on_token=None):
        return [{"sentence": "s2", "refs": []}]  # non-None → commits → cascade fires

    def fr_stub(snapshot, cancel_event, on_token=None):
        friction_ran.set()

    cit_agent = thinking_agents.get_agent("citations")
    fr_agent = thinking_agents.get_agent("friction")
    assert cit_agent is not None and fr_agent is not None
    monkeypatch.setitem(cit_agent, "run", cit_stub)
    monkeypatch.setitem(fr_agent, "run", fr_stub)

    resp = tr_client.post("/transcripts/api/agent/citations/P01/regenerate")
    assert resp.status_code == 200

    _join_orchestrator_threads(transcripts_server._orchestrator)
    assert not friction_ran.is_set(), (
        "regenerating citations must not trigger the disabled friction agent"
    )
    assert "friction" not in transcripts_server._manifest["source_transcripts"]["P01"]


def test_summary_regenerate_marks_friction_stale(
    tr_client, _agent_state_clean, monkeypatch
):
    """Regression (M1): regenerating the summary invalidates friction (the new
    summary feeds the friction prompt), mirroring the summary-edit path."""
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    # Don't spawn real agent threads — we only assert the endpoint's synchronous
    # manifest mutation. The generic regenerate route triggers run_agent directly.
    monkeypatch.setattr(
        transcripts_server._orchestrator, "run_agent", lambda *a, **k: None
    )
    _seed_friction_entry(
        citations=[{"sentence": "s", "refs": []}],
        friction={"stale": False, "moments": []},
    )

    resp = tr_client.post("/transcripts/api/agent/summary/P01/regenerate")
    assert resp.status_code == 200
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    assert entry["friction"]["stale"] is True
    assert "summary" not in entry  # own field cleared (popped) before re-trigger
    assert "citations" not in entry  # citations invalidated alongside friction


def test_on_task_complete_registers_summary_before_disk_write(
    tr_client, _agent_state_clean, monkeypatch
):
    """Regression: when whisper finishes, the summary agent must read as
    in-flight (the UI's "generating" state) *before* the manifest disk write
    runs — not only after it. Otherwise the frontend can observe the task as
    completed with no agent running and stop polling until a manual reload.
    """
    _auto_run(monkeypatch, "summary", True)

    pid = "P01"
    completed_task = {
        "id": "tr_x",
        "participant": pid,
        "status": transcripts.TASK_STATUS_COMPLETED,
        "result": {
            "segments": [{"id": f"{pid}:0", "start": 0.0, "end": 1.0, "text": "hi"}],
            "language": "en",
            "model": "m",
            "source_file": "study_P01.mp4",
            "transcribed_at": "2026-06-18T00:00:00Z",
        },
    }

    class _FakeWorker:
        def get_all_tasks(self, include_partials=True):
            return [dict(completed_task)]

    monkeypatch.setattr(transcripts_server, "_worker", _FakeWorker())

    # When the (mocked) disk write runs, the summary agent must already be
    # registered as in-flight. This assertion fires while persist runs.
    persisted = {"flag": False}

    def _spy_save(*args, **kwargs):
        assert transcripts_server._orchestrator.is_generating(pid, "summary"), (
            "summary must be in-flight before the manifest disk write"
        )
        persisted["flag"] = True

    monkeypatch.setattr(transcripts, "save_transcripts_manifest", _spy_save)

    # Block the summary agent so its in-flight slot stays claimed while we assert.
    started = threading.Event()
    release = threading.Event()

    def _blocking_summary(snapshot, cancel_event, on_token=None):
        started.set()
        release.wait(2.0)

    summary_agent = thinking_agents.get_agent("summary")
    assert summary_agent is not None
    monkeypatch.setitem(summary_agent, "run", _blocking_summary)

    try:
        transcripts_server._on_task_complete()

        assert started.wait(2.0), "summary agent thread did not start"
        assert transcripts_server._orchestrator.is_generating(pid, "summary")
        assert persisted["flag"], "manifest persist did not run"
    finally:
        release.set()
        _join_orchestrator_threads(transcripts_server._orchestrator)


# ---------------------------------------------------------------------------
# Local-model download gating: GGUF download endpoints + /api/models surface
# ---------------------------------------------------------------------------


def test_llm_download_requires_model(tr_client):
    resp = tr_client.post("/transcripts/api/models/llm/download", json={})
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False


def test_llm_download_status_unknown_model(tr_client):
    resp = tr_client.get("/transcripts/api/models/llm/download-status?model=ghost:1b")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["found"] is False


def test_llm_download_starts_and_reports_success(tr_client, monkeypatch):
    import time

    import llm_client

    def _fake_pull(model, on_progress=None):
        if on_progress:
            on_progress({"status": "downloading", "total": 10, "completed": 5})
        return True

    monkeypatch.setattr(llm_client, "download_model", _fake_pull)
    transcripts_server._llm_downloads.clear()

    resp = tr_client.post(
        "/transcripts/api/models/llm/download", json={"model": "tiny:1b"}
    )
    assert resp.status_code == 200
    assert resp.get_json()["started"] is True

    # The download runs in a daemon thread; poll until it reports done.
    status = {}
    for _ in range(100):
        status = tr_client.get(
            "/transcripts/api/models/llm/download-status?model=tiny:1b"
        ).get_json()
        if status.get("found") and status.get("done"):
            break
        time.sleep(0.02)
    assert status["found"] is True
    assert status["done"] is True
    assert status["succeeded"] is True


def test_llm_download_reports_failure(tr_client, monkeypatch):
    import time

    import llm_client

    monkeypatch.setattr(
        llm_client, "download_model", lambda model, on_progress=None: False
    )
    transcripts_server._llm_downloads.clear()

    tr_client.post("/transcripts/api/models/llm/download", json={"model": "bad:1b"})
    status = {}
    for _ in range(100):
        status = tr_client.get(
            "/transcripts/api/models/llm/download-status?model=bad:1b"
        ).get_json()
        if status.get("found") and status.get("done"):
            break
        time.sleep(0.02)
    assert status["done"] is True
    assert status["succeeded"] is False
    assert status["error"]


def _models_dir(tmp_path, monkeypatch):
    import llm_client

    monkeypatch.setattr(llm_client.start_settings, "config_dir", lambda: tmp_path)
    directory = tmp_path / "models"
    directory.mkdir(parents=True, exist_ok=True)
    return directory


def test_llm_delete_removes_model_file(tr_client, tmp_path, monkeypatch):
    import llm_client

    directory = _models_dir(tmp_path, monkeypatch)
    (directory / "tiny.gguf").write_bytes(b"GGUF")
    monkeypatch.setattr(llm_client, "unload_model", lambda name: True)
    resp = tr_client.delete("/transcripts/api/models/llm/tiny")
    assert resp.status_code == 200
    assert resp.get_json()["deleted"] is True
    assert not (directory / "tiny.gguf").exists()


def test_llm_delete_symlink_keeps_target(tr_client, tmp_path, monkeypatch):
    """Deleting an external model unlinks; the ecosystem cache is untouched."""
    import llm_client

    directory = _models_dir(tmp_path, monkeypatch)
    external = tmp_path / "cache" / "big.gguf"
    external.parent.mkdir()
    external.write_bytes(b"GGUF-external")
    (directory / "big.gguf").symlink_to(external)
    monkeypatch.setattr(llm_client, "unload_model", lambda name: True)
    resp = tr_client.delete("/transcripts/api/models/llm/big")
    assert resp.status_code == 200
    assert not (directory / "big.gguf").is_symlink()
    assert external.read_bytes() == b"GGUF-external"


def test_llm_delete_unknown_model_404(tr_client, tmp_path, monkeypatch):
    _models_dir(tmp_path, monkeypatch)
    resp = tr_client.delete("/transcripts/api/models/llm/ghost")
    assert resp.status_code == 404


def test_llm_delete_refused_while_generating(tr_client, tmp_path, monkeypatch):

    directory = _models_dir(tmp_path, monkeypatch)
    (directory / "busy.gguf").write_bytes(b"GGUF")
    monkeypatch.setattr(
        transcripts_server._orchestrator, "busy_models", lambda: {"busy"}
    )
    resp = tr_client.delete("/transcripts/api/models/llm/busy")
    assert resp.status_code == 400
    assert "in use" in resp.get_json()["error"]
    assert (directory / "busy.gguf").exists()


def test_llm_start_returns_the_recorded_reason(tr_client, monkeypatch):
    import llm_client

    monkeypatch.setattr(llm_client, "is_installed", lambda: True)
    monkeypatch.setattr(llm_client, "start_server", lambda: False)
    monkeypatch.setattr(
        llm_client, "take_last_error", lambda: "AI server did not start within timeout."
    )
    resp = tr_client.post("/transcripts/api/models/llm/start", json={})
    assert resp.status_code == 400
    assert "timeout" in resp.get_json()["error"]


def test_api_models_includes_cached_and_agents(monkeypatch):
    import llm_client
    import server as server_mod

    monkeypatch.setattr(
        transcripts, "is_whisper_model_cached", lambda n=None: n == "base"
    )
    monkeypatch.setattr(
        llm_client,
        "list_models",
        lambda: [
            {"name": llm_client.model_name(config.LLM_SUMMARY_MODEL), "size_bytes": 0}
        ],
    )

    app = server_mod.build_combined_app()
    with app.test_client() as c:
        data = c.get("/api/models").get_json()

    assert data["ok"] is True
    whisper = data["whisper"]["models"]
    assert all("cached" in m for m in whisper)
    base = next(m for m in whisper if m["name"] == "base")
    assert base["cached"] is True
    tiny = next(m for m in whisper if m["name"] == "tiny")
    assert tiny["cached"] is False

    agents = data["llm"]["agents"]
    assert {a["key"] for a in agents} == {"summary", "citations", "friction", "report"}
    # The configured summary model is present in the faked models dir, and the
    # blank friction/report models resolve to it.
    assert all(a["installed"] for a in agents)


def _models_payload(monkeypatch, *, binary_present, server_answers):
    import llm_client
    import server as server_mod

    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)
    monkeypatch.setattr(llm_client, "is_installed", lambda: binary_present)
    monkeypatch.setattr(llm_client, "is_available", lambda: server_answers)
    monkeypatch.setattr(llm_client, "list_models", list)
    app = server_mod.build_combined_app()
    with app.test_client() as c:
        return c.get("/api/models").get_json()["llm"]


def test_api_models_separates_not_installed_from_not_running(monkeypatch):
    """`available` alone cannot tell the two apart, and they need opposite
    advice — telling someone who never installed the runtime to "start it" was the
    bug this field exists to fix."""
    missing = _models_payload(monkeypatch, binary_present=False, server_answers=False)
    assert missing["installed"] is False
    assert missing["available"] is False

    stopped = _models_payload(monkeypatch, binary_present=True, server_answers=False)
    assert stopped["installed"] is True
    assert stopped["available"] is False

    running = _models_payload(monkeypatch, binary_present=True, server_answers=True)
    assert running["installed"] is True
    assert running["available"] is True


def test_api_models_ships_install_guidance(monkeypatch):
    """The platform install commands used to reach only the terminal, which a
    desktop-bundle user never sees."""
    payload = _models_payload(monkeypatch, binary_present=False, server_answers=False)
    hint = payload["install_hint"]
    assert hint and all(isinstance(line, str) for line in hint)
    assert any("llama" in line.lower() for line in hint)


# ---- Completed-task merge semantics ----


class _CompletedTasksWorker:
    """Minimal worker stub exposing get_all_tasks for merge tests."""

    def __init__(self, tasks):
        self._tasks = tasks

    def get_all_tasks(self, include_partials=True):
        return self._tasks


def test_merge_completed_results_does_not_clobber_edited_segments(monkeypatch):
    """A completed task's frozen result is merged exactly once. A later persist
    must not re-apply its original segments over in-memory edits."""
    pid = "P01"
    task = {
        "id": "tr_abc123",
        "participant": pid,
        "status": transcripts.TASK_STATUS_COMPLETED,
        "result": {
            "segments": [{"id": "s0", "text": "original"}],
            "language": "en",
        },
    }
    monkeypatch.setattr(
        transcripts_server, "_manifest", {"source_transcripts": {}}, raising=False
    )
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([task])),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()

    transcripts_server._merge_completed_results_locked()
    src = transcripts_server._manifest["source_transcripts"]
    assert src[pid]["segments"][0]["text"] == "original"
    assert "tr_abc123" in transcripts_server._merged_task_ids

    # Simulate an in-memory edit to the segments, then persist again.
    src[pid]["segments"][0]["text"] = "edited"
    transcripts_server._merge_completed_results_locked()

    # The edit survives — the task is not re-merged.
    assert src[pid]["segments"][0]["text"] == "edited"


def test_corrected_lines_have_ids_before_the_save(monkeypatch):
    """The first agent reads a new transcript before the save; its lines are cached."""
    task = {
        "id": "tr_new",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_COMPLETED,
        "result": {"segments": [{"start": 0.0, "end": 1.0, "text": "teh end"}]},
    }
    corrections = [{"id": "c1", "from": "teh", "to": "the"}]
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {"source_transcripts": {}, "corrections": corrections},
    )
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([task])),
    )
    transcripts_server._merged_task_ids.clear()

    transcripts_server._merge_completed_results_locked()

    raw = transcripts_server._manifest["source_transcripts"]["P01"]["segments"]
    shown = transcripts_server._corrected_segments("P01", raw, corrections)
    assert [(s["id"], s["text"]) for s in shown] == [("P01:0", "the end")]


def test_merge_completed_results_new_task_wins(monkeypatch):
    """Re-transcription mints a new task id, so its fresh segments merge once
    and overwrite the previous result."""
    pid = "P01"
    old = {
        "id": "tr_old",
        "participant": pid,
        "status": transcripts.TASK_STATUS_COMPLETED,
        "result": {"segments": [{"id": "s0", "text": "old"}]},
    }
    monkeypatch.setattr(
        transcripts_server, "_manifest", {"source_transcripts": {}}, raising=False
    )
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([old])),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()
    transcripts_server._merge_completed_results_locked()

    new = {
        "id": "tr_new",
        "participant": pid,
        "status": transcripts.TASK_STATUS_COMPLETED,
        "result": {"segments": [{"id": "s0", "text": "new"}]},
    }
    transcripts_server._worker = cast(
        "transcripts.TranscriptWorker", _CompletedTasksWorker([old, new])
    )
    transcripts_server._merge_completed_results_locked()

    assert (
        transcripts_server._manifest["source_transcripts"][pid]["segments"][0]["text"]
        == "new"
    )


def test_on_task_complete_refreshes_agents_on_retranscription(monkeypatch):
    """A re-transcription (new task id) for a participant who already has AI
    outputs must clear those outputs and re-run the agent chain, not leave
    them stale against the old transcript."""
    pid = "P01"
    # Participant already has a full set of AI outputs from a prior run.
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {
            "source_transcripts": {
                pid: {
                    "segments": [{"id": "s0", "text": "old"}],
                    "summary": {"paragraph": "stale"},
                    "citations": {"claims": []},
                    "friction": {"moments": []},
                }
            }
        },
        raising=False,
    )
    new_task = {
        "id": "tr_new",
        "participant": pid,
        "status": transcripts.TASK_STATUS_COMPLETED,
        "result": {"segments": [{"id": "s0", "text": "fresh"}]},
    }
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([new_task])),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()

    chained: list[str] = []
    monkeypatch.setattr(
        transcripts_server._orchestrator, "run_chain", lambda p: chained.append(p)
    )
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)

    transcripts_server._on_task_complete()

    entry = transcripts_server._manifest["source_transcripts"][pid]
    # New segments merged; stale agent outputs cleared.
    assert entry["segments"][0]["text"] == "fresh"
    for agent in thinking_agents.AGENTS:
        assert agent["manifest_field"] not in entry
    # Chain re-run for the participant.
    assert chained == [pid]


@pytest.mark.parametrize(
    ("created_by", "required", "redaction", "ai_on", "model", "queued"),
    [
        ("agent:claude", True, None, True, True, True),
        ("agent:claude", False, None, True, True, False),
        ("", True, None, True, True, False),
        ("agent:claude", True, {"enabled": False}, True, True, False),
        ("agent:claude", True, None, False, True, False),
        ("agent:claude", True, None, True, False, False),
        # The researcher's own switch still queues it, whoever transcribed.
        ("", False, {"enabled": True}, True, True, True),
    ],
)
def test_an_agent_transcription_gets_a_redact_pass_while_required(
    monkeypatch, created_by, required, redaction, ai_on, model, queued
):
    pid = "P01"
    entry: dict = {} if redaction is None else {"redaction": redaction}
    monkeypatch.setattr(
        transcripts_server, "_manifest", {"source_transcripts": {pid: entry}}
    )
    task = {
        "id": "tr_agent",
        "participant": pid,
        "status": transcripts.TASK_STATUS_COMPLETED,
        "result": {"segments": [{"id": "s0", "text": "fresh"}]},
    }
    if created_by:
        task["created_by"] = created_by
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([task])),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()
    monkeypatch.setattr(transcripts_server, "_pending_chain_pids", [])
    monkeypatch.setattr(transcripts_server, "_agent_transcribed", set())
    monkeypatch.setattr(config, "REQUIRE_REDACTION_FOR_AGENTS", required)
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", False)
    monkeypatch.setattr(config, "AI_ENABLED", ai_on)
    monkeypatch.setattr(transcripts_server, "_redact_model_ready", lambda: model)
    redacts: list[str] = []
    monkeypatch.setattr(
        transcripts_server,
        "_enqueue_redact_task",
        lambda p, _entry: redacts.append(p),
    )
    monkeypatch.setattr(transcripts_server._orchestrator, "run_chain", lambda p: None)
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)

    transcripts_server._on_task_complete()

    assert redacts == ([pid] if queued else [])
    assert transcripts_server._agent_transcribed == set()


class TestMediaRouteFollowsTheInputDir:
    """``/media/<file>`` must resolve the input directory per request.

    The Start overlay sets the input directory through ``POST /api/dirs``, which
    moves ``config.INPUT_DIR`` without re-running ``_init_transcripts_state``.
    While the route served a snapshot taken at init, choosing a directory in the
    overlay left the page listing participants from the new one while every
    video 404'd — with the page's own ``?v=`` mtime proving the file was there.
    """

    def test_serves_from_the_directory_chosen_after_startup(
        self, tr_client, tmp_path, monkeypatch
    ):
        first = tmp_path / "before"
        first.mkdir()
        (first / "study_P01.mp4").write_bytes(b"first")
        monkeypatch.setattr(config, "INPUT_DIR", str(first))
        assert tr_client.get("/transcripts/media/study_P01.mp4").status_code == 200

        # The user picks a different folder in the Start overlay.
        second = tmp_path / "after"
        second.mkdir()
        (second / "study_P02.mp4").write_bytes(b"second")
        monkeypatch.setattr(config, "INPUT_DIR", str(second))

        assert tr_client.get("/transcripts/media/study_P02.mp4").status_code == 200
        # ...and the old directory is no longer served.
        assert tr_client.get("/transcripts/media/study_P01.mp4").status_code == 404

    def test_serves_after_the_very_first_directory_choice(
        self, tr_client, tmp_path, monkeypatch
    ):
        """The shape every desktop launch hits.

        Nothing configures an input directory before the Start overlay does, so
        ``get_effective_input_dir()`` falls back to ``Path.cwd()`` — which
        ``cli.main()`` has chdir'd to the folder holding the app. Snapshotting
        that gave the media route a directory that exists but holds no videos,
        so the first transcription's playback 404'd rather than reporting a
        missing configuration.
        """
        monkeypatch.setattr(config, "INPUT_DIR", "")
        chosen = tmp_path / "chosen"
        chosen.mkdir()
        (chosen / "study_P03.mp4").write_bytes(b"chosen")
        monkeypatch.setattr(config, "INPUT_DIR", str(chosen))
        assert tr_client.get("/transcripts/media/study_P03.mp4").status_code == 200


def test_reinit_stops_previous_worker(tmp_path, monkeypatch):
    """An output-folder move re-inits the blueprint and must retire the worker.

    Left alive, its on_task_complete resolves the module globals at call time
    and would merge the old study's segments into the new study's manifest —
    and every move would leak a live worker thread.
    """
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
    monkeypatch.setattr(transcripts_server, "_worker", None)
    monkeypatch.setattr(transcripts_server, "_manifest", {})
    monkeypatch.setattr(transcripts_server, "_participants", [])

    transcripts_server._init_transcripts_state()
    first = transcripts_server._worker
    assert first is not None
    try:
        transcripts_server._init_transcripts_state()
        second = transcripts_server._worker
        assert second is not first
        assert first.on_task_complete is None
        assert first._running is False
    finally:
        if transcripts_server._worker is not None:
            transcripts_server._worker.stop(join_timeout=2.0)


def test_reinit_invalidates_the_corrected_segments_cache(tmp_path, monkeypatch):
    """Participant ids repeat across studies; the memo is keyed on the id.

    Without the version bump a folder move served the previous study's corrected text
    for the new study's P01, zipped against the new raw segments.
    """
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
    monkeypatch.setattr(transcripts_server, "_worker", None)
    monkeypatch.setattr(transcripts_server, "_manifest", {})
    monkeypatch.setattr(transcripts_server, "_participants", [])

    old = [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "old study"}]
    transcripts_server._corrected_segments("P01", old, [])
    assert "P01" in transcripts_server._corrected_cache

    try:
        transcripts_server._init_transcripts_state()
        assert transcripts_server._corrected_cache == {}
        new = [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "new study"}]
        assert transcripts_server._corrected_segments("P01", new, [])[0]["text"] == (
            "new study"
        )
    finally:
        if transcripts_server._worker is not None:
            transcripts_server._worker.stop(join_timeout=2.0)


def test_marks_resolve_by_segment_id_not_index(tr_client):
    """A mark follows its segment's stable id, never its list position.

    The segment carrying id "P01:2" sits at index 0 here; positional
    resolution would return the wrong row (or ship wrong times to Clip
    Marked Lines), by-id resolution finds it regardless of position.
    """
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [
            {"id": "P01:2", "start": 20.0, "end": 21.0, "text": "late"},
            {"id": "P01:0", "start": 0.0, "end": 1.0, "text": "early"},
        ],
    }
    transcripts_server._manifest["marks"] = [
        {
            "id": "m_1",
            "segment_id": "P01:2",
            "category": "friction",
            "label": None,
            "severity": None,
            "created": "2026-01-01T00:00:00+00:00",
        },
        # In numeric range as an index (2 segments would cover idx 1), but no
        # segment carries this id — must resolve invalid, not to index 1.
        {
            "id": "m_2",
            "segment_id": "P01:1",
            "category": "friction",
            "label": None,
            "severity": None,
            "created": "2026-01-01T00:00:00+00:00",
        },
    ]
    marks = tr_client.get("/transcripts/api/marks").get_json()["marks"]
    by_id = {m["id"]: m for m in marks}
    assert by_id["m_1"]["valid"] is True
    assert by_id["m_1"]["text"] == "late"
    assert by_id["m_1"]["start"] == 20.0
    assert by_id["m_2"]["valid"] is False


def test_retranscription_merge_drops_pre_run_marks(monkeypatch, tmp_path):
    """Replacing a transcript invalidates marks made against the old one.

    The fresh save mints the same "{pid}:{index}" ids again, so old marks
    would silently re-point at new content. Marks created after the task
    started (streaming-era marks on the new transcript) survive; other
    participants' marks are untouched.
    """
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {
            "source_transcripts": {
                "P01": {
                    "segments": [
                        {"id": "P01:0", "start": 0.0, "end": 1.0, "text": "old"}
                    ]
                },
            },
            "corrections": [],
            "marks": [
                {
                    "id": "m_old",
                    "segment_id": "P01:0",
                    "created": "2026-01-01T00:00:00+00:00",
                },
                {
                    "id": "m_live",
                    "segment_id": "P01:1",
                    "created": "2026-03-01T12:00:00+00:00",
                },
                {
                    # Made on the old transcript while the re-run sat queued.
                    "id": "m_queued",
                    "segment_id": "P01:2",
                    "created": "2026-03-01T03:00:00+00:00",
                },
                {
                    "id": "m_other",
                    "segment_id": "P02:0",
                    "created": "2026-01-01T00:00:00+00:00",
                },
            ],
        },
    )
    monkeypatch.setattr(transcripts_server, "_merged_task_ids", set())
    monkeypatch.setattr(transcripts_server, "_pending_chain_pids", [])
    task = {
        "id": "tr_rerun001",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_COMPLETED,
        "created_at": "2026-03-01T00:00:00+00:00",
        "started_at": "2026-03-01T06:00:00+00:00",
        "result": {"segments": [{"start": 0.0, "end": 2.0, "text": "new"}]},
    }
    monkeypatch.setattr(transcripts_server, "_worker", _CompletedTasksWorker([task]))

    with transcripts_server._manifest_lock:
        merged = transcripts_server._merge_completed_results_locked()

    assert merged == ["P01"]
    remaining = {m["id"] for m in transcripts_server._manifest["marks"]}
    assert remaining == {"m_live", "m_other"}


def test_corrected_cache_generation_mismatch_recomputes(monkeypatch):
    """A reader whose snapshot predates a segment-list replacement must not be
    served the entry a *newer* snapshot cached under the current version —
    that zipped old raw segments against new corrected text."""
    monkeypatch.setattr(transcripts_server, "_corrected_cache", {})
    monkeypatch.setattr(transcripts_server, "_corrections_version", 5)
    old_segments = [{"start": 0.0, "end": 1.0, "text": "old"}]
    new_segments = [{"start": 0.0, "end": 1.0, "text": "new"}]

    # A current-generation reader populates the cache.
    out_new = transcripts_server._corrected_segments("P01", new_segments, [], version=5)
    assert out_new[0]["text"] == "new"
    # A reader holding a pre-replacement snapshot recomputes from its own
    # segments instead of hitting the newer cache entry...
    out_old = transcripts_server._corrected_segments("P01", old_segments, [], version=4)
    assert out_old[0]["text"] == "old"
    # ...and does not poison the cache for current-generation readers.
    again = transcripts_server._corrected_segments("P01", new_segments, [], version=5)
    assert again[0]["text"] == "new"


def test_regenerate_stops_in_flight_dependents(
    tr_client, _agent_state_clean, monkeypatch
):
    """A citations run computed from the summary being regenerated must be
    aborted, or its result commits after the clear, reads as current, and
    blocks the fresh chain from re-running it."""
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    monkeypatch.setattr(
        transcripts_server._orchestrator, "run_agent", lambda *a, **k: None
    )
    _seed_friction_entry(citations=None, friction=None)
    # Mark citations as in flight for P01 (as if it were mid-run off the old
    # summary) and hand it a cancel event to observe.
    evt = threading.Event()
    transcripts_server._orchestrator._in_flight["citations"].add("P01")
    transcripts_server._orchestrator._cancel_events["citations"]["P01"] = evt

    resp = tr_client.post("/transcripts/api/agent/summary/P01/regenerate")
    assert resp.status_code == 200
    assert evt.is_set(), "in-flight dependent must be cancelled"
    assert "P01" not in transcripts_server._orchestrator._in_flight["citations"]


def test_invalidate_dependents_matches_on_agent_keys(monkeypatch):
    """depends_on holds agent *keys*; an agent whose key differs from its
    manifest_field must still have its dependents invalidated."""
    fake_agents = [
        cast(
            thinking_agents.Agent,
            {
                "key": "themes",
                "manifest_field": "theme_analysis",
                "depends_on": [],
                "on_upstream_change": "clear",
            },
        ),
        cast(
            thinking_agents.Agent,
            {
                "key": "digest",
                "manifest_field": "digest_result",
                "depends_on": ["themes"],
                "on_upstream_change": "clear",
            },
        ),
    ]
    monkeypatch.setattr(thinking_agents, "AGENTS", fake_agents)
    entry = {"theme_analysis": "old", "digest_result": "derived"}
    transcripts_server._invalidate_dependents(entry, fake_agents[0])
    assert "digest_result" not in entry


def test_corrections_add_rejects_non_string_fields(tr_client):
    resp = tr_client.post(
        "/transcripts/api/corrections", json={"from": None, "to": "x"}
    )
    assert resp.status_code == 400


# ---- Speaker attribution -----------------------------------------------------


class _SpeakersWorker:
    """Capture-only worker with the task-list/cancel surface the routes use."""

    is_alive = True

    def __init__(self, tasks=None):
        self.enqueued: list[dict] = []
        self.tasks = list(tasks or [])
        self.cancelled: list[str] = []

    def enqueue(self, task):
        self.enqueued.append(task)
        self.tasks.append(task)

    def get_all_tasks(self, include_partials=True):
        return list(self.tasks)

    def cancel(self, task_id):
        self.cancelled.append(task_id)
        return True


def _seed_speakers(monkeypatch, tmp_path, entry, worker=None):
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {"source_transcripts": {"P01": entry}, "corrections": [], "marks": []},
    )
    transcripts_server._participants = [
        {
            "id": "P01",
            "video_paths": [str(tmp_path / "study_P01.mp4")],
            "has_video": True,
        }
    ]
    worker = worker or _SpeakersWorker()
    transcripts_server._worker = cast("transcripts.TranscriptWorker", worker)
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)
    monkeypatch.setattr(config, "DEBUGGING", True)
    return worker


def _labelled_entry():
    return {
        "segments": [
            {"id": "P01:0", "start": 0, "end": 1, "text": "a", "speaker": "1"},
            {"id": "P01:1", "start": 1, "end": 2, "text": "b", "speaker": "2"},
        ],
        "speakers": {"enabled": True, "labels": {"1": "Mod"}, "count": 2},
        "transcribed_at": "2026-01-01T00:00:00+00:00",
        "audio_index": 0,
    }


def test_speakers_enable_enqueues_task_for_unlabelled_transcript(
    tr_client, monkeypatch, tmp_path
):
    entry = {
        "segments": [{"id": "P01:0", "start": 0, "end": 1, "text": "a"}],
        "audio_index": 1,
    }
    worker = _seed_speakers(monkeypatch, tmp_path, entry)
    resp = tr_client.put("/transcripts/api/speakers/P01", json={"enabled": True})
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["speakers"]["enabled"] is True
    assert body["task"]["kind"] == "speakers"
    task = worker.enqueued[0]
    assert task["kind"] == "speakers"
    assert task["audio_index"] == 1
    assert task["segments"][0]["id"] == "P01:0"
    assert entry["speakers"] == {"enabled": True, "labels": {}, "count": 0}


def test_speakers_enable_without_segments_persists_choice_only(
    tr_client, monkeypatch, tmp_path
):
    worker = _seed_speakers(monkeypatch, tmp_path, {})
    resp = tr_client.put("/transcripts/api/speakers/P01", json={"enabled": True})
    assert resp.status_code == 200
    assert resp.get_json()["task"] is None
    assert worker.enqueued == []
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    assert entry["speakers"]["enabled"] is True
    assert "segments" not in entry


def test_speakers_enable_already_labelled_does_not_requeue(
    tr_client, monkeypatch, tmp_path
):
    worker = _seed_speakers(monkeypatch, tmp_path, _labelled_entry())
    resp = tr_client.put("/transcripts/api/speakers/P01", json={"enabled": True})
    assert resp.status_code == 200
    assert worker.enqueued == []
    assert resp.get_json()["speakers"]["labels"] == {"1": "Mod"}


def test_speakers_enable_without_model_is_409(tr_client, monkeypatch, tmp_path):
    _seed_speakers(monkeypatch, tmp_path, _labelled_entry())
    monkeypatch.setattr(config, "DEBUGGING", False)
    import speakers

    monkeypatch.setattr(speakers, "is_speaker_model_available", lambda: False)
    resp = tr_client.put("/transcripts/api/speakers/P01", json={"enabled": True})
    assert resp.status_code == 409


def test_speakers_rejects_non_bool(tr_client, monkeypatch, tmp_path):
    _seed_speakers(monkeypatch, tmp_path, _labelled_entry())
    resp = tr_client.put("/transcripts/api/speakers/P01", json={"enabled": "yes"})
    assert resp.status_code == 400


def test_speakers_disable_strips_labels_and_cancels(tr_client, monkeypatch, tmp_path):
    entry = _labelled_entry()
    live = {
        "id": "sp_live",
        "kind": "speakers",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_RUNNING,
    }
    worker = _seed_speakers(monkeypatch, tmp_path, entry, _SpeakersWorker([live]))
    before = transcripts_server._corrections_version
    resp = tr_client.put("/transcripts/api/speakers/P01", json={"enabled": False})
    assert resp.status_code == 200
    assert resp.get_json()["speakers"] == {
        "enabled": False,
        "count": 2,
        "labels": {"1": "Mod"},
        "error": None,
    }
    assert all("speaker" not in s for s in entry["segments"])
    # Renames and the stripped ids survive the off/on round trip.
    assert entry["speakers"] == {
        "enabled": False,
        "labels": {"1": "Mod"},
        "count": 2,
        "stash": {"assignments": {"P01:0": "1", "P01:1": "2"}, "manual": []},
    }
    assert worker.cancelled == ["sp_live"]
    assert transcripts_server._corrections_version > before


def test_reenable_remaps_permuted_ids_onto_the_stash(tr_client, monkeypatch, tmp_path):
    """Off then on: a pass that swaps cluster ids must not move a rename."""
    entry = _labelled_entry()
    entry["segments"][1]["speaker_manual"] = True
    _seed_speakers(monkeypatch, tmp_path, entry)
    assert (
        tr_client.put(
            "/transcripts/api/speakers/P01", json={"enabled": False}
        ).status_code
        == 200
    )
    assert (
        tr_client.put(
            "/transcripts/api/speakers/P01", json={"enabled": True}
        ).status_code
        == 200
    )
    assert entry["speakers"]["stash"]["manual"] == ["P01:1"]
    # The second pass numbers the same two voices the other way round.
    transcripts_server._apply_speaker_result(
        entry,
        {
            "segments": [
                {"id": "P01:0", "speaker": "2"},
                {"id": "P01:1", "speaker": "1"},
            ],
            "speakers": {"enabled": True, "labels": {}, "count": 2},
        },
    )
    assert [s["speaker"] for s in entry["segments"]] == ["1", "2"]
    assert entry["segments"][1]["speaker_manual"] is True
    assert entry["speakers"]["labels"] == {"1": "Mod"}
    assert "stash" not in entry["speakers"]


def test_speakers_regenerate_resets_labels_and_enqueues(
    tr_client, monkeypatch, tmp_path
):
    entry = _labelled_entry()
    worker = _seed_speakers(monkeypatch, tmp_path, entry)
    resp = tr_client.post("/transcripts/api/speakers/P01/regenerate")
    assert resp.status_code == 200
    assert resp.get_json()["task"]["kind"] == "speakers"
    assert entry["speakers"]["labels"] == {"1": "Mod"}, "renames survive a re-run"
    assert entry["speakers"]["enabled"] is True
    assert len(worker.enqueued) == 1


def test_speakers_regenerate_without_transcript_is_404(
    tr_client, monkeypatch, tmp_path
):
    _seed_speakers(monkeypatch, tmp_path, {})
    assert tr_client.post("/transcripts/api/speakers/P01/regenerate").status_code == 404


def test_speakers_stop_cancels_live_tasks(tr_client, monkeypatch, tmp_path):
    live = {
        "id": "sp_live",
        "kind": "speakers",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_QUEUED,
    }
    done = {
        "id": "sp_done",
        "kind": "speakers",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_COMPLETED,
    }
    worker = _seed_speakers(
        monkeypatch, tmp_path, _labelled_entry(), _SpeakersWorker([live, done])
    )
    resp = tr_client.post("/transcripts/api/speakers/P01/stop")
    assert resp.get_json()["stopped"] is True
    assert worker.cancelled == ["sp_live"]


def test_speakers_labels_rename_reset_and_validate(tr_client, monkeypatch, tmp_path):
    entry = _labelled_entry()
    _seed_speakers(monkeypatch, tmp_path, entry)
    resp = tr_client.put(
        "/transcripts/api/speakers/P01/labels", json={"2": "  Participant  ", "1": ""}
    )
    assert resp.status_code == 200
    assert resp.get_json()["speakers"]["labels"] == {"2": "Participant"}
    assert entry["speakers"]["labels"] == {"2": "Participant"}
    long = "x" * 100
    resp = tr_client.put("/transcripts/api/speakers/P01/labels", json={"1": long})
    assert len(resp.get_json()["speakers"]["labels"]["1"]) == 40
    assert (
        tr_client.put(
            "/transcripts/api/speakers/P01/labels", json={"3": "Nope"}
        ).status_code
        == 400
    )
    assert (
        tr_client.put("/transcripts/api/speakers/P01/labels", json={"1": 5}).status_code
        == 400
    )


def test_speakers_labels_require_enabled(tr_client, monkeypatch, tmp_path):
    entry = _labelled_entry()
    entry["speakers"] = {"enabled": False}
    _seed_speakers(monkeypatch, tmp_path, entry)
    resp = tr_client.put("/transcripts/api/speakers/P01/labels", json={"1": "Mod"})
    assert resp.status_code == 404


def test_transcript_payload_carries_speakers(tr_client, monkeypatch, tmp_path):
    _seed_speakers(monkeypatch, tmp_path, _labelled_entry())
    body = tr_client.get("/transcripts/api/transcript/P01").get_json()
    assert [s["speaker"] for s in body["segments"]] == ["1", "2"]
    assert body["speakers"]["labels"] == {"1": "Mod"}
    assert body["speakers"]["count"] == 2
    assert body["speakers"]["enabled"] is True


def test_participants_payload_carries_speakers_summary(
    tr_client, monkeypatch, tmp_path
):
    _seed_speakers(monkeypatch, tmp_path, _labelled_entry())
    body = tr_client.get("/transcripts/api/participants").get_json()
    assert body["speaker_model"] is True
    p01 = body["participants"][0]
    assert p01["speakers"]["enabled"] is True
    assert p01["speakers"]["count"] == 2
    # An unset participant reports None so the pill can fall back to the global.
    transcripts_server._manifest["source_transcripts"]["P01"].pop("speakers")
    body = tr_client.get("/transcripts/api/participants").get_json()
    assert body["participants"][0]["speakers"]["enabled"] is None


def test_vtt_emits_voice_tags(tr_client, monkeypatch, tmp_path):
    _seed_speakers(monkeypatch, tmp_path, _labelled_entry())
    text = tr_client.get("/transcripts/api/vtt/P01").get_data(as_text=True)
    assert "<v Mod>a" in text
    assert "<v Speaker 2>b" in text


def test_search_results_carry_speaker_names(tr_client, monkeypatch, tmp_path):
    _seed_speakers(monkeypatch, tmp_path, _labelled_entry())
    body = tr_client.get("/transcripts/api/search?q=a").get_json()
    hit = body["results"][0]
    assert hit["speaker"] == "1"
    assert hit["speaker_name"] == "Mod"


def test_transcribe_status_reports_task_kind(tr_client, monkeypatch, tmp_path):
    live = transcripts.create_speakers_task("P01", ["/v.mp4"], [])
    live.update(status=transcripts.TASK_STATUS_RUNNING, progress=0.4, phase="diarizing")
    _seed_speakers(monkeypatch, tmp_path, _labelled_entry(), _SpeakersWorker([live]))
    body = tr_client.get("/transcripts/api/transcribe/status").get_json()
    assert body["tasks"][0]["kind"] == "speakers"
    assert body["tasks"][0]["phase"] == "diarizing"


@pytest.mark.parametrize(
    ("block", "global_on", "expected"),
    [
        (None, False, False),
        (None, True, True),
        ({"enabled": True}, False, True),
        ({"enabled": False}, True, False),
    ],
)
def test_transcribe_resolves_diarize_per_participant(
    tr_client, monkeypatch, tmp_path, block, global_on, expected
):
    entry = {} if block is None else {"speakers": block}
    worker = _seed_speakers(monkeypatch, tmp_path, entry)
    monkeypatch.setattr(config, "TRANSCRIBE_SPEAKERS", global_on)
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)
    resp = tr_client.post(
        "/transcripts/api/transcribe", json={"participants": ["P01"], "force": True}
    )
    assert resp.status_code == 200
    assert worker.enqueued[0]["diarize"] is expected


def test_transcribe_explicit_opt_in_without_model_is_409(
    tr_client, monkeypatch, tmp_path
):
    _seed_speakers(monkeypatch, tmp_path, {"speakers": {"enabled": True}})
    monkeypatch.setattr(config, "DEBUGGING", False)
    import speakers

    monkeypatch.setattr(speakers, "is_speaker_model_available", lambda: False)
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)
    resp = tr_client.post(
        "/transcripts/api/transcribe", json={"participants": ["P01"], "force": True}
    )
    assert resp.status_code == 409


def test_transcribe_global_default_without_model_silently_skips(
    tr_client, monkeypatch, tmp_path
):
    worker = _seed_speakers(monkeypatch, tmp_path, {})
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(config, "TRANSCRIBE_SPEAKERS", True)
    import speakers

    monkeypatch.setattr(speakers, "is_speaker_model_available", lambda: False)
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)
    resp = tr_client.post(
        "/transcripts/api/transcribe", json={"participants": ["P01"], "force": True}
    )
    assert resp.status_code == 200
    assert worker.enqueued[0]["diarize"] is False


def test_merge_speakers_task_copies_labels_by_id_without_agent_reset(monkeypatch):
    pid = "P01"
    entry = {
        "segments": [
            {"id": "P01:0", "text": "a"},
            {"id": "P01:1", "text": "b"},
            {"id": "P01:2", "text": "c"},
        ],
        "speakers": {"enabled": True, "labels": {}, "count": 0},
        "summary": {"paragraph": "keep"},
        "transcribed_at": "then",
    }
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {
            "source_transcripts": {pid: entry},
            "marks": [{"segment_id": "P01:1", "created": "0000"}],
        },
        raising=False,
    )
    task = {
        "id": "sp_done",
        "kind": "speakers",
        "participant": pid,
        "status": transcripts.TASK_STATUS_COMPLETED,
        "created_at": "9999",
        "transcribed_at": "then",
        "result": {
            "segments": [
                {"id": "P01:0", "text": "a", "speaker": "1"},
                {"id": "P01:1", "text": "b", "speaker": "2"},
                {"id": "P01:9", "text": "gone", "speaker": "1"},
            ],
            "speakers": {"enabled": True, "labels": {}, "count": 2},
        },
    }
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([task])),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()
    # A leftover transcription pid would pop the agent fields below.
    monkeypatch.setattr(transcripts_server, "_pending_chain_pids", [])
    chained: list[str] = []
    monkeypatch.setattr(
        transcripts_server._orchestrator, "run_chain", lambda p: chained.append(p)
    )
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)
    before = transcripts_server._corrections_version

    transcripts_server._on_task_complete()

    assert [s.get("speaker") for s in entry["segments"]] == ["1", "2", None]
    assert entry["speakers"]["count"] == 2
    assert entry["summary"] == {"paragraph": "keep"}
    assert entry["transcribed_at"] == "then"
    assert transcripts_server._manifest["marks"], "marks must survive a speaker pass"
    assert chained == []
    assert transcripts_server._corrections_version > before
    assert "sp_done" in transcripts_server._merged_task_ids


def test_merge_drops_speakers_from_before_a_retranscription(monkeypatch):
    """Labels computed on the old transcript must not land on re-minted ids."""
    entry = {
        "segments": [{"id": "P01:0", "text": "new words"}],
        "speakers": {"enabled": True, "labels": {}, "count": 0},
        "transcribed_at": "second run",
    }
    monkeypatch.setattr(
        transcripts_server, "_manifest", {"source_transcripts": {"P01": entry}}
    )
    task = {
        "id": "sp_stale",
        "kind": "speakers",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_COMPLETED,
        "transcribed_at": "first run",
        "result": {
            "segments": [{"id": "P01:0", "text": "old words", "speaker": "2"}],
            "speakers": {"enabled": True, "labels": {}, "count": 2},
        },
    }
    monkeypatch.setattr(transcripts_server, "_worker", _CompletedTasksWorker([task]))
    monkeypatch.setattr(transcripts_server, "_merged_task_ids", set())
    monkeypatch.setattr(transcripts_server, "_pending_chain_pids", [])

    with transcripts_server._manifest_lock:
        transcripts_server._merge_completed_results_locked()

    assert "speaker" not in entry["segments"][0]
    assert entry["speakers"]["count"] == 0
    assert "sp_stale" in transcripts_server._merged_task_ids


def test_speakers_segment_override_and_new_speaker(tr_client, monkeypatch, tmp_path):
    entry = _labelled_entry()
    _seed_speakers(monkeypatch, tmp_path, entry)
    before = transcripts_server._corrections_version
    resp = tr_client.put(
        "/transcripts/api/speakers/P01/segment",
        json={"segment_id": "P01:0", "speaker": "2"},
    )
    assert resp.status_code == 200
    assert resp.get_json()["speaker"] == "2"
    assert entry["segments"][0]["speaker"] == "2"
    assert entry["segments"][0]["speaker_manual"] is True
    assert transcripts_server._corrections_version > before
    # count + 1 introduces a new speaker; count + 2 does not exist.
    resp = tr_client.put(
        "/transcripts/api/speakers/P01/segment",
        json={"segment_id": "P01:1", "speaker": "3"},
    )
    assert resp.status_code == 200
    assert entry["speakers"]["count"] == 3
    assert resp.get_json()["speakers"]["count"] == 3
    assert (
        tr_client.put(
            "/transcripts/api/speakers/P01/segment",
            json={"segment_id": "P01:1", "speaker": "5"},
        ).status_code
        == 400
    )
    assert (
        tr_client.put(
            "/transcripts/api/speakers/P01/segment",
            json={"segment_id": "P01:9", "speaker": "1"},
        ).status_code
        == 404
    )
    assert (
        tr_client.put(
            "/transcripts/api/speakers/P01/segment",
            json={"segment_id": "P01:1", "speaker": "x"},
        ).status_code
        == 400
    )


def test_speakers_segment_override_requires_enabled(tr_client, monkeypatch, tmp_path):
    entry = _labelled_entry()
    entry["speakers"] = {"enabled": False}
    _seed_speakers(monkeypatch, tmp_path, entry)
    resp = tr_client.put(
        "/transcripts/api/speakers/P01/segment",
        json={"segment_id": "P01:0", "speaker": "1"},
    )
    assert resp.status_code == 404


def test_merge_speakers_task_remaps_ids_and_keeps_manual_lines(monkeypatch):
    pid = "P01"
    entry = {
        "segments": [
            {"id": "P01:0", "text": "a", "speaker": "1"},
            {"id": "P01:1", "text": "b", "speaker": "1"},
            {"id": "P01:2", "text": "c", "speaker": "2"},
            {"id": "P01:3", "text": "d", "speaker": "2", "speaker_manual": True},
        ],
        "speakers": {"enabled": True, "labels": {"1": "Moderator"}, "count": 2},
    }
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {"source_transcripts": {pid: entry}, "marks": []},
        raising=False,
    )
    # The fresh run swapped the cluster ids and put the manual line on "1".
    task = {
        "id": "sp_again",
        "kind": "speakers",
        "participant": pid,
        "status": transcripts.TASK_STATUS_COMPLETED,
        "created_at": "9999",
        "result": {
            "segments": [
                {"id": "P01:0", "speaker": "2"},
                {"id": "P01:1", "speaker": "2"},
                {"id": "P01:2", "speaker": "1"},
                {"id": "P01:3", "speaker": "1"},
            ],
            "speakers": {"enabled": True, "labels": {}, "count": 2},
        },
    }
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([task])),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)

    transcripts_server._on_task_complete()

    assert [s["speaker"] for s in entry["segments"]] == ["1", "1", "2", "2"]
    assert entry["segments"][3]["speaker_manual"] is True
    assert entry["speakers"]["labels"] == {"1": "Moderator"}
    assert entry["speakers"]["count"] == 2


def test_disable_speakers_is_not_undone_by_a_late_result(
    tr_client, monkeypatch, tmp_path
):
    """A completed-but-unmerged speakers task must not flip the switch back on."""
    entry = _labelled_entry()
    late = {
        "id": "sp_late",
        "kind": "speakers",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_COMPLETED,
        "created_at": "9999",
        "result": {
            "segments": [
                {"id": "P01:0", "speaker": "1"},
                {"id": "P01:1", "speaker": "2"},
            ],
            "speakers": {"enabled": True, "labels": {}, "count": 2},
        },
    }
    _seed_speakers(monkeypatch, tmp_path, entry, _SpeakersWorker([late]))
    transcripts_server._merged_task_ids.clear()
    resp = tr_client.put("/transcripts/api/speakers/P01", json={"enabled": False})
    assert resp.status_code == 200
    # The disable path persisted (and so merged) synchronously.
    assert entry["speakers"]["enabled"] is False
    assert all("speaker" not in s for s in entry["segments"])
    assert "sp_late" in transcripts_server._merged_task_ids
    # Nor does a later persist replay it.
    with transcripts_server._manifest_lock:
        transcripts_server._merge_completed_results_locked()
    assert entry["speakers"]["enabled"] is False


def test_merge_strips_speakers_from_a_transcription_after_disable(monkeypatch):
    pid = "P01"
    entry = {
        "segments": [{"id": "P01:0", "text": "old"}],
        "speakers": {"enabled": False},
    }
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {"source_transcripts": {pid: entry}, "marks": []},
        raising=False,
    )
    task = {
        "id": "tr_new",
        "kind": "transcribe",
        "participant": pid,
        "status": transcripts.TASK_STATUS_COMPLETED,
        "created_at": "9999",
        "result": {
            "segments": [{"id": "P01:0", "text": "fresh", "speaker": "1"}],
            "speakers": {"enabled": True, "labels": {}, "count": 1},
        },
    }
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([task])),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()
    with transcripts_server._manifest_lock:
        transcripts_server._merge_completed_results_locked()
    merged = transcripts_server._manifest["source_transcripts"][pid]
    assert merged["segments"][0]["text"] == "fresh"
    assert "speaker" not in merged["segments"][0]
    assert merged["speakers"] == {"enabled": False}


# ---- Corrections chaining + whole-segment edits ----


def _corrections_pairs(tr_client):
    rows = tr_client.get("/transcripts/api/corrections").get_json()["corrections"]
    return sorted((c["from"], c["to"]) for c in rows)


@pytest.mark.parametrize("order", [("teh", "hte"), ("hte", "teh")])
def test_corrections_chain_rewrites_every_matching_rule(tr_client, monkeypatch, order):
    """Two misspellings converging on one word must both follow a later edit,
    and raw text already reading that word must be corrected as well."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "teh hte the"}],
    }
    for word in order:
        assert (
            tr_client.post(
                "/transcripts/api/corrections", json={"from": word, "to": "the"}
            ).status_code
            == 200
        )
    resp = tr_client.post(
        "/transcripts/api/corrections", json={"from": "the", "to": "they"}
    )
    body = resp.get_json()
    assert resp.status_code == 200
    assert len(body["updated"]) == 2 and body["removed"] == []
    assert body["correction"]["from"] == "the"
    assert _corrections_pairs(tr_client) == [
        ("hte", "they"),
        ("teh", "they"),
        ("the", "they"),
    ]
    seg = tr_client.get("/transcripts/api/transcript/P01").get_json()["segments"][0]
    assert seg["text"] == "they they they"


def test_corrections_revert_deletes_without_adding(tr_client, monkeypatch):
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "teh the"}],
    }
    tr_client.post("/transcripts/api/corrections", json={"from": "teh", "to": "the"})
    body = tr_client.post(
        "/transcripts/api/corrections", json={"from": "the", "to": "teh"}
    ).get_json()
    assert len(body["removed"]) == 1 and body["correction"] is None
    assert _corrections_pairs(tr_client) == []
    seg = tr_client.get("/transcripts/api/transcript/P01").get_json()["segments"][0]
    assert seg["text"] == "teh the"


def test_corrections_mixed_revert_still_adds_submitted_pair(tr_client, monkeypatch):
    """Reverting one rule while rewriting another is a global edit, so the
    submitted pair must land too and correct raw occurrences of the word."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": "teh hte the"}],
    }
    tr_client.post("/transcripts/api/corrections", json={"from": "teh", "to": "the"})
    tr_client.post("/transcripts/api/corrections", json={"from": "hte", "to": "the"})
    body = tr_client.post(
        "/transcripts/api/corrections", json={"from": "the", "to": "teh"}
    ).get_json()
    assert len(body["removed"]) == 1 and len(body["updated"]) == 1
    assert body["correction"]["from"] == "the"
    assert _corrections_pairs(tr_client) == [("hte", "teh"), ("the", "teh")]
    seg = tr_client.get("/transcripts/api/transcript/P01").get_json()["segments"][0]
    assert seg["text"] == "teh teh teh"


def test_corrections_duplicate_rule_is_not_added_twice(tr_client, monkeypatch):
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    for _ in range(2):
        tr_client.post(
            "/transcripts/api/corrections", json={"from": "teh", "to": "the"}
        )
    assert _corrections_pairs(tr_client) == [("teh", "the")]


def test_edit_segment_matches_already_corrected_text(tr_client, monkeypatch):
    """A whole-segment edit lands after word rules, so it must match the text
    those rules produce — the text the user actually edited."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "segments": [
            {"id": "P01:0", "start": 0.0, "end": 1.0, "text": "I like teh cat"}
        ],
    }
    tr_client.post("/transcripts/api/corrections", json={"from": "teh", "to": "the"})
    resp = tr_client.put(
        "/transcripts/api/transcript/P01/segment",
        json={"segment_id": "P01:0", "text": "I really like the cat"},
    )
    assert resp.status_code == 200
    assert resp.get_json()["correction"]["from"] == "I like the cat"
    seg = tr_client.get("/transcripts/api/transcript/P01").get_json()["segments"][0]
    assert seg["text"] == "I really like the cat"


def test_edit_segment_scopes_to_that_line(tr_client, monkeypatch):
    """A whole-line edit rewrites its own line only, and stays study-local."""
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    src = transcripts_server._manifest["source_transcripts"]
    src["P01"] = {
        "segments": [
            {"id": "P01:0", "start": 0.0, "end": 1.0, "text": "Okay."},
            {"id": "P01:1", "start": 1.0, "end": 2.0, "text": "I think that's okay."},
        ],
    }
    src["P02"] = {
        "segments": [{"id": "P02:0", "start": 0.0, "end": 1.0, "text": "Okay."}],
    }
    resp = tr_client.put(
        "/transcripts/api/transcript/P01/segment",
        json={"segment_id": "P01:0", "text": "Okay, start the first task."},
    )
    assert resp.get_json()["correction"]["segment_id"] == "P01:0"

    def texts(pid):
        body = tr_client.get(f"/transcripts/api/transcript/{pid}").get_json()
        return [s["text"] for s in body["segments"]]

    assert texts("P01") == ["Okay, start the first task.", "I think that's okay."]
    assert texts("P02") == ["Okay."]
    corrections = transcripts_server._manifest["corrections"]
    assert transcripts.get_corrections_keywords(corrections) == []
    csv_text = tr_client.get("/transcripts/api/dictionary.csv").get_data(as_text=True)
    assert "first task" not in csv_text

    # A re-transcription re-mints the ids, so the line edit goes.
    class _Worker:
        def get_all_tasks(self, include_partials=True):
            return [
                {
                    "id": "t1",
                    "participant": "P01",
                    "status": transcripts.TASK_STATUS_COMPLETED,
                    "created_at": "",
                    "result": {"segments": [{"start": 0.0, "end": 1.0, "text": "x"}]},
                }
            ]

    monkeypatch.setattr(transcripts_server, "_worker", _Worker())
    with transcripts_server._manifest_lock:
        transcripts_server._merge_completed_results_locked()
    assert transcripts_server._manifest["corrections"] == []


# ---- PII redaction ---------------------------------------------------------


def _redacted_entry():
    import redact

    text = "Hi Anna, mail anna@ex.se"
    return {
        "segments": [
            {
                "id": "P01:0",
                "start": 0,
                "end": 1,
                "text": text,
                "pii": [
                    {
                        "label": "GIVEN_NAME",
                        "start": 3,
                        "end": 7,
                        "score": 0.9,
                        "text": "Anna",
                    },
                    {
                        "label": "EMAIL",
                        "start": 14,
                        "end": 24,
                        "score": 1.0,
                        "text": "anna@ex.se",
                    },
                ],
                "pii_crc": redact.text_crc(text),
            },
            {"id": "P01:1", "start": 1, "end": 2, "text": "plain line"},
        ],
        "redaction": {"enabled": True},
        "transcribed_at": "2026-01-01T00:00:00+00:00",
    }


def test_redact_enable_enqueues_task_with_corrected_snapshot(
    tr_client, monkeypatch, tmp_path
):
    entry: dict[str, Any] = {
        "segments": [{"id": "P01:0", "start": 0, "end": 1, "text": "teh mail"}]
    }
    worker = _seed_speakers(monkeypatch, tmp_path, entry)
    transcripts_server._manifest["corrections"] = [{"from": "teh", "to": "the"}]
    resp = tr_client.put("/transcripts/api/redact/P01", json={"enabled": True})
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["redaction"]["enabled"] is True
    assert body["task"]["kind"] == "redact"
    task = worker.enqueued[0]
    assert task["kind"] == "redact"
    assert task["segments"][0]["id"] == "P01:0"
    assert task["segments"][0]["text"] == "the mail"
    assert entry["redaction"]["enabled"] is True


def test_redact_enable_already_tagged_does_not_requeue(
    tr_client, monkeypatch, tmp_path
):
    worker = _seed_speakers(monkeypatch, tmp_path, _redacted_entry())
    resp = tr_client.put("/transcripts/api/redact/P01", json={"enabled": True})
    assert resp.status_code == 200
    assert worker.enqueued == []


def test_redact_terms_hide_matches_and_report_counts(tr_client, monkeypatch, tmp_path):
    entry: dict[str, Any] = {
        "segments": [{"id": "P01:0", "start": 0, "end": 1, "text": "Acme hired Bo"}],
        "redaction": {"enabled": True},
    }
    _seed_speakers(monkeypatch, tmp_path, entry)
    transcripts_server._manifest["source_transcripts"]["P02"] = {
        "segments": [{"id": "P02:0", "start": 0, "end": 1, "text": "acme, Acme"}],
        "redaction": {"enabled": False},
    }
    monkeypatch.setattr(transcripts_server, "_corrected_cache", {})

    resp = tr_client.post("/transcripts/api/redact-terms", json={"term": " acme "})
    assert resp.get_json() == {"ok": True, "terms": ["acme"], "hidden": 1, "off": 2}
    dup = tr_client.post("/transcripts/api/redact-terms", json={"term": "ACME"})
    assert dup.get_json()["duplicate"] is True
    assert transcripts_server._manifest["redact_terms"] == ["acme"]

    body = tr_client.get("/transcripts/api/transcript/P01").get_json()
    assert body["redaction"]["applied"] is True
    assert body["segments"][0]["display_text"] == "[REDACTED_1] hired Bo"
    assert body["segments"][0]["pii"][0]["label"] == "REDACTED"
    assert tr_client.get("/transcripts/api/participants").get_json()[
        "redact_terms"
    ] == ["acme"]
    # Hidden text is unfindable, as with model detections.
    assert tr_client.get("/transcripts/api/search?q=acme").get_json()[
        "counts_by_participant"
    ] == {"P02": 2}
    assert "[REDACTED_1]" in tr_client.get("/transcripts/api/vtt/P01").get_data(
        as_text=True
    )

    gone = tr_client.delete("/transcripts/api/redact-terms/Acme").get_json()
    assert gone == {"ok": True, "terms": []}
    body = tr_client.get("/transcripts/api/transcript/P01").get_json()
    assert body["redaction"]["applied"] is False
    assert "display_text" not in body["segments"][0]
    assert tr_client.delete("/transcripts/api/redact-terms/Acme").status_code == 404


def test_redact_term_needs_two_characters(tr_client):
    resp = tr_client.post("/transcripts/api/redact-terms", json={"term": " a. "})
    assert resp.status_code == 400


def test_redact_enable_without_model_works_once_a_term_exists(
    tr_client, monkeypatch, tmp_path
):
    import redact

    entry: dict[str, Any] = {
        "segments": [{"id": "P01:0", "start": 0, "end": 1, "text": "Hi Anna"}]
    }
    worker = _seed_speakers(monkeypatch, tmp_path, entry)
    transcripts_server._manifest["redact_terms"] = ["Anna"]
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    resp = tr_client.put("/transcripts/api/redact/P01", json={"enabled": True})
    assert resp.status_code == 200
    assert entry["redaction"]["enabled"] is True
    assert worker.enqueued == []


def _seed_permanent(monkeypatch, tmp_path):
    """P01 redacted (Anna + email), P02 switched off; one of everything that copies text."""
    import redact

    entry = _redacted_entry()
    entry["segments"][0]["words"] = [{"word": "Hi", "start": 0.0, "end": 0.2}]
    entry["segments"][1]["text"] = "Ana called"
    entry["segments"][1]["pii_crc"] = redact.text_crc("Anna called")
    entry["segments"][1]["pii"] = [
        {"label": "GIVEN_NAME", "start": 0, "end": 4, "score": 0.9, "text": "Anna"}
    ]
    entry["summary"] = "Anna wants export."
    entry["speakers"] = {"enabled": True, "labels": {"1": "Anna"}}
    worker = _seed_speakers(monkeypatch, tmp_path, entry)
    manifest = transcripts_server._manifest
    manifest["source_transcripts"]["P02"] = {
        "segments": [{"id": "P02:0", "start": 0, "end": 1, "text": "Anna or anna?"}],
        "redaction": {"enabled": False},
    }
    manifest["corrections"] = [
        {"id": "c1", "from": "Ana", "to": "Anna"},
        {"id": "c2", "from": "teh", "to": "the"},
    ]
    manifest["marks"] = [{"id": "m1", "segment_id": "P01:0", "label": "Anna quote"}]
    manifest["known_terms"] = ["Anna", "Widget"]
    monkeypatch.setattr(transcripts_server, "_corrected_cache", {})
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    (tmp_path / "clip.md").write_text("Anna said hi", encoding="utf-8")
    return entry, worker


def test_permanent_item_rewrites_every_copy(tr_client, monkeypatch, tmp_path):
    entry, _worker = _seed_permanent(monkeypatch, tmp_path)
    manifest = transcripts_server._manifest
    body = {"scope": "item", "label": "GIVEN_NAME", "text": "Anna"}
    url = "/transcripts/api/redact/permanent"

    preview = tr_client.post(url, json={**body, "preview": True}).get_json()
    assert (preview["items"], preview["matches"], preview["participants"]) == (1, 3, 2)
    assert entry["segments"][0]["text"] == "Hi Anna, mail anna@ex.se"
    assert tr_client.post(url, json=body).status_code == 400

    report = tr_client.post(url, json={**body, "confirm": "redact"}).get_json()
    assert report["ok"] is True and report["segments"] == 3
    assert report["files"] == ["clip.md"]
    first, second = entry["segments"]
    assert first["text"] == "Hi [GIVEN_NAME_1], mail anna@ex.se"
    assert "words" not in first
    assert [(s["label"], s["start"]) for s in first["pii"]] == [("EMAIL", 24)]
    # The correction that produced the name is folded in, then dropped.
    assert second["text"] == "[GIVEN_NAME_1] called" and "pii" not in second
    assert [c["id"] for c in manifest["corrections"]] == ["c2"]
    # Case-sensitive for a detected item, in every participant.
    other = manifest["source_transcripts"]["P02"]["segments"][0]
    assert other["text"] == "[GIVEN_NAME_1] or anna?"
    assert entry["summary"] == "[GIVEN_NAME_1] wants export."
    assert entry["speakers"]["labels"] == {"1": "[GIVEN_NAME_1]"}
    assert manifest["marks"][0]["label"] == "[GIVEN_NAME_1] quote"
    assert manifest["known_terms"] == ["Widget"]
    assert (tmp_path / "clip.md").read_text(
        encoding="utf-8"
    ) == "[GIVEN_NAME_1] said hi"

    shown = tr_client.get("/transcripts/api/transcript/P01").get_json()
    assert shown["segments"][0]["display_text"] == "Hi [GIVEN_NAME_1], mail [EMAIL_1]"


def test_permanent_all_keeps_a_participants_restores(tr_client, monkeypatch, tmp_path):
    entry, _worker = _seed_permanent(monkeypatch, tmp_path)
    manifest = transcripts_server._manifest
    manifest["redact_terms"] = ["export"]
    entry["redaction"]["excluded"] = [{"label": "EMAIL", "key": "anna@ex.se"}]

    report = tr_client.post(
        "/transcripts/api/redact/permanent", json={"scope": "all", "confirm": "redact"}
    ).get_json()
    assert report["items"] == 2
    assert entry["segments"][0]["text"] == "Hi [GIVEN_NAME_1], mail anna@ex.se"
    assert entry["segments"][0]["pii"][0]["label"] == "EMAIL"
    assert entry["redaction"]["excluded"] == [{"label": "EMAIL", "key": "anna@ex.se"}]
    assert entry["summary"] == "[GIVEN_NAME_1] wants [REDACTED_1]."
    assert manifest["redact_terms"] == []


def test_permanent_rewrites_other_sections_but_not_real_paths(
    tr_client, monkeypatch, tmp_path
):
    import manifest as manifest_io
    import redact

    _seed_permanent(monkeypatch, tmp_path)
    (tmp_path / "Anna intro.mp4").write_bytes(b"\x00")
    manifest_io.save_manifest_section(
        "clips",
        {
            "artifacts": [
                {
                    "id": "a1",
                    "path": "Anna intro.mp4",
                    "transcript": [{"text": "Anna said hi"}],
                }
            ]
        },
    )
    live = [{"description": "Anna on export"}]
    monkeypatch.setattr(
        transcripts_server,
        "_scrub_hooks",
        [lambda sub: redact.scrub_in_place(live, sub)],
    )

    report = tr_client.post(
        "/transcripts/api/redact/permanent",
        json={
            "scope": "item",
            "label": "GIVEN_NAME",
            "text": "Anna",
            "confirm": "redact",
        },
    ).get_json()

    artifact = manifest_io.load_manifest_section("clips")["artifacts"][0]
    assert artifact["transcript"] == [{"text": "[GIVEN_NAME_1] said hi"}]
    assert artifact["path"] == "Anna intro.mp4"
    assert live == [{"description": "[GIVEN_NAME_1] on export"}]
    assert report["unfixed"] == ["Anna intro.mp4"]


def test_permanent_refuses_while_a_task_runs(tr_client, monkeypatch, tmp_path):
    entry, worker = _seed_permanent(monkeypatch, tmp_path)
    worker.tasks.append(
        {
            "id": "t1",
            "kind": "redact",
            "participant": "P01",
            "status": transcripts.TASK_STATUS_RUNNING,
        }
    )
    resp = tr_client.post(
        "/transcripts/api/redact/permanent", json={"scope": "all", "confirm": "redact"}
    )
    assert resp.status_code == 409 and resp.get_json()["reason"] == "busy"
    assert entry["segments"][0]["text"] == "Hi Anna, mail anna@ex.se"


def test_permanent_refuses_while_an_investigation_runs(
    tr_client, monkeypatch, tmp_path
):
    import agent_loop

    entry, _worker = _seed_permanent(monkeypatch, tmp_path)
    monkeypatch.setattr(agent_loop, "_live", {"record": {"id": "inv_1"}})
    resp = tr_client.post(
        "/transcripts/api/redact/permanent", json={"scope": "all", "confirm": "redact"}
    )
    assert resp.status_code == 409 and resp.get_json()["reason"] == "busy"
    assert entry["segments"][0]["text"] == "Hi Anna, mail anna@ex.se"


def test_redact_enable_without_model_is_409(tr_client, monkeypatch, tmp_path):
    import redact

    _seed_speakers(monkeypatch, tmp_path, _redacted_entry())
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    resp = tr_client.put("/transcripts/api/redact/P01", json={"enabled": True})
    assert resp.status_code == 409
    assert resp.get_json()["reason"] == "model_missing"
    resp = tr_client.post("/transcripts/api/redact/P01/regenerate")
    assert resp.status_code == 409


def test_redact_disable_strips_spans_and_cancels(tr_client, monkeypatch, tmp_path):
    entry = _redacted_entry()
    worker = _seed_speakers(monkeypatch, tmp_path, entry)
    worker.tasks.append(
        {
            "id": "rd_live",
            "kind": "redact",
            "participant": "P01",
            "status": transcripts.TASK_STATUS_RUNNING,
        }
    )
    before = transcripts_server._corrections_version
    resp = tr_client.put("/transcripts/api/redact/P01", json={"enabled": False})
    assert resp.status_code == 200
    assert resp.get_json()["redaction"]["enabled"] is False
    assert worker.cancelled == ["rd_live"]
    assert all("pii" not in s and "pii_crc" not in s for s in entry["segments"])
    assert entry["redaction"] == {"enabled": False, "excluded": []}
    assert transcripts_server._corrections_version > before


def test_redact_regenerate_and_stop(tr_client, monkeypatch, tmp_path):
    worker = _seed_speakers(monkeypatch, tmp_path, _redacted_entry())
    resp = tr_client.post("/transcripts/api/redact/P01/regenerate")
    assert resp.status_code == 200
    assert resp.get_json()["task"]["kind"] == "redact"
    assert worker.enqueued[0]["kind"] == "redact"
    worker.tasks.append(
        {
            "id": "rd_live",
            "kind": "redact",
            "participant": "P01",
            "status": transcripts.TASK_STATUS_QUEUED,
        }
    )
    resp = tr_client.post("/transcripts/api/redact/P01/stop")
    assert resp.get_json()["stopped"] is True
    assert "rd_live" in worker.cancelled


def test_transcript_payload_carries_numbered_utf16_spans(
    tr_client, monkeypatch, tmp_path
):
    _seed_speakers(monkeypatch, tmp_path, _redacted_entry())
    body = tr_client.get("/transcripts/api/transcript/P01").get_json()
    assert body["redaction"]["enabled"] is True
    assert body["redaction"]["detected"] is True
    seg = body["segments"][0]
    assert seg["text"] == "Hi Anna, mail anna@ex.se"
    assert [(s["placeholder"], s["start"], s["end"]) for s in seg["pii"]] == [
        ("[GIVEN_NAME_1]", 3, 7),
        ("[EMAIL_1]", 14, 24),
    ]
    assert body["segments"][1]["pii"] == []


def test_transcript_payload_reanchors_after_correction(
    tr_client, monkeypatch, tmp_path
):
    _seed_speakers(monkeypatch, tmp_path, _redacted_entry())
    transcripts_server._manifest["corrections"] = [{"from": "Hi", "to": "Hello there"}]
    transcripts_server._bump_corrections_version()
    seg = tr_client.get("/transcripts/api/transcript/P01").get_json()["segments"][0]
    assert seg["text"] == "Hello there Anna, mail anna@ex.se"
    assert [
        (s["placeholder"], seg["text"][s["start"] : s["end"]]) for s in seg["pii"]
    ] == [
        ("[GIVEN_NAME_1]", "Anna"),
        ("[EMAIL_1]", "anna@ex.se"),
    ]


def test_transcript_payload_hides_spans_when_off(tr_client, monkeypatch, tmp_path):
    entry = _redacted_entry()
    entry["redaction"] = {"enabled": False}
    _seed_speakers(monkeypatch, tmp_path, entry)
    body = tr_client.get("/transcripts/api/transcript/P01").get_json()
    assert body["segments"][0]["pii"] == []
    assert body["redaction"]["enabled"] is False


def test_participants_payload_reports_redaction_and_model(
    tr_client, monkeypatch, tmp_path
):
    _seed_speakers(monkeypatch, tmp_path, _redacted_entry())
    body = tr_client.get("/transcripts/api/participants").get_json()
    assert body["redact_model"] is True
    row = body["participants"][0]
    assert row["redaction"]["enabled"] is True
    assert row["redaction"]["detected"] is True


def test_vtt_search_and_marks_emit_placeholders(tr_client, monkeypatch, tmp_path):
    _seed_speakers(monkeypatch, tmp_path, _redacted_entry())
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    vtt = tr_client.get("/transcripts/api/vtt/P01").get_data(as_text=True)
    assert "Hi [GIVEN_NAME_1], mail [EMAIL_1]" in vtt
    assert "Anna" not in vtt
    hit = tr_client.get("/transcripts/api/search?q=mail").get_json()["results"][0]
    assert hit["text"] == "Hi [GIVEN_NAME_1], mail [EMAIL_1]"
    # Search matches the shown text, so a hidden name finds nothing.
    assert not tr_client.get("/transcripts/api/search?q=anna").get_json()["results"]
    tr_client.post(
        "/transcripts/api/marks",
        json={"segment_ids": ["P01:0"], "category": "friction"},
    )
    marks = tr_client.get("/transcripts/api/marks").get_json()["marks"]
    assert marks and marks[0]["text"] == "Hi [GIVEN_NAME_1], mail [EMAIL_1]"


def test_marks_redact_each_transcript_once(tr_client, monkeypatch):
    """Many marks share one redaction pass, and hide what single reads hide."""
    marks = [
        {"id": f"m{pid}{i}", "segment_id": f"{pid}:{i}"}
        for pid in ("P01", "P02")
        for i in range(3)
    ]
    manifest = {
        "source_transcripts": {
            pid: {
                "segments": [
                    {"id": f"{pid}:{i}", "start": i, "end": i + 1, "text": text}
                    for i, text in enumerate((f"Acme {pid}", "none", "acme again"))
                ],
                "redaction": {"enabled": pid == "P01"},
            }
            for pid in ("P01", "P02")
        },
        "corrections": [],
        "redact_terms": ["acme"],
        "marks": marks,
    }
    monkeypatch.setattr(transcripts_server, "_manifest", manifest)
    transcripts_server._bump_corrections_version()
    alone = []
    for mark in marks:
        manifest["marks"] = [mark]
        alone += transcripts_server._resolved_marks()
    manifest["marks"] = marks
    redacted = []
    real = transcripts_server._redacted_view

    def counted(raw, *args):
        redacted.append(raw[0]["id"])
        return real(raw, *args)

    monkeypatch.setattr(transcripts_server, "_redacted_view", counted)
    shown = tr_client.get("/transcripts/api/marks").get_json()["marks"]
    assert redacted == ["P01:0", "P02:0"]
    assert shown == alone
    assert [m["text"] for m in shown] == [
        "[REDACTED_1] P01",
        "none",
        "[REDACTED_1] again",
        "Acme P02",
        "none",
        "acme again",
    ]


def test_merge_redact_task_copies_spans_by_id(monkeypatch):
    entry: dict[str, Any] = {
        "segments": [
            {"id": "P01:0", "text": "a@b.se"},
            {"id": "P01:1", "text": "b"},
        ],
        "redaction": {"enabled": True},
        "summary": {"paragraph": "keep"},
    }
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {"source_transcripts": {"P01": entry}, "marks": []},
        raising=False,
    )
    task = {
        "id": "rd_done",
        "kind": "redact",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_COMPLETED,
        "created_at": "9999",
        "result": {
            "segments": [
                {
                    "id": "P01:0",
                    "pii": [
                        {
                            "label": "EMAIL",
                            "start": 0,
                            "end": 6,
                            "score": 1.0,
                            "text": "a@b.se",
                        }
                    ],
                    "pii_crc": transcripts_server.redact.text_crc("a@b.se"),
                },
                {"id": "P01:9", "pii": [{"label": "CITY"}], "pii_crc": 2},
            ],
        },
    }
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([task])),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()
    monkeypatch.setattr(transcripts_server, "_pending_chain_pids", [])
    chained: list[str] = []
    monkeypatch.setattr(
        transcripts_server._orchestrator, "run_chain", lambda p: chained.append(p)
    )
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)
    before = transcripts_server._corrections_version

    transcripts_server._on_task_complete()

    first: dict[str, Any] = entry["segments"][0]
    assert first["pii"][0]["label"] == "EMAIL"
    assert first["pii_crc"] == transcripts_server.redact.text_crc("a@b.se")
    assert "pii" not in entry["segments"][1]
    assert "pii_crc" not in entry["segments"][1]
    assert entry["redaction"] == {"enabled": True, "excluded": []}
    assert transcripts_server._redaction_summary(entry)["detected"] is True
    assert entry["summary"] == {"paragraph": "keep"}
    assert chained == []
    assert transcripts_server._corrections_version > before


def test_merge_redact_result_ignored_after_disable(monkeypatch):
    entry = {
        "segments": [{"id": "P01:0", "text": "a@b.se"}],
        "redaction": {"enabled": False},
    }
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {"source_transcripts": {"P01": entry}, "marks": []},
        raising=False,
    )
    task = {
        "id": "rd_late",
        "kind": "redact",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_COMPLETED,
        "created_at": "9999",
        "result": {
            "segments": [{"id": "P01:0", "pii": [{"label": "EMAIL"}], "pii_crc": 1}],
        },
    }
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", _CompletedTasksWorker([task])),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()
    with transcripts_server._manifest_lock:
        transcripts_server._merge_completed_results_locked()
    assert "pii" not in entry["segments"][0]
    assert entry["redaction"]["enabled"] is False
    assert "rd_late" in transcripts_server._merged_task_ids


def test_transcription_completion_enqueues_redact_when_wanted(monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", True)
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    entry: dict = {}
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {"source_transcripts": {"P01": entry}, "marks": [], "corrections": []},
        raising=False,
    )
    task = {
        "id": "tx_done",
        "kind": "transcribe",
        "participant": "P01",
        "status": transcripts.TASK_STATUS_COMPLETED,
        "created_at": "9999",
        "result": {
            "segments": [{"id": "P01:0", "start": 0, "end": 1, "text": "a@b.se"}],
            "transcribed_at": "now",
        },
    }

    class _Worker(_CompletedTasksWorker):
        enqueued: list = []

        def enqueue(self, t):
            self.enqueued.append(t)

    worker = _Worker([task])
    monkeypatch.setattr(
        transcripts_server,
        "_worker",
        cast("transcripts.TranscriptWorker", worker),
        raising=False,
    )
    transcripts_server._merged_task_ids.clear()
    monkeypatch.setattr(transcripts_server, "_pending_chain_pids", [])
    monkeypatch.setattr(transcripts_server._orchestrator, "run_chain", lambda p: None)
    monkeypatch.setattr(transcripts, "save_transcripts_manifest", lambda *a, **k: None)

    transcripts_server._on_task_complete()

    assert [t["kind"] for t in worker.enqueued] == ["redact"]
    assert worker.enqueued[0]["segments"][0]["id"] == "P01:0"


def test_edit_segment_requeues_when_span_text_drifts(tr_client, monkeypatch, tmp_path):
    entry = _redacted_entry()
    worker = _seed_speakers(monkeypatch, tmp_path, entry)
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    # A whole-line edit moves the text under the spans; crc drifts, so a pass requeues.
    resp = tr_client.put(
        "/transcripts/api/transcript/P01/segment",
        json={"segment_id": "P01:0", "text": "Hey Anna, mail anna@ex.se"},
    )
    assert resp.status_code == 200
    assert [t["kind"] for t in worker.enqueued] == ["redact"]
    assert worker.enqueued[0]["segments"][0]["text"] == "Hey Anna, mail anna@ex.se"


def _scanned_entry():
    """_redacted_entry with its clean line scanned too (crc, no hits)."""
    import redact

    entry = _redacted_entry()
    entry["segments"][1]["pii_crc"] = redact.text_crc("plain line")
    return entry


def test_edit_clean_segment_requeues_redaction(tr_client, monkeypatch, tmp_path):
    worker = _seed_speakers(monkeypatch, tmp_path, _scanned_entry())
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    resp = tr_client.put(
        "/transcripts/api/transcript/P01/segment",
        json={"segment_id": "P01:1", "text": "plain Anna"},
    )
    assert resp.status_code == 200
    assert [t["kind"] for t in worker.enqueued] == ["redact"]


def test_dictionary_import_requeues_redaction(tr_client, monkeypatch, tmp_path):
    worker = _seed_speakers(monkeypatch, tmp_path, _scanned_entry())
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    csv_text = "type,from,to\ncorrection,plain,Anna\n"
    resp = tr_client.post("/transcripts/api/dictionary/import", json={"csv": csv_text})
    assert resp.status_code == 200
    assert [t["kind"] for t in worker.enqueued] == ["redact"]


def test_transcript_route_ships_redacted_display_text(tr_client, monkeypatch, tmp_path):
    _seed_speakers(monkeypatch, tmp_path, _redacted_entry())
    segs = tr_client.get("/transcripts/api/transcript/P01").get_json()["segments"]
    assert segs[0]["display_text"] == "Hi [GIVEN_NAME_1], mail [EMAIL_1]"
    assert "display_text" not in segs[1]


def test_agent_output_gets_placeholders_at_read_time(tr_client, monkeypatch, tmp_path):
    entry = _redacted_entry()
    entry["summary"] = "Anna wants mail at anna@ex.se."
    _seed_speakers(monkeypatch, tmp_path, entry)
    body = tr_client.get("/transcripts/api/agent/summary/P01").get_json()
    assert body["summary"] == "[GIVEN_NAME_1] wants mail at [EMAIL_1]."
    # The stored text keeps the names, so turning redaction off needs no rerun.
    assert entry["summary"] == "Anna wants mail at anna@ex.se."
    entry["redaction"]["enabled"] = False
    body = tr_client.get("/transcripts/api/agent/summary/P01").get_json()
    assert body["summary"] == "Anna wants mail at anna@ex.se."


def test_summary_edit_blocked_while_redacted(tr_client, monkeypatch, tmp_path):
    entry = _redacted_entry()
    entry["summary"] = "Anna is happy."
    _seed_speakers(monkeypatch, tmp_path, entry)
    resp = tr_client.put(
        "/transcripts/api/agent/summary/P01", json={"summary": "[GIVEN_NAME_1]"}
    )
    assert resp.status_code == 409
    assert entry["summary"] == "Anna is happy."


def test_agent_snapshot_reads_placeholders(tr_client, monkeypatch, tmp_path):
    entry = _redacted_entry()
    _seed_speakers(monkeypatch, tmp_path, entry)
    monkeypatch.setattr(transcripts_server, "_corrected_cache", {})
    with transcripts_server._manifest_lock:
        segs = transcripts_server._corrected_segments(
            "P01", list(entry["segments"]), []
        )
        view = transcripts_server._redacted_view(entry["segments"], segs, entry, [])
    assert view is not None
    import redact

    assert (
        redact.render_text(segs[0]["text"], view[0])
        == "Hi [GIVEN_NAME_1], mail [EMAIL_1]"
    )
    assert redact.render_text(segs[1]["text"], view[1]) == "plain line"


def test_redact_download_routes(tr_client, monkeypatch, tmp_path):
    import time

    import redact

    calls: list[int] = []

    def _fake_download(on_progress=None):
        calls.append(1)
        if on_progress:
            on_progress({"status": "downloading model", "total": 10, "completed": 5})
        return True

    monkeypatch.setattr(redact, "download", _fake_download)
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    transcripts_server._redact_downloads.clear()

    status = tr_client.get("/transcripts/api/models/redact/download-status").get_json()
    assert status["found"] is False and status["installed"] is False

    resp = tr_client.post("/transcripts/api/models/redact/download")
    assert resp.get_json()["started"] is True
    for _ in range(100):
        status = tr_client.get(
            "/transcripts/api/models/redact/download-status"
        ).get_json()
        if status.get("found") and status.get("done"):
            break
        time.sleep(0.02)
    assert status["succeeded"] is True
    assert calls == [1]

    monkeypatch.setattr(redact, "is_redact_model_available", lambda: True)
    assert tr_client.post("/transcripts/api/models/redact/download").get_json()[
        "installed"
    ]


def test_redact_delete_route(tr_client, monkeypatch, tmp_path):
    import redact

    monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    assert tr_client.delete("/transcripts/api/models/redact").status_code == 404
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: True)
    removed: list[int] = []
    monkeypatch.setattr(redact, "remove", lambda: removed.append(1))
    worker = _seed_speakers(monkeypatch, tmp_path, _redacted_entry())
    worker.tasks.append(
        {
            "id": "rd_live",
            "kind": "redact",
            "participant": "P01",
            "status": transcripts.TASK_STATUS_RUNNING,
        }
    )
    assert tr_client.delete("/transcripts/api/models/redact").status_code == 400
    worker.tasks.clear()
    assert (
        tr_client.delete("/transcripts/api/models/redact").get_json()["deleted"] is True
    )
    assert removed == [1]


def test_redact_exclude_restores_one_surface_everywhere(
    tr_client, monkeypatch, tmp_path
):
    entry = _redacted_entry()
    _seed_speakers(monkeypatch, tmp_path, entry)
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    resp = tr_client.put(
        "/transcripts/api/redact/P01/exclude",
        json={"label": "GIVEN_NAME", "text": "anna", "excluded": True},
    )
    assert resp.status_code == 200
    assert resp.get_json()["redaction"]["excluded"] == [
        {"label": "GIVEN_NAME", "key": "anna"}
    ]
    seg = tr_client.get("/transcripts/api/transcript/P01").get_json()["segments"][0]
    assert [(s["placeholder"], s.get("excluded", False)) for s in seg["pii"]] == [
        ("[GIVEN_NAME_1]", True),
        ("[EMAIL_1]", False),
    ]
    vtt = tr_client.get("/transcripts/api/vtt/P01").get_data(as_text=True)
    assert "Hi Anna, mail [EMAIL_1]" in vtt
    hit = tr_client.get("/transcripts/api/search?q=anna").get_json()["results"][0]
    assert hit["text"] == "Hi Anna, mail [EMAIL_1]"
    # Redact it again; the list empties and the placeholder returns.
    tr_client.put(
        "/transcripts/api/redact/P01/exclude",
        json={"label": "GIVEN_NAME", "text": "Anna", "excluded": False},
    )
    assert entry["redaction"]["excluded"] == []
    vtt = tr_client.get("/transcripts/api/vtt/P01").get_data(as_text=True)
    assert "Hi [GIVEN_NAME_1], mail [EMAIL_1]" in vtt


def test_redact_exclusions_survive_off_on_and_merge(tr_client, monkeypatch, tmp_path):
    entry = _redacted_entry()
    entry["redaction"]["excluded"] = [{"label": "EMAIL", "key": "anna@ex.se"}]
    _seed_speakers(monkeypatch, tmp_path, entry)
    tr_client.put("/transcripts/api/redact/P01", json={"enabled": False})
    assert entry["redaction"]["excluded"] == [{"label": "EMAIL", "key": "anna@ex.se"}]
    tr_client.put("/transcripts/api/redact/P01", json={"enabled": True})
    assert entry["redaction"]["excluded"] == [{"label": "EMAIL", "key": "anna@ex.se"}]
    transcripts_server._apply_redact_result(
        entry,
        {
            "segments": [{"id": "P01:0", "pii": [], "pii_crc": 1}],
        },
    )
    assert entry["redaction"]["excluded"] == [{"label": "EMAIL", "key": "anna@ex.se"}]


def test_intake_transcript_is_corrected_and_redacted(tr_client, monkeypatch):
    """Studio intake clips carry the text the Transcripts page shows."""
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    text = "Hi Anna, see the dashbord"
    transcripts_server._manifest["source_transcripts"]["P01"] = {
        "transcribed_at": "t0",
        "segments": [
            {
                "id": "P01:0",
                "start": 0.0,
                "end": 2.0,
                "text": text,
                "pii": [
                    {
                        "label": "GIVEN_NAME",
                        "start": 3,
                        "end": 7,
                        "score": 0.9,
                        "text": "Anna",
                    }
                ],
                "pii_crc": redact.text_crc(text),
            }
        ],
    }
    transcripts_server._manifest["corrections"] = [
        {"id": "c1", "from": "dashbord", "to": "dashboard"}
    ]
    transcripts_server._manifest["marks"] = [{"id": "m1", "segment_id": "P01:0"}]
    assert transcripts_server.intake_transcript("P01", ["m1"]) == (
        "t0",
        "Hi [GIVEN_NAME_1], see the dashboard",
    )


def test_agent_marks_carry_a_tag_and_skip_others(tr_client):
    marks = transcripts_server._manifest["marks"]
    marks.append({"id": "m_human", "segment_id": "P01:0", "label": "mine"})

    touched = transcripts_server.add_marks(
        ["P01:0", "P01:1"], "quote", "agent note", None, "agent:scout"
    )
    again = transcripts_server.add_marks(
        ["P01:1"], None, "second thought", None, "agent:scout"
    )
    other = transcripts_server.add_marks(["P01:1"], None, "x", None, "agent:other")

    assert [m["segment_id"] for m in touched] == ["P01:1"]
    assert touched[0]["created_by"] == "agent:scout"
    assert marks[0] == {"id": "m_human", "segment_id": "P01:0", "label": "mine"}
    # Its own mark updates in place; another agent's call leaves it alone.
    assert again[0]["id"] == touched[0]["id"]
    assert other == []
    assert marks[1]["label"] == "second thought"
    assert marks[1]["category"] == "quote"
    assert len(marks) == 2


def test_a_human_mark_carries_no_tag(tr_client):
    resp = tr_client.post("/transcripts/api/marks", json={"segment_ids": ["P01:0"]})
    assert "created_by" not in resp.get_json()["marks"][0]


def _agent_summary_entry():
    return {
        "segments": [{"id": "P01:0", "start": 0, "end": 1, "text": "a"}],
        "summary": "From outside.",
        "agent_analyses": {"summary": {"created_by": "agent:scout", "model": "m"}},
    }


def test_agent_route_names_the_outside_agent(tr_client, monkeypatch, tmp_path):
    entry = _agent_summary_entry()
    _seed_speakers(monkeypatch, tmp_path, entry)

    body = tr_client.get("/transcripts/api/agent/summary/P01").get_json()
    assert (body["summary"], body["created_by"]) == ("From outside.", "agent:scout")

    # The app's own results carry no maker.
    entry["agent_analyses"] = {}
    assert (
        "created_by"
        not in tr_client.get("/transcripts/api/agent/summary/P01").get_json()
    )


def test_editing_an_agent_summary_makes_it_the_researchers(
    tr_client, monkeypatch, tmp_path
):
    entry = _agent_summary_entry()
    _seed_speakers(monkeypatch, tmp_path, entry)

    resp = tr_client.put(
        "/transcripts/api/agent/summary/P01", json={"summary": "My wording."}
    )

    assert resp.status_code == 200
    assert entry["summary"] == "My wording."
    assert entry["agent_analyses"] == {}
    with pytest.raises(transcripts_server.ApiError) as raised:
        transcripts_server.save_analysis(
            "P01", "summary", {"text": "again"}, "", "agent:scout"
        )
    assert raised.value.fields == {"reason": "not_owner"}


# ---- Passes an agent asked for ----


@pytest.fixture
def passes(tr_client, _agent_state_clean, monkeypatch):
    """P01 without analyses, and passes that record their order as they run.

    ``hold[kind]`` is an Event a pass waits for; ``fail`` names passes that
    store nothing.
    """
    monkeypatch.setattr(transcripts_server, "_persist_manifest", lambda: None)
    monkeypatch.setattr(transcripts_server.llm_client, "is_model_installed", bool)
    monkeypatch.setattr(config, "LLM_SUMMARY_MODEL", "some-model")
    monkeypatch.setattr(config, "LLM_AUTO_RUN", [])
    entry = _seed_friction_entry()
    del entry["summary"]
    ran: list[str] = []
    hold: dict[str, threading.Event] = {}
    fail: set[str] = set()

    def fake(kind):
        def run(snapshot, cancel_event, on_token=None):
            ran.append(kind)
            if kind in hold:
                hold[kind].wait(5)
            return None if kind in fail else f"a {kind}"

        return run

    for agent in thinking_agents.AGENTS:
        monkeypatch.setitem(agent, "run", fake(agent["key"]))
    orch = transcripts_server._orchestrator

    def settle():
        for _ in range(4):
            _join_orchestrator_threads(orch)

    return SimpleNamespace(
        entry=entry, ran=ran, hold=hold, fail=fail, orch=orch, settle=settle
    )


_THREE = ["summary", "citations", "friction"]


def _write_missing(kinds=_THREE, actor="agent:local"):
    return transcripts_server.write_missing_analyses("P01", list(kinds), actor)


def test_asked_passes_run_in_dependency_order(passes):
    started = _write_missing(["friction", "report", "citations", "summary"])
    assert started == {
        "queued": ["summary", "citations", "friction", "report"],
        "running": [],
        "stored": [],
    }
    passes.settle()
    assert passes.ran == ["summary", "citations", "friction", "report"]
    assert passes.entry["report"] == "a report"
    assert passes.orch.queued("P01") == []


def test_asking_fills_gaps_and_leaves_stored_results(passes):
    passes.entry["summary"] = "A person's edit."
    # An outside agent's work stops the automatic chain, not a request.
    passes.entry["agent_analyses"] = {"summary": {"created_by": "agent:scout"}}
    assert _write_missing()["stored"] == ["summary"]
    passes.settle()
    assert passes.ran == ["citations", "friction"]
    assert passes.entry["summary"] == "A person's edit."
    assert _write_missing() == {"queued": [], "running": [], "stored": _THREE}


def test_asking_joins_a_summary_already_running(passes):
    passes.hold["summary"] = threading.Event()
    passes.orch.run_agent("summary", "P01", force=True)
    started = _write_missing()
    assert started["running"] == ["summary"]
    assert started["queued"] == passes.orch.queued("P01") == ["citations", "friction"]
    passes.hold["summary"].set()
    passes.settle()
    assert passes.ran == ["summary", "citations", "friction"]


def test_a_failed_pass_does_not_hold_the_others(passes):
    passes.fail.add("citations")
    _write_missing()
    passes.settle()
    assert passes.ran == ["summary", "citations", "friction"]
    assert "citations" in passes.orch.errors_for("P01")

    # Without a summary nothing after it can run, and nothing stays queued.
    del passes.entry["summary"], passes.entry["friction"]
    passes.fail.add("summary")
    passes.ran.clear()
    _write_missing()
    passes.settle()
    assert passes.ran == ["summary"]
    assert passes.orch.queued("P01") == []


def test_a_result_saved_while_the_pass_ran_stands(passes):
    passes.hold["summary"] = threading.Event()
    _write_missing(["summary"])
    passes.entry["summary"] = "Typed by a person."
    passes.hold["summary"].set()
    passes.settle()
    assert passes.entry["summary"] == "Typed by a person."


def test_stop_ends_what_was_asked_for(passes):
    passes.hold["summary"] = threading.Event()
    _write_missing()
    assert passes.orch.stop("summary", "P01") is True
    passes.hold["summary"].set()
    passes.settle()
    assert passes.ran == ["summary"]
    assert passes.orch.queued("P01") == [] and "summary" not in passes.entry


def test_an_agent_stops_only_what_it_asked_for(passes):
    passes.hold["summary"] = threading.Event()
    # The app's own run: the agent only joined it.
    passes.orch.run_agent("summary", "P01", force=True)
    _write_missing(["summary", "citations"])
    _write_missing(["friction"], "agent:scout")
    assert passes.orch.stop_asked("P01", "agent:local") == ["citations"]
    assert passes.orch.is_generating("P01", "summary")
    passes.hold["summary"].set()
    passes.settle()
    assert passes.ran == ["summary", "friction"]
    assert passes.orch.stop_asked("P01", "agent:local") == []


def test_a_study_switch_forgets_requests_and_failures(passes):
    passes.fail.add("summary")
    _write_missing(["summary"])
    passes.settle()
    passes.orch.note_asked("P01", ["report"], "agent:local")
    passes.orch.stop_all()
    assert passes.orch.errors_for("P01") == {}
    assert passes.orch.queued("P01") == []


def test_a_person_restarting_a_pass_takes_it_over(passes):
    passes.entry["summary"] = "A summary."
    passes.hold["citations"] = passes.hold["friction"] = threading.Event()
    _write_missing()
    transcripts_server.start_analysis("friction", "P01")
    assert passes.orch.is_generating("P01", "friction")
    assert passes.orch.stop_asked("P01", "agent:local") == ["citations"]
    assert passes.orch.is_generating("P01", "friction")
    passes.hold["friction"].set()
    passes.settle()
    assert passes.entry["friction"] == "a friction"


def test_a_new_summary_does_not_lose_what_waited_on_it(passes):
    passes.entry["summary"] = "Old."
    passes.entry["agent_analyses"] = {"summary": {"created_by": "agent:scout"}}
    passes.hold.update(summary=threading.Event(), citations=threading.Event())
    transcripts_server.start_analysis("summary", "P01", "agent:scout")
    _write_missing()
    # The new summary commits while citations still reads the old one.
    passes.hold["summary"].set()
    for _ in range(100):
        if passes.entry["summary"] == "a summary":
            break
        time.sleep(0.02)
    passes.hold["citations"].set()
    passes.settle()
    assert passes.entry["citations"] == "a citations"
    assert passes.entry["friction"] == "a friction"


def test_a_saved_result_clears_the_old_failure(passes):
    passes.fail.add("summary")
    _write_missing(["summary"])
    passes.settle()
    assert "summary" in passes.orch.errors_for("P01")
    transcripts_server.save_analysis(
        "P01", "summary", {"text": "Fine."}, "", "agent:scout"
    )
    assert passes.orch.errors_for("P01") == {}


def test_a_request_with_ai_off_does_not_linger(passes, monkeypatch):
    monkeypatch.setattr(config, "AI_ENABLED", False)
    _write_missing()
    assert passes.orch.queued("P01") == []
    monkeypatch.setattr(config, "AI_ENABLED", True)
    assert _write_missing()["queued"] == _THREE
    passes.settle()
    assert passes.ran == _THREE


def test_a_request_made_as_a_run_ends_still_starts(passes, monkeypatch):
    """The ending run has already looked for the next pass, yet still holds its slot."""
    run_chain = passes.orch.run_chain
    asked = []

    def late(participant, force=False, skip=None):
        run_chain(participant, force=force, skip=skip)
        if not asked:
            asked.append(passes.orch.note_asked("P01", ["friction"], "agent:local"))

    monkeypatch.setattr(passes.orch, "run_chain", late)
    passes.orch.run_agent("summary", "P01", force=True)
    passes.settle()
    assert passes.ran == ["summary", "friction"]


def test_a_missing_model_folder_is_reported_not_offered(tr_client, monkeypatch):
    """A folder that moved cannot be downloaded, so no consent dialog opens."""
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(config, "TRANSCRIBE_PREWARM", "queue_open")
    monkeypatch.setattr(config, "TRANSCRIBE_MODEL", "/gone/whisper")
    transcripts_server._participants = [
        {"id": "P01", "video_paths": ["/tmp/P01.mp4"], "has_video": True}
    ]
    reply = tr_client.post(
        "/transcripts/api/transcribe", json={"participants": ["P01"]}
    ).get_json()
    assert reply["ok"] is False
    assert "folder not found" in reply["error"]
    assert "uncached" not in reply
    warm = tr_client.post("/transcripts/api/transcribe/warmup", json={}).get_json()
    assert warm["reason"] == "model_folder_missing"
    status = tr_client.get("/transcripts/api/transcribe/model-status").get_json()
    assert "folder not found" in status["error"]
    assert status["download"] is None
