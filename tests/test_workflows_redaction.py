"""Workflows must not use or write unredacted transcript text while redaction is on."""

import json
import re
import threading
from pathlib import Path
from typing import Any

import pytest

pytest.importorskip("flask")

import config
import llm_client
import redact
import thinking_agents
import transcripts
import video
import workflows
import workflows_server

NAMES = ("Ana", "Erik")
LINE = "Ana met Erik in Lund"
HIDDEN = "[GIVEN_NAME_1] met [GIVEN_NAME_2] in Lund"


def _detect(texts, **_kwargs):
    return [
        [
            {
                "label": "GIVEN_NAME",
                "start": m.start(),
                "end": m.end(),
                "score": 0.9,
                "text": m.group(),
            }
            for m in re.finditer("|".join(NAMES), text)
        ]
        for text in texts
    ]


@pytest.fixture
def study(tmp_path, monkeypatch):
    """One participant with video, a stubbed Whisper, detector and local model."""
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    monkeypatch.setattr(config, "TRANSCRIBE_SPEAKERS", 0)
    monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", "off")
    monkeypatch.setattr(transcripts, "_workers_running", 0)
    monkeypatch.setattr(
        workflows_server, "_manifest", workflows.empty_workflows_manifest()
    )
    monkeypatch.setattr(workflows_server, "_runs", {})
    (tmp_path / "study_P01.mp4").write_bytes(b"video")
    heard: list[str] = []

    def transcribe(path, **_kwargs):
        heard.append(str(path))
        return {
            "segments": [{"start": 1.0, "end": 4.0, "text": LINE}],
            "language": "en",
            "source_file": "study_P01.mp4",
            "model": "base",
        }

    monkeypatch.setattr(transcripts, "transcribe_video", transcribe)
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: True)
    monkeypatch.setattr(redact, "detect_spans", _detect)
    monkeypatch.setattr(llm_client, "ensure_server", lambda: True)
    monkeypatch.setattr(video, "get_file_duration", lambda _p: 10)
    monkeypatch.setattr(video, "run_ffmpeg", lambda *_a, **_k: True)
    monkeypatch.setattr(video, "extract_gif", lambda *_a, **_k: True)
    return heard


def _save_transcript(checked=False, **extra):
    entry: dict[str, Any] = {
        "segments": [{"id": "P01:0", "start": 1.0, "end": 4.0, "text": LINE}],
        "friction": {
            "moments": [{"segment_ids": ["P01:0"], "rationale": "Erik got lost"}]
        },
        **extra,
    }
    if checked:
        transcripts.redact_fresh_entry(entry, [])
    marks = [{"id": "m1", "segment_id": "P01:0"}]
    transcripts.save_transcripts_manifest({"P01": entry}, [], marks=marks)


def _run(nodes, edges):
    """Run a graph fed by P01's video; return the finished runner."""
    nodes = [
        {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
        *nodes,
    ]
    wires = [
        {"from": a, "fromPort": ap, "to": b, "toPort": bp} for a, ap, b, bp in edges
    ]
    runner = workflows.WorkflowRunner(
        "run_1",
        {"id": "bp", "nodes": nodes, "edges": wires},
        workflows_server._build_node_context(threading.Event()),
    )
    runner.run()
    return runner


def _node(kind, **params):
    return {"id": kind, "type": kind, "params": params}


_TRANSCRIBE = ("v", "video", "transcribe", "video")


def _check(text: str, on: bool) -> None:
    for name in NAMES:
        assert (name in text) is not on
    assert (HIDDEN in text) is on


# ---- A fresh transcript ----


@pytest.mark.parametrize("on", [True, False])
@pytest.mark.parametrize("fmt", ["md", "srt", "vtt"])
def test_transcript_export(study, tmp_path, monkeypatch, fmt, on):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", on)
    _run(
        [_node("transcribe"), _node("transcript_export", format=fmt)],
        [_TRANSCRIBE, ("transcribe", "transcript", "transcript_export", "transcript")],
    )
    _check((tmp_path / f"transcript_P01.{fmt}").read_text(encoding="utf-8"), on)


@pytest.mark.parametrize("on", [True, False])
def test_segments_export(study, tmp_path, monkeypatch, on):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", on)
    _run(
        [_node("transcribe"), _node("data_export", format="both")],
        [_TRANSCRIBE, ("transcribe", "segments", "data_export", "segments")],
    )
    for ext in ("json", "csv"):
        _check((tmp_path / f"export_segments_P01.{ext}").read_text("utf-8"), on)


@pytest.mark.parametrize("on", [True, False])
def test_embedded_subtitles(study, monkeypatch, on):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", on)
    cues: list[str] = []

    def mux(_video, srt, _out, **_kwargs):
        cues.append(Path(srt).read_text(encoding="utf-8"))
        return True

    monkeypatch.setattr(video, "mux_subtitles", mux)
    _run(
        [_node("transcribe"), _node("post_process", operation="embed_subtitles")],
        [
            _TRANSCRIBE,
            ("v", "video", "post_process", "video"),
            ("transcribe", "transcript", "post_process", "transcript"),
        ],
    )
    _check(cues[0], on)


@pytest.mark.parametrize("on", [True, False])
def test_find_word_finds_names_only_when_off(study, monkeypatch, on):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", on)
    runner = _run(
        [_node("transcribe"), _node("find_word", word="erik")],
        [_TRANSCRIBE, ("transcribe", "segments", "find_word", "segments")],
    )
    assert bool(runner._results["find_word"]["timestamps"]["times"]) is not on


@pytest.mark.parametrize("on", [True, False])
def test_ai_nodes_run_files_and_history(study, tmp_path, monkeypatch, on):
    """The model reads the text; its output lands in run files and clipgen.json."""
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", on)
    read: list[str] = []

    def reads(kind):
        def model(*args, **_kwargs):
            read.append(f"{kind}: {json.dumps(args)}")
            text = next(s[0]["text"] for s in args if isinstance(s, list) and s)
            return text if kind == "summary" else [{"claim": text}]

        return model

    monkeypatch.setattr(thinking_agents, "summarize_transcript", reads("summary"))
    monkeypatch.setattr(thinking_agents, "find_citations", reads("citations"))
    monkeypatch.setattr(thinking_agents, "find_friction_moments", reads("friction"))
    runner = _run(
        [_node(k) for k in ("transcribe", "summarize", "citations", "friction")],
        [
            _TRANSCRIBE,
            ("transcribe", "transcript", "summarize", "transcript"),
            ("transcribe", "segments", "citations", "segments"),
            ("summarize", "summary", "citations", "summary"),
            ("transcribe", "segments", "friction", "segments"),
        ],
    )
    workflows_server._persist_run(runner.snapshot())

    assert len(read) == 3
    for text in read:
        _check(text, on)
    results = tmp_path / "workflow_runs" / "run_1"
    for node in ("transcribe", "summarize", "citations", "friction"):
        _check((results / f"{node}.json").read_text(encoding="utf-8"), on)
        payload = workflows.read_node_sidecar(tmp_path, "run_1", node)
        assert payload
        _check(json.dumps(workflows.inspectable_sidecar_view(payload)), on)
    _check((tmp_path / config.MANIFEST_FILENAME).read_text(encoding="utf-8"), on)


@pytest.mark.parametrize("on", [True, False])
def test_participant_switch_beats_the_setting(study, monkeypatch, on):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", not on)
    transcripts.save_transcripts_manifest({"P01": {"redaction": {"enabled": on}}}, [])
    runner = _run([_node("transcribe")], [_TRANSCRIBE])
    _check(json.dumps(runner._results["transcribe"]["segments"]["segments"]), on)


def test_study_terms_and_restored_words_apply(study):
    transcripts.save_transcripts_manifest(
        {
            "P01": {
                "redaction": {
                    "enabled": True,
                    "excluded": [{"label": "GIVEN_NAME", "key": "ana"}],
                }
            }
        },
        [],
        redact_terms=["Lund"],
    )
    runner = _run([_node("transcribe")], [_TRANSCRIBE])
    (segment,) = runner._results["transcribe"]["segments"]["segments"]
    assert segment["text"] == "Ana met [GIVEN_NAME_2] in [REDACTED_1]"


# ---- When redaction cannot run ----


@pytest.mark.parametrize("missing", ["model", "ai"])
def test_transcribe_fails_before_whisper(study, tmp_path, monkeypatch, missing):
    """Study terms alone do not count as redacted."""
    transcripts.save_transcripts_manifest({}, [], redact_terms=["Lund"])
    if missing == "ai":
        monkeypatch.setattr(config, "AI_ENABLED", False)
    else:
        monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    runner = _run(
        [_node("transcribe"), _node("transcript_export")],
        [_TRANSCRIBE, ("transcribe", "transcript", "transcript_export", "transcript")],
    )
    states = runner.node_states
    assert states["transcribe"]["status"] == "failed"
    assert ("Download" if missing == "model" else "Turn on AI") in states["transcribe"][
        "error"
    ]
    assert not list(tmp_path.glob("transcript_*"))
    assert study == []
    assert not (tmp_path / "workflow_runs" / "run_1" / "transcribe.json").exists()


def test_ai_turned_off_during_transcription_fails(study, monkeypatch):
    whisper = transcripts.transcribe_video

    def transcribe(path, **kwargs):
        monkeypatch.setattr(config, "AI_ENABLED", False)
        return whisper(path, **kwargs)

    monkeypatch.setattr(transcripts, "transcribe_video", transcribe)
    runner = _run([_node("transcribe")], [_TRANSCRIBE])
    assert runner.node_states["transcribe"]["status"] == "failed"


def test_missing_model_is_fine_while_off(study, monkeypatch):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", False)
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    runner = _run([_node("transcribe")], [_TRANSCRIBE])
    assert runner.node_states["transcribe"]["status"] == "completed"


# ---- A saved transcript ----

_RANGE = _node("time_range", ranges="0:00-0:05")
_SAVED_TEXT_GRAPHS = {
    "make_clips": (
        [_RANGE, _node("make_clips")],
        [
            ("v", "video", "make_clips", "video"),
            ("time_range", "timeRange", "make_clips", "timeRange"),
        ],
    ),
    "interval_captures": (
        [_node("interval_captures", interval=2, output_format="gif", gif_duration=2)],
        [("v", "video", "interval_captures", "video")],
    ),
    "build_reel": (
        [_node("transcript_marks"), _node("build_reel")],
        [
            ("v", "video", "transcript_marks", "video"),
            ("transcript_marks", "timeRange", "build_reel", "clips"),
        ],
    ),
    "data_export": ([_node("data_export", include_friction=True)], []),
}


@pytest.mark.parametrize("state", ["off", "checked", "unchecked"])
@pytest.mark.parametrize("node", sorted(_SAVED_TEXT_GRAPHS))
def test_nodes_that_read_saved_transcripts(study, tmp_path, monkeypatch, node, state):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", state != "off")
    monkeypatch.setattr(video, "concatenate_clips", lambda *_a, **_k: True)
    _save_transcript(checked=state == "checked")
    runner = _run(*_SAVED_TEXT_GRAPHS[node])
    status = runner.node_states[node]
    if state == "unchecked":
        assert status["status"] == "failed"
        assert "P01's transcript isn't redacted yet" in status["error"]
        return
    assert status["status"] == "completed", status
    written = json.dumps(runner._results[node], default=str)
    written += "".join(p.read_text("utf-8") for p in tmp_path.glob("export_*.json"))
    assert ("Erik" in written) is (state == "off")
    assert ("[GIVEN_NAME_2]" in written) is (state == "checked")


@pytest.mark.parametrize("state", ["off", "checked", "unchecked"])
def test_report_marks(study, monkeypatch, state):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", state != "off")
    _save_transcript(checked=state == "checked")
    monkeypatch.setattr(
        thinking_agents, "report_source_lines", lambda _pid: ([], ["[0:01] (Mark) x"])
    )
    asked: list[str] = []
    monkeypatch.setattr(
        thinking_agents, "build_report", lambda *a, **_k: asked.append(a[2]) or "ok"
    )
    execute = workflows.NODE_TYPES["report"]["execute"]
    ctx = workflows_server._build_node_context(threading.Event())
    inputs = {"summary": "s", "video": {"participant": "P01"}}
    if state == "unchecked":
        with pytest.raises(RuntimeError, match="isn't redacted yet"):
            execute(ctx, inputs, {})
        assert asked == []
    else:
        execute(ctx, inputs, {})
        assert asked == ["[0:01] (Mark) x"]


@pytest.mark.parametrize("fmt", ["off", "md"])
def test_clips_without_a_saved_transcript(study, monkeypatch, fmt):
    """Only a clip that would be transcribed needs the Redact model."""
    monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", fmt)
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    runner = _run(*_SAVED_TEXT_GRAPHS["make_clips"])
    status = runner.node_states["make_clips"]["status"]
    assert status == ("completed" if fmt == "off" else "failed")
    assert study == []


# ---- Resume and triggers ----


def test_resume_reuses_only_results_redacted_the_same_way(study, monkeypatch):
    """Turning redaction on, or adding a term, runs everything again."""
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", False)
    blueprint = {
        "id": "bp",
        "nodes": [
            {"id": "v", "type": "video_source", "params": {"participant": "P01"}},
            _node("transcribe"),
        ],
        "edges": [{"from": "v", "fromPort": "video", "to": "transcribe"}],
    }
    blueprint["edges"][0]["toPort"] = "video"
    workflows_server._manifest["blueprints"].append(blueprint)
    app = pytest.importorskip("flask").Flask(__name__)
    app.register_blueprint(workflows_server.workflows_bp, url_prefix="/workflows")
    client = app.test_client()

    def run(resume=""):
        body = {"blueprintId": "bp", "resumeFromRunId": resume}
        data = client.post("/workflows/api/runs", json=body).get_json()
        for thread in threading.enumerate():
            if thread.name == f"workflow-{data['run']['id']}":
                thread.join(10)
        done = client.get(f"/workflows/api/runs/{data['run']['id']}").get_json()["run"]
        assert done["status"] == "completed", done
        return done, data

    first, _ = run()
    assert first["redaction"] is None
    run(first["id"])
    assert len(study) == 1  # reused while off

    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    second, data = run(first["id"])
    assert len(study) == 2
    assert second["redaction"] is not None
    assert "Redaction" in data["notice"]
    _, data = run(second["id"])
    assert len(study) == 2  # both runs redacted the same way
    assert "notice" not in data

    transcripts.save_transcripts_manifest({}, [], redact_terms=["Lund"])
    run(second["id"])
    assert len(study) == 3


def test_transcript_trigger_waits_for_the_redact_pass(study, monkeypatch):
    fired: list[str] = []
    monkeypatch.setattr(
        workflows_server, "_maybe_fire_trigger", lambda pid, _type: fired.append(pid)
    )
    monkeypatch.setattr(workflows_server, "_watch_transcript_baseline", {})
    monkeypatch.setattr(workflows_server, "_watch_memo", {})
    poll = workflows_server._poll_transcript_completions

    _save_transcript(transcribed_at="2026-01-01T00:00:00+00:00")
    poll()
    poll()
    assert fired == []
    _save_transcript(checked=True, transcribed_at="2026-01-01T00:00:00+00:00")
    poll()
    poll()
    assert fired == ["P01"]


def test_transcript_trigger_fires_when_redact_cannot_run(study, monkeypatch):
    """The node then shows why it stopped."""
    fired: list[str] = []
    monkeypatch.setattr(
        workflows_server, "_maybe_fire_trigger", lambda pid, _type: fired.append(pid)
    )
    monkeypatch.setattr(workflows_server, "_watch_transcript_baseline", {})
    monkeypatch.setattr(workflows_server, "_watch_memo", {})
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    _save_transcript(transcribed_at="2026-01-01T00:00:00+00:00")
    workflows_server._poll_transcript_completions()
    assert fired == ["P01"]
