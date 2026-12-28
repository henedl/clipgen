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
import transcripts_server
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


def _switch_during_whisper(monkeypatch, **block):
    """Save a redaction choice for P01 while Whisper runs."""
    whisper = transcripts.transcribe_video

    def transcribe(path, **kwargs):
        transcripts.save_transcripts_manifest({"P01": {"redaction": block}}, [])
        return whisper(path, **kwargs)

    monkeypatch.setattr(transcripts, "transcribe_video", transcribe)


def test_switch_turned_on_during_transcription_applies(study, monkeypatch):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", False)
    _switch_during_whisper(monkeypatch, enabled=True)
    runner = _run([_node("transcribe")], [_TRANSCRIBE])
    _check(json.dumps(runner._results["transcribe"]["segments"]["segments"]), True)


def test_switch_turned_on_without_the_model_fails(study, monkeypatch):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", False)
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    _switch_during_whisper(monkeypatch, enabled=True)
    runner = _run([_node("transcribe")], [_TRANSCRIBE])
    assert runner.node_states["transcribe"]["status"] == "failed"


def test_switch_turned_on_while_a_clip_is_transcribed(study, tmp_path, monkeypatch):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", False)
    monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", "md")
    _switch_during_whisper(monkeypatch, enabled=True)
    _run(*_SAVED_TEXT_GRAPHS["make_clips"])
    (written,) = tmp_path.glob("*.md")
    _check(written.read_text(encoding="utf-8"), True)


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


@pytest.fixture
def resume(study):
    """Run a Transcribe graph through the API; pass a run id to resume it."""
    wire = {"from": "v", "fromPort": "video", "to": "transcribe", "toPort": "video"}
    source = {"id": "v", "type": "video_source", "params": {"participant": "P01"}}
    blueprint = {
        "id": "bp",
        "nodes": [source, _node("transcribe")],
        "edges": [wire],
    }
    workflows_server._manifest["blueprints"].append(blueprint)
    app = pytest.importorskip("flask").Flask(__name__)
    app.register_blueprint(workflows_server.workflows_bp, url_prefix="/workflows")
    client = app.test_client()

    def run(prior=""):
        body = {"blueprintId": "bp", "resumeFromRunId": prior}
        data = client.post("/workflows/api/runs", json=body).get_json()
        for thread in threading.enumerate():
            if thread.name == f"workflow-{data['run']['id']}":
                thread.join(10)
        done = client.get(f"/workflows/api/runs/{data['run']['id']}").get_json()["run"]
        assert done["status"] == "completed", done
        return done, data

    return run


def test_resume_reuses_only_results_redacted_the_same_way(study, monkeypatch, resume):
    """Turning redaction on, or adding a term, runs everything again."""
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", False)
    first, _ = resume()
    assert first["redaction"] is None
    resume(first["id"])
    assert len(study) == 1  # reused while off

    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    second, data = resume(first["id"])
    assert len(study) == 2
    assert second["redaction"] is not None
    assert "Redaction" in data["notice"]
    _, data = resume(second["id"])
    assert len(study) == 2  # both runs redacted the same way
    assert "notice" not in data

    transcripts.save_transcripts_manifest({}, [], redact_terms=["Lund"])
    resume(second["id"])
    assert len(study) == 3


def _choose(pid="P01", **block):
    transcripts.save_transcripts_manifest({pid: {"redaction": block}}, [])


def test_resume_after_a_participant_switch(study, resume):
    """The setting is on throughout; only P01's switch moves."""
    _choose(enabled=False)
    first, _ = resume()
    assert first["redaction"] is None  # no "Redaction on" over original text
    _choose(enabled=True)
    second, data = resume(first["id"])
    assert len(study) == 2
    assert "notice" in data
    assert second["redaction"] is not None


def test_resume_after_hiding_a_restored_word(study, resume):
    ana = {"label": "GIVEN_NAME", "key": "ana"}
    _choose(enabled=True, excluded=[ana])
    first, _ = resume()
    _choose(enabled=True, excluded=[])
    second, _ = resume(first["id"])
    assert len(study) == 2
    _choose("P02", enabled=True, excluded=[ana])
    resume(second["id"])
    assert len(study) == 2  # another participant's choice changes nothing here


def test_resume_after_a_switch_off_during_the_run(study, monkeypatch, resume):
    """A run that started redacted may still hold original text."""
    whisper = transcripts.transcribe_video
    _switch_during_whisper(monkeypatch, enabled=False)
    first, _ = resume()
    assert first["redaction"] is None
    monkeypatch.setattr(transcripts, "transcribe_video", whisper)
    _choose(enabled=True)
    resume(first["id"])
    assert len(study) == 2


@pytest.mark.parametrize(
    "node", [_node("sheet_selection"), _node("data_export", include_friction=True)]
)
def test_study_wide_nodes_watch_every_participant(study, node):
    blueprint = {"nodes": [node]}
    marks = set()
    for enabled in (True, False):
        _choose("P02", enabled=enabled)
        marks.add(workflows_server._redaction_mark(blueprint))
    assert len(marks) == 2


@pytest.fixture
def trigger(study, monkeypatch):
    """Poll the transcript trigger; returns (poll, fired pids, active passes)."""
    fired: list[str] = []
    passes: list[dict[str, str]] = []
    monkeypatch.setattr(
        workflows_server, "_maybe_fire_trigger", lambda pid, _type: fired.append(pid)
    )
    monkeypatch.setattr(
        transcripts_server, "_active_tasks", lambda _kind, _pid=None: passes
    )
    for name in ("_watch_transcript_baseline", "_watch_unchecked", "_watch_memo"):
        monkeypatch.setattr(workflows_server, name, {})
    return workflows_server._poll_transcript_completions, fired, passes


_DONE_AT = "2026-01-01T00:00:00+00:00"


def test_transcript_trigger_waits_for_the_redact_pass(trigger):
    poll, fired, passes = trigger
    _save_transcript(transcribed_at=_DONE_AT)
    poll()  # saved, but the pass is not queued yet
    passes.append({"participant": "P01"})
    poll()
    poll()
    passes.clear()
    poll()  # finished, but its result is not saved yet
    assert fired == []
    _save_transcript(checked=True, transcribed_at=_DONE_AT)
    poll()
    poll()
    assert fired == ["P01"]


def test_transcript_trigger_fires_when_no_pass_is_coming(trigger):
    """Stopped, failed or never queued: the node then shows why it stopped."""
    poll, fired, passes = trigger
    passes.append({"participant": "P01"})
    _save_transcript(transcribed_at=_DONE_AT)
    poll()
    passes.clear()
    for _ in range(3):
        poll()
    assert fired == ["P01"]
