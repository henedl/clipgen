"""While redaction is on, text it never checked must not be written or handed out."""

import argparse
import json
import re
import threading
from pathlib import Path
from typing import Any

import pytest

Flask = pytest.importorskip("flask").Flask

import agent_loop
import agent_tools
import cli
import cli_event_clips
import collab
import config
import data_export
import overview
import pipeline
import redact
import server
import server_utils
import start_settings
import thinking_agents
import transcripts
import transcripts_server
import video
import viewer
import workflows

LINE = "Ana met Erik in Lund"
STATES = ("checked", "unchecked", "off")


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
            for m in re.finditer("Ana|Erik", text)
        ]
        for text in texts
    ]


@pytest.fixture
def study(tmp_path, monkeypatch):
    """P01 has video; ffmpeg, Whisper and the detector are stubs."""
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    monkeypatch.setattr(config, "TRANSCRIBE_SPEAKERS", 0)
    monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", "off")
    monkeypatch.setattr(transcripts, "_workers_running", 0)
    monkeypatch.setattr(transcripts_server, "_worker", None)
    monkeypatch.setattr(transcripts_server, "_corrected_cache", {})
    monkeypatch.setattr(redact, "is_redact_model_available", lambda: True)
    monkeypatch.setattr(redact, "detect_spans", _detect)
    monkeypatch.setattr(video, "get_file_duration", lambda _p: 60)
    monkeypatch.setattr(video, "run_ffmpeg", lambda *_a, **_k: True)
    monkeypatch.setattr(video, "concatenate_clips", lambda *_a, **_k: True)
    path = tmp_path / "study_P01.mp4"
    path.write_bytes(b"video")
    monkeypatch.setattr(
        transcripts_server,
        "_participants",
        [{"id": "P01", "video_paths": [str(path)], "has_video": True}],
    )
    heard: list[str] = []

    def transcribe(source, **_kwargs):
        heard.append(str(source))
        return {
            "segments": [{"start": 1.0, "end": 4.0, "text": LINE}],
            "language": "en",
            "source_file": "study_P01.mp4",
            "model": "base",
        }

    monkeypatch.setattr(transcripts, "transcribe_video", transcribe)
    return heard


def _save(monkeypatch, state, pids=("P01",)):
    """Save a transcript per participant, on disk and in the server's memory."""
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", state != "off")
    entries: dict[str, Any] = {}
    for pid in pids:
        entry: dict[str, Any] = {
            "segments": [{"id": f"{pid}:0", "start": 1.0, "end": 4.0, "text": LINE}],
            "source_file": f"study_{pid}.mp4",
            "friction": {"moments": [{"rationale": "Erik got lost"}]},
        }
        if state == "checked":
            transcripts.redact_fresh_entry(entry, [])
        entries[pid] = entry
    marks = [{"id": "m1", "segment_id": "P01:0", "category": "key"}]
    transcripts.save_transcripts_manifest(entries, [], marks=marks)
    manifest = transcripts.load_transcripts_manifest()
    monkeypatch.setattr(transcripts_server, "_manifest", manifest)


def _names(value: Any) -> bool:
    return bool(re.search("Ana|Erik", str(value)))


def _clip(make_clip):
    return make_clip() | {
        "participant": "P01",
        "study": "study",
        "times": [("0:00", "0:10")],
    }


# ---- Clips and reels ----


@pytest.mark.parametrize("state", STATES)
@pytest.mark.parametrize("reel", [False, True])
def test_saved_text_on_clips(study, monkeypatch, capsys, make_clip, state, reel):
    _save(monkeypatch, state)
    monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", "md")
    cut = pipeline.process_reel if reel else pipeline.process_clips
    made, records = cut([_clip(make_clip)])

    assert made == 1
    written = [p.read_text(encoding="utf-8") for p in Path().glob("*.md")]
    assert _names([records, written]) is (state == "off")
    assert ("GIVEN_NAME_1" in str(records)) is (state == "checked")
    out = " ".join(capsys.readouterr().out.split())
    assert ("Transcript text left out for P01." in out) is (state == "unchecked")


@pytest.mark.parametrize("state", ["able", "no model", "ai off", "off"])
def test_fresh_text_on_clips(study, monkeypatch, make_clip, state):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", state != "off")
    monkeypatch.setattr(config, "AI_ENABLED", state != "ai off")
    monkeypatch.setattr(
        redact, "is_redact_model_available", lambda: state != "no model"
    )
    monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", "md")
    made, records = pipeline.process_clips([_clip(make_clip)])

    ran = state in ("able", "off")
    assert made == 1
    assert [r["type"] for r in records] == ["clip"] + ["transcript"] * ran
    assert bool(study) is ran  # Whisper is not run for text nobody may read
    written = [
        p.read_text(encoding="utf-8") for p in Path(config.OUTPUT_DIR).glob("*.md")
    ]
    assert _names(written) is (state == "off")


@pytest.mark.parametrize("state", STATES)
def test_intake_clip_text(study, monkeypatch, state):
    _save(monkeypatch, state)
    item = {
        "participant": "P01",
        "start": 1,
        "end": 4,
        "source": "transcript",
        "mark_ids": ["m1"],
        "text": "[GIVEN_NAME_1] met" if state == "checked" else LINE,
    }
    result = server._process_intake_item(item, "clip", "study")
    assert result["_ok"] is True
    assert _names(result) is (state == "off")


@pytest.mark.parametrize("state", STATES)
def test_viewer_hides_text_saved_before(study, monkeypatch, state):
    """Records cut before redaction was on still hold the names."""
    _save(monkeypatch, state)
    record = {
        "participant": "P01",
        "transcript": [{"text": LINE}],
        "transcriptText": LINE,
    }
    reel = {"components": [{"participant": "P01"}], "transcript": [{"text": LINE}]}
    path = viewer.generate_timeline_viewer({"artifacts": [record], "reels": [reel]})
    assert path is not None
    data = path.read_text(encoding="utf-8").partition("CLIPGEN_DATA=")[2][:600]
    assert _names(data) is (state == "off")
    assert ("GIVEN_NAME_1" in data) is (state == "checked")
    assert record["transcriptText"] == LINE


@pytest.mark.parametrize("state", STATES)
@pytest.mark.parametrize("title", [LINE, "Ana met…", f"{LINE} And then he left…"])
def test_viewer_hides_quoted_titles(study, monkeypatch, state, title):
    """Clips of marked lines and Composer cuts are named after the line."""
    _save(monkeypatch, state)
    clip = {"participant": "P01", "description": title, "intake_label": title}
    reel = {"components": [{"participant": "P01", "description": title}]}
    typed = {"participant": "P01", "description": "Erik's checkout", "cellRow": 4}
    shown = transcripts.redact_saved_records([clip, reel, typed])
    assert _names(shown[:2]) is (state == "off")
    assert ("GIVEN_NAME_1" in str(shown[:2])) is (state == "checked")
    assert shown[2] == typed
    assert clip["description"] == title


@pytest.mark.parametrize("state", STATES)
def test_composer_cut_named_after_line(study, monkeypatch, state):
    _save(monkeypatch, state)
    app = Flask(__name__)
    app.register_blueprint(server.studio_bp, url_prefix="/studio")
    cut = {"participant": "P01", "start": 1, "end": 4, "source": "composer"}
    items = [cut | {"event_type": LINE}, cut | {"event_type": "Erik's checkout"}]
    lines = [
        json.loads(line)
        for line in app.test_client()
        .post("/studio/api/generate-intake", json={"items": items})
        .get_data(as_text=True)
        .splitlines()
    ]
    made = {line["index"]: line["artifact"] for line in lines if "index" in line}
    assert _names(made[0]) is (state == "off")
    assert made[1]["description"] == "Erik's checkout"
    notice = " ".join(line.get("notice", "") for line in lines)
    assert ("left out for P01" in notice) is (state == "unchecked")


@pytest.mark.parametrize("state", STATES)
def test_reel_card_named_after_line(study, monkeypatch, state):
    _save(monkeypatch, state)
    built: list[Any] = []
    monkeypatch.setattr(
        server, "_build_reel", lambda clips, *_a, **_k: built.extend(clips)
    )
    segment = {"participant": "P01", "start": 1, "end": 4, "source": "composer"}
    server.build_segment_reel([segment | {"desc": LINE}], lambda _e: None, None, None)
    assert _names([built[0]["desc"], built[0]["card_text"]]) is (state == "off")


@pytest.mark.parametrize("state", STATES)
def test_exported_comment_on_named_cut(study, monkeypatch, state):
    _save(monkeypatch, state)
    target = {"kind": "composer-cut", "id": "c1", "participant": "P01", "name": LINE}
    rows = data_export.build_comments({"items": [{"id": "x", "target": target}]})
    assert _names(rows[0]["quote"]) is (state == "off")


# ---- Command line ----


@pytest.mark.parametrize("state", STATES)
def test_transcript_clips(study, monkeypatch, state):
    _save(monkeypatch, state)
    cut: list[Any] = []
    monkeypatch.setattr(
        pipeline, "process_clips", lambda clips, **_k: cut.extend(clips) or (1, [])
    )
    args = argparse.Namespace(
        participants=None,
        transcript_clips_mark=None,
        transcript_clips_text=None,
        cluster_gap=0,
        pad=(0, 0),
        max_clip_duration=0,
    )
    cli_event_clips._run_transcript_clips(args)
    assert len(cut) == 1
    assert _names(cut[0]["desc"]) is (state == "off")


@pytest.mark.parametrize("state", ["able", "no model", "ai off", "off"])
def test_transcribe_sources(study, monkeypatch, state):
    from types import SimpleNamespace

    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", state != "off")
    monkeypatch.setattr(config, "AI_ENABLED", state != "ai off")
    monkeypatch.setattr(
        redact, "is_redact_model_available", lambda: state != "no model"
    )
    ctx = SimpleNamespace(
        header_row=0, id_cell=None, num_participants=1, study_name="study"
    )
    monkeypatch.setattr(cli.spreadsheet, "build_sheet_context", lambda _w: ctx)
    monkeypatch.setattr(cli.spreadsheet, "get_participant_list", lambda *_a: ["P01"])
    monkeypatch.setattr(
        cli.spreadsheet, "participant_filename_overrides", lambda _c: {}
    )
    args = argparse.Namespace(participants=None)
    if state in ("able", "off"):
        cli._run_transcribe_sources(None, args)
        saved = transcripts.load_transcripts_manifest()["source_transcripts"]["P01"]
        assert redact.is_checked(saved["segments"]) is (state == "able")
    else:
        with pytest.raises(SystemExit) as stop:
            cli._run_transcribe_sources(None, args)
        assert stop.value.code == 1
        assert study == []


@pytest.mark.parametrize("pinned", [False, True])
def test_command_line_follows_saved_redaction(monkeypatch, pinned):
    monkeypatch.setattr(config, "CLI_PINNED", set())
    names = (
        "TRANSCRIBE_REDACT",
        "TRANSCRIBE_REDACT_MIN_SCORE",
        "TRANSCRIBE_REDACT_ORG",
    )
    for name in names:
        monkeypatch.setattr(config, name, config.SETTING_DEFAULTS[name])
    saved = dict(zip(names, (True, 0.4, True), strict=True))
    start_settings.save_config_json(config.STUDIO_SETTINGS_FILENAME, saved)
    if pinned:
        cli._apply_set_pair("TRANSCRIBE_REDACT=false")
    cli._apply_ai_switches(argparse.Namespace())
    assert config.TRANSCRIBE_REDACT is not pinned
    assert (config.TRANSCRIBE_REDACT_MIN_SCORE, config.TRANSCRIBE_REDACT_ORG) == (
        0.4,
        True,
    )


# ---- Exports ----


@pytest.mark.parametrize("state", STATES)
def test_export_bundle(study, monkeypatch, tmp_path, capsys, state):
    _save(monkeypatch, state, pids=("P01", "P02"))
    if state == "unchecked":
        # P02's own switch is off, so only P01 is held back.
        manifest = transcripts.load_transcripts_manifest()
        manifest["source_transcripts"]["P02"]["redaction"] = {"enabled": False}
        manifest["source_transcripts"]["P02"]["segments"][0]["text"] = "Hello"
        manifest["source_transcripts"]["P02"]["friction"] = {}
        transcripts.save_transcripts_manifest(manifest["source_transcripts"], [])
    data_export.write_export_bundle()
    text = "".join(
        p.read_text(encoding="utf-8") for p in tmp_path.glob("clipgen_export_*")
    )
    assert _names(text) is (state == "off")
    assert "P02" in text
    out = " ".join(capsys.readouterr().out.split())
    assert ("Transcript text left out for P01." in out) is (state == "unchecked")


@pytest.mark.parametrize("state", STATES)
def test_embedded_subtitles(study, monkeypatch, tmp_path, state):
    _save(monkeypatch, state)
    muxed: list[str] = []

    def mux(_video, srt, *_a, **_k):
        muxed.append(Path(srt).read_text(encoding="utf-8"))
        return True

    monkeypatch.setattr(video, "mux_subtitles", mux)
    result = transcripts_server._embed_subtitle_for_participant(
        "P01", tmp_path, default_track=True
    )
    assert result["ok"] is (state != "unchecked")
    assert _names(muxed) is (state == "off")


@pytest.mark.parametrize("state", STATES)
def test_pages_are_told_what_was_left_out(study, monkeypatch, state):
    _save(monkeypatch, state)
    app = Flask(__name__)
    app.register_blueprint(server.studio_bp, url_prefix="/studio")
    app.add_url_rule("/api/export", view_func=server.api_export, methods=["POST"])
    client = app.test_client()
    item = {
        "participant": "P01",
        "start": 1,
        "end": 4,
        "source": "transcript",
        "text": LINE,
    }
    lines = [
        json.loads(line)
        for line in client.post("/studio/api/generate-intake", json={"items": [item]})
        .get_data(as_text=True)
        .splitlines()
    ]
    cut = " ".join(line.get("notice", "") for line in lines)
    exported = client.post("/api/export").get_json()
    viewer_built = client.post("/studio/api/viewer").get_json()
    for notice in (
        cut,
        exported.get("notice") or exported.get("error", ""),
        viewer_built["notice"],
    ):
        assert ("Run redaction from the Redact tab in Transcripts." in notice) is (
            state == "unchecked"
        )


# ---- The Transcripts page and agents ----


@pytest.mark.parametrize("state", ["able", "no model", "ai off", "off"])
def test_transcribe_in_the_app(study, monkeypatch, state):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", state != "off")
    monkeypatch.setattr(config, "AI_ENABLED", state != "ai off")
    monkeypatch.setattr(
        redact, "is_redact_model_available", lambda: state != "no model"
    )
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda _n=None: True)
    monkeypatch.setattr(transcripts_server, "_refresh_participants", lambda: None)
    monkeypatch.setattr(
        transcripts_server, "_manifest", {"source_transcripts": {"P01": {}}}
    )
    if state in ("able", "off"):
        assert len(transcripts_server.queue_transcription(["P01"])) == 1
    else:
        with pytest.raises(server_utils.ApiError, match="Redaction is on"):
            transcripts_server.queue_transcription(["P01"])


@pytest.mark.parametrize("state", STATES)
def test_own_screen_still_reads_and_searches(study, monkeypatch, state):
    """Checking a transcript, or running Redact on it, needs the page to show it."""
    _save(monkeypatch, state)
    hits, _ = transcripts_server.search_segments("Lund")
    assert _names(hits) is (state != "checked")


@pytest.mark.parametrize("required", [True, False])
@pytest.mark.parametrize("state", STATES)
def test_agents_never_read_unchecked_text(study, monkeypatch, required, state):
    _save(monkeypatch, state)
    monkeypatch.setattr(config, "REQUIRE_REDACTION_FOR_AGENTS", required)
    args = {"participant": "P01"}
    if state == "unchecked" or (required and state == "off"):
        with pytest.raises(server_utils.ApiError) as refusal:
            agent_tools.call_tool("get_transcript", args, "agent:x")
        assert refusal.value.fields["reason"] == "unredacted"
    else:
        shown = agent_tools.call_tool("get_transcript", args, "agent:x")
        assert _names(shown) is (state == "off")


@pytest.mark.parametrize("on", [True, False])
def test_report_skips_lines_still_being_transcribed(study, monkeypatch, on):
    """Marks made during a first transcription resolve to its unchecked text."""
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", on)
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {"source_transcripts": {}, "marks": [{"id": "m1", "segment_id": "P01:0"}]},
    )
    partial = {"P01": [{"start": 1.0, "end": 4.0, "text": LINE}]}
    monkeypatch.setattr(transcripts_server, "_build_partial_lookup", lambda: partial)
    monkeypatch.setattr(
        thinking_agents,
        "_participant_marks_getter",
        transcripts_server.marks_for_participant,
    )
    sent: list[str] = []
    monkeypatch.setattr("llm_client.ensure_server", lambda: True)
    monkeypatch.setattr(
        thinking_agents, "build_report", lambda *a, **_k: sent.append(str(a)) or "text"
    )
    ctx: Any = argparse.Namespace(cancel_event=None)
    workflows._exec_report(
        ctx, {"summary": "Fine.", "video": {"participant": "P01"}}, {}
    )
    assert _names(sent) is not on


# ---- The local AI ----

_KINDS = ["summary", "citations", "friction", "report"]


@pytest.fixture
def prompts(study, monkeypatch):
    """P01 as a researcher left it, with every prompt the local model gets."""
    del study
    asked: list[str] = []

    def generate(prompt, **kwargs):
        asked.append(prompt + str(kwargs.get("system")))
        return "1: 0:05"

    monkeypatch.setattr("llm_client.generate", generate)
    monkeypatch.setattr(thinking_agents, "_MIN_TEXT_LENGTH", 1)
    monkeypatch.setattr(collab, "bump", lambda *_a, **_k: None)
    monkeypatch.setattr(
        thinking_agents,
        "_participant_marks_getter",
        transcripts_server.marks_for_participant,
    )
    monkeypatch.setattr(
        thinking_agents,
        "_observation_rows_getter",
        lambda: [{"participant": "P01", "text": "Note on Sven"}],
    )
    monkeypatch.setattr(
        transcripts_server,
        "_orchestrator",
        transcripts_server.AgentOrchestrator(transcripts_server._manifest_lock),
    )
    monkeypatch.setattr(transcripts_server, "_awaiting_redact", set())
    monkeypatch.setattr(config, "LLM_AUTO_RUN", [])
    return asked


def _save_analysed(monkeypatch, state):
    """A summary, speaker name and mark label that all name people."""
    _save(monkeypatch, state)
    manifest = transcripts_server._manifest
    entry = manifest["source_transcripts"]["P01"]
    second = {"id": "P01:1", "start": 5.0, "end": 9.0, "speaker": "S1"}
    second["text"] = "I'm confused, where is Erik?"
    entry["segments"].append(second)
    if state == "checked":
        transcripts.redact_fresh_entry(entry, [])
    entry["summary"] = "Ana was lost."
    entry["speakers"] = {"enabled": True, "labels": {"S1": "Erik"}}
    manifest["marks"][0]["label"] = "Ana smiles"
    transcripts.save_transcripts_manifest(
        manifest["source_transcripts"], [], marks=manifest["marks"]
    )
    return entry


def _run_and_wait(kind):
    transcripts_server.start_analysis(kind, "P01")
    for thread in list(transcripts_server._orchestrator._threads[kind]):
        thread.join(5)


@pytest.mark.parametrize("state", STATES)
@pytest.mark.parametrize("kind", _KINDS)
def test_local_ai_reads_redacted_text(prompts, monkeypatch, kind, state):
    entry = _save_analysed(monkeypatch, state)
    if state == "unchecked":
        with pytest.raises(server_utils.ApiError, match="isn't redacted") as refusal:
            _run_and_wait(kind)
        assert refusal.value.fields["reason"] == "unredacted"
        assert prompts == []
        assert entry["summary"] == "Ana was lost."
        return
    _run_and_wait(kind)
    assert len(prompts) == 1
    assert _names(prompts) is (state == "off")
    assert (config.LLM_PLACEHOLDER_NOTE in prompts[0]) is (state == "checked")
    if kind == "report":
        assert "Note on Sven" in prompts[0]
    if kind == "citations":
        # Lines keep their order and times, so a time still finds its line.
        assert entry["citations"][0]["refs"][0]["segment_index"] == 1


@pytest.mark.parametrize("state", STATES)
@pytest.mark.parametrize("kind", _KINDS)
def test_analyze_reads_redacted_text(prompts, monkeypatch, capsys, kind, state):
    _save_analysed(monkeypatch, state)
    cli._run_analyze(
        argparse.Namespace(analyze=kind, participants="P01", overwrite=True)
    )
    assert len(prompts) == (state != "unchecked")
    assert _names(prompts) is (state == "off")
    assert ("isn't redacted yet" in capsys.readouterr().out) is (state == "unchecked")


def test_participant_switch_off_reads_the_original(prompts, monkeypatch):
    entry = _save_analysed(monkeypatch, "checked")
    entry["redaction"]["enabled"] = False
    _run_and_wait("summary")
    assert _names(prompts)


def test_new_summary_replaces_an_agents_old_one(prompts, monkeypatch):
    """The kept old text is compared as stored, not as the model read it."""
    entry = _save_analysed(monkeypatch, "checked")
    entry["agent_analyses"] = {"summary": {"created_by": "agent:x"}}
    monkeypatch.setattr("llm_client.is_model_installed", lambda _m: True)
    transcripts_server.start_analysis("summary", "P01", "agent:x")
    for thread in list(transcripts_server._orchestrator._threads["summary"]):
        thread.join(5)
    assert len(prompts) == 1
    assert entry["summary"] == "1: 0:05"


def test_chain_waits_when_redact_comes_on_partway(prompts, monkeypatch):
    entry = _save_analysed(monkeypatch, "unchecked")
    monkeypatch.setattr(config, "LLM_AUTO_RUN", ["friction"])
    entry.pop("friction")
    transcripts_server._orchestrator.run_chain("P01")
    assert prompts == []
    assert transcripts_server._awaiting_redact == {"P01"}
    transcripts.redact_fresh_entry(entry, [])
    transcripts_server._start_redacted_chains()
    for thread in list(transcripts_server._orchestrator._threads["friction"]):
        thread.join(5)
    assert len(prompts) == 1
    assert not _names(prompts)


@pytest.mark.parametrize("state", ["checked", "off"])
def test_workflow_report_hides_mark_labels(prompts, monkeypatch, state):
    _save_analysed(monkeypatch, state)
    monkeypatch.setattr("llm_client.ensure_server", lambda: True)
    ctx: Any = argparse.Namespace(cancel_event=None)
    workflows._exec_report(
        ctx, {"summary": "Fine.", "video": {"participant": "P01"}}, {}
    )
    assert "smiles" in prompts[0]
    assert _names(prompts) is (state == "off")


# ---- Investigate reads earlier answers ----


@pytest.mark.parametrize("state", STATES)
def test_follow_up_rereads_earlier_answers(study, monkeypatch, state):
    """The answers were saved with names, while redaction was off."""
    _save(monkeypatch, state)
    monkeypatch.setattr(agent_loop, "_live", {})
    evidence = [{"participant": "P01", "start": 1, "end": 4, "note": "Ana waves"}]
    first = agent_loop.save_finding("Who met Ana?", "Erik did.", evidence)
    sent: list[Any] = []

    def chat(messages, **_kwargs):
        sent.append(json.dumps(messages))
        done = {"id": "f", "name": "finish", "arguments": {"answer": "Lund."}}
        return {"content": "", "tool_calls": [done]}

    monkeypatch.setattr("llm_client.chat", chat)
    app = Flask("overview", static_folder=None)
    app.register_blueprint(overview.overview_bp, url_prefix="/overview")
    started = app.test_client().post(
        "/overview/api/investigations",
        json={"question": "Where?", "thread": first["id"]},
    )
    assert started.status_code == 200
    for thread in threading.enumerate():
        if thread.name == "investigation":
            thread.join(10)
    assert len(sent) == 1 and "Where?" in sent[0]
    assert _names(sent) is (state == "off")
    assert ("[GIVEN_NAME_2] did." in sent[0]) is (state == "checked")
    # The page still shows what was saved.
    (stored,) = agent_loop.list_investigations()
    assert stored["turns"][0]["answer"] == "Erik did."


@pytest.mark.parametrize("state", STATES)
def test_findings_wait_for_every_redact_pass(study, monkeypatch, state):
    _save(monkeypatch, state)
    monkeypatch.setattr(agent_loop, "_live", {})
    agent_loop.save_finding("Who met Ana?", "Erik did.")
    if state == "unchecked":
        with pytest.raises(server_utils.ApiError) as refusal:
            agent_tools.call_tool("list_findings", {}, "agent:x")
        assert refusal.value.fields["reason"] == "unredacted"
    else:
        found = agent_tools.call_tool("list_findings", {}, "agent:x")
        assert _names(found["items"]) is (state == "off")


# ---- A correction unchecks the line ----


class _Worker:
    """Keeps tasks and lets a test finish them."""

    def __init__(self) -> None:
        self.tasks: list[dict[str, Any]] = []

    def get_all_tasks(self, include_partials: bool = True) -> list[dict[str, Any]]:
        return self.tasks

    def enqueue(self, task: dict[str, Any]) -> None:
        self.tasks.append(task)

    def cancel(self, task_id: str) -> bool:
        for task in self.tasks:
            if task["id"] == task_id:
                task["status"] = transcripts.TASK_STATUS_CANCELLED
        return True

    def finish(self, status: str) -> None:
        task = self.tasks[-1]
        task["status"] = status
        if status == transcripts.TASK_STATUS_COMPLETED:
            transcripts.redact_entry(task["segments"])
            task["result"] = {"segments": task["segments"]}
        transcripts_server._on_task_complete()


@pytest.fixture
def corrected(study, monkeypatch):
    """P01, checked, and a way to correct Lund to a name through the page."""
    _save(monkeypatch, "checked")
    worker = _Worker()
    monkeypatch.setattr(transcripts_server, "_worker", worker)
    monkeypatch.setattr(transcripts_server, "_merged_task_ids", set())
    monkeypatch.setattr(transcripts_server, "_schedule_persist", lambda: None)
    monkeypatch.setattr(config, "LLM_AUTO_RUN", [])
    app = Flask("transcripts", static_folder=None)
    app.register_blueprint(transcripts_server.transcripts_bp, url_prefix="/transcripts")

    def correct(old, new):
        body = {"from": old, "to": new}
        reply = app.test_client().post("/transcripts/api/corrections", json=body)
        assert reply.status_code == 200

    return worker, correct


def _refused() -> bool:
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    return transcripts.redaction_error(entry, "P01") is not None


@pytest.mark.parametrize("status", ["failed", "cancelled"])
def test_corrected_line_waits_for_a_pass_that_succeeds(corrected, status):
    worker, correct = corrected
    assert not _refused()
    correct("Lund", "Erik")
    assert _refused()
    worker.finish(status)
    assert _refused()
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    assert transcripts_server._redaction_summary(entry)["checked"] is False
    transcripts_server._enqueue_redact_task("P01", entry)
    worker.finish("completed")
    assert not _refused()


def test_correction_that_changes_no_line_keeps_the_check(corrected):
    worker, correct = corrected
    correct("Oslo", "Bergen")
    assert not _refused() and worker.tasks == []


@pytest.mark.parametrize("off", ["AI_ENABLED", "TRANSCRIBE_REDACT", "model"])
def test_correction_unchecks_when_no_pass_can_run(corrected, monkeypatch, off):
    worker, correct = corrected
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    del entry["redaction"]
    if off == "model":
        monkeypatch.setattr(redact, "is_redact_model_available", lambda: False)
    else:
        monkeypatch.setattr(config, off, False)
    correct("Lund", "Erik")
    assert worker.tasks == []
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    assert _refused()


def test_correction_during_a_pass_starts_another(corrected):
    worker, correct = corrected
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    for seg in entry["segments"]:
        del seg["pii_crc"]
    transcripts_server._enqueue_redact_task("P01", entry)
    correct("Lund", "Erik")
    worker.finish("completed")
    assert _refused() and len(worker.tasks) == 2
    worker.finish("completed")
    assert not _refused() and len(worker.tasks) == 2


def _join_agents():
    """Wait for the running pass and every pass it starts."""
    threads = transcripts_server._orchestrator._threads
    while live := [t for running in threads.values() for t in list(running)]:
        for thread in live:
            thread.join(5)
            assert not thread.is_alive()


def _correct_midway(prompts, monkeypatch, correct):
    """Ask for a summary and citations; a line is corrected during the summary."""
    monkeypatch.setattr("llm_client.is_model_installed", lambda _m: True)

    def generate(prompt, **_kwargs):
        prompts.append(prompt)
        if len(prompts) == 1:
            correct("Lund", "Erik")
        return "1: 0:01"

    monkeypatch.setattr("llm_client.generate", generate)
    kinds = ["summary", "citations"]
    transcripts_server.write_missing_analyses("P01", kinds, "agent:x")
    _join_agents()
    assert len(prompts) == 1
    assert transcripts_server._orchestrator.queued("P01") == ["citations"]


def test_asked_passes_resume_after_redact(prompts, corrected, monkeypatch):
    worker, correct = corrected
    _correct_midway(prompts, monkeypatch, correct)
    worker.finish("failed")
    assert transcripts_server._orchestrator.queued("P01") == ["citations"]
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    transcripts_server._enqueue_redact_task("P01", entry)
    worker.finish("completed")
    _join_agents()
    assert len(prompts) == 2 and entry["citations"]
    assert not _names(prompts)
    assert transcripts_server._orchestrator.queued("P01") == []


def test_asked_passes_can_be_cancelled_while_held(prompts, corrected, monkeypatch):
    worker, correct = corrected
    _correct_midway(prompts, monkeypatch, correct)
    assert transcripts_server._orchestrator.stop_asked("P01", "agent:x") == [
        "citations"
    ]
    worker.finish("completed")
    _join_agents()
    assert len(prompts) == 1


def test_stopping_a_queued_rerun_resumes_the_chain(prompts, corrected, monkeypatch):
    """The transcript is still checked, and a queued task ends without a callback."""
    del corrected
    monkeypatch.setattr("llm_client.is_model_installed", lambda _m: True)
    entry = transcripts_server._manifest["source_transcripts"]["P01"]
    transcripts_server._enqueue_redact_task("P01", entry)
    transcripts_server._orchestrator.note_asked("P01", ["summary"], "agent:x")
    transcripts_server._orchestrator.run_chain("P01")
    assert prompts == []
    app = Flask("transcripts", static_folder=None)
    app.register_blueprint(transcripts_server.transcripts_bp, url_prefix="/transcripts")
    reply = app.test_client().post("/transcripts/api/redact/P01/stop")
    assert reply.get_json()["stopped"] is True
    _join_agents()
    assert len(prompts) == 1
