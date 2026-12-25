"""Tests for the thinking-agent CLI flag (--analyze)."""

from argparse import Namespace

import pytest

import cli


def _agent_args(**overrides):
    defaults = {
        "batch": False,
        "lines": None,
        "range": None,
        "category": None,
        "cell": None,
        "participant": None,
        "keyword": False,
        "severity": None,
        "mixed": None,
        "reel": None,
        "chronologic": None,
        "highlights": None,
        "screen": False,
        "gif": False,
        "no_input": False,
        "overwrite": False,
        "verbose": False,
        "spreadsheet": None,
        "viewer": False,
        "manifest": False,
        "regenerate": False,
        "open": None,
        "timeline_viewer": False,
        "gallery": None,
        "interval": None,
        "bundle": False,
        "input": None,
        "output": None,
        "transcribe": False,
        "transcribe_sources": None,
        "analyze": None,
        "participants": None,
        "ss_task": None,
        "ss_list": None,
        "ss_target_color": None,
        "ss_tolerance": None,
        "ss_threshold": None,
        "ss_reference_timestamp": None,
        "ss_text": None,
        "ss_fuzzy_threshold": None,
        "ss_operator": None,
        "ss_target_value": None,
        "ss_range_min": None,
        "ss_range_max": None,
        "ss_speedup": None,
        "ss_output_format": None,
        "ss_span": None,
        "ss_interval": None,
        "ss_event_label": None,
    }
    defaults.update(overrides)
    return Namespace(**defaults)


def _make_manifest(**entries):
    """Build a fake transcripts manifest dict with the given entries."""
    return {
        "source_transcripts": dict(entries),
        "corrections": {},
        "marks": {},
    }


# ---- Argparse parsing ----


def test_parse_analyze_with_participants(monkeypatch):
    monkeypatch.setattr(
        "sys.argv",
        ["clipgen.py", "--analyze", "summary,report", "--participants", "P01,P03"],
    )
    args = cli.parse_arguments()
    assert args.analyze == "summary,report"
    assert args.participants == "P01,P03"


def test_parse_analyze_with_model_setting(monkeypatch):
    monkeypatch.setattr(
        "sys.argv",
        [
            "clipgen.py",
            "--analyze",
            "citations",
            "--set",
            "LLM_SUMMARY_MODEL=gemma3:4b",
        ],
    )
    args = cli.parse_arguments()
    assert args.set_pairs == ["LLM_SUMMARY_MODEL=gemma3:4b"]


def test_parse_overwrite(monkeypatch):
    monkeypatch.setattr(
        "sys.argv", ["clipgen.py", "--analyze", "summary", "--overwrite"]
    )
    args = cli.parse_arguments()
    assert args.overwrite is True


def test_analysis_kinds_follow_registry_order():
    assert cli._analysis_kinds(_agent_args(analyze="friction,Summary")) == [
        "summary",
        "friction",
    ]


@pytest.mark.parametrize("value", ["", "summary,poem"])
def test_analysis_kinds_reject_unknown(capsys, value):
    with pytest.raises(SystemExit) as exc:
        cli._analysis_kinds(_agent_args(analyze=value))
    assert exc.value.code == 2
    assert "summary, citations, friction, report" in capsys.readouterr().out


# ---- Conflict validation ----


def test_overwrite_needs_agent_flag(capsys):
    with pytest.raises(SystemExit):
        cli._validate_mode_conflicts(_agent_args(overwrite=True))
    assert "--overwrite" in capsys.readouterr().out


def test_overwrite_with_agent_flag_passes():
    modes = cli._validate_mode_conflicts(
        _agent_args(analyze="friction", overwrite=True)
    )
    assert modes["analyze"]


def test_summarize_conflicts_with_screenspace_ui():
    args = _agent_args(analyze="summary", open="screenspace")
    with pytest.raises(SystemExit):
        cli._validate_mode_conflicts(args)


def test_analyze_runs_dependencies_first(monkeypatch):
    seen = []
    monkeypatch.setattr(cli, "_run_thinking_agent", lambda _a, kind: seen.append(kind))
    cli._run_analyze(_agent_args(analyze="citations,summary"))
    assert seen == ["summary", "citations"]


# ---- summary ----


def test_summarize_default_runs_all(monkeypatch):
    saved = {}

    def fake_save(source_transcripts, corrections, marks=None, known_terms=None):
        saved["source_transcripts"] = {
            k: dict(v) for k, v in source_transcripts.items()
        }

    manifest = _make_manifest(
        P01={"segments": [{"start": 0, "end": 1, "text": "hello"}]},
        P02={"segments": [{"start": 0, "end": 1, "text": "world"}]},
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(cli.transcripts, "save_transcripts_manifest", fake_save)

    import thinking_agents

    monkeypatch.setattr(thinking_agents, "summarize_transcript", lambda segs, **kw: "S")

    args = _agent_args(analyze="summary")
    cli._run_analyze(args)

    assert saved["source_transcripts"]["P01"]["summary"] == "S"
    assert saved["source_transcripts"]["P02"]["summary"] == "S"


def test_summarize_specific_ids_only(monkeypatch):
    saved = []

    def fake_save(source_transcripts, corrections, marks=None, known_terms=None):
        saved.append({k: dict(v) for k, v in source_transcripts.items()})

    manifest = _make_manifest(
        P01={"segments": [{"start": 0, "end": 1, "text": "hello"}]},
        P02={"segments": [{"start": 0, "end": 1, "text": "world"}]},
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(cli.transcripts, "save_transcripts_manifest", fake_save)

    import thinking_agents

    monkeypatch.setattr(thinking_agents, "summarize_transcript", lambda segs, **kw: "S")

    args = _agent_args(analyze="summary", participants="P02")
    cli._run_analyze(args)

    # Only P02 should have summary; P01 untouched.
    final = saved[-1]
    assert final["P02"]["summary"] == "S"
    assert "summary" not in final.get("P01", {})


@pytest.mark.parametrize("no_input", [False, True])
def test_summarize_skips_existing_without_overwrite(monkeypatch, capsys, no_input):
    saved = []

    def fake_save(source_transcripts, corrections, marks=None, known_terms=None):
        saved.append(True)

    manifest = _make_manifest(
        P01={"segments": [{"start": 0, "end": 1, "text": "hello"}], "summary": "old"},
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(cli.transcripts, "save_transcripts_manifest", fake_save)

    import thinking_agents

    monkeypatch.setattr(
        thinking_agents, "summarize_transcript", lambda segs, **kw: "NEW"
    )

    args = _agent_args(analyze="summary", participants="P01", no_input=no_input)
    cli._run_analyze(args)

    out = capsys.readouterr().out
    assert "already present" in out
    assert "--overwrite" in out
    # Manifest must NOT have been overwritten — summarize should not have been called
    assert manifest["source_transcripts"]["P01"]["summary"] == "old"


def test_summarize_overwrites_with_overwrite(monkeypatch):
    saved = []

    def fake_save(source_transcripts, corrections, marks=None, known_terms=None):
        saved.append({k: dict(v) for k, v in source_transcripts.items()})

    manifest = _make_manifest(
        P01={
            "segments": [{"start": 0, "end": 1, "text": "hello"}],
            "summary": "old",
            "agent_analyses": {"summary": {"created_by": "agent:claude"}},
        },
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(cli.transcripts, "save_transcripts_manifest", fake_save)

    import thinking_agents

    monkeypatch.setattr(
        thinking_agents, "summarize_transcript", lambda segs, **kw: "NEW"
    )

    args = _agent_args(analyze="summary", participants="P01", overwrite=True)
    cli._run_analyze(args)

    assert saved[-1]["P01"]["summary"] == "NEW"
    # The outside agent no longer made it.
    assert saved[-1]["P01"]["agent_analyses"] == {}


def test_summarize_handles_none_result(monkeypatch, capsys):
    manifest = _make_manifest(
        P01={"segments": [{"start": 0, "end": 1, "text": "hi"}]},
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(
        cli.transcripts, "save_transcripts_manifest", lambda *a, **kw: None
    )

    import thinking_agents

    monkeypatch.setattr(
        thinking_agents, "summarize_transcript", lambda segs, **kw: None
    )

    args = _agent_args(analyze="summary", participants="P01")
    cli._run_analyze(args)

    err = capsys.readouterr().out
    assert "P01" in err
    assert "summary" not in manifest["source_transcripts"]["P01"]


# ---- citations ----


def test_citations_requires_summary(monkeypatch, capsys):
    manifest = _make_manifest(
        P01={"segments": [{"start": 0, "end": 1, "text": "hi"}]},
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(
        cli.transcripts, "save_transcripts_manifest", lambda *a, **kw: None
    )

    import thinking_agents

    monkeypatch.setattr(
        thinking_agents,
        "find_citations",
        lambda s, segs, **kw: [{"sentence": "x", "refs": []}],
    )

    args = _agent_args(analyze="citations", participants="P01")
    cli._run_analyze(args)

    err = capsys.readouterr().out
    assert "P01" in err and "summary" in err
    assert "citations" not in manifest["source_transcripts"]["P01"]


def test_citations_writes_refs(monkeypatch):
    saved = []

    def fake_save(source_transcripts, corrections, marks=None, known_terms=None):
        saved.append({k: dict(v) for k, v in source_transcripts.items()})

    manifest = _make_manifest(
        P01={
            "segments": [{"start": 0, "end": 1, "text": "hi"}],
            "summary": "S",
        },
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(cli.transcripts, "save_transcripts_manifest", fake_save)

    import thinking_agents

    fake_citations = [{"sentence": "claim", "refs": [{"start": 0, "end": 1}]}]
    monkeypatch.setattr(
        thinking_agents, "find_citations", lambda s, segs, **kw: fake_citations
    )

    args = _agent_args(analyze="citations", participants="P01")
    cli._run_analyze(args)

    assert saved[-1]["P01"]["citations"] == fake_citations


# ---- friction ----


def _fake_friction_agent(monkeypatch, result):
    """Stub the friction registry entry with a run() returning `result`."""
    import thinking_agents

    calls = []

    def fake_run(entry, cancel_event, on_token=None):
        calls.append(entry)
        return result

    real = thinking_agents.get_agent("friction")
    assert real is not None
    monkeypatch.setattr(
        thinking_agents, "get_agent", lambda key: {**real, "key": key, "run": fake_run}
    )
    return calls


def test_friction_requires_summary(monkeypatch, capsys):
    manifest = _make_manifest(
        P01={"segments": [{"start": 0, "end": 1, "text": "hi"}]},
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(
        cli.transcripts, "save_transcripts_manifest", lambda *a, **kw: None
    )
    calls = _fake_friction_agent(monkeypatch, {"moments": [], "llm_ok": True})

    args = _agent_args(analyze="friction", participants="P01")
    cli._run_analyze(args)

    out = capsys.readouterr().out
    assert "P01" in out and "summary" in out
    assert calls == []
    assert "friction" not in manifest["source_transcripts"]["P01"]


@pytest.mark.parametrize("no_input", [False, True])
def test_friction_skips_existing_without_overwrite(monkeypatch, capsys, no_input):
    manifest = _make_manifest(
        P01={
            "segments": [{"start": 0, "end": 1, "text": "hi"}],
            "summary": "S",
            "friction": {"moments": [], "llm_ok": True},
        },
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(
        cli.transcripts, "save_transcripts_manifest", lambda *a, **kw: None
    )
    calls = _fake_friction_agent(monkeypatch, {"moments": [], "llm_ok": True})

    args = _agent_args(analyze="friction", participants="P01", no_input=no_input)
    cli._run_analyze(args)

    assert "already present" in capsys.readouterr().out
    assert calls == []


def test_friction_writes_result_with_overwrite(monkeypatch):
    saved = []

    def fake_save(source_transcripts, corrections, marks=None, known_terms=None):
        saved.append({k: dict(v) for k, v in source_transcripts.items()})

    manifest = _make_manifest(
        P01={
            "segments": [{"start": 0, "end": 1, "text": "hi"}],
            "summary": "S",
            "friction": {"moments": [], "llm_ok": False},
        },
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(cli.transcripts, "save_transcripts_manifest", fake_save)
    fake_result = {"moments": [{"reason": "r"}], "llm_ok": True}
    _fake_friction_agent(monkeypatch, fake_result)

    args = _agent_args(analyze="friction", participants="P01", overwrite=True)
    cli._run_analyze(args)

    assert saved[-1]["P01"]["friction"] == fake_result


def test_friction_warns_when_llm_failed(monkeypatch, capsys):
    manifest = _make_manifest(
        P01={"segments": [{"start": 0, "end": 1, "text": "hi"}], "summary": "S"},
    )
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(
        cli.transcripts, "save_transcripts_manifest", lambda *a, **kw: None
    )
    _fake_friction_agent(monkeypatch, {"moments": [], "llm_ok": False})

    args = _agent_args(analyze="friction", participants="P01")
    cli._run_analyze(args)

    out = capsys.readouterr().out
    assert "programmatic scores stored" in out
    assert manifest["source_transcripts"]["P01"]["friction"]["llm_ok"] is False


def test_report_reads_the_saved_marks(monkeypatch):
    import thinking_agents

    manifest = _make_manifest(
        P01={
            "segments": [
                {"id": "P01:0", "start": 0, "end": 1, "text": "hello"},
                {"id": "P01:1", "start": 65, "end": 66, "text": "teh menu is hidden"},
            ],
            "summary": "They looked.",
        },
    )
    manifest["corrections"] = [{"id": "c1", "from": "teh", "to": "the"}]
    manifest["marks"] = [
        {"id": "m1", "segment_id": "P01:1", "category": "pain", "label": ""}
    ]
    monkeypatch.setattr(cli.transcripts, "load_transcripts_manifest", lambda: manifest)
    monkeypatch.setattr(
        cli.transcripts, "save_transcripts_manifest", lambda *a, **k: None
    )
    seen = {}
    report = thinking_agents.get_agent("report")
    assert report is not None

    def run(entry, cancel_event, on_token=None):
        seen["lines"] = thinking_agents.report_source_lines(entry["participant"])

    monkeypatch.setitem(report, "run", run)
    cli._run_analyze(_agent_args(analyze="report", participants="P01"))

    _observations, marks = seen["lines"]
    assert any("the menu is hidden" in line for line in marks), marks


def test_analyze_matches_the_app(monkeypatch):
    """Corrected text in, dependents invalidated, edits saved meanwhile kept."""
    import thinking_agents
    import transcripts

    entry = {
        "segments": [{"id": "P01:0", "start": 0, "end": 1, "text": "teh menu"}],
        "summary": "old",
        "citations": [{"sentence": "old", "refs": []}],
        "friction": {"moments": [], "stale": False},
    }
    corrections = [{"id": "c1", "from": "teh", "to": "the"}]
    transcripts.save_transcripts_manifest({"P01": entry}, corrections)
    seen = []

    def summarize(segs, **_kw):
        seen.extend(segs)
        live = transcripts.load_transcripts_manifest()
        live["source_transcripts"]["P02"] = {"segments": []}
        transcripts.save_transcripts_manifest(
            live["source_transcripts"],
            corrections,
            marks=[{"id": "m1", "segment_id": "P01:0"}],
        )
        return "NEW"

    monkeypatch.setattr(thinking_agents, "summarize_transcript", summarize)
    cli._run_analyze(_agent_args(analyze="summary", participants="P01", overwrite=True))

    assert [(s["id"], s["text"]) for s in seen] == [("P01:0", "the menu")]
    saved = transcripts.load_transcripts_manifest()
    after = saved["source_transcripts"]["P01"]
    assert after["summary"] == "NEW"
    assert "citations" not in after
    assert after["friction"]["stale"] is True
    assert after["segments"][0]["text"] == "teh menu"
    assert "P02" in saved["source_transcripts"]
    assert [m["id"] for m in saved["marks"]] == ["m1"]


@pytest.mark.parametrize("change", ["transcribed_at", "text", "correction", "summary"])
def test_analyze_drops_outdated_result(monkeypatch, capsys, change):
    """A result is not saved once what the model read has changed."""
    import thinking_agents
    import transcripts

    entry = {
        "segments": [{"id": "P01:0", "start": 0, "end": 1, "text": "Anna spoke"}],
        "transcribed_at": "t1",
        "summary": "S",
    }
    transcripts.save_transcripts_manifest({"P01": entry}, [])

    def cite(_summary, _segs, **_kw):
        live = transcripts.load_transcripts_manifest()
        now = live["source_transcripts"]["P01"]
        if change == "text":
            now["segments"][0]["text"] = "[GIVEN_NAME_1] spoke"
        elif change == "correction":
            live["corrections"] = [{"id": "c1", "from": "Anna", "to": "Anne"}]
        else:
            now[change] = "new"
        transcripts.save_transcripts_manifest(
            live["source_transcripts"], live["corrections"]
        )
        return [{"sentence": "Anna spoke", "refs": []}]

    monkeypatch.setattr(thinking_agents, "find_citations", cite)
    cli._run_analyze(_agent_args(analyze="citations", participants="P01"))

    saved = transcripts.load_transcripts_manifest()["source_transcripts"]["P01"]
    assert "citations" not in saved
    assert "not saved" in capsys.readouterr().out
