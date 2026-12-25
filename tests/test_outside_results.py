"""A running app takes in what a command-line run saves to ``clipgen.json``.

``_other_process`` edits the file directly, as a second process would, so the
app's own record of what it saved stays untouched.
"""

import json
from pathlib import Path

import pytest

pytest.importorskip("flask")

import config
import manifest
import screenspace_server
import server
import start_settings
import transcripts_server


@pytest.fixture(scope="module")
def combined_app():
    return server.build_combined_app(worksheet=None, default_page="studio")


@pytest.fixture
def client(combined_app, monkeypatch, tmp_path):
    for name in ("INPUT_DIR", "OUTPUT_DIR"):
        (tmp_path / name).mkdir()
        monkeypatch.setattr(config, name, str(tmp_path / name))
    monkeypatch.setattr(
        start_settings, "_settings_path", lambda: tmp_path / "start.json"
    )
    _other_process(
        lambda doc: doc.update(
            transcripts={
                "source_transcripts": {"P01": _entry("hello", summary="old")},
                "corrections": [],
                "marks": [],
                "known_terms": [],
                "redact_terms": [],
            },
            screenspace={"tasks": [_scan("old")], "events": [_event("old")]},
        )
    )
    server._init_combined_state(worksheet=None)
    yield combined_app.test_client()
    # A write still in its delay would land in the next test's folder.
    screenspace_server._cancel_pending_persist_timer()
    transcripts_server._cancel_pending_persist_timer()


def _entry(text, **fields):
    segments = [{"id": "P01:0", "start": 0.0, "end": 1.0, "text": text}]
    return {"segments": segments, "transcribed_at": text, **fields}


def _scan(name):
    return {
        "id": f"ss_{name}",
        "type": "change",
        "name": name,
        "participant": "P01",
        "status": "completed",
        "parameters": {},
        "result": [{"timestamp": 1.0}],
    }


def _event(name):
    return {"id": f"ev_{name}", "task_id": f"ss_{name}", "participant": "P01"}


def _file():
    return Path(config.OUTPUT_DIR) / config.MANIFEST_FILENAME


def _saved():
    return json.loads(_file().read_text())


def _other_process(change):
    """Edit the file the way another process does: load, change, replace."""
    doc = _saved() if _file().exists() else {}
    change(doc)
    tmp = _file().with_suffix(".other")
    tmp.write_text(json.dumps(doc))
    tmp.replace(_file())


def _add_scan(doc, name="new"):
    doc["screenspace"]["tasks"].append(_scan(name))
    doc["screenspace"]["events"].append(_event(name))


def _set_field(field, value):
    return lambda doc: doc["transcripts"]["source_transcripts"]["P01"].update(
        {field: value}
    )


def _scans(client):
    return [t["id"] for t in client.get("/screenspace/api/tasks").get_json()["tasks"]]


def _live_entry(client, pid="P01"):
    assert client.get("/api/status").status_code == 200
    return transcripts_server._manifest["source_transcripts"][pid]


def _flush():
    screenspace_server._persist_manifest()
    transcripts_server._persist_manifest()


def test_a_new_scan_shows_up_and_survives_the_next_save(client):
    _other_process(_add_scan)

    assert _scans(client) == ["ss_old", "ss_new"]
    events = client.get("/screenspace/api/events").get_json()["events"]
    assert [e["id"] for e in events] == ["ev_old", "ev_new"]
    _flush()
    assert [t["id"] for t in _saved()["screenspace"]["tasks"]] == ["ss_old", "ss_new"]
    assert _scans(client) == ["ss_old", "ss_new"]


def test_a_save_without_a_request_keeps_both_results(client):
    """The save itself takes them in; no page has to ask first."""
    _other_process(_add_scan)
    _other_process(
        lambda doc: doc["transcripts"]["source_transcripts"].update(P02=_entry("new"))
    )
    _flush()

    saved = _saved()
    assert [e["id"] for e in saved["screenspace"]["events"]] == ["ev_old", "ev_new"]
    assert sorted(saved["transcripts"]["source_transcripts"]) == ["P01", "P02"]


def test_an_unsaved_edit_survives_a_command_line_save(client):
    client.post("/transcripts/api/known-terms", json={"term": "Acme"})
    _other_process(_set_field("summary", "fresh"))

    assert _live_entry(client)["summary"] == "fresh"
    assert transcripts_server._manifest["known_terms"] == ["Acme"]
    _flush()
    saved = _saved()["transcripts"]
    assert saved["known_terms"] == ["Acme"]
    assert saved["source_transcripts"]["P01"]["summary"] == "fresh"


def test_a_summary_edited_here_beats_the_command_line(client):
    client.put("/transcripts/api/agent/summary/P01", json={"summary": "mine"})
    _other_process(_set_field("summary", "theirs"))

    assert _live_entry(client)["summary"] == "mine"
    _flush()
    assert _saved()["transcripts"]["source_transcripts"]["P01"]["summary"] == "mine"


def test_two_transcripts_of_one_participant_never_mix(client):
    entries = transcripts_server._manifest["source_transcripts"]
    entries["P01"] = _entry("made here")
    _other_process(
        lambda doc: doc["transcripts"]["source_transcripts"].update(
            P01=_entry("made there", speakers={"count": 2})
        )
    )

    assert _live_entry(client) == _entry("made here")


def test_a_removed_field_goes_and_a_removed_transcript_stays_gone(client):
    _other_process(
        lambda doc: doc["transcripts"]["source_transcripts"]["P01"].pop("summary")
    )
    assert "summary" not in _live_entry(client)

    del transcripts_server._manifest["source_transcripts"]["P01"]
    _other_process(_set_field("summary", "late"))
    client.get("/api/status")
    assert "P01" not in transcripts_server._manifest["source_transcripts"]


def test_a_dismissed_scan_stays_gone(client):
    client.delete("/screenspace/api/tasks/ss_old?dismiss=true")
    _other_process(_add_scan)

    assert _scans(client) == ["ss_new"]
    _flush()
    assert _scans(client) == ["ss_new"]


def test_another_page_reading_the_section_hides_nothing(client):
    """Workflows and exports parse these sections too."""
    _other_process(_add_scan)
    manifest.load_manifest_section("screenspace")

    assert _scans(client) == ["ss_old", "ss_new"]


def test_moving_the_output_folder_adds_nothing_twice(client, tmp_path):
    other = tmp_path / "other"
    other.mkdir()
    doc = {"screenspace": {"tasks": [_scan("b")], "events": [_event("b")]}}
    (other / config.MANIFEST_FILENAME).write_text(json.dumps(doc))

    assert client.post("/api/dirs", json={"output": str(other)}).status_code == 200

    assert _scans(client) == ["ss_b"]
    events = client.get("/screenspace/api/events").get_json()["events"]
    assert [e["id"] for e in events] == ["ev_b"]


def test_a_deleted_file_comes_back_with_the_next_save(client):
    _file().unlink()

    assert _scans(client) == ["ss_old"]
    _flush()
    assert sorted(_saved()) == ["screenspace", "transcripts"]
