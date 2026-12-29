"""Integration tests for Start-overlay endpoints on the combined Flask app.

Exercises the routes registered directly on ``combined`` (not on a blueprint):

* ``GET  /api/changelog``
* ``GET  /api/dirs``           ``POST /api/dirs``
* ``POST /api/folder-picker``
* ``POST /api/sessions/record``
* ``GET  /api/spreadsheets/google``
* ``POST /api/spreadsheets/google/auth``
* ``GET  /api/update/status``  ``POST /api/update/{check,download,apply,reveal}``

We build the live app via :func:`server.build_combined_app` and drive it
through ``test_client``. State globals (``_google_auth``, ``config.INPUT_DIR``,
etc.) are reset around each test so order doesn't matter.
"""

from __future__ import annotations

import json
import threading
from pathlib import Path

import pytest
from _open_sheet import set_sheet

pytest.importorskip("flask")

import config
import native_dialogs
import manifest
import open_sheet
import server
import settings
import start_settings


@pytest.fixture(scope="module")
def combined_app():
    """The combined Flask app, built once for the module.

    A build costs ~23 ms, almost all of it compiling the six blueprints' ~200
    Werkzeug URL rules; the app object itself carries no per-test state. What it
    *cannot* share is the process-state wiring ``build_combined_app`` also does —
    ``conftest``'s autouse ``_reset_overview_observation_getter`` /
    ``_reset_thinking_agents_getters`` snapshot-and-restore exactly those getters
    around every test, so a once-only build would have its wiring torn down by
    the first test's teardown. Hence the split: routes here, state per test in
    ``app`` below via ``server._init_combined_state``.
    """
    return server.build_combined_app(worksheet=None, default_page="studio")


@pytest.fixture
def app(combined_app, monkeypatch, tmp_path):
    """Combined Flask app with the worksheet unset and dirs pinned to tmp."""
    in_dir = tmp_path / "in"
    out_dir = tmp_path / "out"
    in_dir.mkdir()
    out_dir.mkdir()

    # Pin config dirs so /api/dirs sees a known starting point.
    monkeypatch.setattr(config, "INPUT_DIR", str(in_dir), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(out_dir), raising=False)

    # Persist Start settings to tmp so tests don't touch the user's real file.
    monkeypatch.setattr(
        start_settings, "_settings_path", lambda: tmp_path / "start.json"
    )

    # Reset Google-auth state between tests. The Drive listing cache goes with
    # it: the suite runs -n auto with a random seed, so a listing cached by one
    # test would otherwise answer another test's request.
    monkeypatch.setattr(server, "_google_auth", server._GoogleAuthState())
    monkeypatch.setattr(server, "_google_sheet_list_cache", None)

    # /api/spreadsheets/open reassigns these module globals directly;
    # monkeypatch restores them however the route left them.
    monkeypatch.setattr(server, "_sheet_payload_cache", None)
    monkeypatch.setattr(server, "_active_sheet_meta", None)

    # Re-run only the state half of the app build. The monkeypatch calls above
    # already reset what this test file drives directly; this re-wires the
    # cross-module getters the autouse conftest fixtures restore after each test.
    server._init_combined_state(worksheet=None)

    return combined_app


@pytest.fixture
def client(app):
    return app.test_client()


# ---------- /api/export/status, /api/licenses -------------------------------


def test_export_status_reports_only_exportable_sections(client, monkeypatch):
    def status_for(sections):
        monkeypatch.setattr(server.manifest, "manifest_sections", lambda: sections)
        body = client.get("/api/export/status").get_json()
        return body["screenspace"], body["transcripts"], body["any"]

    assert status_for(set()) == (False, False, False)
    assert status_for({"clips", "composer"}) == (False, False, False)
    assert status_for({"transcripts"}) == (False, True, True)
    assert status_for({"screenspace", "transcripts"}) == (True, True, True)


def test_licenses_lists_the_notice_summary(client, monkeypatch):
    import licenses

    rows = [{"component": "ffmpeg", "license": "LGPL"}]
    monkeypatch.setattr(licenses, "load_components", lambda: rows)
    assert client.get("/api/licenses").get_json()["components"] == rows


def test_licenses_lists_the_default_models(client, monkeypatch):
    # A user's own pick must not change what the table calls a default.
    monkeypatch.setattr(config, "TRANSCRIBE_MODEL", "tiny")
    models = client.get("/api/licenses").get_json()["models"]
    assert [m["bundled"] for m in models] == [True, True, False, False, False]
    assert models[2]["model"] == "Whisper base"
    assert all(m["use"] and m["model"] and m["license"] for m in models)


# ---------- /api/changelog --------------------------------------------------


def test_changelog_returns_entries(client):
    """Happy-path: real CHANGELOG.md parses into a non-empty entries list."""
    resp = client.get("/api/changelog")
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["ok"] is True
    assert isinstance(body["entries"], list)
    # The repo ships a populated CHANGELOG.md; if entries is empty, the
    # parser regex drifted from the file format.
    assert body["entries"], "CHANGELOG.md present but no entries parsed"
    first = body["entries"][0]
    assert {"version", "date", "changes"} <= set(first)
    assert {"tool", "kind", "text"} <= set(first["changes"][0])


def test_changelog_handles_missing_file(client, monkeypatch):
    """A missing CHANGELOG.md returns ok with an empty list (warning logged)."""
    import changelog

    monkeypatch.setattr(changelog, "_changelog_path", lambda: Path("/nope/missing.md"))
    resp = client.get("/api/changelog")
    assert resp.status_code == 200
    assert resp.get_json() == {"ok": True, "entries": []}


# ---------- /api/dirs (GET + POST) ------------------------------------------


def test_dirs_get_returns_current(client, tmp_path):
    resp = client.get("/api/dirs")
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["ok"] is True
    assert body["input"] == str(tmp_path / "in")
    assert body["output"] == str(tmp_path / "out")


def test_dirs_post_updates_both(client, tmp_path):
    new_in = tmp_path / "alt_in"
    new_in.mkdir()
    new_out = tmp_path / "alt_out"  # doesn't exist yet — POST should mkdir
    resp = client.post(
        "/api/dirs",
        data=json.dumps({"input": str(new_in), "output": str(new_out)}),
        content_type="application/json",
    )
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["ok"] is True
    assert body["input"] == str(new_in)
    assert body["output"] == str(new_out)
    assert new_out.is_dir()  # Output dir auto-created


def test_dirs_post_rejects_nonexistent_input(client, tmp_path):
    bogus = tmp_path / "definitely_not_here"
    resp = client.post(
        "/api/dirs",
        data=json.dumps({"input": str(bogus)}),
        content_type="application/json",
    )
    assert resp.status_code == 400
    body = resp.get_json()
    assert body["ok"] is False
    assert "input" in body["errors"]


def test_dirs_post_rejects_output_under_file(client, tmp_path):
    """If the path points at an existing file (not a dir), mkdir fails."""
    blocker = tmp_path / "blocker"
    blocker.write_text("not a directory")
    resp = client.post(
        "/api/dirs",
        data=json.dumps({"output": str(blocker / "child")}),
        content_type="application/json",
    )
    assert resp.status_code == 400
    body = resp.get_json()
    assert body["ok"] is False
    assert "output" in body["errors"]


def test_an_uncaught_error_replies_with_json(client, monkeypatch, capsys):
    def boom():
        raise RuntimeError("disk gone")

    monkeypatch.setattr(start_settings, "load_start_settings", boom)
    resp = client.get("/api/dirs")
    assert resp.status_code == 500
    assert resp.get_json() == {"ok": False, "error": "disk gone"}
    printed = capsys.readouterr()
    assert "Traceback" in printed.out + printed.err

    missing = client.get("/no-such-page")
    assert missing.status_code == 404
    assert not missing.is_json


def test_dirs_post_rejected_during_generation(client, monkeypatch, tmp_path):
    """A folder switch mid-build would send the build's output to the new folder."""
    monkeypatch.setattr(server._slots["generate"], "busy", True)
    resp = client.post("/api/dirs", json={"output": str(tmp_path / "alt_out")})
    assert resp.status_code == 409
    assert config.OUTPUT_DIR == str(tmp_path / "out")


def test_dirs_post_output_change_reloads_artifacts(client, monkeypatch, tmp_path):
    """The old folder's artifacts must not merge into the new folder's manifest."""
    monkeypatch.setattr(server, "_generated_artifacts", [{"id": "old", "file": "x"}])
    monkeypatch.setattr(server, "_generated_reels", [])
    resp = client.post("/api/dirs", json={"output": str(tmp_path / "alt_out")})
    assert resp.status_code == 200
    assert server._generated_artifacts == []


def _write_project(out_dir: Path) -> None:
    """Seed a second project folder with state for every tool."""
    out_dir.mkdir()
    doc = {
        "composer": {
            "cuts": [{"id": "cut_B", "participant": "P01", "start": 1, "end": 5}],
            "ui": {},
        },
        "workflows": {
            "blueprints": [
                {
                    "id": "bp_B",
                    "name": "B blueprint",
                    "nodes": [{"id": "n1", "type": "video_source", "params": {}}],
                    "edges": [],
                }
            ],
        },
        "transcripts": {
            "source_transcripts": {
                "P09": {
                    "segments": [{"id": 0, "start": 0, "end": 1, "text": "B words"}]
                }
            },
            "redact_terms": ["Bterm"],
        },
        "screenspace": {"regions": {"B_region": {"x": 0, "y": 0, "w": 0.5, "h": 0.5}}},
    }
    (out_dir / "clipgen.json").write_text(json.dumps(doc))


def test_dirs_post_output_change_reloads_every_tool(client, tmp_path):
    """Each tool serves and saves the new folder's data, not the old one's."""
    import transcripts_server

    region = {
        "x": 0,
        "y": 0,
        "w": 10,
        "h": 10,
        "canvas_width": 100,
        "canvas_height": 100,
    }
    client.post(
        "/composer/api/cuts", json={"participant": "P01", "start": 10, "end": 20}
    )
    client.post("/screenspace/api/regions", json={"name": "A_region", **region})
    new_out = tmp_path / "B"
    _write_project(new_out)

    assert client.post("/api/dirs", json={"output": str(new_out)}).status_code == 200

    cuts = client.get("/composer/api/manifest").get_json()["manifest"]["cuts"]
    assert [c["id"] for c in cuts] == ["cut_B"]
    bps = client.get("/workflows/api/blueprints").get_json()["blueprints"]
    assert [b["id"] for b in bps] == ["bp_B"]
    assert "B words" in client.get("/transcripts/api/transcript/P09").get_data(True)
    assert list(client.get("/screenspace/api/regions").get_json()["regions"]) == [
        "B_region"
    ]

    client.post(
        "/composer/api/cuts", json={"participant": "P01", "start": 30, "end": 40}
    )
    client.post(
        "/workflows/api/blueprints", json={"name": "new", "nodes": [{"id": "x"}]}
    )
    client.post("/transcripts/api/redact-terms", json={"term": "Zed"})
    client.post("/screenspace/api/regions", json={"name": "B_new", **region})
    transcripts_server._flush_pending_persist()

    doc = json.loads((new_out / "clipgen.json").read_text())
    cut_ids = [c["id"] for c in doc["composer"]["cuts"]]
    assert cut_ids[0] == "cut_B" and len(cut_ids) == 2
    bp_ids = [b["id"] for b in doc["workflows"]["blueprints"]]
    assert bp_ids[0] == "bp_B" and len(bp_ids) == 2
    assert list(doc["transcripts"]["source_transcripts"]) == ["P09"]
    assert doc["transcripts"]["redact_terms"] == ["Bterm", "Zed"]
    assert sorted(doc["screenspace"]["regions"]) == ["B_new", "B_region"]


def test_dirs_post_flushes_pending_writes_to_old_folder(client, tmp_path):
    """A debounced write queued before the switch lands in the old folder."""
    import transcripts_server

    with transcripts_server._manifest_lock:
        transcripts_server._manifest["known_terms"] = ["Aterm"]
    transcripts_server._schedule_persist()
    new_out = tmp_path / "B"
    _write_project(new_out)

    assert client.post("/api/dirs", json={"output": str(new_out)}).status_code == 200

    old = json.loads((tmp_path / "out" / "clipgen.json").read_text())
    assert old["transcripts"]["known_terms"] == ["Aterm"]
    new = json.loads((new_out / "clipgen.json").read_text())
    assert not new["transcripts"].get("known_terms")


def test_sheet_swap_flushes_pending_writes(app, tmp_path):
    """Edits still in the save delay survive opening or closing a sheet."""
    import screenspace_server
    import transcripts_server

    transcripts_server._manifest["known_terms"] = ["Aterm"]
    transcripts_server._schedule_persist()
    screenspace_server._manifest["regions"] = {"hud": {"x": 0, "y": 0, "w": 1, "h": 1}}
    screenspace_server._schedule_persist()
    workers = screenspace_server._worker, transcripts_server._worker

    server._swap_worksheet(None)

    saved = json.loads((tmp_path / "out" / "clipgen.json").read_text())
    assert saved["transcripts"]["known_terms"] == ["Aterm"]
    assert list(saved["screenspace"]["regions"]) == ["hud"]
    assert transcripts_server._manifest["known_terms"] == ["Aterm"]
    assert (screenspace_server._worker, transcripts_server._worker) == workers


def _live_batch(monkeypatch):
    import workflows_server

    monkeypatch.setitem(workflows_server._batches, "batch_x", {})


def _live_agent(monkeypatch):
    import transcripts_server

    monkeypatch.setitem(transcripts_server._orchestrator._in_flight, "summary", {"P01"})


def _live_transcription(monkeypatch):
    import transcripts_server

    tasks = [{"status": "queued"}]
    monkeypatch.setattr(
        transcripts_server._worker, "get_all_tasks", lambda **_kw: tasks
    )


def _live_scan(monkeypatch):
    import screenspace_server

    tasks = [{"status": "paused"}]
    monkeypatch.setattr(
        screenspace_server._worker, "get_all_tasks", lambda **_kw: tasks
    )


def _live_investigation(monkeypatch):
    import agent_loop

    monkeypatch.setattr(agent_loop, "_live", {"record": {"id": "inv_1"}})


def _live_embed(monkeypatch):
    import transcripts_server

    monkeypatch.setattr(transcripts_server._embed_slot, "busy", True)


def _live_normalize(monkeypatch):
    import transcripts_server

    monkeypatch.setattr(transcripts_server._normalize_slot, "busy", True)


_LIVE_WORK = [
    _live_batch,
    _live_agent,
    _live_transcription,
    _live_scan,
    _live_investigation,
    _live_embed,
    _live_normalize,
]


@pytest.mark.parametrize("make_live", _LIVE_WORK)
def test_dirs_post_rejected_during_tool_work(client, monkeypatch, tmp_path, make_live):
    """Live work would land its results in the new folder."""
    make_live(monkeypatch)
    resp = client.post("/api/dirs", json={"output": str(tmp_path / "alt_out")})
    assert resp.status_code == 409
    assert resp.get_json()["error"] == server._TOOL_BUSY_MESSAGE
    assert config.OUTPUT_DIR == str(tmp_path / "out")


def test_dirs_post_rejected_during_composer_export(client, monkeypatch, tmp_path):
    """An export's file and its record must land in the same folder."""
    import composer_server

    before = config.OUTPUT_DIR
    replies = []

    def fake_export(data, *, gif):
        replies.append(client.post("/api/dirs", json={"output": str(tmp_path / "new")}))
        return composer_server.ok()

    monkeypatch.setattr(composer_server, "_run_overlay_export", fake_export)
    for route in ("burn", "gif"):
        assert client.post(f"/composer/api/export/{route}", json={}).status_code == 200
    assert [r.status_code for r in replies] == [409, 409]
    assert before == config.OUTPUT_DIR


def test_dirs_post_same_output_ignores_tool_work(client, monkeypatch, tmp_path):
    """Re-posting the current folder changes nothing, so live work is fine."""
    _live_scan(monkeypatch)
    resp = client.post("/api/dirs", json={"output": str(tmp_path / "out")})
    assert resp.status_code == 200


def test_dirs_post_keeps_the_new_video_watch(client, monkeypatch, tmp_path):
    """The video watch follows the input dir; transcript baselines follow the output."""
    import workflows_server

    copying = (("study_P07.mp4", 10, 1.0),)
    monkeypatch.setitem(workflows_server._watch_pending, "P07", copying)
    new_out = tmp_path / "B"
    new_out.mkdir()
    entry = {"segments": [], "transcribed_at": "2026-01-01T00:00:00"}
    doc = {"transcripts": {"source_transcripts": {"P09": entry}}}
    (new_out / "clipgen.json").write_text(json.dumps(doc))

    assert client.post("/api/dirs", json={"output": str(new_out)}).status_code == 200

    assert workflows_server._watch_pending["P07"] == copying
    assert workflows_server._watch_transcript_baseline == {
        "P09": entry["transcribed_at"]
    }


# ---------- /api/folder-picker ---------------------------------------------


def test_folder_picker_returns_chosen_path(client, monkeypatch):
    """The route returns whatever native_dialogs.open_native_folder_picker returns."""

    monkeypatch.setattr(
        native_dialogs, "open_native_folder_picker", lambda initial="": "/picked"
    )
    resp = client.post(
        "/api/folder-picker",
        data=json.dumps({"initial": "/start"}),
        content_type="application/json",
    )
    assert resp.status_code == 200
    assert resp.get_json() == {"ok": True, "path": "/picked"}


def test_folder_picker_returns_null_on_cancel(client, monkeypatch):

    monkeypatch.setattr(
        native_dialogs, "open_native_folder_picker", lambda initial="": None
    )
    resp = client.post(
        "/api/folder-picker",
        data=json.dumps({}),
        content_type="application/json",
    )
    assert resp.status_code == 200
    assert resp.get_json() == {"ok": True, "path": None}


# ---------- /api/sessions/record -------------------------------------------


def test_sessions_record_happy_path(client, tmp_path):
    payload = {
        "input": str(tmp_path / "in"),
        "output": str(tmp_path / "out"),
        "spreadsheet": {
            "type": "excel",
            "id_or_path": str(tmp_path / "book.xlsx"),
            "label": "book.xlsx",
        },
    }
    resp = client.post(
        "/api/sessions/record",
        data=json.dumps(payload),
        content_type="application/json",
    )
    assert resp.status_code == 200
    assert resp.get_json() == {"ok": True}
    saved = start_settings.load_start_settings()
    assert saved["recent_projects"], "Session record didn't persist"
    entry = saved["recent_projects"][0]
    assert entry["input"] == payload["input"]
    assert entry["output"] == payload["output"]
    assert entry["spreadsheet"]["type"] == "excel"


def test_sessions_record_no_sheet_path(client, tmp_path):
    """Spreadsheet omitted → still records a session with spreadsheet=None."""
    resp = client.post(
        "/api/sessions/record",
        data=json.dumps(
            {"input": str(tmp_path / "in"), "output": str(tmp_path / "out")}
        ),
        content_type="application/json",
    )
    assert resp.status_code == 200
    saved = start_settings.load_start_settings()
    assert saved["recent_projects"][0]["spreadsheet"] is None


def test_sessions_record_stores_the_project_name(client, tmp_path):
    resp = client.post(
        "/api/sessions/record",
        data=json.dumps(
            {
                "input": str(tmp_path / "in"),
                "output": str(tmp_path / "out"),
                "name": "  Coffee machine study  ",
            }
        ),
        content_type="application/json",
    )
    assert resp.status_code == 200
    saved = start_settings.load_start_settings()
    assert saved["recent_projects"][0]["name"] == "Coffee machine study"


def test_sessions_record_rejects_non_string_name(client, tmp_path):
    resp = client.post(
        "/api/sessions/record",
        data=json.dumps(
            {"input": str(tmp_path / "in"), "output": str(tmp_path / "out"), "name": 7}
        ),
        content_type="application/json",
    )
    assert resp.status_code == 400
    assert "name" in resp.get_json()["error"]


def test_sessions_record_omitted_name_keeps_the_stored_one(client, tmp_path):
    payload = {"input": str(tmp_path / "in"), "output": str(tmp_path / "out")}
    client.post(
        "/api/sessions/record",
        data=json.dumps({**payload, "name": "Kept"}),
        content_type="application/json",
    )
    client.post(
        "/api/sessions/record",
        data=json.dumps(payload),
        content_type="application/json",
    )
    saved = start_settings.load_start_settings()
    assert saved["recent_projects"][0]["name"] == "Kept"


def test_sessions_record_rejects_non_string_input(client):
    resp = client.post(
        "/api/sessions/record",
        data=json.dumps({"input": 42, "output": "/some/where"}),
        content_type="application/json",
    )
    assert resp.status_code == 400
    body = resp.get_json()
    assert body["ok"] is False
    assert "input" in body["error"]


def test_sessions_record_rejects_bad_spreadsheet_type(client, tmp_path):
    resp = client.post(
        "/api/sessions/record",
        data=json.dumps(
            {
                "input": str(tmp_path / "in"),
                "output": str(tmp_path / "out"),
                "spreadsheet": {"type": "csv", "id_or_path": "/x"},
            }
        ),
        content_type="application/json",
    )
    assert resp.status_code == 400
    body = resp.get_json()
    assert body["ok"] is False
    assert "google" in body["error"] and "excel" in body["error"]


def test_sessions_record_rejects_non_dict_spreadsheet(client, tmp_path):
    resp = client.post(
        "/api/sessions/record",
        data=json.dumps(
            {
                "input": str(tmp_path / "in"),
                "output": str(tmp_path / "out"),
                "spreadsheet": "not-a-dict",
            }
        ),
        content_type="application/json",
    )
    assert resp.status_code == 400
    body = resp.get_json()
    assert body["ok"] is False


def test_sessions_record_rejects_missing_spreadsheet_id(client, tmp_path):
    resp = client.post(
        "/api/sessions/record",
        data=json.dumps(
            {
                "input": str(tmp_path / "in"),
                "output": str(tmp_path / "out"),
                "spreadsheet": {"type": "google", "id_or_path": "  "},
            }
        ),
        content_type="application/json",
    )
    assert resp.status_code == 400
    body = resp.get_json()
    assert body["ok"] is False
    assert "id_or_path" in body["error"]


# ---------- /api/spreadsheets/excel + /worksheets --------------------------


def _write_workbook(path, titles):
    import openpyxl

    wb = openpyxl.Workbook()
    wb.active.title = titles[0]
    for t in titles[1:]:
        wb.create_sheet(t)
    wb.save(path)
    wb.close()


def test_excel_list_includes_modified(client, tmp_path):
    """Each .xlsx entry carries a numeric file-modified time for the picker."""
    _write_workbook(tmp_path / "in" / "study.xlsx", ["Sheet1"])
    resp = client.get("/api/spreadsheets/excel")
    body = resp.get_json()
    assert body["ok"] is True
    names = [f["name"] for f in body["files"]]
    assert "study.xlsx" in names
    entry = next(f for f in body["files"] if f["name"] == "study.xlsx")
    assert isinstance(entry["modified"], (int, float))
    assert entry["modified"] > 0


def test_worksheets_route_excel(client, tmp_path):
    """The worksheets route lists an .xlsx's tabs + the priority recommendation."""
    wb_path = tmp_path / "in" / "multi.xlsx"
    _write_workbook(wb_path, ["Intro", "Data", "Extra"])
    resp = client.get(
        "/api/spreadsheets/worksheets",
        query_string={"type": "excel", "id_or_path": str(wb_path)},
    )
    body = resp.get_json()
    assert body["ok"] is True
    assert body["worksheets"] == ["Intro", "Data", "Extra"]
    assert body["recommended"] == "Data"


def test_worksheets_route_rejects_bad_type(client):
    resp = client.get(
        "/api/spreadsheets/worksheets",
        query_string={"type": "bogus", "id_or_path": "x"},
    )
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False


def test_worksheets_route_google_requires_auth(client):
    resp = client.get(
        "/api/spreadsheets/worksheets",
        query_string={"type": "google", "id_or_path": "My Study"},
    )
    assert resp.get_json()["ok"] is False


def _write_preview_workbook(path, participants, filename_row=None):
    """Write a one-tab .xlsx with *participants* and an optional Filename row.

    ``filename_row`` maps a participant id to its Filename-row override cell.
    """
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "Study"
    ws["A2"] = "ID"
    ws["D2"] = "Observation"
    ws["E2"] = "Category"
    for i, pid in enumerate(participants):
        ws.cell(row=2, column=2 + i, value=pid)
    if filename_row:
        ws["A3"] = "Filename"
        for i, pid in enumerate(participants):
            override = filename_row.get(pid)
            if override:
                ws.cell(row=3, column=2 + i, value=override)
    wb.save(path)
    wb.close()


def test_preview_reports_expected_filenames_and_disk_status(client, tmp_path):
    """Each participant gets its expected name plus whether it is on disk."""
    wb_path = tmp_path / "in" / "preview.xlsx"
    _write_preview_workbook(wb_path, ["P01", "P02"])
    (tmp_path / "in" / "study_P01.mp4").write_bytes(b"")

    resp = client.get(
        "/api/spreadsheets/preview",
        query_string={
            "type": "excel",
            "id_or_path": str(wb_path),
            "input_dir": str(tmp_path / "in"),
        },
    )
    body = resp.get_json()
    assert body["ok"] is True
    assert body["study"] == "study"
    assert body["participants"] == [
        {
            "id": "P01",
            "filenames": ["study_P01.mp4"],
            "found": True,
            "override": False,
            "override_value": "",
            "sheet_value": "",
        },
        {
            "id": "P02",
            "filenames": ["study_P02.mp4"],
            "found": False,
            "override": False,
            "override_value": "",
            "sheet_value": "",
        },
    ]
    assert body["unmatched"] == []


def test_preview_honours_the_filename_row_override(client, tmp_path):
    """A plus-separated Filename cell previews both parts, in order."""
    wb_path = tmp_path / "in" / "override.xlsx"
    _write_preview_workbook(
        wb_path, ["P01"], filename_row={"P01": "morning.mp4 + afternoon.mp4"}
    )
    (tmp_path / "in" / "morning.mp4").write_bytes(b"")

    body = client.get(
        "/api/spreadsheets/preview",
        query_string={
            "type": "excel",
            "id_or_path": str(wb_path),
            "input_dir": str(tmp_path / "in"),
        },
    ).get_json()
    entry = body["participants"][0]
    assert entry["filenames"] == ["morning.mp4", "afternoon.mp4"]
    assert entry["override"] is True
    assert entry["found"] is False  # afternoon.mp4 is missing


def test_preview_lists_unclaimed_videos_for_the_override_datalist(client, tmp_path):
    """Footage sitting unused in the folder is what an override is likely to want."""
    wb_path = tmp_path / "in" / "preview.xlsx"
    _write_preview_workbook(wb_path, ["P01"])
    (tmp_path / "in" / "study_P01.mp4").write_bytes(b"")
    (tmp_path / "in" / "session two.mp4").write_bytes(b"")

    body = client.get(
        "/api/spreadsheets/preview",
        query_string={
            "type": "excel",
            "id_or_path": str(wb_path),
            "input_dir": str(tmp_path / "in"),
        },
    ).get_json()
    # The claimed file is not offered; the orphan is.
    assert body["unmatched"] == ["session two.mp4"]


def test_preview_applies_a_stored_user_override(client, tmp_path):
    """A saved override wins over the sheet's own Filename row."""
    wb_path = tmp_path / "in" / "override.xlsx"
    _write_preview_workbook(wb_path, ["P01"], filename_row={"P01": "morning.mp4"})
    (tmp_path / "in" / "actually-this-one.mp4").write_bytes(b"")
    start_settings.set_filename_override(
        "excel", str(wb_path), "Data", "P01", "actually-this-one.mp4"
    )

    body = client.get(
        "/api/spreadsheets/preview",
        query_string={
            "type": "excel",
            "id_or_path": str(wb_path),
            "input_dir": str(tmp_path / "in"),
        },
    ).get_json()
    entry = body["participants"][0]
    assert entry["filenames"] == ["actually-this-one.mp4"]
    assert entry["found"] is True
    assert entry["override_value"] == "actually-this-one.mp4"
    assert entry["sheet_value"] == "morning.mp4"  # what Restore falls back to


def test_override_route_persists_and_recomputes_the_row(client, tmp_path):
    (tmp_path / "in" / "recording 3.mp4").write_bytes(b"")

    body = client.post(
        "/api/spreadsheets/preview/override",
        json={
            "type": "excel",
            "id_or_path": str(tmp_path / "in" / "study.xlsx"),
            "worksheet": "Data",
            "participant": "P01",
            "filename": "recording 3.mp4",
            "study": "study",
            "input_dir": str(tmp_path / "in"),
        },
    ).get_json()

    assert body["ok"] is True
    assert body["row"] == {
        "id": "P01",
        "filenames": ["recording 3.mp4"],
        "found": True,
        "override": True,
        "override_value": "recording 3.mp4",
        "sheet_value": "",
    }
    assert start_settings.filename_overrides(
        "excel", str(tmp_path / "in" / "study.xlsx"), "Data"
    ) == {"P01": "recording 3.mp4"}


def test_override_route_clears_back_to_the_sheet_value(client, tmp_path):
    wb = str(tmp_path / "in" / "study.xlsx")
    start_settings.set_filename_override("excel", wb, "Data", "P01", "wrong.mp4")

    body = client.post(
        "/api/spreadsheets/preview/override",
        json={
            "type": "excel",
            "id_or_path": wb,
            "worksheet": "Data",
            "participant": "P01",
            "filename": "",
            "study": "study",
            "sheet_value": "morning.mp4",
            "input_dir": str(tmp_path / "in"),
        },
    ).get_json()

    assert body["row"]["filenames"] == ["morning.mp4"]
    assert body["row"]["override_value"] == ""
    assert start_settings.filename_overrides("excel", wb, "Data") == {}


def test_override_route_refreshes_the_cached_participant_lists(client, tmp_path):
    """Transcripts/Screenspace cache on the input dir's mtime, which an override
    does not move — the edit has to poke that gate or those pages keep serving
    the previous file."""
    import transcripts_server

    in_dir = tmp_path / "in"
    (in_dir / "study_P01.mp4").write_bytes(b"")
    (in_dir / "recording 3.mp4").write_bytes(b"")
    wb_path = in_dir / "cache.xlsx"
    _write_preview_workbook(wb_path, ["P01"])

    client.post(
        "/api/spreadsheets/open", json={"type": "excel", "id_or_path": str(wb_path)}
    )
    transcripts_server._refresh_participants()
    before = transcripts_server._participants[0]["video_paths"]
    assert [Path(p).name for p in before] == ["study_P01.mp4"]

    client.post(
        "/api/spreadsheets/preview/override",
        json={
            "type": "excel",
            "id_or_path": str(wb_path),
            "worksheet": "Data",
            "participant": "P01",
            "filename": "recording 3.mp4",
            "study": "study",
            "input_dir": str(in_dir),
        },
    )
    transcripts_server._refresh_participants()
    after = transcripts_server._participants[0]["video_paths"]
    assert [Path(p).name for p in after] == ["recording 3.mp4"]


def test_override_route_rejects_a_missing_participant(client):
    body = client.post(
        "/api/spreadsheets/preview/override",
        json={"type": "excel", "id_or_path": "/x.xlsx", "filename": "a.mp4"},
    ).get_json()
    assert body["ok"] is False


def test_open_seeds_the_session_filename_overrides(client, tmp_path):
    """Opening a sheet points the whole session at that sheet's overrides."""
    wb_path = tmp_path / "in" / "open.xlsx"
    _write_preview_workbook(wb_path, ["P01"])
    start_settings.set_filename_override(
        "excel", str(wb_path), "Data", "P01", "recording 3.mp4"
    )

    resp = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": str(wb_path)},
    )
    assert resp.get_json()["ok"] is True
    assert config.FILENAME_OVERRIDES == {"P01": "recording 3.mp4"}

    client.post("/api/spreadsheets/close", json={})
    assert config.FILENAME_OVERRIDES == {}


def test_preview_does_not_swap_the_active_sheet(client, tmp_path):
    """Previewing is read-only: no sheet is loaded as a side effect."""
    wb_path = tmp_path / "in" / "preview.xlsx"
    _write_preview_workbook(wb_path, ["P01"])
    assert client.get("/api/status").get_json()["sheet_loaded"] is False

    client.get(
        "/api/spreadsheets/preview",
        query_string={"type": "excel", "id_or_path": str(wb_path)},
    )
    assert client.get("/api/status").get_json()["sheet_loaded"] is False


def test_preview_reports_an_unreadable_worksheet(client, tmp_path):
    """A sheet with no clipgen headers fails with guidance, not a stack trace."""
    import openpyxl

    wb_path = tmp_path / "in" / "empty.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = "nothing useful"
    wb.active["A2"] = "still nothing"
    wb.save(wb_path)
    wb.close()

    resp = client.get(
        "/api/spreadsheets/preview",
        query_string={"type": "excel", "id_or_path": str(wb_path)},
    )
    body = resp.get_json()
    assert body["ok"] is False
    assert "Observation" in body["error"]


def test_preview_rejects_bad_type(client):
    resp = client.get(
        "/api/spreadsheets/preview",
        query_string={"type": "bogus", "id_or_path": "x"},
    )
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False


def test_preview_google_requires_auth(client):
    resp = client.get(
        "/api/spreadsheets/preview",
        query_string={"type": "google", "id_or_path": "My Study"},
    )
    assert resp.get_json()["ok"] is False


def _write_valid_workbook(path, tabs, study="Study"):
    """Write an .xlsx whose every tab has a minimal valid clipgen layout."""
    import openpyxl

    wb = openpyxl.Workbook()
    for i, (title, pid) in enumerate(tabs):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = title
        ws["A1"] = study
        ws["A2"] = "ID"
        ws["B2"] = pid
        ws["D2"] = "Observation"
        ws["E2"] = "Category"
        ws["A3"] = "1"
        ws["B3"] = "00:10-00:20"
        ws["D3"] = "Obs"
        ws["E3"] = "CatA"
    wb.save(path)
    wb.close()


def _open_excel(client, path):
    return client.post(
        "/api/spreadsheets/open", json={"type": "excel", "id_or_path": str(path)}
    )


def _sheet_seen_by_tools(client):
    """The sheet participants each tool shows, and the study a workflow run gets."""
    import threading

    import workflows_server

    seen = {"studio": client.get("/studio/api/sheet").get_json()["participants"]}
    for tool in ("screenspace", "transcripts", "composer"):
        listed = client.get(f"/{tool}/api/participants").get_json()
        seen[tool] = [p["id"] for p in listed["participants"] if p["in_sheet"]]
        assert listed["has_sheet"] is bool(seen["studio"])
    run = workflows_server._build_node_context(threading.Event())
    assert (run.worksheet is None) is (run.sheet_context is None)
    return seen, getattr(run.sheet_context, "study_name", None)


def _on_sheet(pid):
    tools = ("studio", "screenspace", "transcripts", "composer")
    return {tool: [pid] for tool in tools}


@pytest.fixture
def two_sheets(tmp_path):
    """Two workbooks with one participant each, and a video for both."""
    for study, pid in (("alpha", "P01"), ("beta", "P02")):
        _write_valid_workbook(tmp_path / f"{study}.xlsx", [("Data", pid)], study)
        (tmp_path / "in" / f"{study}_{pid}.mp4").write_bytes(b"")
    return tmp_path / "alpha.xlsx", tmp_path / "beta.xlsx"


def test_every_tool_follows_the_open_sheet(client, two_sheets):
    """Opening, switching and closing a sheet reaches all five tools."""
    first, second = two_sheets
    assert _open_excel(client, first).status_code == 200
    assert _sheet_seen_by_tools(client) == (_on_sheet("P01"), "alpha")

    assert _open_excel(client, second).status_code == 200
    assert _sheet_seen_by_tools(client) == (_on_sheet("P02"), "beta")

    assert client.post("/api/spreadsheets/close").status_code == 200
    seen, study = _sheet_seen_by_tools(client)
    assert study is None and not any(seen.values())


def test_a_failed_open_keeps_the_old_sheet_everywhere(client, two_sheets, tmp_path):
    import openpyxl

    assert _open_excel(client, two_sheets[0]).status_code == 200
    version = client.get("/studio/api/sheet").get_json()["sheet_version"]
    broken = tmp_path / "broken.xlsx"
    openpyxl.Workbook().save(broken)

    reply = _open_excel(client, broken)

    assert reply.status_code == 500
    assert reply.get_json()["error"] == "Could not parse the spreadsheet"
    assert _sheet_seen_by_tools(client) == (_on_sheet("P01"), "alpha")
    assert client.get("/api/status").get_json()["spreadsheet_label"] == "alpha (Data)"
    after = client.get("/studio/api/sheet").get_json()["sheet_version"]
    assert after >= version


def test_an_edit_made_before_a_switch_survives_it(client, two_sheets, tmp_path):
    client.post("/transcripts/api/known-terms", json={"term": "Aterm"})
    assert _open_excel(client, two_sheets[1]).status_code == 200

    terms = client.get("/transcripts/api/known-terms").get_json()["terms"]
    saved = json.loads((tmp_path / "out" / "clipgen.json").read_text())
    assert terms == saved["transcripts"]["known_terms"] == ["Aterm"]


def test_open_excel_with_worksheet_reflected_in_status(client, tmp_path):
    """Opening a chosen tab loads it and surfaces it via /api/status."""
    wb_path = tmp_path / "in" / "multi.xlsx"
    _write_valid_workbook(
        wb_path, [("Intro", "P01"), ("Data", "P02"), ("Extra", "P03")]
    )
    resp = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": str(wb_path), "worksheet": "Extra"},
    )
    assert resp.get_json()["ok"] is True
    st = client.get("/api/status").get_json()
    assert st["spreadsheet_worksheet"] == "Extra"
    assert st["spreadsheet_label"].endswith("(Extra)")
    # Confirm the Extra tab's data actually loaded (its participant is P03).
    sheet = client.get("/studio/api/sheet").get_json()
    assert sheet["participants"] == ["P03"]


def test_open_excel_records_the_project_name(client, tmp_path):
    """The Start overlay rides project_name along with the sheet open."""
    wb_path = tmp_path / "in" / "named.xlsx"
    _write_valid_workbook(wb_path, [("Data", "P01")])
    resp = client.post(
        "/api/spreadsheets/open",
        json={
            "type": "excel",
            "id_or_path": str(wb_path),
            "project_name": "Coffee machine study",
        },
    )
    assert resp.get_json()["ok"] is True
    saved = start_settings.load_start_settings()
    assert saved["recent_projects"][0]["name"] == "Coffee machine study"


def test_open_excel_rejects_non_string_project_name(client, tmp_path):
    wb_path = tmp_path / "in" / "named.xlsx"
    _write_valid_workbook(wb_path, [("Data", "P01")])
    resp = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": str(wb_path), "project_name": 7},
    )
    assert resp.status_code == 400
    assert "project_name" in resp.get_json()["error"]


def test_open_excel_without_worksheet_uses_priority_tab(client, tmp_path):
    """No worksheet field → priority auto-pick ("Data"), not the first tab."""
    wb_path = tmp_path / "in" / "multi.xlsx"
    _write_valid_workbook(
        wb_path, [("Intro", "P01"), ("Data", "P02"), ("Extra", "P03")]
    )
    resp = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": str(wb_path)},
    )
    assert resp.get_json()["ok"] is True
    st = client.get("/api/status").get_json()
    assert st["spreadsheet_worksheet"] == "Data"


# ---------- /api/spreadsheets/google + /auth -------------------------------


def test_google_list_unauthenticated(client):
    """No cached client → authenticated=False, no in-flight flag."""
    resp = client.get("/api/spreadsheets/google")
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["ok"] is True
    assert body["authenticated"] is False
    assert body["auth_in_flight"] is False
    assert body["sheets"] == []


def test_google_list_unauthenticated_explains_credentials(client):
    """The overlay could say "check credentials.json" but never what that file
    is or where it goes — the searched paths only ever reached stdout, which a
    windowed launch has no console for."""
    import cli

    body = client.get("/api/spreadsheets/google").get_json()
    assert body["credentials_filename"] == "credentials.json"
    assert body["credentials_paths"] == [str(p) for p in cli.credentials_search_paths()]
    assert len(body["credentials_paths"]) >= 2
    assert "gspread" in body["credentials_guide_url"]
    # Empty string (not null) when nothing is on disk, so the JS can branch on
    # truthiness without a null check.
    assert isinstance(body["credentials_found"], str)


def test_google_list_authenticated(client, monkeypatch):
    """Sheet metadata (incl. modifiedTime) comes from get_all_spreadsheet_meta."""
    server._google_auth.client = object()  # stand-in
    import google_api

    monkeypatch.setattr(
        google_api,
        "get_all_spreadsheet_meta",
        lambda _c: [
            {"name": "Alpha", "id": "a", "modifiedTime": "2026-07-20T10:00:00Z"},
            {"name": "Beta", "id": "b", "modifiedTime": ""},
        ],
    )
    resp = client.get("/api/spreadsheets/google")
    body = resp.get_json()
    assert body["authenticated"] is True
    assert [s["name"] for s in body["sheets"]] == ["Alpha", "Beta"]
    # id stays the name (open-by-name contract), modifiedTime flows through.
    assert body["sheets"][0]["id"] == "Alpha"
    assert body["sheets"][0]["modifiedTime"] == "2026-07-20T10:00:00Z"


def test_google_list_surfaces_api_error(client, monkeypatch):
    server._google_auth.client = object()
    import google_api

    def _boom(_c):
        raise RuntimeError("rate limited")

    monkeypatch.setattr(google_api, "get_all_spreadsheet_meta", _boom)
    resp = client.get("/api/spreadsheets/google")
    body = resp.get_json()
    assert body["authenticated"] is True
    assert "rate limited" in body["auth_error"]
    assert body["sheets"] == []


def _count_drive_listings(monkeypatch, metas=None):
    """Patch the Drive listing with a call counter. Returns the counter list."""
    import google_api

    calls: list[int] = []
    rows = metas if metas is not None else [{"name": "Alpha", "id": "a"}]

    def _list(_c):
        calls.append(1)
        return [dict(m) for m in rows]

    monkeypatch.setattr(google_api, "get_all_spreadsheet_meta", _list)
    return calls


def test_google_list_second_call_is_served_from_cache(client, monkeypatch):
    """Within the TTL a repeat listing costs no Drive round-trip."""
    server._google_auth.client = object()
    calls = _count_drive_listings(monkeypatch)

    first = client.get("/api/spreadsheets/google").get_json()
    second = client.get("/api/spreadsheets/google").get_json()

    assert len(calls) == 1
    assert first["sheets"] == second["sheets"]


def test_google_list_refresh_param_relists(client, monkeypatch):
    """?refresh=true is the picker's escape hatch for a mid-session sheet."""
    server._google_auth.client = object()
    calls = _count_drive_listings(monkeypatch)

    client.get("/api/spreadsheets/google")
    client.get("/api/spreadsheets/google", query_string={"refresh": "true"})

    assert len(calls) == 2


def test_google_list_cache_expires(client, monkeypatch):
    server._google_auth.client = object()
    calls = _count_drive_listings(monkeypatch)
    monkeypatch.setattr(server, "_GOOGLE_SHEET_LIST_TTL_SEC", 0)

    client.get("/api/spreadsheets/google")
    client.get("/api/spreadsheets/google")

    assert len(calls) == 2


def test_google_list_failure_is_not_cached(client, monkeypatch):
    """A rate-limited listing must not poison the cache with an empty result."""
    server._google_auth.client = object()
    import google_api

    def _boom(_c):
        raise RuntimeError("rate limited")

    monkeypatch.setattr(google_api, "get_all_spreadsheet_meta", _boom)
    assert (
        "rate limited"
        in client.get("/api/spreadsheets/google").get_json()["auth_error"]
    )

    _count_drive_listings(monkeypatch)
    body = client.get("/api/spreadsheets/google").get_json()
    assert [s["name"] for s in body["sheets"]] == ["Alpha"]


def test_google_auth_invalidates_the_listing_cache(client, monkeypatch):
    """A newly signed-in account must not inherit the previous one's listing."""
    import threading

    server._google_sheet_list_cache = (1.0, [{"name": "Stale", "id": "s"}])

    def fake_thread(target, daemon=True):
        target()

        class _Joined:
            def start(self_inner):
                pass

        return _Joined()

    monkeypatch.setattr(threading, "Thread", fake_thread)
    import cli

    monkeypatch.setattr(cli, "authenticate_google", lambda: object())

    client.post("/api/spreadsheets/google/auth", json={})
    assert server._google_sheet_list_cache is None


def test_open_by_name_relists_when_the_name_is_missing(monkeypatch):
    """A sheet created after the cache filled stays openable inside the TTL."""
    import app as _app

    monkeypatch.setattr(server, "_google_auth", server._GoogleAuthState())
    server._google_auth.client = object()
    monkeypatch.setattr(server, "_google_sheet_list_cache", None)
    calls = _count_drive_listings(monkeypatch, [{"name": "Alpha", "id": "a"}])

    seen: list[list[str]] = []

    def _open(_client, doc_list, _name, worksheet_name=None):
        seen.append(list(doc_list))
        return object()

    monkeypatch.setattr(_app, "open_spreadsheet_by_name", _open)

    server._open_worksheet_for("google", "Alpha", None)
    assert len(calls) == 1  # cached name: no second listing

    server._open_worksheet_for("google", "Brand New", None)
    assert len(calls) == 2  # unknown name: one forced re-list
    assert seen == [["Alpha"], ["Alpha"]]


def test_worksheets_route_reuses_the_cached_names(client, monkeypatch):
    """The worksheet dropdown takes the cached doc list instead of re-listing."""
    import app as _app

    server._google_auth.client = object()
    calls = _count_drive_listings(monkeypatch)

    received: list[list[str] | None] = []

    def _titles(_client, _id_or_path, doc_list=None):
        received.append(doc_list)
        return ["Data"], "Data"

    monkeypatch.setattr(_app, "list_worksheet_titles", _titles)

    client.get("/api/spreadsheets/google")  # primes the cache
    resp = client.get(
        "/api/spreadsheets/worksheets",
        query_string={"type": "google", "id_or_path": "Alpha"},
    )

    assert resp.get_json()["worksheets"] == ["Data"]
    assert received == [["Alpha"]]
    assert len(calls) == 1


def test_worksheets_route_google_url_skips_the_drive_listing(client, monkeypatch):
    """A URL resolves without a listing — the doc list stays None."""
    import app as _app

    server._google_auth.client = object()
    calls = _count_drive_listings(monkeypatch)

    received: list[list[str] | None] = []

    def _titles(_client, _id_or_path, doc_list=None):
        received.append(doc_list)
        return ["Data"], "Data"

    monkeypatch.setattr(_app, "list_worksheet_titles", _titles)
    client.get(
        "/api/spreadsheets/worksheets",
        query_string={
            "type": "google",
            "id_or_path": "https://docs.google.com/spreadsheets/d/abc",
        },
    )

    assert received == [None]
    assert calls == []


def test_google_auth_short_circuits_when_already_authenticated(client):
    """POST /auth returns authenticated=True without spawning a thread."""
    server._google_auth.client = object()
    resp = client.post("/api/spreadsheets/google/auth", json={})
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["ok"] is True
    assert body["started"] is False
    assert body["authenticated"] is True


def test_google_auth_short_circuits_when_in_flight(client):
    server._google_auth.in_flight = True
    resp = client.post("/api/spreadsheets/google/auth", json={})
    body = resp.get_json()
    assert body["started"] is False
    assert body["in_flight"] is True


def test_google_auth_runs_handler_when_idle(client, monkeypatch):
    """When no client and no flight, the thread runs cli.authenticate_google."""
    import threading

    # Force the spawned thread to run inline so we can assert end state.
    def fake_thread(target, daemon=True):
        target()

        class _Joined:
            def start(self_inner):
                pass

        return _Joined()

    monkeypatch.setattr(threading, "Thread", fake_thread)

    sentinel = object()
    import cli

    monkeypatch.setattr(cli, "authenticate_google", lambda: sentinel)

    resp = client.post("/api/spreadsheets/google/auth", json={})
    assert resp.status_code == 202
    body = resp.get_json()
    assert body["started"] is True
    # After the (synchronous) thread ran, state should reflect success.
    assert server._google_auth.client is sentinel
    assert server._google_auth.in_flight is False
    assert server._google_auth.error == ""


def test_google_auth_records_thread_error(client, monkeypatch):
    import threading

    def fake_thread(target, daemon=True):
        target()

        class _Joined:
            def start(self_inner):
                pass

        return _Joined()

    monkeypatch.setattr(threading, "Thread", fake_thread)

    import cli

    def _explode():
        raise RuntimeError("creds missing")

    monkeypatch.setattr(cli, "authenticate_google", _explode)

    client.post("/api/spreadsheets/google/auth", json={})
    assert server._google_auth.client is None
    assert "creds missing" in server._google_auth.error
    assert server._google_auth.in_flight is False


def test_rejected_google_sign_in_asks_to_connect_again(client, monkeypatch, tmp_path):
    """An expired sign-in shows Connect, and Connect replaces the dead token."""
    import cli
    import google_api
    from google.auth.exceptions import RefreshError

    def _rejected(_client):
        raise RefreshError("invalid_grant", {"error": "invalid_grant"})

    token = tmp_path / "authorized_user.json"
    token.write_text("{}")
    monkeypatch.setattr(cli, "_gspread_config_dir", lambda: tmp_path)
    monkeypatch.setattr(google_api, "get_all_spreadsheet_meta", _rejected)
    server._google_auth.client = object()

    body = client.get("/api/spreadsheets/google").get_json()
    assert body["authenticated"] is False
    assert body["auth_error"] == google_api.SIGN_IN_EXPIRED
    assert body["credentials_paths"]
    assert token.exists(), "only a Connect click may remove the saved sign-in"

    done = threading.Event()

    def _sign_in():
        assert not token.exists()
        done.set()
        return object()

    monkeypatch.setattr(cli, "authenticate_google", _sign_in)
    client.post("/api/spreadsheets/google/auth", json={})
    assert done.wait(5)


@pytest.mark.parametrize("route", ["google", "worksheets", "open"])
def test_no_internet_keeps_the_google_sign_in(client, monkeypatch, route):
    import google_api
    from google.auth.exceptions import TransportError

    def _offline(_client):
        raise TransportError("Max retries exceeded")

    monkeypatch.setattr(google_api, "get_all_spreadsheet_meta", _offline)
    server._google_auth.client = object()
    source = {"type": "google", "id_or_path": "Alpha"}
    if route == "open":
        body = client.post("/api/spreadsheets/open", json=source).get_json()
    else:
        body = client.get(f"/api/spreadsheets/{route}", query_string=source).get_json()

    assert "Check your internet" in (body.get("auth_error") or body["error"])
    assert server._google_auth.client is not None
    assert server._google_auth.expired is False


# ---------- sheet-switch guard during active generation ---------------------


def test_spreadsheets_open_rejected_during_generation(client, monkeypatch):
    """Switching spreadsheets is rejected with 409 while a clip generation is
    in progress, so the generated lists are not rebound under an active stream."""
    monkeypatch.setattr(server._slots["generate"], "busy", True)
    resp = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": "/tmp/whatever.xlsx"},
    )
    assert resp.status_code == 409
    data = resp.get_json()
    assert data["ok"] is False
    assert "in progress" in data["error"]


def test_spreadsheets_open_unparseable_sheet_rolls_back(client, monkeypatch):
    """A sheet that fails to parse returns 500 and keeps the previous sheet."""
    import spreadsheet

    prev_ws = object()
    set_sheet(monkeypatch, worksheet=prev_ws)
    monkeypatch.setattr(
        server, "_open_worksheet_for", lambda *a, **k: (object(), "Broken")
    )
    monkeypatch.setattr(spreadsheet, "build_sheet_context", lambda ws: None)
    resp = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": "/tmp/broken.xlsx"},
    )
    assert resp.status_code == 500
    assert resp.get_json()["error"] == "Could not parse the spreadsheet"
    assert open_sheet.current().worksheet is prev_ws


def test_spreadsheets_open_rejected_during_intake(client, monkeypatch):
    """An in-flight intake stream also blocks a spreadsheet switch."""
    monkeypatch.setattr(server._slots["intake"], "busy", True)
    resp = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": "/tmp/whatever.xlsx"},
    )
    assert resp.status_code == 409
    assert resp.get_json()["ok"] is False


def test_spreadsheets_open_rejected_during_timeline_viewer(client, monkeypatch):
    """A timeline-viewer build blocks a spreadsheet switch: it appends into the
    shared generated list/manifest, so a swap mid-build would rebind those under
    it and mix old-sheet artifacts into the new sheet."""
    monkeypatch.setattr(server._slots["timeline_viewer"], "busy", True)
    resp = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": "/tmp/whatever.xlsx"},
    )
    assert resp.status_code == 409
    assert resp.get_json()["ok"] is False


def test_spreadsheets_open_rejected_during_gallery(client, monkeypatch):
    """A gallery build also blocks a spreadsheet switch."""
    monkeypatch.setattr(server._slots["gallery"], "busy", True)
    resp = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": "/tmp/whatever.xlsx"},
    )
    assert resp.status_code == 409
    assert resp.get_json()["ok"] is False


def test_spreadsheets_close_rejected_during_reel(client, monkeypatch):
    """Closing the spreadsheet is rejected with 409 while a reel build runs."""
    monkeypatch.setattr(server._slots["reel"], "busy", True)
    resp = client.post("/api/spreadsheets/close")
    assert resp.status_code == 409
    assert resp.get_json()["ok"] is False


@pytest.mark.parametrize("make_live", _LIVE_WORK)
def test_spreadsheets_open_rejected_during_tool_work(
    client, monkeypatch, tmp_path, make_live
):
    """Live work keeps the sheet it started with, so it blocks a switch."""
    path = tmp_path / "study.xlsx"
    _write_valid_workbook(path, [("Sheet", "P01")])
    make_live(monkeypatch)
    resp = client.post(
        "/api/spreadsheets/open", json={"type": "excel", "id_or_path": str(path)}
    )
    assert resp.status_code == 409
    assert resp.get_json()["error"] == server._TOOL_BUSY_MESSAGE
    assert open_sheet.current().worksheet is None


def test_spreadsheets_open_keeps_a_queued_transcription(client, monkeypatch, tmp_path):
    """Opening a sheet must not cancel the transcription queue."""
    import transcripts
    import transcripts_server

    path = tmp_path / "study.xlsx"
    _write_valid_workbook(path, [("Sheet", "P01")])
    worker = transcripts.TranscriptWorker()  # never started, so the task stays queued
    monkeypatch.setattr(transcripts_server, "_worker", worker)
    task_id = worker.enqueue(transcripts._new_task("transcribe", "tr", "P01"))
    resp = client.post(
        "/api/spreadsheets/open", json={"type": "excel", "id_or_path": str(path)}
    )
    assert resp.status_code == 409
    task = worker.get_task(task_id)
    assert task is not None and task["status"] == "queued"


@pytest.mark.parametrize("make_live", _LIVE_WORK)
def test_spreadsheets_close_rejected_during_tool_work(client, monkeypatch, make_live):
    """Closing the sheet swaps too, so live work blocks it."""
    sentinel = object()
    set_sheet(monkeypatch, worksheet=sentinel)
    make_live(monkeypatch)
    resp = client.post("/api/spreadsheets/close")
    assert resp.status_code == 409
    assert open_sheet.current().worksheet is sentinel


def test_combined_server_forces_non_interactive(monkeypatch):
    """The web server has no console: serve_combined_app must flip
    utils.NO_INPUT_MODE on so a missing source video is skipped-and-reported
    instead of blocking a Flask/daemon thread on input() (regression: watch-dir
    triggered runs + Studio generate hung on the fuzzy-match prompt)."""
    import utils

    def _fake_app(environ, start_response):
        start_response("200 OK", [("Content-Type", "text/plain")])
        return [b"ok"]

    monkeypatch.setattr(utils, "NO_INPUT_MODE", False)
    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **kwargs: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "build_combined_app", lambda **kwargs: _fake_app)
    monkeypatch.setattr(server, "_SERVER_POLL_INTERVAL", 0.01)

    live = server.serve_combined_app(port=0, block_until_ready=True)
    try:
        assert utils.NO_INPUT_MODE is True
        assert live.boot["ready"] is True
    finally:
        # Close the socket directly: stop_combined_app would import the heavy
        # blueprint modules to stop workers the fake app never started.
        live.srv.shutdown()
        live.srv.server_close()


def test_start_settings_toggles_are_independent(client):
    """Turning off project history must not also stop remembering the window.

    They are two checkboxes with two meanings; wiring the window rect to
    persist_enabled made the feature a silent no-op for anyone who had already
    opted out of recents.
    """
    resp = client.post(
        "/api/start-settings",
        data=json.dumps({"persist_enabled": False}),
        content_type="application/json",
    )
    assert resp.status_code == 200
    settings = resp.get_json()["settings"]
    assert settings["persist_enabled"] is False
    assert settings["remember_window"] is True

    start_settings.record_window_geometry(10, 20, 1200, 800)
    assert start_settings.load_window_geometry() is not None


def test_start_settings_remember_window_toggle(client):
    resp = client.post(
        "/api/start-settings",
        data=json.dumps({"remember_window": False}),
        content_type="application/json",
    )
    assert resp.status_code == 200
    assert resp.get_json()["settings"]["remember_window"] is False

    start_settings.record_window_geometry(10, 20, 1200, 800)
    assert start_settings.load_window_geometry() is None


def test_start_settings_get_reports_desktop_launch(client, monkeypatch):
    """The overlay only offers the window toggle when there is a window."""
    import utils

    monkeypatch.setattr(utils, "GUI_LAUNCH", False)
    assert client.get("/api/start-settings").get_json()["desktop"] is False
    monkeypatch.setattr(utils, "GUI_LAUNCH", True)
    assert client.get("/api/start-settings").get_json()["desktop"] is True


# ---------- startup notice ---------------------------------------------------


def test_status_startup_notice_empty_by_default(client):
    assert client.get("/api/status").get_json()["startup_notice"] == ""


def test_status_carries_startup_notice(client, monkeypatch):
    monkeypatch.setattr(
        server,
        "_startup_notice",
        {"message": "boot could not open 'X'", "source_type": "excel"},
    )
    s = client.get("/api/status").get_json()
    assert s["startup_notice"] == "boot could not open 'X'"
    assert s["startup_notice_source"] == "excel"


def test_successful_open_clears_startup_notice(client, monkeypatch, tmp_path):
    """Opening any sheet moots whatever the boot build failed to open."""
    monkeypatch.setattr(
        server,
        "_startup_notice",
        {"message": "boot could not open 'X'", "source_type": "google"},
    )
    wb_path = tmp_path / "in" / "study.xlsx"
    _write_preview_workbook(wb_path, ["P01"])
    resp = client.post(
        "/api/spreadsheets/open", json={"type": "excel", "id_or_path": str(wb_path)}
    )
    assert resp.get_json()["ok"] is True
    assert client.get("/api/status").get_json()["startup_notice"] == ""


# ---------- /api/settings ---------------------------------------------------


def test_settings_get_reports_the_config_dir_path(client, monkeypatch, tmp_path):
    """The GET carries the settings path so the modal can show it."""
    monkeypatch.setattr(start_settings, "config_dir", lambda: tmp_path)
    body = client.get("/api/settings").get_json()
    assert body["ok"] is True
    assert body["path"] == str(tmp_path / config.STUDIO_SETTINGS_FILENAME)


@pytest.mark.parametrize("gui_launch", [True, False])
def test_settings_get_reports_the_desktop_flag(client, monkeypatch, gui_launch):
    """The reveal button follows GUI_LAUNCH, so every native window gets it.

    Not ``html[data-desktop-chrome]``: that is macOS-only, and a Windows or
    Linux webview has no address bar either.
    """
    monkeypatch.setattr(server.utils, "GUI_LAUNCH", gui_launch)
    assert client.get("/api/settings").get_json()["desktop"] is gui_launch


def test_settings_put_writes_beside_start_json(client, monkeypatch, tmp_path):
    """A settings PUT lands in the config dir, never in the output dir."""
    cfg = tmp_path / "cfg"
    monkeypatch.setattr(start_settings, "config_dir", lambda: cfg)
    monkeypatch.setattr(server.config, "WEBP_QUALITY", server.config.WEBP_QUALITY)

    resp = client.put("/api/settings", json={"settings": {"WEBP_QUALITY": 55}})
    assert resp.get_json()["ok"] is True

    saved = json.loads(
        (cfg / config.STUDIO_SETTINGS_FILENAME).read_text(encoding="utf-8")
    )
    assert saved["WEBP_QUALITY"] == 55
    output_copy = Path(config.OUTPUT_DIR) / config.STUDIO_SETTINGS_FILENAME
    assert not output_copy.exists()


def test_settings_reveal_shows_the_file(client, monkeypatch, tmp_path):
    """The reveal route hands the settings file to the OS file browser."""
    monkeypatch.setattr(start_settings, "config_dir", lambda: tmp_path)
    settings_file = tmp_path / config.STUDIO_SETTINGS_FILENAME
    settings_file.write_text("{}", encoding="utf-8")
    shown: list[Path] = []
    monkeypatch.setattr(
        server.native_dialogs,
        "reveal_in_file_manager",
        lambda p: shown.append(p) or True,
    )

    body = client.post("/api/settings/reveal", json={}).get_json()
    assert body["ok"] is True
    assert shown == [settings_file]


def test_settings_reveal_falls_back_to_the_folder(client, monkeypatch, tmp_path):
    """With everything at default there is no file, so the folder opens."""
    cfg = tmp_path / "cfg"
    monkeypatch.setattr(start_settings, "config_dir", lambda: cfg)
    shown: list[Path] = []
    monkeypatch.setattr(
        server.native_dialogs,
        "reveal_in_file_manager",
        lambda p: shown.append(p) or True,
    )

    body = client.post("/api/settings/reveal", json={}).get_json()
    assert body["ok"] is True
    assert shown == [cfg]
    assert cfg.is_dir()


def test_settings_reveal_reports_failure(client, monkeypatch, tmp_path):
    """A file browser that would not start is an error, not a silent ok."""
    monkeypatch.setattr(start_settings, "config_dir", lambda: tmp_path)
    (tmp_path / config.STUDIO_SETTINGS_FILENAME).write_text("{}", encoding="utf-8")
    monkeypatch.setattr(
        server.native_dialogs, "reveal_in_file_manager", lambda p: False
    )

    body = client.post("/api/settings/reveal", json={}).get_json()
    assert body["ok"] is False
    assert "folder" in body["error"]


# ---------- /studio/api/reveal-artifact -----------------------------------


def test_reveal_artifact_shows_the_file(client, monkeypatch):
    """A log row's basename resolves against the output dir and is revealed."""
    out_dir = Path(config.OUTPUT_DIR)
    clip = out_dir / "study_P01_clip.mp4"
    clip.write_bytes(b"stub")
    shown: list[Path] = []
    monkeypatch.setattr(
        server.native_dialogs,
        "reveal_in_file_manager",
        lambda p: shown.append(p) or True,
    )

    body = client.post(
        "/studio/api/reveal-artifact", json={"file": clip.name}
    ).get_json()
    assert body["ok"] is True
    assert shown == [clip.resolve()]
    assert body["path"] == str(clip.resolve())


def test_reveal_artifact_stays_inside_the_output_dir(client, monkeypatch, tmp_path):
    """A path that escapes the output dir is refused before any OS call."""
    outside = tmp_path / "secret.txt"
    outside.write_text("x", encoding="utf-8")
    monkeypatch.setattr(server.native_dialogs, "reveal_in_file_manager", lambda p: True)

    for name in ("../secret.txt", str(outside)):
        resp = client.post("/studio/api/reveal-artifact", json={"file": name})
        assert resp.status_code == 403, name
        assert resp.get_json()["error"] == "Invalid file path"


def test_reveal_artifact_reports_a_missing_file(client, monkeypatch):
    """A row whose file was deleted is a 404, not a blank file-browser call."""
    monkeypatch.setattr(server.native_dialogs, "reveal_in_file_manager", lambda p: True)

    resp = client.post("/studio/api/reveal-artifact", json={"file": "gone.mp4"})
    assert resp.status_code == 404
    assert client.post("/studio/api/reveal-artifact", json={}).get_json()["ok"] is False


@pytest.mark.parametrize("gui_launch", [True, False])
def test_status_reports_the_desktop_flag(client, monkeypatch, gui_launch):
    """Studio gates its Artifact Log reveal buttons on this one status field."""
    monkeypatch.setattr(server.utils, "GUI_LAUNCH", gui_launch)
    assert client.get("/api/status").get_json()["desktop"] is gui_launch


# ---------- /api/models/llm ------------------------------------------------


def test_llm_reveal_shows_the_gguf(client, monkeypatch, tmp_path):
    """Reveal hands the model's file in the models dir to the file browser."""
    monkeypatch.setattr(start_settings, "config_dir", lambda: tmp_path)
    models = tmp_path / "models"
    models.mkdir()
    gguf = models / "tiny.gguf"
    gguf.write_bytes(b"stub")
    shown: list[Path] = []
    monkeypatch.setattr(
        server.native_dialogs,
        "reveal_in_file_manager",
        lambda p: shown.append(p) or True,
    )

    body = client.post("/api/models/llm/reveal", json={"model": "tiny"}).get_json()
    assert body["ok"] is True
    assert shown == [gguf]
    assert body["path"] == str(gguf)


def test_llm_reveal_rejects_an_unknown_model(client, monkeypatch, tmp_path):
    """Nothing on disk under that name is a 404, not a blank file-browser call."""
    monkeypatch.setattr(start_settings, "config_dir", lambda: tmp_path)
    monkeypatch.setattr(server.native_dialogs, "reveal_in_file_manager", lambda p: True)

    resp = client.post("/api/models/llm/reveal", json={"model": "ghost"})
    assert resp.status_code == 404
    assert resp.get_json()["error"] == "Model not found"


def test_llm_reveal_reports_failure(client, monkeypatch, tmp_path):
    """A file browser that would not start is an error, not a silent ok."""
    monkeypatch.setattr(start_settings, "config_dir", lambda: tmp_path)
    models = tmp_path / "models"
    models.mkdir()
    (models / "tiny.gguf").write_bytes(b"stub")
    monkeypatch.setattr(
        server.native_dialogs, "reveal_in_file_manager", lambda p: False
    )

    body = client.post("/api/models/llm/reveal", json={"model": "tiny"}).get_json()
    assert body["ok"] is False
    assert "folder" in body["error"]


def test_llm_delete_is_reachable_from_the_combined_root(client, monkeypatch, tmp_path):
    """The settings modal opens from every page, so it calls the root path.

    The rule itself lives on the transcripts blueprint; without the root
    registration this 404s on routing and the Delete button does nothing.
    """
    monkeypatch.setattr(start_settings, "config_dir", lambda: tmp_path)
    models = tmp_path / "models"
    models.mkdir()
    gguf = models / "tiny.gguf"
    gguf.write_bytes(b"stub")

    body = client.delete("/api/models/llm/tiny").get_json()
    assert body["ok"] is True
    assert not gguf.exists()


def test_ollama_models_are_flagged_and_refuse_delete(client, monkeypatch, tmp_path):
    """Ollama owns the blob; the row says so instead of failing with "not found"."""
    import llm_client

    monkeypatch.setattr(start_settings, "config_dir", lambda: tmp_path)
    blob = tmp_path / "blobs" / "sha256-abc"
    blob.parent.mkdir()
    blob.write_bytes(b"stub")
    monkeypatch.setattr(
        llm_client,
        "_ollama_manifest_models",
        lambda: [{"stem": "gemma4-latest", "path": blob, "size_bytes": 4}],
    )
    monkeypatch.setattr(llm_client, "load_failures", dict)

    models = client.get("/api/models").get_json()["llm"]["models"]
    assert [(m["name"], m["source"]) for m in models] == [("gemma4-latest", "ollama")]

    resp = client.delete("/api/models/llm/gemma4-latest")
    assert resp.status_code == 409
    assert "Ollama" in resp.get_json()["error"]
    assert blob.exists()


def test_models_payload_lists_suggested_models_with_install_state(client, monkeypatch):
    """Every catalog entry is offered; only the one on disk reads installed."""
    import hardware
    import llm_client
    import thinking_agents

    fixed_hw = {
        "memory_mb": 16384,
        "cpu_count": 8,
        "arch": "arm64",
        "gpu": "apple",
        "chip": "Apple M2",
        "unified_memory": True,
    }
    monkeypatch.setattr(hardware, "profile", lambda: fixed_hw)
    on_disk = llm_client.model_name(llm_client.SUGGESTED_MODELS[1]["name"])
    monkeypatch.setattr(
        llm_client, "list_models", lambda: [{"name": on_disk, "size_bytes": 1024}]
    )
    monkeypatch.setattr(llm_client, "load_failures", dict)
    monkeypatch.setattr(
        llm_client,
        "is_model_installed",
        lambda m, installed=None: any(
            x["name"] == llm_client.model_name(m) for x in installed or []
        ),
    )

    body = client.get("/api/models").get_json()
    # Each step names the setting that picks its model, for the Summaries row.
    assert {a["key"]: a["model_setting"] for a in body["llm"]["agents"]} == {
        a["key"]: a["model_config_key"] for a in thinking_agents.AGENTS
    }
    suggested = body["llm"]["suggested"]
    assert [m["name"] for m in suggested] == [
        m["name"] for m in llm_client.SUGGESTED_MODELS
    ]
    for entry, catalog in zip(suggested, llm_client.SUGGESTED_MODELS):
        assert entry["size_mb"] == catalog["size_mb"]
        assert entry["description"] == catalog["description"]
        assert entry["stem"] == llm_client.model_name(catalog["name"])
        assert entry["label"] == catalog["label"]
        repo = catalog["name"].split(":", 1)[0]
        assert entry["model_url"] == f"https://huggingface.co/{repo}"
        assert entry["unusable"] == ""
        assert entry["rank"] == catalog["rank"]
        assert entry["fit"]["level"] == "fits"
        assert entry["license"] == catalog["license"]
        assert entry["license_url"] == catalog["license_url"]
    assert [m["installed"] for m in suggested] == [False, True, False, False]
    # An installed catalog model keeps its license; Whisper sizes carry theirs.
    by_stem = {m["name"]: m for m in body["llm"]["models"]}
    for catalog in llm_client.SUGGESTED_MODELS:
        stem = llm_client.model_name(catalog["name"])
        if stem in by_stem:
            assert by_stem[stem]["license_url"] == catalog["license_url"]
    assert all(m["license_url"] for m in body["whisper"]["models"])

    # The recommendation widget reads the machine and the pick off the same payload.
    llm = body["llm"]
    assert llm["hardware"]["memory_mb"] == 16384
    assert llm["hardware"]["chip"] == "Apple M2"
    assert llm["hardware"]["note"] == ""
    assert llm["recommended"] == llm_client.recommend_model(fixed_hw)
    assert llm["models"][0]["fit"]["level"] == "fits"
    for agent in llm["agents"]:
        assert agent["fit"]["level"] in {"fits", "tight", "too_big", "unknown"}

    # Each model says whether vision can be added; Gemma's file is untested.
    assert [m["vision"]["available"] for m in suggested] == [True, True, True, False]
    assert suggested[1]["vision"] == {
        "available": True,
        "installed": False,
        "size_mb": llm_client.SUGGESTED_MODELS[1]["projector_mb"],
    }
    assert llm["models"][0]["vision"] == suggested[1]["vision"]
    assert llm["vision_enabled"] is True

    # The downloaded list and the agent gate name and link the same model.
    installed = body["llm"]["models"][0]
    catalog = llm_client.SUGGESTED_MODELS[1]
    assert installed["label"] == catalog["label"]
    assert installed["model_url"] == suggested[1]["model_url"]
    for agent in body["llm"]["agents"]:
        assert agent["label"] == llm_client.model_label(agent["model"])
        assert agent["model_url"] == llm_client.model_card_url(agent["model"])


def test_llm_download_routes_are_reachable_from_the_combined_root(client, monkeypatch):
    """The Models tab's Download button posts to the root, like Delete."""
    import time

    import llm_client
    import transcripts_server

    monkeypatch.setattr(
        llm_client, "download_model", lambda model, on_progress=None: True
    )
    transcripts_server._llm_downloads.clear()

    body = client.post("/api/models/llm/download", json={"model": "acme/tiny"})
    assert body.get_json()["started"] is True

    status = {}
    for _ in range(100):
        status = client.get(
            "/api/models/llm/download-status?model=acme/tiny"
        ).get_json()
        if status.get("found") and status.get("done"):
            break
        time.sleep(0.02)
    assert status["succeeded"] is True


def test_models_payload_flags_a_model_that_would_not_load(client, monkeypatch):
    """The picker must say which models are known-bad, and why.

    Nothing about a GGUF on disk predicts this — an Ollama-converted file looks
    healthy until llama.cpp tries to read it — so the payload reports what the
    last attempt learned.
    """
    import llm_client

    monkeypatch.setattr(
        llm_client, "list_models", lambda: [{"name": "tiny", "size_bytes": 1024}]
    )
    monkeypatch.setattr(
        llm_client,
        "load_failures",
        lambda: {"tiny": "model name=tiny failed to load"},
    )

    body = client.get("/api/models").get_json()
    entry = next(m for m in body["llm"]["models"] if m["name"] == "tiny")
    assert entry["unusable"] == "model name=tiny failed to load"


def test_models_payload_leaves_working_models_unflagged(client, monkeypatch):
    import llm_client

    monkeypatch.setattr(
        llm_client, "list_models", lambda: [{"name": "tiny", "size_bytes": 1024}]
    )
    monkeypatch.setattr(llm_client, "load_failures", dict)

    body = client.get("/api/models").get_json()
    entry = next(m for m in body["llm"]["models"] if m["name"] == "tiny")
    assert entry["unusable"] == ""


# ---------- /api/update/* ---------------------------------------------------


@pytest.fixture
def updater_state(monkeypatch, tmp_path):
    import updater

    updater.reset_for_tests()
    monkeypatch.setattr(start_settings, "config_dir", lambda: tmp_path / "cfg")
    yield updater
    updater.reset_for_tests()


def test_update_status_is_unsupported_from_source(client, updater_state):
    body = client.get("/api/update/status").get_json()
    assert body["ok"] is True
    assert body["supported"] is False
    assert body["phase"] == "idle"


def test_update_check_skips_the_thread_when_unsupported(
    client, updater_state, monkeypatch
):
    calls = []
    monkeypatch.setattr(updater_state, "finish_check", lambda **kw: calls.append(kw))
    body = client.post("/api/update/check", json={"force": True}).get_json()
    assert body["ok"] is True and body["supported"] is False
    assert calls == []


def test_update_check_runs_on_a_thread_when_supported(
    client, updater_state, monkeypatch
):
    import threading

    done = threading.Event()
    calls = []

    def fake_finish_check(**kw):
        calls.append(kw)
        done.set()

    monkeypatch.setattr(updater_state, "is_supported", lambda: True)
    monkeypatch.setattr(updater_state, "finish_check", fake_finish_check)
    body = client.post("/api/update/check", json={"force": True}).get_json()
    assert body["ok"] is True
    # The reply already carries the in-flight phase so the page starts polling.
    assert body["phase"] == "checking"
    assert done.wait(timeout=5)
    assert calls == [{"force": True}]


def test_update_download_replies_with_the_downloading_phase(
    client, updater_state, monkeypatch
):
    import threading

    done = threading.Event()
    monkeypatch.setattr(updater_state, "is_supported", lambda: True)
    monkeypatch.setattr(updater_state, "finish_download", done.set)
    with updater_state._lock:
        updater_state._latest = {"tag": "v9.9.9", "url": "", "assets": []}
        updater_state._status.update(phase="available", asset="x")
    body = client.post("/api/update/download").get_json()
    assert body["phase"] == "downloading"
    assert done.wait(timeout=5)


def test_update_download_and_apply_refuse_the_wrong_phase(client, updater_state):
    assert client.post("/api/update/download").status_code == 409
    assert client.post("/api/update/apply").status_code == 409
    assert client.post("/api/update/skip").status_code == 409
    assert client.post("/api/update/reveal").status_code == 404


def test_update_reveal_replies_with_a_full_snapshot(client, updater_state, monkeypatch):
    monkeypatch.setattr(updater_state, "reveal_download", lambda: True)
    body = client.post("/api/update/reveal").get_json()
    assert body["ok"] is True and "phase" in body and "supported" in body


class TestCrossOriginGuard:
    """State-changing requests from another origin are refused."""

    def test_foreign_origin_post_is_refused(self, app):
        client = app.test_client()
        r = client.post(
            "/api/dirs",
            json={"input_dir": "x"},
            headers={"Origin": "http://evil.example"},
        )
        assert r.status_code == 403
        assert r.get_json()["ok"] is False

    def test_foreign_referer_post_is_refused(self, app):
        client = app.test_client()
        r = client.post(
            "/api/dirs",
            json={},
            headers={"Referer": "http://evil.example/page"},
        )
        assert r.status_code == 403

    def test_same_origin_post_passes(self, app):
        client = app.test_client()
        r = client.post(
            "/api/dirs",
            json={},
            headers={"Origin": "http://localhost"},
        )
        assert r.status_code != 403

    def test_headerless_post_passes(self, app):
        client = app.test_client()
        assert client.post("/api/dirs", json={}).status_code != 403

    def test_foreign_get_passes(self, app):
        client = app.test_client()
        r = client.get("/api/dirs", headers={"Origin": "http://evil.example"})
        assert r.status_code == 200


# ---------- Agent access: the Settings switch and the page's status route ------


@pytest.fixture
def agent_access(monkeypatch):
    """Access off, a bound port, and settings that never reach the real file."""
    import agent_server

    monkeypatch.setattr(config, "AGENT_ACCESS_ENABLED", False)
    monkeypatch.setattr(config, "AGENT_ACCESS_FORCED", False)
    agent_server.sync_access(9100)
    return agent_server


def _switch(client, on):
    resp = client.put(
        "/studio/api/settings", json={"settings": {"AGENT_ACCESS_ENABLED": on}}
    )
    assert resp.status_code == 200, resp.get_json()


def test_agent_switch_mints_and_forgets_the_token(client, agent_access):
    (record,) = start_settings.load_server_records()
    assert "token" not in record
    assert client.get("/agent/api/tools").status_code == 403

    _switch(client, True)
    token = agent_access._token
    (record,) = start_settings.load_server_records()
    assert len(token) >= 32 and record["token"] == token
    auth = {"Authorization": f"Bearer {token}"}
    assert client.get("/agent/api/tools", headers=auth).status_code == 200

    # Off: the token an agent copied stops working at once.
    _switch(client, False)
    assert agent_access._token == ""
    assert "token" not in start_settings.load_server_records()[0]
    assert client.get("/agent/api/tools", headers=auth).status_code == 403

    # On again is a new token, never the old one.
    _switch(client, True)
    assert agent_access._token not in ("", token)


def test_a_serve_run_keeps_access_on_whatever_the_switch_says(
    client, agent_access, monkeypatch
):
    monkeypatch.setattr(config, "AGENT_ACCESS_FORCED", True)
    token = agent_access.sync_access()

    _switch(client, False)

    assert agent_access._token == token
    status = client.get("/api/agent/status").get_json()
    assert (status["access"], status["forced"]) == (True, True)


def test_settings_reset_leaves_agent_access_alone(client, agent_access):
    _switch(client, True)
    resp = client.put("/studio/api/settings", json={"reset": "all"})
    assert "AGENT_ACCESS_ENABLED" not in resp.get_json()["applied"]
    assert config.AGENT_ACCESS_ENABLED is True


def test_a_saved_switch_gets_its_token_once_settings_load(agent_access, monkeypatch):
    """The socket binds before settings load; the token must catch up."""
    start_settings.save_config_json(
        config.STUDIO_SETTINGS_FILENAME, {"AGENT_ACCESS_ENABLED": True}
    )
    monkeypatch.setattr(settings, "revert_unsupported", lambda: None)
    monkeypatch.setattr(server, "_load_generated_output", lambda: None)

    server._init_studio_state()

    assert config.AGENT_ACCESS_ENABLED is True
    (record,) = start_settings.load_server_records()
    assert record["token"] == agent_access._token != ""


def test_agent_status_serves_the_page_without_a_token(client, agent_access, tmp_path):
    import agent_tools

    off = client.get("/api/agent/status").get_json()
    assert (off["ok"], off["access"], off["forced"]) == (True, False, False)
    assert "--mcp" in off["command"]
    assert str(tmp_path / "out") in off["command"]
    assert str(tmp_path / "in") in off["command"]

    before = len(off["activity"])
    with pytest.raises(agent_tools.ApiError):
        agent_tools.call_tool("find_evidence", {}, "agent:scout")
    seen = client.get("/api/agent/status").get_json()["activity"]
    assert len(seen) == before + 1
    assert (seen[-1]["actor"], seen[-1]["tool"]) == ("agent:scout", "find_evidence")
    assert seen[-1]["ok"] is False
    later = client.get(f"/api/agent/status?since={seen[-1]['seq']}").get_json()
    assert later["activity"] == []


# ---------- /api/remote-hosts ------------------------------------------------


def _probe(monkeypatch, info, reason=""):
    seen = []

    def fake(url):
        seen.append(url)
        return info, reason

    monkeypatch.setattr(server.collab, "probe_host", fake)
    return seen


def test_connect_saves_a_sharing_host(client, monkeypatch):
    seen = _probe(monkeypatch, {"ok": True, "active": True, "name": "lab-mac"})
    body = client.post(
        "/api/remote-hosts/connect", json={"host": "10.0.0.7"}
    ).get_json()
    url = f"http://10.0.0.7:{config.SERVER_PORT}"
    assert seen == [url]
    assert body["ok"] and body["url"] == url + "/"
    assert body["hosts"][0]["url"] == url and body["hosts"][0]["name"] == "lab-mac"
    saved = start_settings.load_start_settings()["remote_hosts"]
    assert [h["url"] for h in saved] == [url]


@pytest.mark.parametrize(
    "reason, words",
    [
        ("unreachable", "Could not reach"),
        ("collab_off", "Sharing is off"),
        ("not_clipgen", "not a clipgen host"),
    ],
)
def test_connect_refusals_save_nothing(client, monkeypatch, reason, words):
    _probe(monkeypatch, None, reason)
    reply = client.post("/api/remote-hosts/connect", json={"host": "10.0.0.7"})
    assert reply.status_code == 400
    body = reply.get_json()
    assert body["reason"] == reason and words in body["error"]
    assert start_settings.load_start_settings()["remote_hosts"] == []


def test_connect_refuses_a_blank_host_and_this_computer(client, monkeypatch):
    seen = _probe(monkeypatch, {"ok": True, "active": True, "is_host": True})
    blank = client.post("/api/remote-hosts/connect", json={"host": " "})
    assert blank.get_json()["reason"] == "bad_host"
    assert seen == []
    self_ = client.post("/api/remote-hosts/connect", json={"host": "127.0.0.1"})
    assert self_.get_json()["reason"] == "self"
    assert start_settings.load_start_settings()["remote_hosts"] == []


def test_forget_drops_one_host(client):
    start_settings.record_remote_host("http://a:8089", "")
    start_settings.record_remote_host("http://b:8089", "")
    body = client.post(
        "/api/remote-hosts/forget", json={"url": "http://a:8089"}
    ).get_json()
    assert [h["url"] for h in body["hosts"]] == ["http://b:8089"]


def test_collab_info_names_the_host(client):
    assert client.get("/api/collab/info").get_json()["name"]


def test_saved_card_survives_a_launch_in_another_folder(client, monkeypatch, tmp_path):
    """A card uploaded in one project keeps its pick while another is open."""
    config = server.config
    elsewhere = tmp_path / "elsewhere"
    project = tmp_path / "project"
    (project / config.TITLECARD_IMAGES_DIRNAME).mkdir(parents=True)
    (project / config.TITLECARD_IMAGES_DIRNAME / "mine.png").write_bytes(b"x")
    elsewhere.mkdir()
    monkeypatch.setattr(config, "OUTPUT_DIR", str(elsewhere))
    monkeypatch.setattr(config, "TITLECARD_IMAGE", config.CARD_IMAGE_NONE)
    monkeypatch.setattr(config, "ENDCARD_IMAGE", config.ENDCARD_IMAGE)
    monkeypatch.setattr(config, "REENCODING", config.REENCODING)
    server.start_settings.save_config_json(
        config.STUDIO_SETTINGS_FILENAME, {"TITLECARD_IMAGE": "mine.png"}
    )
    settings.load()
    # The bundled card stands in, so titlecards stay on.
    assert config.TITLECARD_IMAGE == ""
    # An unrelated save keeps the pick for its project.
    client.put("/studio/api/settings", json={"settings": {"REENCODING": True}})
    saved = server.start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME)
    assert saved["TITLECARD_IMAGE"] == "mine.png"
    # Opening the project restores it.
    reply = client.post("/api/dirs", json={"output": str(project)})
    assert reply.status_code == 200, reply.get_json()
    assert config.TITLECARD_IMAGE == "mine.png"


# ---- Paths named by an outside link ----


@pytest.mark.parametrize("site", ["cross-site", "none", "same-origin"])
@pytest.mark.parametrize(
    "route, query",
    [
        ("mindnode/thumb", {"path": "/away/outsider"}),
        ("mindnode/preview", {"path": "/away/outsider"}),
        ("worksheets", {"type": "excel", "id_or_path": "/away/outsider"}),
        ("preview", {"type": "excel", "id_or_path": "/away/outsider"}),
    ],
)
def test_only_our_pages_reach_a_named_path(client, touched_paths, route, query, site):
    ours = site == "same-origin"
    reply = client.get(
        f"/api/spreadsheets/{route}",
        query_string=query,
        headers={
            "Sec-Fetch-Site": site,
            "Sec-Fetch-Mode": "cors" if ours else "navigate",
            "Sec-Fetch-Dest": "empty" if ours else "document",
        },
    )
    assert (reply.status_code == 403) is not ours
    assert any("outsider" in path for path in touched_paths) is ours
