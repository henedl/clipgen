"""The collaboration switch: ``COLLAB_ENABLED`` and a network ``--host``.

Off must leave no trace for a solo user: no page flag, no scripts, and no
access from another computer. On, a remote browser is a guest: it may not drive
the host's dialogs, updater or model store, and only opens shared folders.
"""

import argparse
import json
import re
from pathlib import Path

import pytest

import cli
import collab
import config
import server
import server_utils
import start_settings

WEB = Path(__file__).resolve().parent.parent / "assets" / "web"
REMOTE = {"REMOTE_ADDR": "192.168.1.20"}
LIVE_PAGES = (
    "studio",
    "screenspace",
    "transcripts",
    "workflows",
    "composer",
    "overview",
)


@pytest.fixture(scope="module")
def combined_app():
    return server.build_combined_app(worksheet=None, default_page="studio")


@pytest.fixture
def client(combined_app, monkeypatch, tmp_path):
    in_dir = tmp_path / "in"
    out_dir = tmp_path / "out"
    in_dir.mkdir()
    out_dir.mkdir()
    monkeypatch.setattr(config, "INPUT_DIR", str(in_dir), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(out_dir), raising=False)
    monkeypatch.setattr(server, "_worksheet", None)
    monkeypatch.setattr(server, "_sheet_context", None)
    server._init_combined_state(worksheet=None)
    return combined_app.test_client()


@pytest.fixture
def collab_on(monkeypatch):
    monkeypatch.setattr(config, "COLLAB_ENABLED", True)


# ---- Off by default ----


def test_off_by_default():
    assert config.COLLAB_ENABLED is False
    assert config.COLLAB_FORCED is False
    assert config.BIND_HOST == "127.0.0.1"
    assert collab.active() is False
    assert collab.shared() is False


def test_bump_does_nothing_while_off(monkeypatch):
    assert collab.bump("marks") == 0
    assert collab.versions() == {}
    monkeypatch.setattr(config, "COLLAB_ENABLED", True)
    assert collab.bump("marks") == 1
    assert collab.bump("marks") == 2
    assert collab.versions() == {"marks": 2}
    collab.stop()
    assert collab.versions() == {}


def test_a_network_host_counts_as_on(monkeypatch):
    monkeypatch.setattr(config, "COLLAB_FORCED", True)
    assert collab.active() is True


# ---- Page flags and scripts ----


def test_every_live_page_carries_the_marker_before_its_hub():
    for page in LIVE_PAGES:
        html = (WEB / f"{page}.html").read_text(encoding="utf-8")
        marker = html.index(server_utils._COLLAB_MARKER)
        assert html.index('src="command-palette.js"') < marker, page
        assert marker < html.index(f'src="{page}.js"'), page


def test_export_pages_carry_no_marker():
    for page in ("viewer", "gallery", "timeline-viewer"):
        html = (WEB / f"{page}.html").read_text(encoding="utf-8")
        assert server_utils._COLLAB_MARKER not in html, page


def test_solo_page_has_no_trace(monkeypatch):
    monkeypatch.setattr(server_utils, "_COLLAB_SCRIPTS", ("collab.js",))
    html = server_utils.render_index_html(WEB, "studio.html")
    assert server_utils._COLLAB_MARKER not in html
    assert "dataset.collab" not in html
    assert "collab.js" not in html


def test_shared_page_carries_the_flag_and_scripts(monkeypatch, collab_on):
    monkeypatch.setattr(server_utils, "_COLLAB_SCRIPTS", ("collab.js",))
    html = server_utils.render_index_html(WEB, "studio.html")
    assert server_utils._COLLAB_MARKER not in html
    assert 'dataset.collab = ""' in html
    assert "dataset.collabGuest" not in html
    assert '<script src="collab.js" defer></script>' in html
    # Turning it back off must not serve the cached shared page.
    monkeypatch.setattr(config, "COLLAB_ENABLED", False)
    assert "dataset.collab" not in server_utils.render_index_html(WEB, "studio.html")


def test_remote_page_is_marked_guest_without_desktop_chrome(
    combined_app, monkeypatch, collab_on
):
    monkeypatch.setattr(server_utils.utils, "DESKTOP_CHROME", "macos")
    with combined_app.test_request_context("/studio/", environ_base=REMOTE):
        guest = server_utils.render_index_html(WEB, "studio.html")
    with combined_app.test_request_context("/studio/"):
        host = server_utils.render_index_html(WEB, "studio.html")
    assert "dataset.collabGuest" in guest
    assert "desktopChrome" not in guest
    assert "dataset.collabGuest" not in host
    assert "desktopChrome" in host


# ---- Settings ----


def test_reset_never_flips_sharing(monkeypatch, collab_on):
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    monkeypatch.setattr(config, "COLLAB_SHARED_FOLDERS", ["/srv/studies"])
    for directive in ("all", "tab:Collaboration"):
        applied, error, extra = server._apply_settings_payload({"reset": directive})
        assert error is None
        assert not any(name.startswith("COLLAB_") for name in applied)
        assert {"COLLAB_ENABLED", "COLLAB_SHARED_FOLDERS"} <= set(extra["skipped"])
    assert config.COLLAB_ENABLED is True
    assert config.COLLAB_SHARED_FOLDERS == ["/srv/studies"]


def test_saved_switch_survives_a_later_save(monkeypatch):
    monkeypatch.setattr(config, "COLLAB_ENABLED", False)
    monkeypatch.setattr(config, "REENCODING", False)
    start_settings.save_config_json(
        config.STUDIO_SETTINGS_FILENAME, {"COLLAB_ENABLED": True}
    )
    server._load_studio_settings()
    assert config.COLLAB_ENABLED is True
    _, error, _ = server._apply_settings_payload({"settings": {"REENCODING": True}})
    assert error is None
    saved = start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME, default={})
    assert saved["COLLAB_ENABLED"] is True


def test_turning_the_switch_off_drops_live_state(monkeypatch, collab_on):
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    collab.bump("marks")
    _, error, _ = server._apply_settings_payload(
        {"settings": {"COLLAB_ENABLED": False}}
    )
    assert error is None
    assert collab.versions() == {}


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (["/srv/a", " /srv/a ", "", "/srv/b"], ["/srv/a", "/srv/b"]),
        ([], []),
        (["relative/path"], None),
        ("/srv/a", None),
        ([3], None),
    ],
)
def test_folder_list_coercion(value, expected):
    assert server._coerce_folder_list(value) == expected


def test_collaboration_tab_holds_the_switch_and_folders():
    names = [
        n for n, m in config.STUDIO_SETTINGS.items() if m["tab"] == "Collaboration"
    ]
    assert names == [
        "COLLAB_ENABLED",
        "COLLAB_SHARED_FOLDERS",
        "COLLAB_ALLOWED_NAMES",
    ]
    assert config.STUDIO_SETTINGS["COLLAB_ENABLED"]["type"] == "collab_switch"
    assert not set(names) & config.GUEST_SETTINGS


# ---- CLI ----


def _share(monkeypatch, host=None):
    monkeypatch.setattr(config, "BIND_HOST", "127.0.0.1")
    monkeypatch.setattr(config, "COLLAB_FORCED", False)
    cli._apply_share_settings(argparse.Namespace(host=host))


def test_host_flag_parses(monkeypatch):
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--serve", "--host", "0.0.0.0"])
    assert cli.parse_arguments().host == "0.0.0.0"


def test_network_host_shares_for_the_run(monkeypatch):
    _share(monkeypatch, "0.0.0.0")
    assert config.BIND_HOST == "0.0.0.0"
    assert config.COLLAB_FORCED is True
    # The run never writes the saved switch.
    assert config.COLLAB_ENABLED is False


def test_loopback_host_stays_solo(monkeypatch):
    _share(monkeypatch, "127.0.0.1")
    assert config.BIND_HOST == "127.0.0.1"
    assert config.COLLAB_FORCED is False


def test_saved_switch_binds_the_network(monkeypatch):
    start_settings.save_config_json(
        config.STUDIO_SETTINGS_FILENAME, {"COLLAB_ENABLED": True}
    )
    _share(monkeypatch)
    assert config.BIND_HOST == "0.0.0.0"
    assert config.COLLAB_FORCED is False


@pytest.mark.parametrize(
    "saved,pinned,host", [(True, False, "127.0.0.1"), (False, True, "0.0.0.0")]
)
def test_a_pinned_sharing_switch_beats_the_saved_one(monkeypatch, saved, pinned, host):
    monkeypatch.setattr(config, "COLLAB_ENABLED", saved)
    start_settings.save_config_json(
        config.STUDIO_SETTINGS_FILENAME, {"COLLAB_ENABLED": saved}
    )
    cli._apply_set_pair(f"COLLAB_ENABLED={str(pinned).lower()}")
    _share(monkeypatch)
    assert config.BIND_HOST == host


def test_no_flag_and_no_switch_binds_loopback(monkeypatch):
    _share(monkeypatch)
    assert config.BIND_HOST == "127.0.0.1"


# ---- Addresses ----


@pytest.mark.parametrize(
    ("address", "expected"),
    [
        ("127.0.0.1", True),
        ("::1", True),
        ("::ffff:127.0.0.1", True),
        ("localhost", True),
        ("192.168.1.20", False),
        ("0.0.0.0", False),
        ("", False),
        ("studio-mac.local", False),
    ],
)
def test_is_loopback(address, expected):
    assert collab.is_loopback(address) is expected


def test_share_urls_follow_the_bind(monkeypatch):
    assert collab.share_urls(8089) == []
    monkeypatch.setattr(config, "BIND_HOST", "10.0.0.7")
    assert collab.share_urls(8089) == ["http://10.0.0.7:8089/"]
    assert collab.local_host() == "10.0.0.7"
    monkeypatch.setattr(config, "BIND_HOST", "0.0.0.0")
    monkeypatch.setattr(collab, "lan_addresses", lambda: ["10.0.0.7", "10.0.0.8"])
    assert collab.share_urls(9000) == ["http://10.0.0.7:9000/", "http://10.0.0.8:9000/"]
    assert collab.local_host() == "127.0.0.1"


def test_server_record_names_its_host():
    start_settings.save_server_record(8123, "tok", "10.0.0.7")
    record = next(r for r in start_settings.load_server_records() if r["port"] == 8123)
    assert record["host"] == "10.0.0.7"
    start_settings.remove_server_record(8123)


# ---- Remote browsers ----


def test_remote_browser_is_refused_while_off(client):
    assert client.get("/api/status").status_code == 200
    refused = client.get("/api/status", environ_base=REMOTE)
    assert refused.status_code == 403
    assert refused.get_json()["reason"] == "collab_off"
    assert client.get("/studio/", environ_base=REMOTE).status_code == 403


def test_remote_browser_is_served_while_on(client, collab_on):
    assert client.get("/api/status", environ_base=REMOTE).status_code == 200
    assert client.get("/studio/", environ_base=REMOTE).status_code == 200


# Words that mark a route acting on the host machine itself.
_HOST_ACTION = re.compile(
    r"reveal|picker|/update/|/models/|remote-hosts|start-settings|open-viewer"
    r"|/auth$|download"
)
# Starting the local model server is shared work, not a host action.
_GUEST_HOST_ACTIONS = {"/transcripts/api/models/llm/start"}


def _host_action_rules(app):
    for rule in app.url_map.iter_rules():
        methods = rule.methods & server._STATE_CHANGING_METHODS
        shared = rule.rule in _GUEST_HOST_ACTIONS
        if methods and _HOST_ACTION.search(rule.rule) and not shared:
            yield rule, sorted(methods)


def test_url_map_has_host_actions(combined_app):
    # Guards the walk below against a regex that matches nothing.
    assert len(list(_host_action_rules(combined_app))) > 20


def test_every_host_action_refuses_a_remote_browser(combined_app, client, collab_on):
    for rule, methods in _host_action_rules(combined_app):
        path = re.sub(r"<[^>]+>", "x", rule.rule)
        for method in methods:
            reply = client.open(path, method=method, json={}, environ_base=REMOTE)
            assert reply.status_code == 403, (method, rule.rule)
            assert reply.get_json()["reason"] == "host_only", (method, rule.rule)


def test_remote_browser_may_still_start_the_model_server(
    client, collab_on, monkeypatch
):
    reply = client.delete("/transcripts/api/models/redact", environ_base=REMOTE)
    assert reply.get_json()["reason"] == "host_only"
    assert not server._HOST_ONLY_PATH.search("/transcripts/api/models/llm/start")


def test_host_keeps_its_own_dialogs(client, collab_on, monkeypatch):
    monkeypatch.setattr(
        server.native_dialogs, "open_native_folder_picker", lambda _initial: "/picked"
    )
    reply = client.post("/api/folder-picker", json={})
    assert reply.get_json() == {"ok": True, "path": "/picked"}


def test_remote_browser_cannot_change_sharing_settings(client, collab_on, monkeypatch):
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    monkeypatch.setattr(config, "CROSS_REFERENCES_ENABLED", False)
    changed = client.put(
        "/studio/api/settings",
        json={"settings": {"COLLAB_SHARED_FOLDERS": ["/"]}},
        environ_base=REMOTE,
    )
    assert changed.status_code == 403
    body = changed.get_json()
    assert body["error"] == "Only the host computer can change this setting."
    assert body["setting"] == "COLLAB_SHARED_FOLDERS"
    assert config.COLLAB_SHARED_FOLDERS == []
    # The modal re-sends every key; an unchanged one must not block the save.
    same = client.put(
        "/studio/api/settings",
        json={
            "settings": {"COLLAB_SHARED_FOLDERS": [], "CROSS_REFERENCES_ENABLED": True}
        },
        environ_base=REMOTE,
    )
    assert same.status_code == 200
    assert same.get_json()["applied"] == {"CROSS_REFERENCES_ENABLED": True}
    # A guest cannot let agents read unchecked transcripts either.
    looser = client.put(
        "/studio/api/settings",
        json={"settings": {"REQUIRE_REDACTION_FOR_AGENTS": False}},
        environ_base=REMOTE,
    )
    assert looser.status_code == 403
    assert config.REQUIRE_REDACTION_FOR_AGENTS is True
    # Nor turn AI off for the host.
    monkeypatch.setattr(config, "AI_ENABLED", True)
    ai_off = client.put(
        "/studio/api/settings",
        json={"settings": {"AI_ENABLED": False}},
        environ_base=REMOTE,
    )
    assert ai_off.status_code == 403
    assert ai_off.get_json()["reason"] == "host_only"
    assert config.AI_ENABLED is True


def test_guest_settings_are_a_short_allowlist():
    assert config.GUEST_SETTINGS <= set(config.STUDIO_SETTINGS)
    for name in (
        "LLM_BASE_URL",
        "TRANSCRIBE_MODEL",
        "AI_CHOICE_MADE",
        "HOTKEY_OVERRIDES",
    ):
        assert name not in config.GUEST_SETTINGS


def test_guest_cannot_repoint_the_llm_server(client, collab_on, monkeypatch):
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    monkeypatch.setattr(config, "LLM_BASE_URL", "http://127.0.0.1:8790")
    reply = client.put(
        "/api/settings",
        json={"settings": {"LLM_BASE_URL": "http://0.0.0.0:9999"}},
        environ_base=REMOTE,
    )
    assert reply.status_code == 403
    assert reply.get_json()["reason"] == "host_only"
    assert config.LLM_BASE_URL == "http://127.0.0.1:8790"


def test_guest_may_change_an_allowed_setting(client, collab_on, monkeypatch):
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    monkeypatch.setattr(config, "TITLECARD_DURATION_SECONDS", 2)
    reply = client.put(
        "/api/settings",
        json={"settings": {"TITLECARD_DURATION_SECONDS": 4}},
        environ_base=REMOTE,
    )
    assert reply.status_code == 200
    assert config.TITLECARD_DURATION_SECONDS == 4


@pytest.mark.parametrize("scope", ["all", "tab:Models"])
def test_guest_cannot_reset_settings(client, collab_on, monkeypatch, scope):
    saved = []
    monkeypatch.setattr(server, "_save_studio_settings", saved.append)
    monkeypatch.setattr(config, "LLM_BASE_URL", "http://127.0.0.1:1")
    reply = client.put("/api/settings", json={"reset": scope}, environ_base=REMOTE)
    assert reply.status_code == 403
    assert reply.get_json()["reason"] == "host_only"
    assert config.LLM_BASE_URL == "http://127.0.0.1:1"
    assert saved == []


def test_guest_cannot_download_a_whisper_model(client, collab_on, monkeypatch):
    import transcripts_server

    monkeypatch.setattr(
        transcripts_server, "queue_transcription", lambda *a, **k: pytest.fail("ran")
    )
    reply = client.post(
        "/transcripts/api/transcribe",
        json={"participants": ["P01"], "allow_download": True},
        environ_base=REMOTE,
    )
    assert reply.status_code == 403
    assert reply.get_json()["reason"] == "host_only"


def test_guest_cannot_force_a_warmup_download(client, collab_on, monkeypatch):
    import transcripts
    import transcripts_server

    monkeypatch.setattr(config, "AI_TRANSCRIPTION_ENABLED", True)
    monkeypatch.setattr(transcripts_server, "_transcribe_prewarm_setting", lambda: "on")
    monkeypatch.setattr(transcripts, "is_transcription_model_loaded", lambda: False)
    reply = client.post(
        "/transcripts/api/transcribe/warmup", json={"force": True}, environ_base=REMOTE
    )
    assert reply.status_code == 403
    assert reply.get_json()["reason"] == "host_only"


def test_remote_browser_opens_only_shared_folders(
    client, collab_on, monkeypatch, tmp_path
):
    shared = tmp_path / "shared"
    study = shared / "study-a"
    private = tmp_path / "private"
    for folder in (study, private):
        folder.mkdir(parents=True)
    monkeypatch.setattr(config, "COLLAB_SHARED_FOLDERS", [str(shared)])

    outside = client.post(
        "/api/dirs", json={"input": str(private)}, environ_base=REMOTE
    )
    assert outside.status_code == 403
    assert outside.get_json()["reason"] == "not_shared"
    assert config.INPUT_DIR != str(private)

    escape = client.post(
        "/api/dirs",
        json={"input": str(study / ".." / ".." / "private")},
        environ_base=REMOTE,
    )
    assert escape.status_code == 403

    inside = client.post("/api/dirs", json={"input": str(study)}, environ_base=REMOTE)
    assert inside.status_code == 200
    assert config.INPUT_DIR == str(study)

    # The host's own browser is not limited.
    assert client.post("/api/dirs", json={"input": str(private)}).status_code == 200


def test_remote_path_must_be_a_shared_string(client, collab_on, monkeypatch, tmp_path):
    shared = tmp_path / "shared"
    shared.mkdir()
    monkeypatch.setattr(config, "COLLAB_SHARED_FOLDERS", [str(shared)])
    monkeypatch.chdir(tmp_path)
    before = config.OUTPUT_DIR
    for body in (
        {"output": ["/../../escaped"]},
        {"output": " " + str(shared / "x")},
        {"output": "escaped"},
        {"input": "."},
        {"input": ""},
    ):
        reply = client.post("/api/dirs", json=body, environ_base=REMOTE)
        assert reply.status_code == 403, body
        assert reply.get_json()["reason"] == "not_shared"
    assert config.OUTPUT_DIR == before
    assert not (tmp_path / "escaped").exists()
    opened = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": {"path": "x"}},
        environ_base=REMOTE,
    )
    assert opened.status_code == 403


def _override(client, tmp_path, filename):
    source = str(tmp_path / "in" / "study.xlsx")
    return client.post(
        "/api/spreadsheets/preview/override",
        json={
            "type": "excel",
            "id_or_path": source,
            "worksheet": "",
            "participant": "P99",
            "filename": filename,
        },
        environ_base=REMOTE,
    )


def test_guest_override_cannot_name_a_host_file(
    client, collab_on, monkeypatch, tmp_path
):
    monkeypatch.setattr(config, "FILENAME_OVERRIDES", {}, raising=False)
    secret = tmp_path / "private" / "8089.json"
    secret.parent.mkdir()
    secret.write_text('{"token": "SECRET"}')
    for name in (str(secret), "../private/8089.json", "ok.mp4 + ../private/8089.json"):
        reply = _override(client, tmp_path, name)
        assert reply.status_code == 403, name
        assert reply.get_json()["reason"] == "not_shared"
    assert "P99" not in config.FILENAME_OVERRIDES


def test_guest_override_may_name_a_study_file(client, collab_on, monkeypatch, tmp_path):
    monkeypatch.setattr(start_settings, "set_filename_override", lambda *a: {})
    reply = _override(client, tmp_path, "day1/P99.mp4")
    assert reply.status_code == 200, reply.get_json()


def test_overridden_stream_stays_in_the_input_folder(
    client, collab_on, monkeypatch, tmp_path
):
    secret = tmp_path / "8089.json"
    secret.write_text('{"token": "SECRET"}')
    monkeypatch.setattr(config, "FILENAME_OVERRIDES", {}, raising=False)
    source = {
        "type": "excel",
        "id_or_path": str(tmp_path / "in" / "study.xlsx"),
        "label": "Study",
        "worksheet": "",
    }
    monkeypatch.setattr(server, "_active_project_source", source)
    # The host itself may store any name; resolving it must still stay inside.
    body = dict(source, participant="P99", filename=str(secret))
    assert (
        client.post("/api/spreadsheets/preview/override", json=body).status_code == 200
    )
    reply = client.get("/screenspace/api/video/stream/P99", environ_base=REMOTE)
    assert b"SECRET" not in reply.data


def _open_google(monkeypatch, name="Study"):
    source = {"type": "google", "id_or_path": name, "label": name, "worksheet": ""}
    monkeypatch.setattr(server, "_active_project_source", source)


def test_guest_lists_only_the_open_google_sheet(client, collab_on, monkeypatch):
    _open_google(monkeypatch)
    monkeypatch.setattr(server._google_auth, "client", object())
    metas = [{"name": "Study"}, {"name": "Payroll"}]
    monkeypatch.setattr(server, "_cached_spreadsheet_meta", lambda force=False: metas)
    guest = client.get("/api/spreadsheets/google", environ_base=REMOTE).get_json()
    assert [s["name"] for s in guest["sheets"]] == ["Study"]
    host = client.get("/api/spreadsheets/google").get_json()
    assert len(host["sheets"]) == 2


def test_guest_start_page_does_not_contact_google(client, collab_on, monkeypatch):
    monkeypatch.setattr(server, "_active_project_source", None)
    monkeypatch.setattr(server._google_auth, "client", object())
    monkeypatch.setattr(
        server,
        "_cached_spreadsheet_meta",
        lambda **_kw: pytest.fail("a guest with no sheet open reached Google"),
    )
    guest = client.get("/api/spreadsheets/google", environ_base=REMOTE).get_json()
    assert guest["authenticated"] is True and guest["sheets"] == []


def test_guest_gets_no_google_setup_paths(client, collab_on, monkeypatch):
    monkeypatch.setattr(server._google_auth, "client", None)
    body = client.get("/api/spreadsheets/google", environ_base=REMOTE).get_json()
    assert "credentials_paths" not in body and body["sheets"] == []


def test_guest_cannot_open_another_google_sheet(client, collab_on, monkeypatch):
    _open_google(monkeypatch)
    for target, allowed in (("Payroll", False), ("Study", True)):
        reply = client.get(
            "/api/spreadsheets/worksheets",
            query_string={"type": "google", "id_or_path": target},
            environ_base=REMOTE,
        )
        assert (reply.status_code != 403) is allowed, target
    opened = client.post(
        "/api/spreadsheets/open",
        json={"type": "google", "id_or_path": "Payroll"},
        environ_base=REMOTE,
    )
    assert opened.status_code == 403
    assert opened.get_json()["reason"] == "not_shared"


def test_guest_reads_no_host_recents_or_paths(client, collab_on):
    start_settings.record_recent_input("/Users/host/Secret Client/videos")
    start_settings.record_remote_host("http://10.0.0.7:8089", "other-host")
    guest = client.get("/api/start-settings", environ_base=REMOTE).get_json()
    assert sorted(guest["settings"]) == ["persist_enabled", "remember_window"]
    assert "Secret Client" not in json.dumps(guest)
    host = client.get("/api/start-settings").get_json()
    assert host["settings"]["remote_hosts"]
    assert client.get("/api/settings", environ_base=REMOTE).get_json()["path"] == ""
    assert client.get("/api/settings").get_json()["path"]


def test_guest_cannot_answer_the_first_run_ai_question(client, collab_on, monkeypatch):
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    monkeypatch.setattr(config, "AI_CHOICE_MADE", False)
    reply = client.put(
        "/api/settings",
        json={"settings": {"AI_CHOICE_MADE": True}},
        environ_base=REMOTE,
    )
    assert reply.status_code == 403
    assert config.AI_CHOICE_MADE is False
    overlay = (WEB / "start-overlay.js").read_text()
    assert "els.aiChoice.hidden = !!ai.choice_made || isGuest;" in overlay


def test_host_bound_to_a_lan_address_is_local(combined_app, monkeypatch):
    monkeypatch.setattr(config, "BIND_HOST", "192.168.1.5")
    for address, local in (("192.168.1.5", True), ("192.168.1.20", False)):
        with combined_app.test_request_context(environ_base={"REMOTE_ADDR": address}):
            assert server_utils.is_local_request() is local


def test_remote_browser_may_name_the_open_study_folders(client, collab_on, tmp_path):
    reply = client.post(
        "/api/dirs", json={"input": config.INPUT_DIR}, environ_base=REMOTE
    )
    assert reply.status_code == 200


def test_remote_spreadsheet_path_must_be_shared(client, collab_on, tmp_path):
    reply = client.post(
        "/api/spreadsheets/open",
        json={"type": "excel", "id_or_path": str(tmp_path / "elsewhere" / "s.xlsx")},
        environ_base=REMOTE,
    )
    assert reply.status_code == 403
    assert reply.get_json()["reason"] == "not_shared"


def test_collab_info_reports_sharing_state(client, monkeypatch):
    solo = client.get("/api/collab/info").get_json()
    assert solo["active"] is False
    assert solo["shared"] is False
    assert solo["urls"] == []
    assert solo["is_host"] is True

    monkeypatch.setattr(config, "COLLAB_ENABLED", True)
    pending = client.get("/api/collab/info").get_json()
    assert pending["pending_restart"] is True

    monkeypatch.setattr(config, "BIND_HOST", "10.0.0.7")
    live = client.get("/api/collab/info", environ_base=REMOTE).get_json()
    assert live["pending_restart"] is False
    assert live["is_host"] is False
    assert live["urls"] and live["urls"][0].startswith("http://10.0.0.7:")


def test_agent_command_stays_on_the_host(client, collab_on):
    assert client.get("/api/agent/status").get_json()["command"]
    assert (
        client.get("/api/agent/status", environ_base=REMOTE).get_json()["command"] == ""
    )


def test_settings_modal_knows_the_new_row_types():
    source = (WEB / "settings-modal.js").read_text(encoding="utf-8")
    assert 'gitem.type === "collab_switch"' in source
    lists = source[source.index("var LIST_ROWS") :]
    for row_type in ("folder_list", "host_list"):
        assert f"{row_type}: {{" in lists
    # Sharing keys leave ordinary saves, as the AI group does.
    assert 's.group === "Sharing" && !_collabDirty' in source
    assert json.dumps("Collaboration") in source


def test_settings_save_sends_only_changed_keys():
    source = (WEB / "settings-modal.js").read_text(encoding="utf-8")
    save = source[
        source.index("function _save(done)") : source.index("function _reset(")
    ]
    assert "var json = JSON.stringify(s.value);" in save
    assert "if (json === _sent[s.name])" in save
    # Both loads snapshot what the server holds.
    assert source.count("_noteSent();") == 2


def test_copy_goes_through_the_fallback_helper():
    for name in ("transcripts.js", "transcripts-agents.js", "settings-modal.js"):
        source = (WEB / name).read_text(encoding="utf-8")
        # A shared server is plain http, where navigator.clipboard is undefined.
        assert "navigator.clipboard" not in source, name
        assert "clipgenCopyText(" in source, name


# ---- Browser side ----


def test_collab_script_stays_out_of_static_pages():
    for page in (*LIVE_PAGES, "viewer", "gallery", "timeline-viewer"):
        html = (WEB / f"{page}.html").read_text(encoding="utf-8")
        # Only the marker expansion may load it, so solo pages never request it.
        assert "collab.js" not in html, page
        assert "collab.css" not in html, page


def test_collab_script_keeps_its_contracts():
    source = (WEB / "collab.js").read_text(encoding="utf-8")
    assert 'hasAttribute("data-collab")) return;' in source
    # The header comment names the banned APIs; check the code below it.
    source = source[source.index("(function () {") :]
    # Names come from other people; plain http has no secure-context APIs.
    for banned in ("innerHTML", "randomUUID", "navigator.clipboard", "Notification("):
        assert banned not in source, banned
    assert "window.ClipgenCollab = {" in source


def test_shared_page_links_the_collab_styles(monkeypatch, collab_on):
    assert 'href="collab.css"' in server_utils.render_index_html(WEB, "studio.html")
    monkeypatch.setattr(config, "COLLAB_ENABLED", False)
    assert "collab.css" not in server_utils.render_index_html(WEB, "studio.html")


@pytest.mark.parametrize(
    ("cookie", "expected"),
    [
        (
            "00000000000000aa.200.Anna",
            {"id": "00000000000000aa", "name": "Anna", "hue": 200},
        ),
        (
            "00000000000000aa.0.Ben%20K.",
            {"id": "00000000000000aa", "name": "Ben K.", "hue": 0},
        ),
        ("00000000000000aa.200.%20%20", None),
        ("00000000000000aa.360.Anna", None),
        ("00000000000000aa.\u00b2.Anna", None),
        ("short.200.Anna", None),
        ("00000000000000aa.200", None),
        ("", None),
    ],
)
def test_identity_cookie_parsing(cookie, expected):
    assert collab.parse_identity(cookie) == expected


def test_identity_name_is_cleaned_and_capped():
    parsed = collab.parse_identity("00000000000000aa.10." + "A%0A%09b" + "x" * 80)
    assert parsed is not None
    assert parsed["name"].startswith("A bx")
    assert len(parsed["name"]) == config.COLLAB_NAME_MAX_LEN


def test_hubs_report_their_participant():
    for name in ("transcripts.js", "screenspace.js", "composer.js"):
        source = (WEB / name).read_text(encoding="utf-8")
        assert "window.ClipgenCollab.setContext({ pid: pid })" in source, name
    workflows = (WEB / "workflows.js").read_text(encoding="utf-8")
    assert "window.ClipgenCollab.setContext({ bp: bp.id })" in workflows


# ---- Live sync ----


@pytest.mark.parametrize(
    ("path", "topic"),
    [
        ("/transcripts/api/marks", "marks"),
        ("/transcripts/api/marks/m_1", "marks"),
        ("/transcripts/api/agent/summary/P01", "transcripts.analysis"),
        ("/transcripts/api/transcribe", "transcripts.tasks"),
        ("/transcripts/api/embed-subtitles", ""),
        ("/transcripts/api/normalize-audio/cancel", ""),
        ("/transcripts/api/transcribe/warmup", ""),
        ("/transcripts/api/transcribe/t_1", "transcripts.tasks"),
        ("/transcripts/api/models/llm/download", ""),
        ("/transcripts/api/corrections", "transcripts"),
        ("/transcripts/api/transcript/P01/segment", "transcripts"),
        ("/screenspace/api/regions", "screenspace.regions"),
        ("/screenspace/api/stashes/s1/restore", "screenspace.regions"),
        ("/screenspace/api/events/ev_1/exclude", "screenspace.events"),
        ("/screenspace/api/participants/P01/notes", "screenspace.notes"),
        ("/screenspace/api/pins/P01", "screenspace.notes"),
        ("/screenspace/api/pins/pin_1", "screenspace.notes"),
        ("/screenspace/api/tasks", "screenspace.tasks"),
        ("/composer/api/cuts", "composer"),
        ("/composer/api/ui", ""),
        ("/workflows/api/blueprints/b1", "workflows"),
        ("/workflows/api/runs", "workflows.runs"),
        ("/overview/api/convergence/offsets", "convergence"),
        ("/overview/api/investigations", "investigations"),
        ("/studio/api/stashes", "stashes"),
        ("/studio/api/settings", "settings"),
        ("/api/settings", "settings"),
        ("/studio/api/generate", "studio.jobs"),
        ("/api/status", ""),
    ],
)
def test_topic_rules(path, topic):
    assert collab.topic_for(path) == topic


def test_every_agent_write_kind_has_a_topic():
    source = (Path(server.__file__).parent / "agent_tools.py").read_text(
        encoding="utf-8"
    )
    kinds = set(re.findall(r'"kind": "([a-z_-]+)"', source))
    assert kinds
    assert kinds <= set(collab.WRITE_TOPICS)


def test_successful_writes_announce_their_topic(client, collab_on, monkeypatch):
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    seen = []
    monkeypatch.setattr(collab, "bump", lambda topic: seen.append(topic) or 1)
    client.get("/studio/api/settings")
    assert seen == []
    client.put("/studio/api/settings", json={"settings": {}})
    assert seen == ["settings"]
    # A refused write changed nothing.
    client.put("/studio/api/settings", json={"settings": "nope"})
    assert seen == ["settings"]


def test_solo_writes_announce_nothing(client, monkeypatch):
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    seen = []
    monkeypatch.setattr(collab, "bump", lambda topic: seen.append(topic) or 1)
    client.put("/studio/api/settings", json={"settings": {}})
    assert seen == []


def test_writes_name_their_tab():
    source = (WEB / "utils.js").read_text(encoding="utf-8")
    assert 'headers["X-Clipgen-Tab"] = window.ClipgenCollab.tabId' in source
    # Every JSON write wrapper goes through the shared header builder.
    assert source.count("headers: _apiWriteHeaders(") == 4


def test_pages_defer_agent_writes_to_the_channel():
    for name in ("transcripts.js", "screenspace.js"):
        source = (WEB / name).read_text(encoding="utf-8")
        listener = source[source.index('addEventListener("clipgen:agent-write"') :]
        assert "if (window.ClipgenCollab) return;" in listener[:400], name
        assert "window.ClipgenCollab.onTopic(" in source, name


# ---- Study switch ----


@pytest.fixture
def ben_connected(collab_on):
    conn = collab.join(
        {"id": "00000000000000bb", "name": "Ben", "hue": 40},
        "tabben01",
        lambda _m: None,
    )
    yield conn
    collab.stop()


def test_switching_folders_needs_a_confirm_when_others_are_here(
    client, ben_connected, tmp_path
):
    target = tmp_path / "other-study"
    target.mkdir()
    refused = client.post("/api/dirs", json={"input": str(target)})
    assert refused.status_code == 409
    body = refused.get_json()
    assert body["reason"] == "others_connected"
    assert body["users"] == ["Ben"]
    assert config.INPUT_DIR != str(target)

    frames = []
    ben_connected["sink"] = frames.append
    agreed = client.post("/api/dirs", json={"input": str(target), "confirm": True})
    assert agreed.status_code == 200
    assert config.INPUT_DIR == str(target)
    # Ben's page is told to reload.
    study = [f for f in frames if f["type"] == "study"]
    assert len(study) == 1
    assert study[0]["study_seq"] == collab.study_seq()


def test_the_same_folders_need_no_confirm(client, ben_connected):
    reply = client.post("/api/dirs", json={"input": config.INPUT_DIR})
    assert reply.status_code == 200


def test_the_person_switching_is_not_counted_as_other(client, collab_on, tmp_path):
    target = tmp_path / "other-study"
    target.mkdir()
    conn = collab.join(
        {"id": "00000000000000aa", "name": "Anna", "hue": 200},
        "tabanna1",
        lambda _m: None,
    )
    try:
        client.set_cookie(collab.COOKIE, "00000000000000aa.200.Anna")
        assert client.post("/api/dirs", json={"input": str(target)}).status_code == 200
    finally:
        collab.leave(conn)
        collab.stop()


def test_open_and_close_need_a_confirm_too(client, ben_connected):
    opened = client.post(
        "/api/spreadsheets/open", json={"type": "google", "id_or_path": "abc"}
    )
    assert opened.get_json()["reason"] == "others_connected"
    closed = client.post("/api/spreadsheets/close", json={})
    assert closed.get_json()["reason"] == "others_connected"


def test_a_write_from_a_stale_study_is_refused(client, collab_on, monkeypatch):
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    current = str(collab.study_seq())
    fresh = client.put(
        "/studio/api/settings",
        json={"settings": {}},
        headers={"X-Clipgen-Study": current},
    )
    assert fresh.status_code == 200
    collab.announce_study()
    stale = client.put(
        "/studio/api/settings",
        json={"settings": {}},
        headers={"X-Clipgen-Study": current},
    )
    assert stale.status_code == 409
    assert stale.get_json()["reason"] == "stale_study"
    # Reads, and writes from clients that send no stamp (the CLI), still pass.
    assert (
        client.get("/api/status", headers={"X-Clipgen-Study": current}).status_code
        == 200
    )
    assert client.put("/studio/api/settings", json={"settings": {}}).status_code == 200


def test_guest_folder_listing_stays_inside_shared_roots(
    client, collab_on, monkeypatch, tmp_path
):
    shared = tmp_path / "shared"
    (shared / "study-a" / "raw").mkdir(parents=True)
    (shared / ".hidden").mkdir()
    (shared / "notes.txt").write_text("x")
    monkeypatch.setattr(config, "COLLAB_SHARED_FOLDERS", [str(shared)])

    roots = client.get("/collab/api/folders", environ_base=REMOTE).get_json()
    assert roots["folders"] == [str(shared)]
    assert roots["path"] == ""

    inside = client.get(
        "/collab/api/folders", query_string={"path": str(shared)}, environ_base=REMOTE
    ).get_json()
    assert [Path(f).name for f in inside["folders"]] == ["study-a"]
    # Above a shared root there is only the list of roots.
    assert inside["parent"] == ""

    deeper = client.get(
        "/collab/api/folders",
        query_string={"path": str(shared / "study-a")},
        environ_base=REMOTE,
    ).get_json()
    assert deeper["parent"] == str(shared.resolve())

    outside = client.get(
        "/collab/api/folders", query_string={"path": str(tmp_path)}, environ_base=REMOTE
    )
    assert outside.status_code == 403


@pytest.mark.parametrize(
    "route", ["/collab/api/folders", "/api/spreadsheets/mindnode/thumb"]
)
def test_unshared_guest_path_is_never_touched(
    client, collab_on, monkeypatch, tmp_path, touched_paths, route
):
    monkeypatch.setattr(config, "COLLAB_SHARED_FOLDERS", [str(tmp_path / "shared")])
    for path, touched in (("/away/outsider", False), ("shared/outsider", True)):
        reply = client.get(
            route, query_string={"path": str(tmp_path / path)}, environ_base=REMOTE
        )
        assert (reply.status_code == 403) is not touched
        assert any("outsider" in seen for seen in touched_paths) is touched


def test_folder_listing_is_absent_while_off(client):
    assert client.get("/collab/api/folders").status_code == 404


def test_start_overlay_warns_before_switching_others():
    source = (WEB / "start-overlay.js").read_text(encoding="utf-8")
    confirm = source[source.index("  function confirm() {") :]
    # The warning runs before any folder or spreadsheet call.
    assert confirm.index("if (warnOthersOnce()) return;") < confirm.index('"/api/dirs"')
    assert "if (state.switchConfirmed) body.confirm = true;" in source
    assert 'hasAttribute("data-collab-guest")' in source


# ---- Comments UI ----


def test_collab_scripts_load_hub_first_with_their_styles(monkeypatch, collab_on):
    assert server_utils._COLLAB_SCRIPTS[0] == "collab.js"
    html = server_utils.render_index_html(WEB, "transcripts.html")
    positions = [html.index(f'src="{name}"') for name in server_utils._COLLAB_SCRIPTS]
    assert positions == sorted(positions)
    # After the shared modules a satellite needs, before the page's own hub.
    assert html.index('src="command-palette.js"') < positions[0]
    assert positions[-1] < html.index('src="transcripts.js"')
    for name in server_utils._COLLAB_STYLES:
        assert f'href="{name}"' in html
    for name in (*server_utils._COLLAB_SCRIPTS, *server_utils._COLLAB_STYLES):
        assert (WEB / name).is_file(), name


@pytest.mark.parametrize(
    "name",
    ["collab-comments.js", "collab-comment-cursor.js", "collab-comment-marks.js"],
)
def test_collab_satellites_keep_the_contracts(name):
    source = (WEB / name).read_text(encoding="utf-8")
    code = source[source.index("(function () {") :]
    assert "var CC = window.ClipgenCollab;\n  if (!CC) return;" in code
    for banned in ("innerHTML", "randomUUID", "navigator.clipboard", "Notification("):
        assert banned not in code, banned
    # Hotkeys go through the shared registry, never a document listener.
    assert 'document.addEventListener("keydown"' not in code


def test_comment_hotkey_is_registered_and_hidden_while_solo():
    cursor = (WEB / "collab-comment-cursor.js").read_text(encoding="utf-8")
    assert 'register([{ id: "collab.comment", handler: toggle }])' in cursor
    # One-shot: opening a thread disarms the cursor first.
    opener = cursor[cursor.index("function open(hit)") :]
    assert opener.index("arm(false);") < opener.index("CM.openThread(")
    hotkeys = (WEB / "hotkeys.js").read_text(encoding="utf-8")
    assert '{ id: "collab",      label: "Collaboration",  pages: null }' in hotkeys
    modal = (WEB / "settings-modal.js").read_text(encoding="utf-8")
    assert (
        'section.id === "collab" && !document.documentElement.hasAttribute("data-collab")'
        in modal
    )


def test_comment_buttons_are_added_by_selector_not_page_markup():
    comments = (WEB / "collab-comments.js").read_text(encoding="utf-8")
    assert 'watch("#segmentList")' in comments
    assert 'watch("#taskList")' in comments
    for page in (
        "transcripts.js",
        "screenspace-tasks.js",
        "transcripts.html",
        "screenspace.html",
    ):
        assert "segment-comment" not in (WEB / page).read_text(encoding="utf-8"), page


# ---- Ghosts ----


def test_ghosts_satellite_keeps_the_contracts():
    source = (WEB / "collab-ghosts.js").read_text(encoding="utf-8")
    code = source[source.index("(function () {") :]
    assert "var CC = window.ClipgenCollab;\n  if (!CC) return;" in code
    for banned in ("innerHTML", "randomUUID", "navigator.clipboard", "Notification("):
        assert banned not in code, banned
    assert 'document.addEventListener("keydown"' not in code
    assert 'register([{ id: "collab.toggleGhosts", handler: toggleGhosts }])' in code
    assert "collab-ghosts.js" in server_utils._COLLAB_SCRIPTS


def test_ghost_toggle_hides_in_this_browser_only():
    source = (WEB / "collab-ghosts.js").read_text(encoding="utf-8")
    # A local preference and a page attribute; nothing is sent to anyone.
    toggle = source[
        source.index("function toggleGhosts()") : source.index("function buildToggle()")
    ]
    assert 'CC.setPref("ghosts", on)' in toggle
    assert 'CC.setPref("comments", on)' in toggle
    assert "send" not in toggle
    css = (WEB / "collab.css").read_text(encoding="utf-8")
    for selector in (
        ".collab-ghost-tag",
        ".collab-pill-dots",
        ".collab-playhead",
    ):
        assert f"html[data-collab-ghosts-off] {selector}" in css
    comments_css = (WEB / "collab-comments.css").read_text(encoding="utf-8")
    for selector in (".collab-count-btn", ".collab-comment-badge"):
        assert f"html[data-collab-comments-off] {selector}" in comments_css
    # The hover bubbles: one per layer, each its own pressed state.
    for bubble in ('"ghostToggle"', '"commentsToggle"', '"collabToggle"'):
        assert bubble in source


def test_ghosts_find_their_items_by_selector():
    source = (WEB / "collab-ghosts.js").read_text(encoding="utf-8")
    for root in ("#segmentList", "#taskList", "#coCutList", "#wfWorld"):
        assert f'root: "{root}"' in source
    # The one hook a page needed: cut rows had no id to select on.
    assert 'item.setAttribute("data-cut-id", cut.id);' in (
        WEB / "composer.js"
    ).read_text(encoding="utf-8")
    video = (WEB / "transcripts-video.js").read_text(encoding="utf-8")
    assert "TS.videoGlobalTime = videoGlobalTime;" in video


# ---- Cursors ----


def test_cursors_never_travel_as_pixels():
    source = (WEB / "collab-cursors.js").read_text(encoding="utf-8")
    code = source[source.index("(function () {") :]
    assert "var CC = window.ClipgenCollab;\n  if (!CC) return;" in code
    for banned in ("innerHTML", "randomUUID", "navigator.clipboard", "Notification("):
        assert banned not in code, banned
    describe = code[code.index("function describe(") : code.index("var lastSent")]
    # Every payload is an anchor kind plus a position inside it.
    assert describe.count('k: "') == 6
    assert "clientX" not in describe and "pageX" not in describe
    assert "collab-cursors.js" in server_utils._COLLAB_SCRIPTS


def test_cursor_anchors_name_real_selectors():
    source = (WEB / "collab-cursors.js").read_text(encoding="utf-8")
    block = source[
        source.index("var ITEM_ANCHORS = [") : source.index(
            "];", source.index("var ITEM_ANCHORS = [")
        )
    ]
    anchors = re.findall(r'\["(\.[\w-]+)", "(data-[\w-]+)"\]', block)
    assert len(anchors) >= 6
    pages = "".join(
        p.read_text(encoding="utf-8")
        for p in WEB.glob("*.js")
        if not p.name.startswith("collab")
    )
    for selector, attribute in anchors:
        # A renamed class or attribute would silently stop a cursor from landing.
        assert selector[1:] in pages, selector
        # Pages write it as an attribute or through dataset.
        words = attribute[len("data-") :].split("-")
        camel = words[0] + "".join(w.title() for w in words[1:])
        assert attribute in pages or f"dataset.{camel}" in pages, attribute


# ---- Follow mode ----


def test_follow_satellite_keeps_the_contracts():
    source = (WEB / "collab-follow.js").read_text(encoding="utf-8")
    code = source[source.index("(function () {") :]
    assert "var CC = window.ClipgenCollab;\n  if (!CC) return;" in code
    for banned in ("innerHTML", "randomUUID", "navigator.clipboard", "Notification("):
        assert banned not in code, banned
    assert 'document.addEventListener("keydown"' not in code
    assert 'register([{ id: "collab.follow", handler: toggle }])' in code
    # A page change is a full load, so the leader survives in sessionStorage.
    assert "window.sessionStorage.setItem(STORE_KEY, leaderId)" in code
    # Drift is fixed by seeking; these players do not preserve pitch.
    playback = code[code.index("function onPeer(") : code.index("// ---- Wiring ----")]
    assert "media.seek(" in playback
    assert "collab-follow.js" in server_utils._COLLAB_SCRIPTS


def test_every_collab_hotkey_is_in_the_collab_section():
    hotkeys = (WEB / "hotkeys.js").read_text(encoding="utf-8")
    ids = re.findall(r'\{ id: "(collab\.[a-zA-Z]+)", section: "([a-z]+)"', hotkeys)
    assert sorted(ids) == [
        ("collab.activity", "collab"),
        ("collab.comment", "collab"),
        ("collab.follow", "collab"),
        ("collab.toggleGhosts", "collab"),
    ]


# ---- Review fixes ----


def test_port_probe_sees_a_loopback_listener_behind_a_wildcard_bind(monkeypatch):
    import socket

    listener = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    listener.bind(("127.0.0.1", 0))
    listener.listen(1)
    port = listener.getsockname()[1]
    try:
        # BSD allows 0.0.0.0:port beside 127.0.0.1:port, so a bind alone would pass.
        monkeypatch.setattr(config, "BIND_HOST", "0.0.0.0")
        assert server._port_available(port) is False
        monkeypatch.setattr(config, "BIND_HOST", "127.0.0.1")
        assert server._port_available(port) is False
    finally:
        listener.close()
    assert server._port_available(port) is True


def test_a_switch_call_is_not_refused_as_stale(
    client, ben_connected, tmp_path, monkeypatch
):
    target = tmp_path / "next-study"
    target.mkdir()
    stamp = {"X-Clipgen-Study": str(collab.study_seq())}
    moved = client.post(
        "/api/dirs", json={"input": str(target), "confirm": True}, headers=stamp
    )
    assert moved.status_code == 200
    assert collab.study_seq() == 1
    # The overlay's second call still carries the old stamp; it must get through.
    opened = client.post(
        "/api/spreadsheets/open",
        json={"type": "google", "id_or_path": "abc", "confirm": True},
        headers=stamp,
    )
    assert opened.get_json().get("reason") != "stale_study"
    # Everything else from that tab is still refused.
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    stale = client.put("/studio/api/settings", json={"settings": {}}, headers=stamp)
    assert stale.get_json()["reason"] == "stale_study"


def test_a_half_moved_folder_switch_still_tells_everyone(
    client, ben_connected, tmp_path
):
    out = tmp_path / "new-out"
    frames = []
    ben_connected["sink"] = frames.append
    reply = client.post(
        "/api/dirs",
        json={"input": str(tmp_path / "missing"), "output": str(out), "confirm": True},
    )
    assert reply.status_code == 400
    assert config.OUTPUT_DIR == str(out)
    assert [f["type"] for f in frames if f["type"] == "study"] == ["study"]


@pytest.mark.parametrize("kind", ["excel", "excel ", " mindnode", "", "xlsx"])
def test_a_guest_cannot_name_a_local_file_outside_shared_folders(
    client, collab_on, kind, tmp_path
):
    reply = client.get(
        "/api/spreadsheets/worksheets",
        query_string={"type": kind, "id_or_path": str(tmp_path / "private" / "b.xlsx")},
        environ_base=REMOTE,
    )
    assert reply.status_code == 403
    assert reply.get_json()["reason"] == "not_shared"


def test_a_malformed_presence_patch_is_ignored(collab_on):
    seen = []
    anna = collab.join(
        {"id": "00000000000000aa", "name": "Anna", "hue": 1}, "tabanna1", seen.append
    )
    ben = collab.join(
        {"id": "00000000000000bb", "name": "Ben", "hue": 2}, "tabben01", lambda _m: None
    )
    collab.update(ben, {"ctx": "x", "focus": 7, "editing": [1], "away": "yes"})
    assert ben["ctx"] is None and ben["focus"] is None and ben["away"] is None
    # A relay still works for everyone afterwards.
    collab.update(anna, {"ctx": {"page": "transcripts", "pid": "P01"}})
    collab.update(
        ben, {"ctx": {"page": "transcripts", "pid": "P01"}, "cur": {"k": "seg"}}
    )
    assert next(f for f in seen if f["type"] == "peer")["cur"] == {"k": "seg"}


def test_a_room_is_one_blueprint_not_the_whole_workflows_page(collab_on):
    seen = []
    anna = collab.join(
        {"id": "00000000000000aa", "name": "Anna", "hue": 1}, "tabanna1", seen.append
    )
    ben = collab.join(
        {"id": "00000000000000bb", "name": "Ben", "hue": 2}, "tabben01", lambda _m: None
    )
    collab.update(anna, {"ctx": {"page": "workflows", "bp": "bp_a"}})
    collab.update(
        ben, {"ctx": {"page": "workflows", "bp": "bp_b"}, "cur": {"k": "world"}}
    )
    assert not [f for f in seen if f["type"] == "peer"]
    collab.update(
        ben, {"ctx": {"page": "workflows", "bp": "bp_a"}, "cur": {"k": "world"}}
    )
    assert len([f for f in seen if f["type"] == "peer"]) == 1


def test_browser_rooms_follow_only_known_pages_and_share_one_rule():
    hub = (WEB / "collab.js").read_text(encoding="utf-8")
    assert '(theirs.bp || "") === (mine.bp || "")' in hub
    assert "var NAME_MAX = CLIPGEN_CONFIG.collabNameMaxLen;" in hub
    for name in ("collab-cursors.js", "collab-ghosts.js"):
        assert "CC.sameRoom(tabs[t].ctx, mine)" in (WEB / name).read_text(
            encoding="utf-8"
        ), name
    follow = (WEB / "collab-follow.js").read_text(encoding="utf-8")
    place = follow[
        follow.index("function mirrorPlace()") : follow.index("// ---- Playback ----")
    ]
    assert place.index("CC.isPage(theirs.page)") < place.index("window.location.href")


def test_raw_writes_carry_the_tab_and_study_headers():
    offsets = (WEB / "overview-convergence.js").read_text(encoding="utf-8")
    put = offsets[offsets.index("function cvPutOffsets()") :][:900]
    assert "headers: _apiWriteHeaders(true)," in put
    # A failed save puts its participants back for the next one.
    assert "cvState.dirtyPids[pid] = true;" in put
    intake = (WEB / "studio-intake.js").read_text(encoding="utf-8")
    dismiss = intake[intake.index("function trIntakeDismissCluster(") :][:500]
    assert "headers: _apiWriteHeaders(true)," in dismiss


def test_scans_finished_while_solo_are_not_news_later(monkeypatch):
    import screenspace
    import screenspace_server

    tasks = [
        {"id": "ss_old", "status": screenspace.TASK_STATUS_COMPLETED, "name": "old"}
    ]
    worker = argparse.Namespace(get_all_tasks=lambda include_results=False: list(tasks))
    monkeypatch.setattr(screenspace_server, "_worker", worker)
    monkeypatch.setattr(screenspace_server, "_persist_manifest", lambda: None)
    monkeypatch.setattr(screenspace_server, "_announced_done", set())
    screenspace_server._on_task_complete()
    monkeypatch.setattr(config, "COLLAB_ENABLED", True)
    tasks.append(
        {"id": "ss_new", "status": screenspace.TASK_STATUS_FAILED, "name": "new"}
    )
    screenspace_server._on_task_complete()
    assert [e["text"] for e in collab.recent_activity()] == ["new failed"]


# ---- Performance pass ----


def test_a_focus_change_reaches_only_the_room(collab_on):
    frames = {"anna": [], "ben": [], "cho": []}
    anna = collab.join(
        {"id": "00000000000000aa", "name": "Anna", "hue": 1},
        "tabanna1",
        frames["anna"].append,
    )
    ben = collab.join(
        {"id": "00000000000000bb", "name": "Ben", "hue": 2},
        "tabben01",
        frames["ben"].append,
    )
    cho = collab.join(
        {"id": "00000000000000cc", "name": "Cho", "hue": 3},
        "tabcho01",
        frames["cho"].append,
    )
    collab.update(anna, {"ctx": {"page": "transcripts", "pid": "P01"}})
    collab.update(ben, {"ctx": {"page": "transcripts", "pid": "P01"}})
    collab.update(cho, {"ctx": {"page": "studio"}})
    for seen in frames.values():
        seen.clear()

    # Focus moves with a playing video: the room hears it, Studio does not.
    collab.update(anna, {"focus": {"k": "seg", "id": "P01:4"}})
    assert [f["type"] for f in frames["ben"]] == ["users"]
    assert [f["type"] for f in frames["anna"]] == ["users"]
    assert frames["cho"] == []

    # Entering the room brings the full list, focus included.
    collab.update(cho, {"ctx": {"page": "transcripts", "pid": "P01"}})
    tabs = {t["tab"]: t for u in frames["cho"][-1]["users"] for t in u["tabs"]}
    assert tabs["tabanna1"]["focus"] == {"k": "seg", "id": "P01:4"}
    # Where someone is still reaches everyone.
    assert [f["type"] for f in frames["ben"]][-1] == "users"


def test_ghost_playheads_tick_on_a_timer_not_every_frame():
    source = (WEB / "collab-ghosts.js").read_text(encoding="utf-8")
    draw = source[
        source.index("  function drawPlays() {") : source.index(
            "  function wireMedia() {"
        )
    ]
    assert "window.setTimeout(" in draw and "PLAY_TICK_MS" in draw
    assert "requestAnimationFrame" not in draw
    # Departed tabs are pruned on presence, not looked up on every tick.
    assert "userForTab" not in draw
    assert "if (!cfg || document.hidden) return;" in source


def test_cursors_skip_work_nobody_sees_and_batch_their_layout():
    source = (WEB / "collab-cursors.js").read_text(encoding="utf-8")
    flush = source[
        source.index("  function flushPointer() {") : source.index(
            "  function onPointerMove("
        )
    ]
    assert flush.index("!CC.hasRoomPeer()") < flush.index("elementFromPoint")
    # One frame: every read first, then every write.
    queue = source[
        source.index("  function queuePlace(") : source.index("  function onPeer(")
    ]
    assert queue.index("measure(") < queue.index("apply(")
    assert (
        "getComputedStyle"
        not in source[
            source.index("  function clipRect(") : source.index(
                "  // ---- Receiver: cursor elements"
            )
        ]
    )
    assert "new WeakMap()" in source


def test_comment_counts_come_from_one_index():
    source = (WEB / "collab-comments.js").read_text(encoding="utf-8")
    count = source[
        source.index("  function openCount(") : source.index(
            "  // ---- Small DOM helpers"
        )
    ]
    assert "threads(" not in count
    assert "indexCounts();\n    decorate();" in source
    # The roster is refetched when who is online changes, not on every presence frame.
    assert "CC.onPresence(knownIfChanged);" in source
    assert "CC.onPresence(loadKnown)" not in source
