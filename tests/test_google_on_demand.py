"""Launching clipgen must not contact Google; choosing Google Sheets does.

The recording guard refuses every connection and name lookup that leaves this
computer, so a saved sign-in is loaded for real while no request gets out.
"""

import json
import socket
import time
from typing import Any
from urllib.request import urlopen

import gspread
import openpyxl
import pytest

import cli
import excel_io
import google_api
import manifest
import server
import utils

# What the pages request on their own while they load.
_LAUNCH_ROUTES = (
    "/studio/",
    "/api/status",
    "/api/dirs",
    "/api/start-settings",
    "/api/spreadsheets/excel",
    "/api/spreadsheets/mindnode",
    "/studio/api/sheet",
)


@pytest.fixture
def outside(monkeypatch) -> list[str]:
    """Hosts clipgen tried to reach outside this computer."""
    hosts: list[str] = []
    real_connect, real_lookup = socket.socket.connect, socket.getaddrinfo

    def check(host: Any) -> None:
        name = host.decode() if isinstance(host, bytes) else host
        if name not in ("127.0.0.1", "::1", "localhost", None, ""):
            hosts.append(str(name))
            raise OSError("no outside connections in tests")

    def connect(self, address):
        if isinstance(address, tuple):
            check(address[0])
        return real_connect(self, address)

    def lookup(host, *args, **kwargs):
        check(host)
        return real_lookup(host, *args, **kwargs)

    monkeypatch.setattr(socket.socket, "connect", connect)
    monkeypatch.setattr(socket, "getaddrinfo", lookup)
    return hosts


@pytest.fixture
def saved_sign_in(monkeypatch, tmp_path):
    """A made-up saved Google sign-in; gspread loads it without a request."""
    token = tmp_path / "authorized_user.json"
    fields = ("client_id", "client_secret", "refresh_token", "token")
    token.write_text(json.dumps(dict.fromkeys(fields, "fake")))
    monkeypatch.setattr("gspread.auth.DEFAULT_AUTHORIZED_USER_FILENAME", token)
    # gspread fixes its default path at import, so name the made-up file here.
    real_oauth = gspread.oauth
    monkeypatch.setattr(
        gspread, "oauth", lambda: real_oauth(authorized_user_filename=token)
    )
    monkeypatch.setattr(cli, "resolve_credentials_path", lambda: None)


def _workbook(path) -> Any:
    book = openpyxl.Workbook()
    sheet = book.active
    assert sheet is not None
    sheet.append(["ID", "Observation", "Category", "P01"])
    sheet.append(["1", "Made-up note", "Menu", "0:10"])
    book.save(path)
    return excel_io.open_excel_workbook(str(path))


@pytest.mark.parametrize("with_excel", [False, True])
def test_launch_contacts_google_only_for_sheets(
    monkeypatch, tmp_path, outside, saved_sign_in, with_excel
):
    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **_kw: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "_SERVER_POLL_INTERVAL", 0.01)
    monkeypatch.setattr(server, "_google_auth", server._GoogleAuthState())
    for name in (
        "_google_sheet_list_cache",
        "_worksheet",
        "_sheet_context",
        "_sheet_payload_cache",
        "_active_sheet_meta",
        "_active_project_source",
    ):
        monkeypatch.setattr(server, name, None)

    live = server.serve_combined_app(
        worksheet=_workbook(tmp_path / "study.xlsx") if with_excel else None,
        port=0,
        gspread_client_factory=cli._try_silent_google_auth,
        block_until_ready=True,
    )
    try:
        assert server._google_auth.client is not None, "the saved sign-in must load"
        for route in _LAUNCH_ROUTES:
            assert urlopen(live.origin + route, timeout=10).status == 200
        # Background threads started at boot get a moment to misbehave.
        time.sleep(0.3)
        assert outside == [], "launch contacted a server without a reason"

        reply = urlopen(live.origin + "/api/spreadsheets/google", timeout=30)
        assert google_api._UNREACHABLE == json.load(reply)["auth_error"]
        assert set(outside) == {"oauth2.googleapis.com"}
    finally:
        server.stop_combined_app(live)
