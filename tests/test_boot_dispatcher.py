"""Boot dispatcher: the WSGI shim that serves a boot page until the app is built.

The dispatcher is what lets the server socket bind in well under a second while
the heavy build (av/cv2 preload + blueprint imports) runs in the background.
These tests exercise it as a plain WSGI callable — no sockets, no Flask.
"""

import json
import socket
import threading
from typing import Any

import pytest

import server
import manifest
import utils


@pytest.fixture(autouse=True)
def _fast_server_poll(monkeypatch):
    monkeypatch.setattr(server, "_SERVER_POLL_INTERVAL", 0.01)
    # The boot thread sets this global; restore it so later tests start clean.
    monkeypatch.setattr(server, "_startup_notice", None)


def _boot_state(**overrides: Any) -> dict[str, Any]:
    state: dict[str, Any] = {
        "ready": False,
        "phase": "starting",
        "message": "Starting clipgen…",
        "error": None,
        "app": None,
    }
    state.update(overrides)
    return state


def _call(app: Any, path: str) -> tuple[str, dict[str, str], bytes]:
    captured: dict[str, Any] = {}

    def start_response(status: str, headers: list) -> None:
        captured["status"] = status
        captured["headers"] = dict(headers)

    environ = {
        "PATH_INFO": path,
        "REQUEST_METHOD": "GET",
        "HTTP_HOST": "127.0.0.1:8089",
    }
    body = b"".join(app(environ, start_response))
    return captured["status"], captured["headers"], body


def _fake_app(environ: Any, start_response: Any) -> list:
    start_response("200 OK", [("Content-Type", "text/plain")])
    return [b"real-app"]


def test_boot_page_served_while_building():
    dispatcher = server._make_boot_dispatcher(_boot_state())
    status, headers, body = _call(dispatcher, "/studio/")
    assert status == "200 OK"
    assert "text/html" in headers["Content-Type"]
    assert headers["Cache-Control"] == "no-store"
    assert b"api/boot-status" in body  # the poll loop shipped with the page


def test_api_gets_503_envelope_while_building():
    dispatcher = server._make_boot_dispatcher(_boot_state())
    for path in ("/api/status", "/transcripts/api/participants"):
        status, _headers, body = _call(dispatcher, path)
        assert status.startswith("503")
        payload = json.loads(body)
        assert payload["ok"] is False
        assert payload["error"]


def test_boot_status_reflects_phase_and_survives_swap():
    state = _boot_state(
        phase="vision_libs", message="Loading computer-vision libraries…"
    )
    dispatcher = server._make_boot_dispatcher(state)

    _, _, body = _call(dispatcher, "/api/boot-status")
    payload = json.loads(body)
    assert payload == {
        "ready": False,
        "phase": "vision_libs",
        "message": "Loading computer-vision libraries…",
        "error": None,
    }

    # After the swap the dispatcher still owns the route — a boot-page poll
    # landing just after the swap must see ready, not the real app's 404.
    state["app"] = _fake_app
    state["ready"] = True
    state["phase"] = "ready"
    _, _, body = _call(dispatcher, "/api/boot-status")
    assert json.loads(body)["ready"] is True


def test_requests_delegate_to_installed_app():
    state = _boot_state(app=_fake_app, ready=True, phase="ready")
    dispatcher = server._make_boot_dispatcher(state)
    for path in ("/studio/", "/api/status"):
        status, _, body = _call(dispatcher, path)
        assert status == "200 OK"
        assert body == b"real-app"


def test_build_error_lands_on_boot_page():
    state = _boot_state(error="SystemExit: 1")
    dispatcher = server._make_boot_dispatcher(state)
    _, _, body = _call(dispatcher, "/api/boot-status")
    assert json.loads(body)["error"] == "SystemExit: 1"


def test_boot_page_splices_desktop_chrome(monkeypatch):
    monkeypatch.setattr(utils, "DESKTOP_CHROME", "dark")
    dispatcher = server._make_boot_dispatcher(_boot_state())
    _, _, body = _call(dispatcher, "/studio/")
    assert b"desktopChrome" in body
    assert b"CLIPGEN_BOOT_CHROME" not in body  # marker consumed by the splice


def test_serve_combined_app_raises_on_build_failure(monkeypatch):
    """block_until_ready surfaces a build-thread death (incl. SystemExit — a
    bad worksheet exits, and swallowing that in a daemon thread would leave the
    boot page spinning forever) as a RuntimeError with the cause."""

    def _exit_build(**kwargs: Any) -> Any:
        raise SystemExit(1)

    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **kwargs: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "build_combined_app", _exit_build)

    with pytest.raises(RuntimeError, match="SystemExit"):
        server.serve_combined_app(port=0, block_until_ready=True)


def test_serve_combined_app_returns_before_build_completes(monkeypatch):
    """Without block_until_ready the socket is live while the build is still
    running — the whole point of the two-phase boot."""
    release = threading.Event()

    def _slow_build(**kwargs: Any) -> Any:
        release.wait(timeout=10)
        return _fake_app

    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **kwargs: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "build_combined_app", _slow_build)

    live = server.serve_combined_app(port=0)
    try:
        assert live.boot["ready"] is False
        assert live.thread.is_alive()
        release.set()
        assert live.ready.wait(timeout=10)
        assert live.boot["ready"] is True
        assert live.boot["app"] is _fake_app
    finally:
        release.set()
        live.srv.shutdown()
        live.srv.server_close()


def test_build_waits_for_start_build(monkeypatch):
    """Until then pages show the boot page and no route can answer or save."""
    built = threading.Event()

    def _build(**kwargs: Any) -> Any:
        built.set()
        return _fake_app

    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **kwargs: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "build_combined_app", _build)

    start_build = threading.Event()
    live = server.serve_combined_app(port=0, start_build=start_build)
    try:
        assert not built.wait(timeout=0.05)
        dispatcher = live.srv.app
        assert b"api/boot-status" in _call(dispatcher, "/studio/")[2]
        assert _call(dispatcher, "/studio/api/sheet")[0].startswith("503")

        start_build.set()
        assert live.ready.wait(timeout=10)
        assert _call(dispatcher, "/studio/")[2] == b"real-app"
    finally:
        start_build.set()
        live.srv.shutdown()
        live.srv.server_close()


def test_gspread_client_factory_runs_on_build_thread(monkeypatch):
    """The deferred silent-auth factory must run on the boot-build thread (its
    import cost is the reason it was deferred) and its client must reach
    build_combined_app."""
    seen: dict[str, Any] = {}

    def _factory() -> str:
        seen["thread"] = threading.current_thread().name
        return "client-from-factory"

    def _build(**kwargs: Any) -> Any:
        seen["gspread_client"] = kwargs.get("gspread_client")
        return _fake_app

    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **kwargs: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "build_combined_app", _build)

    live = server.serve_combined_app(
        port=0, gspread_client_factory=_factory, block_until_ready=True
    )
    try:
        assert seen["thread"] == "clipgen-boot-build"
        assert seen["gspread_client"] == "client-from-factory"
    finally:
        live.srv.shutdown()
        live.srv.server_close()


def test_gspread_client_factory_skipped_when_client_passed(monkeypatch):
    """A caller-authenticated client wins; the factory must not run."""

    def _build(**kwargs: Any) -> Any:
        assert kwargs.get("gspread_client") == "upstream-client"
        return _fake_app

    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **kwargs: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "build_combined_app", _build)

    live = server.serve_combined_app(
        port=0,
        gspread_client="upstream-client",
        gspread_client_factory=lambda: pytest.fail(
            "factory must not run when a client was already passed"
        ),
        block_until_ready=True,
    )
    try:
        assert live.boot["app"] is _fake_app
    finally:
        live.srv.shutdown()
        live.srv.server_close()


def test_worksheet_factory_success_reaches_build(monkeypatch):
    """A deferred `-s` open runs on the build thread; its worksheet must reach
    build_combined_app and leave no startup notice behind."""
    seen: dict[str, Any] = {}

    def _factory(client: Any) -> tuple[Any, None]:
        seen["client"] = client
        seen["thread"] = threading.current_thread().name
        return "ws-from-factory", None

    def _build(**kwargs: Any) -> Any:
        seen["worksheet"] = kwargs.get("worksheet")
        return _fake_app

    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **kwargs: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "build_combined_app", _build)

    live = server.serve_combined_app(
        port=0,
        gspread_client="upstream-client",
        worksheet_factory=_factory,
        block_until_ready=True,
    )
    try:
        assert seen["thread"] == "clipgen-boot-build"
        assert seen["client"] == "upstream-client"
        assert seen["worksheet"] == "ws-from-factory"
        assert server._startup_notice is None
    finally:
        live.srv.shutdown()
        live.srv.server_close()


def test_worksheet_factory_failure_degrades_to_sheetless(monkeypatch):
    """A factory that could not open the sheet must not kill the boot: the app
    builds sheetless, ready is set, and the notice is surfaced for /api/status."""

    def _factory(client: Any) -> tuple[None, dict[str, str]]:
        return None, {
            "message": "Could not open spreadsheet 'X' — pick a source below.",
            "source_type": "excel",
        }

    def _build(**kwargs: Any) -> Any:
        assert kwargs.get("worksheet") is None
        return _fake_app

    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **kwargs: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "build_combined_app", _build)

    live = server.serve_combined_app(
        port=0, worksheet_factory=_factory, block_until_ready=True
    )
    try:
        assert live.boot["ready"] is True
        assert live.boot["error"] is None
        assert server._startup_notice == {
            "message": "Could not open spreadsheet 'X' — pick a source below.",
            "source_type": "excel",
        }
    finally:
        live.srv.shutdown()
        live.srv.server_close()


def _serve_fake_app(monkeypatch):
    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **kwargs: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    monkeypatch.setattr(server, "build_combined_app", lambda **kwargs: _fake_app)
    monkeypatch.setattr(server, "_SERVER_POLL_INTERVAL", 0.01)
    return server.serve_combined_app(port=0)


def test_bind_does_no_name_lookup(monkeypatch):
    """A lookup at launch makes macOS ask for local-network access."""
    lookups: list[str] = []
    monkeypatch.setattr(socket, "getfqdn", lambda host="": lookups.append(host) or host)
    live = _serve_fake_app(monkeypatch)
    live.srv.shutdown()
    live.srv.server_close()
    assert lookups == []


def test_server_record_lives_as_long_as_the_server(monkeypatch):
    import config
    import start_settings

    monkeypatch.setattr(config, "AGENT_ACCESS_ENABLED", False)
    live = _serve_fake_app(monkeypatch)
    try:
        (record,) = start_settings.load_server_records()
        assert record["port"] == live.port
        # No consent, no token: the record only names the port.
        assert "token" not in record
    finally:
        # Mid-boot stop: returns before the worker teardown imports.
        monkeypatch.setitem(live.boot, "ready", False)
        server.stop_combined_app(live)
    assert start_settings.load_server_records() == []


def test_agent_access_puts_a_token_in_the_record(monkeypatch):
    import agent_server
    import config
    import start_settings

    monkeypatch.setattr(config, "AGENT_ACCESS_ENABLED", True)
    monkeypatch.setattr(agent_server, "_token", "")
    live = _serve_fake_app(monkeypatch)
    try:
        (record,) = start_settings.load_server_records()
        assert record["token"] == agent_server._token
        assert len(record["token"]) >= 32
    finally:
        live.srv.shutdown()
        live.srv.server_close()


def test_an_explicit_busy_port_refuses_to_start(monkeypatch):
    monkeypatch.setattr(server, "_port_available", lambda _port: False)
    monkeypatch.setattr(utils, "error_print", lambda *_a, **_k: None)
    monkeypatch.setattr(
        server,
        "serve_combined_app",
        lambda **_kw: pytest.fail("a named port must never fall back"),
    )
    with pytest.raises(SystemExit) as exc:
        server.start_combined_server(port=9123)
    assert exc.value.code == 1


def test_headless_start_opens_no_browser_and_stops_on_sigterm(monkeypatch):
    import signal
    import types
    import webbrowser

    live = types.SimpleNamespace(
        origin="http://127.0.0.1:1", url="", port=1, thread=threading.Thread()
    )
    handlers = {}
    stopped = []
    monkeypatch.setattr(server, "serve_combined_app", lambda **_kw: live)
    monkeypatch.setattr(server, "stop_combined_app", stopped.append)
    monkeypatch.setattr(utils, "info_print", lambda *_a, **_k: None)
    monkeypatch.setattr(signal, "signal", handlers.__setitem__)
    monkeypatch.setattr(
        webbrowser, "open", lambda _url: pytest.fail("headless opens no browser")
    )

    server.start_combined_server(open_browser=False)

    # SIGTERM then unwinds like Ctrl+C, through the cleanup below.
    assert handlers == {signal.SIGTERM: signal.default_int_handler}
    assert stopped == [live]


def test_until_replaces_the_wait_and_the_server_stops_after_it(monkeypatch):
    import signal
    import types

    live = types.SimpleNamespace(
        origin="http://127.0.0.1:1", url="", port=1, thread=threading.Thread()
    )
    order = []
    monkeypatch.setattr(server, "serve_combined_app", lambda **_kw: live)
    monkeypatch.setattr(server, "stop_combined_app", lambda _l: order.append("stop"))
    monkeypatch.setattr(utils, "info_print", lambda *_a, **_k: None)
    monkeypatch.setattr(signal, "signal", lambda *_a: None)

    def until(handle):
        order.append(("until", handle))
        raise KeyboardInterrupt

    server.start_combined_server(open_browser=False, until=until)

    # SIGTERM surfaces as KeyboardInterrupt inside the stdio loop.
    assert order == [("until", live), "stop"]
