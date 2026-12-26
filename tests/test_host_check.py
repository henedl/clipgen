"""Only requests addressed to a name clipgen knows are answered.

A page whose own hostname is re-pointed at this computer sends that name in
both ``Host`` and ``Origin``, so the origin check alone lets it through.
"""

import argparse
import http.client
import io
import json
import socket
import urllib.error

import pytest
from werkzeug.test import Client

import cli
import collab
import config
import server
import utils

EVIL = "rebind.example"
KNOWN = "127.0.0.1:8089"


def _dispatcher(app=None):
    """The boot dispatcher over *app*, or still booting when None."""
    state = {"app": app, "ready": False, "phase": "", "message": "", "error": None}
    return Client(server._make_boot_dispatcher(state))


def _app(_environ, start_response):
    start_response("200 OK", [("Content-Type", "text/plain")])
    return [b"study data"]


@pytest.fixture(scope="module")
def combined_app():
    return server.build_combined_app(worksheet=None, default_page="studio")


@pytest.mark.parametrize("app", [_app, None])
@pytest.mark.parametrize("path", ["/studio/", "/api/status", "/api/boot-status"])
def test_a_rebound_name_gets_nothing(app, path):
    client = _dispatcher(app)
    assert client.get(path, headers={"Host": KNOWN}).status_code != 403
    evil = {"Host": f"{EVIL}:8089", "Origin": f"http://{EVIL}:8089"}
    reply = client.get(path, headers=evil)
    assert reply.status_code == 403
    assert EVIL not in reply.text
    assert "study data" not in reply.text


@pytest.fixture
def named(monkeypatch):
    """This computer is ``Studio-Mac.lan``, announced as ``Studio-Mac-2.local``."""
    monkeypatch.setattr(socket, "gethostname", lambda: "Studio-Mac.lan")
    monkeypatch.setattr(collab, "_bonjour_name", lambda: "studio-mac-2")


@pytest.fixture
def networked(named, monkeypatch):
    monkeypatch.setattr(config, "BIND_HOST", "0.0.0.0")


@pytest.mark.parametrize(
    "header",
    [
        "127.0.0.1:8089",
        "127.0.0.1",
        "127.0.0.1.",
        "192.168.1.20:9000",
        "100.101.102.103:8089",
        "[::1]:8089",
        "[::1]",
        "[FE80::1]:8089",
        "[fe80::1%25en0]:8089",
        "[::ffff:127.0.0.1]:8089",
        "localhost:8089",
        "LocalHost",
        "localhost.:8089",
        "localhost:65535",
    ],
)
def test_addresses_and_localhost_always_work(header):
    assert collab.host_allowed(header)


@pytest.mark.parametrize(
    "header",
    [
        "",
        "localhost:port",
        "localhost,rebind.example",
        "user@localhost",
        "::1",
        "localhost..",
        "rebind.example:8089",
        "localhost.rebind.example",
        "127.0.0.1.rebind.example",
        "2130706433",
    ],
)
def test_other_hosts_are_refused(networked, header):
    assert not collab.host_allowed(header)


@pytest.mark.parametrize(
    "header",
    [
        "studio-mac.lan:8089",
        "STUDIO-MAC.LAN",
        "studio-mac.lan.:8089",
        "studio-mac",
        "studio-mac.local",
        "studio-mac-2.local:8089",
    ],
)
def test_own_names_work_only_on_the_network(networked, monkeypatch, header):
    assert collab.host_allowed(header)
    monkeypatch.setattr(config, "BIND_HOST", "127.0.0.1")
    assert not collab.host_allowed(header)


@pytest.mark.parametrize("header", ["mac.local", "studio-mac.rebind.example"])
def test_names_near_our_own_are_refused(networked, header):
    assert not collab.host_allowed(header)


def test_the_host_flag_names_itself(named, monkeypatch):
    monkeypatch.setattr(config, "BIND_HOST", "Lab.Example")
    assert collab.host_allowed("lab.example:8089")
    assert not collab.host_allowed("other.example:8089")


def test_the_announced_name_comes_from_macos(monkeypatch):
    reply = argparse.Namespace(stdout="Mac-2\n")
    monkeypatch.setattr(collab.sys, "platform", "darwin")
    monkeypatch.setattr(collab.subprocess, "run", lambda *_a, **_kw: reply)
    # Past the cache, so other tests keep this computer's real name.
    assert collab._bonjour_name.__wrapped__() == "mac-2"


def test_a_missing_host_is_refused():
    seen: list[str] = []
    server._make_boot_dispatcher({"app": _app})(
        {"PATH_INFO": "/api/status"}, lambda status, _h: seen.append(status)
    )
    assert seen == ["403 Forbidden"]


def test_the_refusal_says_what_to_do():
    client = _dispatcher(_app)
    page = client.get("/studio/", headers={"Host": EVIL})
    reply = client.get("/api/status", headers={"Host": EVIL})
    assert page.text == server._UNKNOWN_HOST
    assert reply.get_json() == {
        "ok": False,
        "error": server._UNKNOWN_HOST,
        "reason": "unknown_host",
    }
    assert len(server._UNKNOWN_HOST.split()) <= 15


# ---- Origin and Host agree ----


@pytest.mark.parametrize(
    "origin, host, same",
    [
        ("http://localhost:8089", "localhost:8089", True),
        ("http://localhost:8089/studio/", "LOCALHOST:8089", True),
        ("http://localhost.:8089", "localhost:8089", True),
        ("http://[::1]:8089", "[::1]:8089", True),
        ("http://lab.example", "lab.example:80", True),
        ("https://lab.example", "lab.example", True),
        ("https://lab.example", "lab.example:443", True),
        ("http://localhost:3000", "localhost:8089", False),
        ("http://localhost", "localhost:8089", False),
        ("http://localhost:8089", "127.0.0.1:8089", False),
        ("http://rebind.example:8089", "localhost:8089", False),
        ("null", "localhost:8089", False),
        ("file://", "localhost:8089", False),
        ("chrome-extension://localhost:8089", "localhost:8089", False),
        ("http://[bad", "localhost:8089", False),
        ("http://localhost:8089", "", False),
    ],
)
def test_same_origin(origin, host, same):
    assert collab.same_origin(origin, host) is same


def test_a_known_host_still_refuses_another_origin(combined_app):
    client = combined_app.test_client()
    for origin in (f"http://{EVIL}:8089", "http://localhost:3000", "null"):
        reply = client.put(
            "/api/settings",
            json={"settings": {}},
            headers={"Host": "localhost:8089", "Origin": origin},
        )
        assert reply.status_code == 403, origin


# ---- The Allowed names setting ----


def _coerce(value):
    meta = config.STUDIO_SETTINGS["COLLAB_ALLOWED_NAMES"]
    return utils.coerce_setting("COLLAB_ALLOWED_NAMES", value, [], meta)


@pytest.mark.parametrize(
    "value, names",
    [
        (["Mac.Tailnet.TS.net."], ["mac.tailnet.ts.net"]),
        (["https://lab.example:8443/studio/", "lab.example"], ["lab.example"]),
        ("a.example, b.example:8089,", ["a.example", "b.example"]),
        (["b\u00fcro.example"], ["xn--bro-hoa.example"]),
        (["", "  "], []),
        ([], []),
    ],
)
def test_allowed_names_are_cleaned(value, names):
    assert _coerce(value) == (True, names, None)


@pytest.mark.parametrize(
    "value", [["*"], ["*.example"], [".example"], ["a b"], ["a..b"], {}, 5, ["x"] * 21]
)
def test_allowed_names_refuse_wildcards_and_junk(value):
    ok, _names, error = _coerce(value)
    assert not ok
    assert error


def test_allowing_a_name_takes_effect_at_once(combined_app, monkeypatch):
    monkeypatch.setattr(config, "COLLAB_ALLOWED_NAMES", [])
    monkeypatch.setattr(server, "_save_studio_settings", lambda _o: None)
    assert not collab.host_allowed("studio.example")
    save = {"settings": {"COLLAB_ALLOWED_NAMES": ["Studio.Example"]}}
    reply = combined_app.test_client().put("/api/settings", json=save)
    assert reply.status_code == 200
    assert collab.host_allowed("studio.example")
    assert not collab.host_allowed("sub.studio.example")


@pytest.mark.parametrize("host", [None, "0.0.0.0", "127.0.0.1"])
def test_saved_names_load_before_the_socket_binds(monkeypatch, host):
    import start_settings

    for name in ("BIND_HOST", "COLLAB_FORCED", "COLLAB_ALLOWED_NAMES"):
        monkeypatch.setattr(config, name, getattr(config, name))
    start_settings.save_config_json(
        config.STUDIO_SETTINGS_FILENAME, {"COLLAB_ALLOWED_NAMES": ["lab.example"]}
    )
    cli._apply_share_settings(argparse.Namespace(host=host))
    assert config.COLLAB_ALLOWED_NAMES == ["lab.example"]


def test_set_beats_the_saved_names(monkeypatch):
    import start_settings

    monkeypatch.setattr(config, "COLLAB_ALLOWED_NAMES", [])
    monkeypatch.setattr(config, "CLI_PINNED", set())
    monkeypatch.setattr(config, "BIND_HOST", "127.0.0.1")
    start_settings.save_config_json(
        config.STUDIO_SETTINGS_FILENAME, {"COLLAB_ALLOWED_NAMES": ["lab.example"]}
    )
    ok, names, _ = utils.parse_setting_text("COLLAB_ALLOWED_NAMES", "a.example")
    assert ok
    utils.pin_setting("COLLAB_ALLOWED_NAMES", names)
    cli._apply_share_settings(argparse.Namespace(host=None))
    assert config.COLLAB_ALLOWED_NAMES == ["a.example"]


# ---- Joining a host by a name it refuses ----


def test_the_probe_reports_a_refused_name(monkeypatch):
    class Refusing:
        def open(self, url, timeout):
            body = json.dumps({"ok": False, "reason": "unknown_host"}).encode()
            raise urllib.error.HTTPError(
                url, 403, "", http.client.HTTPMessage(), io.BytesIO(body)
            )

    monkeypatch.setattr(collab, "_PROBE_OPENER", Refusing())
    assert collab.probe_host(f"http://{EVIL}:8089") == (None, "unknown_host")
    assert "IP address" in server._JOIN_REFUSALS["unknown_host"]
