"""Only requests addressed to a name clipgen knows are answered.

A page whose own hostname is re-pointed at this computer sends that name in
both ``Host`` and ``Origin``, so the origin check alone lets it through.
"""

import argparse
import http.client
import io
import json
import socket
import time
import urllib.error

import pytest

import _ws_client
import agent_server
import cli
import collab
import config
import manifest
import screenspace_server
import server
import utils

EVIL = "rebind.example"
ANNA = "00000000000000aa.200.Anna"


@pytest.fixture(scope="module")
def live(tmp_path_factory):
    """One real server for the module, with collaboration and agent access on."""
    root = tmp_path_factory.mktemp("host_check")
    with pytest.MonkeyPatch.context() as mp:
        for name in ("in", "out"):
            (root / name).mkdir()
        mp.setattr(config, "INPUT_DIR", str(root / "in"), raising=False)
        mp.setattr(config, "OUTPUT_DIR", str(root / "out"), raising=False)
        (root / "out" / "clip.mp4").write_bytes(b"0123456789")
        # Forced, not the settings: the build reloads those from disk.
        mp.setattr(config, "COLLAB_FORCED", True)
        mp.setattr(config, "AGENT_ACCESS_FORCED", True)
        mp.setattr(utils, "preload_vision_libs_quietly", lambda **_kw: None)
        mp.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
        mp.setattr(server, "_SERVER_POLL_INTERVAL", 0.01)
        live = server.serve_combined_app(port=0, block_until_ready=True)
        yield live
        # A stream notices its closed socket on the next write.
        deadline = time.monotonic() + 5
        while screenspace_server._sse_clients and time.monotonic() < deadline:
            screenspace_server._notify_sse_clients()
            time.sleep(0.01)
        collab.stop()
        server.stop_combined_app(live)
        agent_server._token, agent_server._port = "", 0


@pytest.fixture(autouse=True)
def _keep_agent_token(live, monkeypatch):
    """conftest clears the token before each test; this server outlives one."""
    monkeypatch.setattr(agent_server, "_token", live.token)


def _send(live, method, path, hosts, body=None, headers=None):
    """One raw request with *hosts* as its Host headers: ``(status, body)``."""
    conn = http.client.HTTPConnection("127.0.0.1", live.port, timeout=10)
    try:
        conn.putrequest(method, path, skip_host=True)
        for host in hosts:
            conn.putheader("Host", host)
        data = None if body is None else json.dumps(body).encode()
        if data is not None:
            conn.putheader("Content-Type", "application/json")
            conn.putheader("Content-Length", str(len(data)))
        for name, value in (headers or {}).items():
            conn.putheader(name, value)
        conn.endheaders(data)
        reply = conn.getresponse()
        # A stream never ends, so read only what a short answer holds.
        return reply.status, reply.read1(4096)
    finally:
        conn.close()


def _requests(live):
    token = {"Authorization": f"Bearer {live.token}"}
    return {
        "page": ("GET", "/studio/", None, {}),
        "read": ("GET", "/api/status", None, {}),
        "write": ("PUT", "/api/settings", {"settings": {}}, {}),
        "media": ("GET", "/studio/media/clip.mp4", None, {"Range": "bytes=2-5"}),
        "stream": ("GET", "/screenspace/api/tasks/stream", None, {}),
        "agent": ("POST", "/agent/api/call/get_project", {}, token),
        "static": ("GET", "/studio/utils.js", None, {}),
        "missing": ("GET", "/no/such/page", None, {}),
        "boot": ("GET", "/api/boot-status", None, {}),
    }


@pytest.mark.parametrize(
    "kind",
    ["page", "read", "write", "media", "stream", "agent", "static", "missing", "boot"],
)
def test_a_rebound_name_gets_nothing(live, kind):
    method, path, body, headers = _requests(live)[kind]
    known = f"127.0.0.1:{live.port}"
    evil = f"{EVIL}:{live.port}"
    ok_status, _ = _send(
        live, method, path, [known], body, {**headers, "Origin": f"http://{known}"}
    )
    assert ok_status == {"media": 206, "missing": 404}.get(kind, 200)
    status, text = _send(
        live, method, path, [evil], body, {**headers, "Origin": f"http://{evil}"}
    )
    assert status == 403, text[:200]
    assert EVIL.encode() not in text


def test_a_rebound_name_opens_no_socket(live):
    evil = f"{EVIL}:{live.port}"
    with pytest.raises(_ws_client.Refused) as refused:
        _ws_client.connect(
            f"ws://127.0.0.1:{live.port}/collab/ws?tab=tabanna1",
            headers={
                "Cookie": f"{collab.COOKIE}={ANNA}",
                "Origin": f"http://{evil}",
            },
            host=evil,
        )
    assert refused.value.status_code == 403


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
        " ",
        ".",
        ":8089",
        "localhost:",
        "localhost:port",
        "localhost:123456",
        "localhost,rebind.example",
        "rebind.example,localhost",
        "localhost localhost",
        "user@localhost",
        "localhost/path",
        "localhost#",
        "::1",
        "[::1",
        "[localhost]",
        "[]",
        "localhost\n",
        "localhost..",
        "l\u00f6calhost",
        "rebind.example:8089",
        "localhost.rebind.example",
        "127.0.0.1.rebind.example",
        "192-168-1-20.rebind.example",
        "notlocalhost",
        "2130706433",
        "0x7f.0.0.1",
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


def test_bonjour_name_is_read_again_after_a_while(monkeypatch):
    replies = iter(["Mac\n", "Mac-2\n"])
    clock = [100.0]
    monkeypatch.setattr(collab, "_bonjour", ("", 0.0))
    monkeypatch.setattr(collab.sys, "platform", "darwin")
    monkeypatch.setattr(collab.time, "monotonic", lambda: clock[0])
    monkeypatch.setattr(
        collab.subprocess,
        "run",
        lambda *_a, **_kw: argparse.Namespace(stdout=next(replies)),
    )
    assert collab._bonjour_name() == "mac"
    clock[0] += collab._BONJOUR_TTL - 1
    assert collab._bonjour_name() == "mac"
    clock[0] += 2
    assert collab._bonjour_name() == "mac-2"


@pytest.mark.parametrize("hosts", [[], ["localhost", EVIL], [EVIL, "localhost"]])
def test_missing_and_repeated_hosts_are_refused(live, hosts):
    status, _ = _send(live, "GET", "/api/status", hosts)
    assert status == 403


def test_the_refusal_says_what_to_do(live, capsys, monkeypatch):
    monkeypatch.setattr(server, "_reported_hosts", set())
    for _ in range(2):
        _, page = _send(live, "GET", "/studio/", [EVIL])
        _, reply = _send(live, "GET", "/api/status", [EVIL])
    assert page.decode() == server._UNKNOWN_HOST
    assert json.loads(reply) == {
        "ok": False,
        "error": server._UNKNOWN_HOST,
        "reason": "unknown_host",
    }
    assert len(server._UNKNOWN_HOST.split()) <= 15
    # Named once on the console, so the host learns which name to allow.
    captured = capsys.readouterr()
    assert (captured.out + captured.err).count(EVIL) == 1


def test_console_reports_are_capped(live, monkeypatch):
    seen: list[str] = []
    monkeypatch.setattr(server, "_reported_hosts", set())
    monkeypatch.setattr(utils, "warning_print", lambda text, **_kw: seen.append(text))
    for n in range(server._MAX_REPORTED_HOSTS + 5):
        _send(live, "GET", "/api/status", [f"n{n}.{EVIL}"])
    assert len(seen) == server._MAX_REPORTED_HOSTS


def test_the_boot_page_is_covered():
    state = {"app": None, "ready": False, "phase": "", "message": "", "error": None}
    seen: list[str] = []
    body = server._make_boot_dispatcher(state)(
        {"PATH_INFO": "/", "HTTP_HOST": EVIL}, lambda status, _h: seen.append(status)
    )
    assert seen == ["403 Forbidden"]
    assert b"".join(body).decode() == server._UNKNOWN_HOST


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


def test_a_known_host_still_refuses_another_origin(live):
    known = f"localhost:{live.port}"
    for origin in (f"http://{EVIL}:{live.port}", "http://localhost:3000", "null"):
        status, _ = _send(
            live,
            "PUT",
            "/api/settings",
            [known],
            {"settings": {}},
            {"Origin": origin},
        )
        assert status == 403, origin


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


def test_allowing_a_name_takes_effect_at_once(live, monkeypatch):
    monkeypatch.setattr(config, "COLLAB_ALLOWED_NAMES", [])
    known = [f"127.0.0.1:{live.port}"]
    save = {"settings": {"COLLAB_ALLOWED_NAMES": ["Studio.Example"]}}
    # A rebound page cannot allow itself.
    evil = {"Origin": "http://studio.example"}
    assert _send(live, "PUT", "/api/settings", ["studio.example"], save, evil)[0] == 403
    assert _send(live, "GET", "/api/status", ["studio.example"])[0] == 403
    assert _send(live, "PUT", "/api/settings", known, save)[0] == 200
    assert _send(live, "GET", "/api/status", ["studio.example"])[0] == 200
    assert _send(live, "GET", "/api/status", ["sub.studio.example"])[0] == 403
    # A TLS proxy passes its own name, with the page's https origin.
    proxied = {"Origin": "https://studio.example"}
    keep = {"settings": {}}
    assert (
        _send(live, "PUT", "/api/settings", ["studio.example"], keep, proxied)[0] == 200
    )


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
    monkeypatch.setattr(config, "CLI_PINNED", {})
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


def test_the_probe_reports_a_refused_name(live, monkeypatch):
    class Refusing:
        def open(self, url, timeout):
            status, body = _send(live, "GET", "/api/collab/info", [EVIL])
            raise urllib.error.HTTPError(
                url, status, "", http.client.HTTPMessage(), io.BytesIO(body)
            )

    monkeypatch.setattr(collab, "_PROBE_OPENER", Refusing())
    assert collab.probe_host(f"http://{EVIL}:8089") == (None, "unknown_host")
    assert "IP address" in server._JOIN_REFUSALS["unknown_host"]
