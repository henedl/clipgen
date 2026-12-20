"""Joining another host from the Start overlay: address parsing and the probe."""

import json
import socket
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import pytest

import collab
import config


@pytest.mark.parametrize(
    "typed, url",
    [
        ("192.168.1.20", f"http://192.168.1.20:{config.SERVER_PORT}"),
        ("192.168.1.20:9000", "http://192.168.1.20:9000"),
        (" studio-mac.local:8089/ ", "http://studio-mac.local:8089"),
        ("http://10.0.0.7:8089/studio/", "http://10.0.0.7:8089"),
        ("https://lab.example:8443", "https://lab.example:8443"),
        ("[fe80::1]:8089", "http://[fe80::1]:8089"),
    ],
)
def test_host_url_forms(typed, url):
    assert collab.host_url(typed) == url


@pytest.mark.parametrize("typed", ["", "   ", "ftp://host", "host:notaport", "http://"])
def test_host_url_refuses_junk(typed):
    assert collab.host_url(typed) is None


# One canned reply per path; the probe only asks /api/collab/info.
_REPLIES: dict[str, tuple[int, str, str]] = {}


class _Host(BaseHTTPRequestHandler):
    def do_GET(self):
        status, kind, body = _REPLIES["reply"]
        data = body.encode()
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, format, *args):
        pass


@pytest.fixture(scope="module")
def fake_host():
    httpd = ThreadingHTTPServer(("127.0.0.1", 0), _Host)
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    yield f"http://127.0.0.1:{httpd.server_address[1]}"
    httpd.shutdown()
    httpd.server_close()


def _reply(status, body, kind="application/json"):
    _REPLIES["reply"] = (
        status,
        kind,
        body if isinstance(body, str) else json.dumps(body),
    )


def test_probe_accepts_a_sharing_host(fake_host):
    _reply(
        200, {"ok": True, "active": True, "is_host": False, "name": "lab", "boot": "1"}
    )
    info, reason = collab.probe_host(fake_host)
    assert reason == ""
    assert info and info["name"] == "lab"


def test_probe_reads_sharing_off(fake_host):
    _reply(403, {"ok": False, "error": "Sharing is off.", "reason": "collab_off"})
    assert collab.probe_host(fake_host) == (None, "collab_off")
    # Reached as its own browser, a host answers 200 with the switch off.
    _reply(200, {"ok": True, "active": False, "boot": "1"})
    assert collab.probe_host(fake_host) == (None, "collab_off")


@pytest.mark.parametrize(
    "status, body, kind",
    [
        (200, "<html>router login</html>", "text/html"),
        (404, "not found", "text/plain"),
        (200, {"ok": True}, "application/json"),
        (200, {"ok": True, "active": True}, "application/json"),
        (200, ["not", "an", "object"], "application/json"),
    ],
)
def test_probe_refuses_other_servers(fake_host, status, body, kind):
    _reply(status, body, kind)
    assert collab.probe_host(fake_host) == (None, "not_clipgen")


def test_probe_reports_an_unreachable_host():
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        port = sock.getsockname()[1]
    # Bound then closed: nothing listens there now.
    assert collab.probe_host(f"http://127.0.0.1:{port}") == (None, "unreachable")


def test_probe_knows_its_own_server(fake_host):
    _reply(200, {"ok": True, "active": True, "boot": collab.BOOT})
    assert collab.probe_host(fake_host) == (None, "self")


def _raw_server(handler):
    """A TCP server that runs *handler(conn)* once, for non-HTTP replies."""
    sock = socket.socket()
    sock.bind(("127.0.0.1", 0))
    sock.listen(1)

    def serve():
        conn, _ = sock.accept()
        with conn:
            handler(conn)
        sock.close()

    threading.Thread(target=serve, daemon=True).start()
    return f"http://127.0.0.1:{sock.getsockname()[1]}"


def test_probe_survives_a_non_http_port():
    def reply(conn):
        conn.recv(1024)
        conn.sendall(b"SSH-2.0-OpenSSH_9.6\r\n")

    assert collab.probe_host(_raw_server(reply)) == (None, "unreachable")


def test_probe_gives_up_on_a_slow_host(monkeypatch):
    monkeypatch.setattr(collab, "_PROBE_TIMEOUT", 0.5)
    done = threading.Event()

    def drip(conn):
        conn.recv(1024)
        conn.sendall(b"HTTP/1.0 200 OK\r\n")
        while not done.wait(0.2):
            conn.sendall(b"X-Slow: 1\r\n")

    started = time.monotonic()
    assert collab.probe_host(_raw_server(drip)) == (None, "unreachable")
    done.set()
    assert time.monotonic() - started < 2


def test_probe_follows_no_redirect(fake_host):
    _reply(200, {"ok": True, "active": True, "boot": "1"})

    def redirect(conn):
        conn.recv(1024)
        where = f"{fake_host}/api/collab/info".encode()
        conn.sendall(b"HTTP/1.0 302 Found\r\nLocation: " + where + b"\r\n\r\n")

    assert collab.probe_host(_raw_server(redirect)) == (None, "not_clipgen")


def test_probe_refuses_an_address_with_a_space():
    url = collab.host_url("a b")
    assert url is None or collab.probe_host(url) == (None, "unreachable")
