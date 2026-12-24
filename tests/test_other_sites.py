"""What another website may do to a running clipgen: never frame it, never call its API.

Requests go through the boot dispatcher, as they do on a live server, so the
boot page and refusals are covered as well as the app's own responses.
"""

import pytest
from werkzeug.test import Client

import _live_server
import config
import profiling
import server

KNOWN = {"Host": "127.0.0.1:8089"}


@pytest.fixture(scope="module")
def live(tmp_path_factory):
    root = tmp_path_factory.mktemp("other_sites")
    with _live_server.live_server(root) as live:
        (root / "out" / "clip.mp4").write_bytes(b"0123456789")
        (root / "out" / "viewer.html").write_text("<p>exported</p>")
        yield live


@pytest.fixture
def client(live):
    return Client(live.srv.app)


def _assert_unframeable(reply):
    assert reply.headers.getlist("Content-Security-Policy") == [
        "frame-ancestors 'none'"
    ]
    assert reply.headers.getlist("X-Frame-Options") == ["DENY"]


@pytest.mark.parametrize(
    "path, status",
    [
        ("/", 302),
        ("/studio/", 200),
        ("/screenspace/", 200),
        ("/transcripts/", 200),
        ("/workflows/", 200),
        ("/composer/", 200),
        ("/overview/", 200),
        ("/studio/utils.js", 200),
        ("/studio/icons/link.svg", 200),
        ("/studio/media/clip.mp4", 200),
        ("/studio/media/viewer.html", 200),
        ("/api/status", 200),
        ("/api/boot-status", 200),
        ("/screenspace/api/tasks/stream", 200),
        ("/no/such/page", 404),
        ("/agent/api/tools", 403),
        ("/collab/ws", 400),
    ],
)
def test_no_response_can_be_framed(client, path, status):
    reply = client.get(path, headers=KNOWN)
    assert reply.status_code == status
    _assert_unframeable(reply)
    reply.close()


def test_partial_unchanged_and_refused_replies_carry_the_rule(client):
    part = client.get("/studio/media/clip.mp4", headers={**KNOWN, "Range": "bytes=2-5"})
    assert part.status_code == 206
    _assert_unframeable(part)
    etag = client.get("/studio/utils.js", headers=KNOWN).headers["ETag"]
    same = client.get("/studio/utils.js", headers={**KNOWN, "If-None-Match": etag})
    assert same.status_code == 304
    _assert_unframeable(same)
    write = client.put(
        "/api/settings", json={}, headers={**KNOWN, "Origin": "http://evil.example"}
    )
    assert write.status_code == 403
    _assert_unframeable(write)


def test_a_crash_carries_the_rule(client, live, monkeypatch):
    def crash():
        raise RuntimeError("boom")

    monkeypatch.setitem(live.boot["app"].view_functions, "status", crash)
    reply = client.get("/api/status", headers=KNOWN)
    assert reply.status_code == 500
    _assert_unframeable(reply)


@pytest.mark.parametrize("path, status", [("/studio/", 200), ("/api/status", 503)])
def test_the_boot_page_cannot_be_framed(path, status):
    state = {"app": None, "ready": False, "phase": "", "message": "", "error": None}
    reply = Client(server._make_boot_dispatcher(state)).get(path, headers=KNOWN)
    assert reply.status_code == status
    _assert_unframeable(reply)


def test_an_unknown_name_refusal_cannot_be_framed(client):
    reply = client.get("/studio/", headers={"Host": "rebind.example"})
    assert reply.status_code == 403
    _assert_unframeable(reply)


# ---- Reads another site triggers ----

IMAGE = {"Sec-Fetch-Mode": "no-cors", "Sec-Fetch-Dest": "image"}
FRAME = {"Sec-Fetch-Mode": "navigate", "Sec-Fetch-Dest": "iframe"}
LINK = {"Sec-Fetch-Mode": "navigate", "Sec-Fetch-Dest": "document"}
PREFETCH = {**LINK, "Sec-Purpose": "prefetch"}


def _get(client, path, site=None, how=None):
    sent = {**KNOWN, **(how or {}), **({"Sec-Fetch-Site": site} if site else {})}
    reply = client.get(path, headers=sent)
    reply.close()
    return reply


@pytest.mark.parametrize("site", ["cross-site", "same-site"])
@pytest.mark.parametrize("how", [IMAGE, FRAME, PREFETCH])
@pytest.mark.parametrize(
    "path",
    [
        "/api/status",
        "/studio/api/thumbnail/P01/1",
        "/screenspace/api/tasks/stream",
        "/transcripts/api/marks",
    ],
)
def test_another_site_cannot_start_api_reads(client, path, how, site):
    reply = _get(client, path, site, how)
    assert reply.status_code == 403
    assert reply.get_json()["reason"] == "cross_site"


@pytest.mark.parametrize("path", ["/api/status", "/transcripts/api/marks"])
def test_our_pages_typed_urls_and_other_clients_can_read(client, path):
    assert _get(client, path, "same-origin", IMAGE).status_code == 200
    assert _get(client, path, "none", LINK).status_code == 200
    # curl, --agent and --mcp send no such header.
    assert _get(client, path).status_code == 200


@pytest.mark.parametrize(
    "path", ["/", "/transcripts/", "/studio/media/clip.mp4", "/transcripts/api/marks"]
)
def test_links_from_another_site_open(client, path):
    assert _get(client, path, "cross-site", LINK).status_code in (200, 302)


def test_a_link_cannot_reset_the_profile(client, monkeypatch):
    monkeypatch.setattr(config, "PROFILING", True)
    profiling.add("scan.callback", 1.5, 10)
    assert _get(client, "/api/profile?reset=1", "cross-site", LINK).status_code == 403
    assert "scan.callback" in profiling.snapshot()
    assert _get(client, "/api/profile", "cross-site", LINK).status_code == 200
    assert _get(client, "/api/profile?reset=1").status_code == 200
    assert "scan.callback" not in profiling.snapshot()
