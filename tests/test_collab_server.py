"""The live channel: a real server, real WebSocket clients.

Flask's test client cannot upgrade a connection, so these tests bind a socket
through the boot dispatcher, the same path a launch takes.
"""

import json
import urllib.error
import urllib.request

import pytest

import _ws_client

import collab
import config
import manifest
import server
import utils

ANNA = "00000000000000aa.200.Anna"
BEN = "00000000000000bb.40.Ben%20K"


@pytest.fixture
def live(monkeypatch, tmp_path):
    for name in ("in", "out"):
        (tmp_path / name).mkdir()
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path / "in"), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path / "out"), raising=False)
    # Forced, not the setting: the build reloads settings from disk.
    monkeypatch.setattr(config, "COLLAB_FORCED", True)
    monkeypatch.setattr(config, "COLLAB_LEAVE_GRACE_SECONDS", 0.2)
    monkeypatch.setattr(utils, "preload_vision_libs_quietly", lambda **_kw: None)
    monkeypatch.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
    live = server.serve_combined_app(port=0, block_until_ready=True)
    # The build itself bumps topics; start each test from a clean slate.
    collab.stop()
    yield live
    collab.stop()
    server.stop_combined_app(live)


def _connect(live, cookie, tab, **headers):
    return _ws_client.connect(
        f"ws://127.0.0.1:{live.port}/collab/ws?tab={tab}",
        headers={"Cookie": f"{collab.COOKIE}={cookie}", **headers},
    )


def _next(ws, kind, timeout=5.0):
    """The next frame of *kind*, skipping others."""
    while True:
        raw = ws.receive(timeout=timeout)
        assert raw is not None, f"no {kind} frame arrived"
        frame = json.loads(raw)
        if frame["type"] == kind:
            return frame


def _names(frame):
    return sorted(user["name"] for user in frame["users"])


def test_socket_upgrades_through_the_boot_dispatcher(live):
    ws = _connect(live, ANNA, "tabanna1")
    try:
        state = _next(ws, "state")
        assert state["boot"] == collab.BOOT
        assert state["you"] == {"id": "00000000000000aa", "is_host": True}
        assert _names(state) == ["Anna"]
        assert state["versions"] == {}
    finally:
        ws.close()


def test_two_people_see_each_other_come_and_go(live):
    anna = _connect(live, ANNA, "tabanna1")
    _next(anna, "state")
    ben = _connect(live, BEN, "tabben01")
    try:
        assert _names(_next(ben, "state")) == ["Anna", "Ben K"]
        assert _names(_next(anna, "users")) == ["Anna", "Ben K"]
    finally:
        ben.close()
    # The avatar lingers for the grace, then goes.
    while _names(_next(anna, "users")) != ["Anna"]:
        pass
    anna.close()


def test_presence_reaches_everyone_and_peer_frames_stay_in_the_room(live):
    anna = _connect(live, ANNA, "tabanna1")
    ben = _connect(live, BEN, "tabben01")
    try:
        _next(anna, "state")
        _next(ben, "state")
        anna.send(json.dumps({"ctx": {"page": "transcripts", "pid": "P01"}}))
        ben.send(json.dumps({"ctx": {"page": "screenspace", "pid": "P01"}}))

        def tabs_settled(frame):
            pages = {
                t["ctx"]["page"] for u in frame["users"] for t in u["tabs"] if t["ctx"]
            }
            return pages == {"transcripts", "screenspace"}

        while not tabs_settled(_next(anna, "users")):
            pass

        # Different pages: a cursor stays home. The away flag after it is the marker.
        anna.send(json.dumps({"cur": {"a": "seg:P01:1", "x": 0.5, "y": 0.5}}))
        anna.send(json.dumps({"away": True}))

        def anna_away(frame):
            return any(t.get("away") for u in frame["users"] for t in u["tabs"])

        while not anna_away(_next(ben, "users")):
            pass
        ben.send(json.dumps({"ctx": {"page": "transcripts", "pid": "P01"}}))
        while not all(
            t["ctx"] and t["ctx"]["page"] == "transcripts"
            for u in _next(anna, "users")["users"]
            for t in u["tabs"]
        ):
            pass
        anna.send(json.dumps({"cur": {"a": "seg:P01:2", "x": 0.1, "y": 0.2}}))
        peer = _next(ben, "peer")
        assert peer["id"] == "00000000000000aa"
        assert peer["tab"] == "tabanna1"
        assert peer["cur"]["a"] == "seg:P01:2"
    finally:
        anna.close()
        ben.close()


def test_a_bump_reaches_every_tab(live):
    anna = _connect(live, ANNA, "tabanna1")
    try:
        _next(anna, "state")
        assert collab.bump("marks") == 1
        topic = _next(anna, "topic")
        assert topic == {"type": "topic", "topic": "marks", "n": 1, "origin_tab": ""}
    finally:
        anna.close()


def test_a_request_names_its_tab_on_the_bump(live, monkeypatch):
    seen = []
    monkeypatch.setattr(collab, "bump", lambda topic: seen.append(collab.actor_tab()))
    request = urllib.request.Request(
        f"http://127.0.0.1:{live.port}/api/collab/info",
        headers={"X-Clipgen-Tab": "tabanna1", "Cookie": f"{collab.COOKIE}={ANNA}"},
    )
    original = server.api_collab_info

    def spy():
        collab.bump("probe")
        assert (collab.actor() or {}).get("name") == "Anna"
        return original()

    monkeypatch.setitem(live.boot["app"].view_functions, "api_collab_info", spy)
    with urllib.request.urlopen(request, timeout=5) as reply:
        assert reply.status == 200
    assert seen == ["tabanna1"]


@pytest.mark.parametrize(
    ("cookie", "tab", "headers", "status"),
    [
        ("", "tabanna1", {}, 400),
        (ANNA, "x", {}, 400),
        (ANNA, "tabanna1", {"Origin": "http://evil.example"}, 403),
    ],
)
def test_bad_handshakes_are_refused(live, cookie, tab, headers, status):
    with pytest.raises(_ws_client.Refused) as caught:
        _connect(live, cookie, tab, **headers)
    assert caught.value.status_code == status


def test_a_rebound_name_opens_no_socket(live):
    evil = f"rebind.example:{live.port}"
    with pytest.raises(_ws_client.Refused) as refused:
        _ws_client.connect(
            f"ws://127.0.0.1:{live.port}/collab/ws?tab=tabanna1",
            headers={"Cookie": f"{collab.COOKIE}={ANNA}", "Origin": f"http://{evil}"},
            host=evil,
        )
    assert refused.value.status_code == 403


def test_channel_is_absent_while_off(live, monkeypatch):
    monkeypatch.setattr(config, "COLLAB_FORCED", False)
    with pytest.raises(_ws_client.Refused) as caught:
        _connect(live, ANNA, "tabanna1")
    assert caught.value.status_code == 404


def test_plain_requests_cannot_reach_the_socket_route(live):
    request = urllib.request.Request(f"http://127.0.0.1:{live.port}/collab/ws?tab=t")
    with pytest.raises(urllib.error.HTTPError) as caught:
        urllib.request.urlopen(request, timeout=5)
    assert caught.value.code == 400


def test_a_batch_merges_one_senders_peer_frames():
    import collab_server

    def peer(tab, **fields):
        return {"type": "peer", "id": "u1", "tab": tab, **fields}

    pause = peer("t1", play={"t": 4.0, "playing": False}, now=1)
    batch = [
        pause,
        {"type": "topic", "topic": "marks", "n": 1},
        peer("t1", cur={"k": "seg", "x": 0.1}, now=2),
        peer("t2", cur={"k": "seg", "x": 0.9}, now=3),
        peer("t1", cur={"k": "seg", "x": 0.2}, now=4),
    ]
    out = collab_server._coalesce(batch)
    assert [m["type"] for m in out] == ["topic", "peer", "peer"]
    merged = out[2]
    # The pause survives the cursor moves queued behind it; the newest cursor wins.
    assert merged["play"] == {"t": 4.0, "playing": False}
    assert merged["cur"] == {"k": "seg", "x": 0.2}
    assert merged["now"] == 4
    assert out[1]["tab"] == "t2"
    # The queued dicts are shared with other writers and must stay untouched.
    assert "cur" not in pause
    assert merged is not batch[4]
