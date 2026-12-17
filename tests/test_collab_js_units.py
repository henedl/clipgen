"""Behaviour of ``collab.js`` under node, with a stubbed browser.

Timers are captured and run by ``flush()``, so coalescing and busy-parking are
tested without waiting.
"""

import json

import pytest
from _frontend_source import NODE, node_eval, read

pytestmark = pytest.mark.skipif(NODE is None, reason="node not installed")

_PRELUDE = """
var timers = [];
var sockets = [];
var store = { "clipgen-collab": JSON.stringify({ id: "00000000000000aa", name: "Anna", hue: 200 }) };
var storage = {
  getItem: function (k) { return Object.prototype.hasOwnProperty.call(store, k) ? store[k] : null; },
  setItem: function (k, v) { store[k] = String(v); },
};
var window = {
  location: { pathname: "/transcripts/", protocol: "http:", host: "host:1" },
  localStorage: storage,
  sessionStorage: storage,
  crypto: { getRandomValues: function (a) { for (var i = 0; i < a.length; i++) a[i] = i + 1; return a; } },
  setTimeout: function (fn, ms) { timers.push({ fn: fn, ms: ms }); return timers.length; },
  clearTimeout: function (id) { if (timers[id - 1]) timers[id - 1].fn = null; },
  addEventListener: function () {},
};
var document = {
  documentElement: { hasAttribute: function (n) { return n === "data-collab"; } },
  hidden: false, cookie: "", readyState: "complete", activeElement: null, body: {},
  addEventListener: function () {},
  querySelector: function () { return null; },
};
function WebSocket(url) { this.url = url; this.readyState = 1; this.sent = []; sockets.push(this); }
WebSocket.prototype.send = function (d) { this.sent.push(JSON.parse(d)); };
WebSocket.prototype.close = function () { this.readyState = 3; if (this.onclose) this.onclose(); };
var toasts = [];
function showToast(message) { toasts.push(message); }
var CLIPGEN_CONFIG = { collabNameMaxLen: 32 };
function flush() {
  var due = timers; timers = [];
  due.forEach(function (t) { if (t.fn) t.fn(); });
}
"""

_SETUP = """
var CC = window.ClipgenCollab;
var ws = sockets[0];
ws.onopen();
flush();
function frame(f) { ws.onmessage({ data: JSON.stringify(f) }); }
function state(versions, users, study) {
  frame({ type: "state", boot: "b1", you: { id: "00000000000000aa", is_host: true },
          users: users || [], versions: versions, study_seq: study || 0 });
}
function out(v) { console.log(JSON.stringify(v)); }
"""


def _run(probe: str) -> list:
    lines = node_eval(read("collab.js"), _SETUP + probe, prelude=_PRELUDE)
    return [json.loads(line) for line in lines]


def test_identity_reaches_the_cookie_and_the_socket_url():
    cookie, url, first = _run("out(document.cookie); out(ws.url); out(ws.sent[0]);")
    assert cookie.startswith("clipgen_user=00000000000000aa.200.Anna;")
    assert url.startswith("ws://host:1/collab/ws?tab=")
    # The first message tells the server which page this tab shows.
    assert first["ctx"] == {"page": "transcripts", "pid": ""}


def test_own_echo_is_dropped_and_changes_coalesce():
    result = _run(
        """
        var calls = [];
        CC.onTopic(["marks", "transcripts"], function (c) { calls.push(Object.keys(c).sort().join(",")); });
        state({});
        frame({ type: "topic", topic: "marks", n: 2, origin_tab: CC.tabId });
        flush();
        out(calls.slice());
        frame({ type: "topic", topic: "marks", n: 3, origin_tab: "other1" });
        frame({ type: "topic", topic: "transcripts", n: 1, origin_tab: "" });
        frame({ type: "topic", topic: "composer", n: 1, origin_tab: "other1" });
        flush();
        out(calls.slice());
        """
    )
    assert result == [[], ["marks,transcripts"]]


def test_a_busy_page_parks_the_refresh_until_it_settles():
    result = _run(
        """
        var calls = 0, busy = true;
        CC.onTopic(["marks"], function () { calls++; }, { busy: function () { return busy; } });
        state({});
        frame({ type: "topic", topic: "marks", n: 1, origin_tab: "other1" });
        flush(); flush();
        out(calls);
        busy = false;
        CC.settle();
        out(calls);
        flush();
        out(calls);
        """
    )
    assert result == [0, 1, 1]


def test_a_reconnect_replays_topics_that_moved_while_away():
    result = _run(
        """
        var calls = [];
        CC.onTopic(["marks", "sheet"], function (c) { calls.push(Object.keys(c).sort().join(",")); });
        state({ marks: 1, sheet: 4 });
        flush();
        out(calls.slice());
        state({ marks: 5, sheet: 4 });
        flush();
        out(calls.slice());
        """
    )
    # The page may have loaded before those first versions moved.
    assert result == [["marks,sheet"], ["marks,sheet", "marks"]]


def test_a_reconnect_into_another_study_reloads():
    result = _run(
        """
        var reloads = 0;
        window.location.reload = function () { reloads++; };
        state({}, [], 1);
        state({}, [], 1);
        out(reloads);
        state({}, [], 2);
        out(reloads);
        """
    )
    assert result == [0, 1]


def test_peer_fields_wait_for_someone_in_the_same_room():
    result = _run(
        """
        var ben = function (page, pid, away) {
          return [{ id: "00000000000000bb", name: "Ben", hue: 40,
                    tabs: [{ tab: "t2", ctx: { page: page, pid: pid }, away: !!away }] }];
        };
        CC.setContext({ pid: "P01" });
        flush();
        var before = ws.sent.length;
        state({}, []);
        CC.sendPeer({ cur: { a: "seg:1" } });
        flush();
        out(ws.sent.length - before);
        state({}, ben("screenspace", "P01"));
        CC.sendPeer({ cur: { a: "seg:1" } });
        flush();
        out(ws.sent.length - before);
        state({}, ben("transcripts", "P01", true));
        out(CC.hasRoomPeer());
        state({}, ben("transcripts", "P01"));
        CC.sendPeer({ cur: { a: "seg:2" } });
        flush();
        out(ws.sent[ws.sent.length - 1]);
        out(CC.others().map(function (u) { return u.name; }));
        """
    )
    assert result == [0, 0, False, {"cur": {"a": "seg:2"}}, ["Ben"]]


def test_presence_changes_are_sent_once():
    result = _run(
        """
        var before = ws.sent.length;
        CC.setFocus("seg", "P01:4");
        CC.setFocus("seg", "P01:4");
        flush();
        CC.setFocus("seg", "P01:4");
        flush();
        out(ws.sent.slice(before));
        CC.setEditing("seg", "P01:4");
        CC.setEditing(null);
        flush();
        out(ws.sent[ws.sent.length - 1]);
        """
    )
    assert result == [[{"focus": {"k": "seg", "id": "P01:4"}}], {"editing": None}]


def test_a_restarted_server_reloads_the_page():
    (reloaded,) = _run(
        """
        var reloads = 0;
        window.location.reload = function () { reloads++; };
        state({});
        frame({ type: "state", boot: "b2", you: {}, users: [], versions: {} });
        out(reloads);
        """
    )
    assert reloaded == 1


def test_another_persons_study_switch_reloads_this_page():
    result = _run(
        """
        var reloads = 0;
        window.location.reload = function () { reloads++; };
        state({});
        frame({ type: "study", study_seq: 4, by: "Ben", origin_tab: CC.tabId });
        flush();
        out(reloads);
        frame({ type: "study", study_seq: 5, by: "Ben", origin_tab: "other1" });
        flush();
        out(reloads);
        out(toasts);
        out(CC.studySeq());
        """
    )
    # This tab's own switch reloads through the Start overlay instead.
    assert result == [0, 1, ["Ben opened another study. Reloading."], 5]
