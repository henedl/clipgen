"""Executed regression tests for pure utils.js helpers (node, no browser).

Slices are anchored on literal source text; a moved helper fails loudly here
rather than silently losing coverage.
"""

import json

import pytest

from _frontend_source import NODE, node_eval, node_eval_async, read, slice_between

pytestmark = pytest.mark.skipif(NODE is None, reason="node not installed")

_UTILS = read("utils.js")
_TIME = slice_between(_UTILS, "var pad2 = ", "// ---- Elapsed-time")
_MARKDOWN = slice_between(
    _UTILS, "var clipgenRenderInlineMarkdown = ", "var hexToRgba = "
)
_PENDING = slice_between(_UTILS, "var isPending = ", "var _apiJson = ")
_HIGHLIGHT = slice_between(
    _UTILS, "var clipgenHighlightMatches = ", "// Escapes, then converts"
)
_ESCAPE_STUB = 'var escapeHtml = function (s) { return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); };'
_CLAMP = slice_between(_UTILS, "var clamp = ", "\n\n")
_NDJSON = slice_between(
    _UTILS, "// ---- NDJSON streaming reader ----", "// ---- File downloads ----"
)


def _probe(expr: str, prelude: str = "", snippet: str = _TIME) -> list:
    return json.loads(
        node_eval(snippet, f"console.log(JSON.stringify({expr}));", prelude)[0]
    )


def test_format_duration_pads_and_promotes_hours():
    out = _probe(
        "[formatDuration(0), formatDuration(65), formatDuration(3600), formatDuration(3661.6), formatDuration(null), formatDuration(NaN)]"
    )
    assert out == ["0:00", "1:05", "1:00:00", "1:01:02", "--:--", "--:--"]


def test_format_time_decimals_round_not_floor():
    out = _probe(
        "[formatTime(69.96, {decimals: 1}), formatTime(59.97, {decimals: 1}), formatTime(3599.9), formatTime(65.4)]"
    )
    assert out == ["1:10.0", "1:00.0", "59:59", "1:05"]


def test_highlight_matches_raw_text_not_entities():
    out = _probe(
        '[clipgenHighlightMatches("A&B", "&", "hl"), clipgenHighlightMatches("A&B", "amp", "hl"), clipgenHighlightMatches("<x>", "", "hl")]',
        prelude=_ESCAPE_STUB,
        snippet=_HIGHLIGHT,
    )
    assert out == ['A<span class="hl">&amp;</span>B', "A&amp;B", "&lt;x&gt;"]


def test_inline_markdown_escapes_before_marking_up():
    out = _probe(
        '[clipgenRenderInlineMarkdown("<b>x</b> `a<b` **bold** *em* snake_case"), clipgenRenderInlineMarkdown(null)]',
        prelude=_ESCAPE_STUB,
        snippet=_MARKDOWN,
    )
    assert (
        out[0]
        == "&lt;b&gt;x&lt;/b&gt; <code>a&lt;b</code> <strong>bold</strong> <em>em</em> snake_case"
    )
    assert out[1] == ""


def test_is_pending_reads_the_generating_flag_only():
    out = _probe(
        "[isPending({ok: false, generating: true}), isPending({ok: true, generating: true}), isPending({ok: false}), isPending(null)]",
        snippet=_PENDING,
    )
    assert out == [True, True, False, False]


def test_clamp_bounds_both_ends():
    out = _probe("[clamp(5, 0, 3), clamp(-1, 0, 3), clamp(2, 0, 3)]", snippet=_CLAMP)
    assert out == [3, 0, 2]


# ---- Composer undo/redo history (composer.js) ----

_COMPOSER = read("composer.js")
_HISTORY = slice_between(
    _COMPOSER, "  var _undoStack = [];", "  // ---- User-facing cut actions"
)

# A fake server: create allocates a fresh id, edits on unknown ids reject.
_HISTORY_STUBS = """
var qs = function () { return {}; };
var server = { cuts: {}, anns: {}, next: 0 };
var fresh = function (prefix) { server.next += 1; return prefix + server.next; };
var known = function (store, id) {
  return id in store ? Promise.resolve() : Promise.reject(new Error("No " + id));
};
var applyCreate = function (cut) {
  var c = { id: fresh("cut_"), start: cut.start, end: cut.end };
  server.cuts[c.id] = c; return Promise.resolve(c);
};
var applyDelete = function (id) {
  return known(server.cuts, id).then(function () { delete server.cuts[id]; });
};
var applyTimes = function (id, t) {
  return known(server.cuts, id).then(function () { server.cuts[id].end = t.end; });
};
var applyAnnCreate = function (ann) {
  var a = { id: fresh("ann_"), text: ann.text };
  server.anns[a.id] = a; return Promise.resolve(a);
};
var applyAnnDelete = function (id) {
  return known(server.anns, id).then(function () { delete server.anns[id]; });
};
var applyAnnPatch = function (id, p) {
  return known(server.anns, id).then(function () { server.anns[id].text = p.text; });
};
var applyTrim = function () { return Promise.resolve(); };
var failures = [];
var opFailed = function (e) { failures.push(String(e && e.message)); };
var settle = function () { return new Promise(function (r) { setTimeout(r, 0); }); };
var steps = function (fns) {
  return fns.reduce(function (p, fn) { return p.then(fn).then(settle); }, Promise.resolve());
};
"""


def _run_history(script: str) -> dict:
    """Drive the sliced history code with *script* and dump the outcome."""
    probe = (
        "steps(["
        + script
        + "]).then(function () { console.log(JSON.stringify({"
        + "failures: failures, undo: _undoStack.length, redo: _redoStack.length,"
        + " cuts: Object.keys(server.cuts), anns: Object.keys(server.anns),"
        + " server: server })); });"
    )
    return json.loads(node_eval(_HISTORY, probe, _HISTORY_STUBS)[0])


def test_composer_history_survives_cut_delete_and_restore():
    """create → edit → delete, undo ×3 then redo ×3 must never hit a stale id."""
    out = _run_history(
        """
        function () { return applyCreate({start: 1, end: 2}).then(function (c) {
          recordOp({type: "create", cut: c});
          recordOp({type: "edit", id: c.id, before: {start: 1, end: 2}, after: {start: 1, end: 5}});
          return applyTimes(c.id, {end: 5});
        }); },
        function () { return applyDelete("cut_1").then(function () {
          recordOp({type: "delete", cut: {id: "cut_1", start: 1, end: 5}});
        }); },
        function () { undo(); }, function () { undo(); }, function () { undo(); },
        function () { redo(); }, function () { redo(); }, function () { redo(); }
        """
    )
    assert out["failures"] == []
    assert (out["undo"], out["redo"]) == (3, 0)
    assert out["cuts"] == []  # redo of the delete removed the restored cut


def test_composer_history_remaps_grouped_annotation_edits():
    """A group holding an ann-edit on a restored annotation follows the new id."""
    out = _run_history(
        """
        function () { return applyAnnCreate({text: "a"}).then(function (a) {
          recordOp({type: "ann-create", annotation: a});
          recordOp({type: "ann-group", ops: [
            {type: "ann-edit", id: a.id, field: "text", before: "a", after: "b"}
          ]});
          return applyAnnPatch(a.id, {text: "b"});
        }); },
        function () { return applyAnnDelete("ann_1").then(function () {
          recordOp({type: "ann-delete", annotation: {id: "ann_1", text: "b"}});
        }); },
        function () { undo(); }, function () { undo(); },
        function () { redo(); }
        """
    )
    assert out["failures"] == []
    assert (out["undo"], out["redo"]) == (2, 1)
    assert next(iter(out["server"]["anns"].values()))["text"] == "b"


# ---- Transcript inline-edit word diff (transcripts.js) ----

_TRANSCRIPTS = read("transcripts.js")
_EXTRACT = slice_between(
    _TRANSCRIPTS, "  function extractCorrections(", "  function saveCorrections("
)


def _diff(old: str, new: str) -> list:
    return _probe(
        "extractCorrections(" + json.dumps(old) + ", " + json.dumps(new) + ")",
        snippet=_EXTRACT,
    )


def test_extract_corrections_keeps_insertions_and_deletions():
    """Pure insert / delete groups surface with one empty side, never vanish."""
    assert _diff("I like it", "I really like it") == [{"from": "", "to": "really"}]
    assert _diff("I really like it", "I like it") == [{"from": "really", "to": ""}]
    assert _diff("I like it", "I love it") == [{"from": "like", "to": "love"}]
    assert _diff("I like it today", "I really love it") == [
        {"from": "like", "to": "really love"},
        {"from": "today", "to": ""},
    ]
    assert _diff("same text", "same  text") == []


# ---- Sheet cross-reference load (transcripts.js) ----

_XREF_LOAD = slice_between(
    _TRANSCRIPTS, "  function loadCrossRefData() {", "  function parseSheetTimestamps("
)

# A fake server: the sheet answers "unchanged" to a version cursor.
_XREF_STUBS = """
var state = { ssEventsVersion: null, sheetVersion: null, sheetRows: [],
              sheetBaselines: {}, sheetLoaded: false };
var _sheetXrefIdle = false, baselineDown = true, urls = [];
var _markXrefSource = function () {};
var _buildEventsIndex = function () {};
var _buildSheetIndex = function () {};
var _sheetParseConfigKey = function () { return ""; };
var clipgenApplyConfig = function () {};
var apiGet = function (url) {
  if (url.indexOf("screenspace") >= 0) return Promise.resolve({ ok: false });
  urls.push(url);
  if (url.indexOf("sheet/baseline") >= 0) {
    return baselineDown
      ? Promise.reject(new Error("server restarting"))
      : Promise.resolve({ ok: true, baselines: { P01: 33120 } });
  }
  if (url.indexOf("sheet_version=") >= 0) {
    return Promise.resolve({ ok: true, sheet_version: 7, sheet_unchanged: true });
  }
  return Promise.resolve({ ok: true, sheet_version: 7, rows: [{ cells: {} }] });
};
var settled = function () {
  return new Promise(function (resolve) { setTimeout(resolve, 0); });
};
"""


def test_sheet_xref_retries_a_failed_baseline_fetch():
    """A dropped baseline request must not leave clock columns read as relative.

    The sheet poll sends its version cursor and gets ``sheet_unchanged`` back,
    which skips the baseline fetch; a failure therefore has to drop the cursor.
    """
    out = node_eval_async(
        _XREF_LOAD,
        """(function () {
          loadCrossRefData();
          return settled().then(function () {
            var failed = { baselines: state.sheetBaselines, loaded: state.sheetLoaded };
            baselineDown = false;
            loadCrossRefData();
            return settled().then(function () {
              return { failed: failed, urls: urls, baselines: state.sheetBaselines,
                       version: state.sheetVersion };
            });
          });
        })()""",
        prelude=_XREF_STUBS,
    )
    # The page still loads the sheet while the baseline is unavailable.
    assert out["failed"] == {"baselines": {}, "loaded": True}
    assert out["urls"] == [
        "../studio/api/sheet",
        "../studio/api/sheet/baseline",
        "../studio/api/sheet",
        "../studio/api/sheet/baseline",
    ]
    assert out["baselines"] == {"P01": 33120}
    assert out["version"] == 7


_TASK_PICK = slice_between(
    _TRANSCRIPTS,
    "  function _taskForSelectedParticipant(",
    "  // Diarization rides the same task list",
)
_TASK_PICK_STUBS = r"""
var state = { selectedParticipant: "P01", tasks: [] };
function _isSpeakerTask(t) { return t.kind === "speakers"; }
function _isRedactTask(t) { return t.kind === "redact"; }
function pick(tasks) { state.tasks = tasks; var t = _taskForSelectedParticipant(); return t && t.id; }
"""


def test_status_task_pick_prefers_active_then_newest():
    """A retry that completed must replace the older failure in the indicator."""
    out = _probe(
        "["
        'pick([{id: "a", participant: "P01", status: "failed", created_at: 1},'
        ' {id: "b", participant: "P01", status: "completed", created_at: 2}]),'
        'pick([{id: "a", participant: "P01", status: "completed", created_at: 1},'
        ' {id: "b", participant: "P01", status: "failed", created_at: 2}]),'
        'pick([{id: "a", participant: "P01", status: "queued", created_at: 3},'
        ' {id: "b", participant: "P01", status: "running", created_at: 1},'
        ' {id: "c", participant: "P01", status: "failed", created_at: 4}]),'
        'pick([{id: "a", participant: "P01", status: "completed", created_at: 1},'
        ' {id: "b", participant: "P01", status: "running", created_at: 2, kind: "redact"}])'
        "]",
        prelude=_TASK_PICK_STUBS,
        snippet=_TASK_PICK,
    )
    assert out == ["b", "b", "b", "a"]


_EDIT_TEXT = slice_between(
    _TRANSCRIPTS, "  function _removeBadges(", "  function startSegmentEditing("
)

# A .segment-text node that starts with the severity word and mark label badges.
_FAKE_TEXT_EL = r"""
function fakeTextEl(badges, wordText) {
  var parts = badges.concat(wordText);
  return { cloneNode: function () {
    var kids = parts.slice();
    return {
      querySelectorAll: function () {
        return badges.map(function () { return { remove: function () { kids.shift(); } }; });
      },
      get textContent() { return kids.join(""); },
    };
  } };
}
"""


def test_segment_edit_text_drops_the_mark_badge():
    """Severity and label badges must not leak into a saved correction."""
    out = _probe(
        '[_segmentEditText(fakeTextEl(["High", "Friction · confusion"], "I can not find it")),'
        ' _segmentEditText(fakeTextEl([], "plain line"))]',
        prelude=_FAKE_TEXT_EL,
        snippet=_EDIT_TEXT,
    )
    assert out == ["I can not find it", "plain line"]


# ---- NDJSON streaming (utils.js) ----

# Each chunk is a string, a byte array, or an Error the reader rejects with.
_STREAM_STUBS = r"""
var enc = new TextEncoder();
function fakeResponse(chunks) {
  var i = 0;
  return { ok: true, status: 200, body: { getReader: function () {
    return { read: function () {
      if (i >= chunks.length) return Promise.resolve({ done: true });
      var c = chunks[i++];
      if (c instanceof Error) return Promise.reject(c);
      return Promise.resolve({ done: false, value: typeof c === "string" ? enc.encode(c) : c });
    } };
  } } };
}
function outcome(p, lines) {
  return p.then(
    function () { return { lines: lines }; },
    function (e) { return { lines: lines, error: e.message, name: e.name, status: e.status, bodyText: e.bodyText }; }
  );
}
function collect(chunks) {
  var lines = [];
  return outcome(readNDJSONStream(fakeResponse(chunks), function (l) { lines.push(l); }), lines);
}
function all(cases) {
  var keys = Object.keys(cases), out = {};
  return keys.reduce(function (p, k) {
    return p.then(cases[k]).then(function (v) { out[k] = v; });
  }, Promise.resolve()).then(function () { return out; });
}
// Bytes 6..8 hold the euro sign; slicing at 7 splits it.
var euro = enc.encode('{"t":"€"}\n');
"""


def test_read_ndjson_stream_splits_buffers_and_trims():
    out = node_eval_async(
        _NDJSON,
        """all({
          several: function () { return collect(['{"a":1}\\n{"a":2}\\n{"a":3}\\n']); },
          split: function () { return collect(['{"a":', '1}', '\\n']); },
          multibyte: function () { return collect([euro.slice(0, 7), euro.slice(7)]); },
          blanks: function () { return collect(['\\n  {"a":1}  \\r\\n\\r\\n\\n', '\\t{"b":2}\\n']); },
          tail: function () { return collect(['{"a":1}\\n{"a"', ':2}  ']); },
          empty: function () { return collect([]); },
          raw: function () { return collect(['not json\\n']); },
          types: function () {
            var seen = [];
            return readNDJSONStream(fakeResponse(['{"a":1}\\n']), function (l) { seen.push(typeof l); })
              .then(function () { return seen; });
          }
        })""",
        _STREAM_STUBS,
    )
    assert out["several"] == {"lines": ['{"a":1}', '{"a":2}', '{"a":3}']}
    assert out["split"] == {"lines": ['{"a":1}']}
    assert out["multibyte"] == {"lines": ['{"t":"€"}']}
    assert out["blanks"] == {"lines": ['{"a":1}', '{"b":2}']}
    assert out["tail"] == {"lines": ['{"a":1}', '{"a":2}']}
    assert out["empty"] == {"lines": []}
    assert out["raw"] == {"lines": ["not json"]}
    assert out["types"] == ["string"]


def test_read_ndjson_stream_rejects_on_failures():
    out = node_eval_async(
        _NDJSON,
        """all({
          noBody: function () { return outcome(readNDJSONStream({}, function () {}), []); },
          noReader: function () { return outcome(readNDJSONStream({ body: {} }, function () {}), []); },
          readFails: function () { return collect(['{"a":1}\\n', new Error("boom")]); },
          onLineThrows: function () {
            return outcome(readNDJSONStream(fakeResponse(['x\\n']), function () {
              throw new Error("bad line");
            }), []);
          }
        })""",
        _STREAM_STUBS,
    )
    unsupported = {
        "lines": [],
        "error": "Streaming response not supported",
        "name": "Error",
    }
    assert out["noBody"] == unsupported
    assert out["noReader"] == unsupported
    assert out["readFails"] == {"lines": ['{"a":1}'], "error": "boom", "name": "Error"}
    assert out["onLineThrows"] == {"lines": [], "error": "bad line", "name": "Error"}


_FETCH_STUBS = (
    # The write wrappers share one header builder; solo pages have no ClipgenCollab.
    "var window = {};\n"
    + slice_between(_UTILS, "var _apiWriteHeaders = ", "var _apiSend = ")
    + """
var calls = [];
var reply;
var fetch = function (url, init) { calls.push({ url: url, init: init }); return reply(); };
var abortErr = new DOMException("The operation was aborted.", "AbortError");
function errorReply(status, text) {
  return function () {
    return Promise.resolve({ ok: false, status: status, text: text });
  };
}
function post(opts) {
  var lines = [];
  opts = opts || {};
  opts.onLine = opts.onLine === false ? undefined : function (l) { lines.push(l); };
  return outcome(apiPostNDJSON("api/generate", { cells: [1, 2] }, opts), lines);
}
"""
)


def test_api_post_ndjson_sends_request_and_streams():
    out = node_eval_async(
        _NDJSON,
        """(function () {
          var ac = new AbortController();
          reply = function () { return Promise.resolve(fakeResponse(['{"a":1}\\n', '{"b":2}'])); };
          return post({ signal: ac.signal }).then(function (res) {
            var c = calls[0];
            res.request = { url: c.url, method: c.init.method, headers: c.init.headers,
              body: c.init.body, sameSignal: c.init.signal === ac.signal, count: calls.length };
            return post({ onLine: false }).then(function (bare) { res.bare = bare; return res; });
          });
        })()""",
        _STREAM_STUBS + _FETCH_STUBS,
    )
    assert out["request"] == {
        "url": "api/generate",
        "method": "POST",
        "headers": {"Content-Type": "application/json"},
        "body": '{"cells":[1,2]}',
        "sameSignal": True,
        "count": 1,
    }
    assert out["lines"] == ['{"a":1}', '{"b":2}']
    assert "error" not in out
    assert out["bare"] == {"lines": []}


def test_api_post_ndjson_errors_and_aborts():
    out = node_eval_async(
        _NDJSON,
        """all({
          http: function () {
            reply = errorReply(409, function () { return Promise.resolve('{"error":"busy"}'); });
            return post();
          },
          bodyFails: function () {
            reply = errorReply(502, function () { return Promise.reject(new Error("gone")); });
            return post();
          },
          fetchAbort: function () {
            reply = function () { return Promise.reject(abortErr); };
            return apiPostNDJSON("x", {}).then(null, function (e) { return e === abortErr; });
          },
          readAbort: function () {
            reply = function () { return Promise.resolve(fakeResponse(['{"a":1}\\n', abortErr])); };
            return apiPostNDJSON("x", {}).then(null, function (e) { return e === abortErr; });
          }
        })""",
        _STREAM_STUBS + _FETCH_STUBS,
    )
    assert out["http"] == {
        "lines": [],
        "error": "Server error 409",
        "name": "Error",
        "status": 409,
        "bodyText": '{"error":"busy"}',
    }
    assert out["bodyFails"] == {
        "lines": [],
        "error": "Server error 502",
        "name": "Error",
        "status": 502,
        "bodyText": "",
    }
    assert out["fetchAbort"] is True
    assert out["readAbort"] is True


# ---- Studio generate cancellation (studio-generate.js) ----

_GENERATE = read("studio-generate.js")
_CANCEL = slice_between(
    _GENERATE,
    "  function isGenerateFetchAborted(err) {",
    "  // Sheet and intake halves",
) + slice_between(
    _GENERATE, "  function onCancelGenerate() {", "  STUDIO.onGenerate = onGenerate;"
)

# A rejected cancel post with no handler crashes node, failing the probe.
_CANCEL_STUBS = """
var state = {};
var hidden = [];
var qs = function (sel) {
  return { classList: { add: function (c) { hidden.push(sel + "." + c); } } };
};
var posts = [];
var apiPost = function (path) { posts.push(path); return Promise.reject(new Error("offline")); };
var tick = function () { return new Promise(function (r) { setTimeout(r, 0); }); };
"""


def test_on_cancel_generate_aborts_every_controller():
    out = node_eval_async(
        _CANCEL,
        """(function () {
          var first = new AbortController(), last = new AbortController();
          var hit = [];
          var broken = { abort: function () { hit.push("broken"); throw new Error("x"); } };
          state.activeGenerateAborts = [first, broken, last];
          onCancelGenerate();
          var res = {
            aborted: [first.signal.aborted, hit, last.signal.aborted],
            cancelled: state.generateCancelledByUser,
            hidden: hidden.slice(),
            left: state.activeGenerateAborts,
            posts: posts.slice()
          };
          state.activeGenerateAborts = [];
          onCancelGenerate();
          delete state.activeGenerateAborts;
          onCancelGenerate();
          res.afterAbsent = state.activeGenerateAborts;
          res.postCount = posts.length;
          return tick().then(function () { return res; });
        })()""",
        _CANCEL_STUBS,
    )
    assert out["aborted"] == [True, ["broken"], True]
    assert out["cancelled"] is True
    assert out["hidden"] == ["#cancelGenerateBtn.hidden"]
    assert out["left"] == []
    assert out["posts"] == ["api/generate/cancel", "api/generate-intake/cancel"]
    assert out["afterAbsent"] == []
    assert out["postCount"] == 6


def test_is_generate_fetch_aborted_classifies_errors():
    out = node_eval_async(
        _CANCEL,
        """(function () {
          var abortErr = new DOMException("aborted", "AbortError");
          var plain = new Error("HTTP 500");
          var res = [isGenerateFetchAborted(abortErr), isGenerateFetchAborted(plain),
            isGenerateFetchAborted(null)];
          state.generateCancelledByUser = true;
          res.push(isGenerateFetchAborted(plain));
          return res;
        })()""",
        _CANCEL_STUBS,
    )
    assert out == [True, False, False, True]


_RESULT_ROW = slice_between(
    read("screenspace-results.js"),
    "function buildResultRow(",
    "// Which detectors offer a certainty cutoff",
)
_RESULT_ROW_STUBS = """
function el(tag, cls, text) {
  var kids = [];
  return { dataset: {}, cls: cls, text: text || "", kids: kids,
    appendChild: function (c) { kids.push(c); } };
}
function formatTime(t) { return String(t); }
"""


def test_result_row_accepts_streamed_color_instants():
    """A running color scan streams {timestamp, _confidence}; treating it as a
    span threw on r.duration and stalled the Results panel."""
    out = _probe(
        "[buildResultRow({timestamp: 4, _confidence: 0.9}, 0, null, false, {type: 'color'}).kids.map(function (k) { return k.text; }),"
        " buildResultRow({start: 1, end: 3, duration: 2}, 0, null, false, {type: 'color'}).kids.map(function (k) { return k.text; })]",
        prelude=_RESULT_ROW_STUBS,
        snippet=_RESULT_ROW,
    )
    assert out == [["4"], ["1 – 3", "2.0s"]]


_SET_RANGE = slice_between(
    read("screenspace-utils.js"), "function setRangeValue(", "// Click the numeral"
)
_SET_RANGE_STUBS = """
function numberOrDefault(v, d) { var n = parseFloat(v); return isNaN(n) ? d : n; }
function slider(min, step) {
  return { min: String(min), step: String(step), value: "",
    getAttribute: function () { return String(step); } };
}
function typed(min, step, value) {
  var s = slider(min, step);
  setRangeValue(s, value);
  return s.step;
}
"""


def test_typed_slider_value_keeps_off_step_precision():
    """A range input snaps its value to `step`, so a typed 137 on a step-5
    slider read back as 135 unless the step is refined first."""
    out = _probe(
        "[typed(25, 5, 137), typed(25, 5, 140), typed(0.5, 0.01, 0.755),"
        " typed(0.5, 0.01, 0.7), typed(0.5, 0.5, 2.25), typed(0, 1, 30)]",
        prelude=_SET_RANGE_STUBS,
        snippet=_SET_RANGE,
    )
    assert out == ["1", "5", "0.001", "0.01", "0.05", "1"]


def test_screenspace_markers_stay_with_their_study():
    """Two studies can both have a P01; its range must not follow the ID."""
    snippet = (
        slice_between(
            read("screenspace-timeline.js"),
            "var MARKERS_STORAGE_KEY = ",
            "function _commitMarkers()",
        )
        + slice_between(
            read("screenspace-timeline.js"),
            "function restoreMarkers(pid)",
            "function clampMarkersToDuration",
        ).rpartition("//")[0]
    )
    prelude = """
    var store = {};
    var sessionStorage = {
      getItem: function (k) { return store[k] || null; },
      setItem: function (k, v) { store[k] = v; },
    };
    var state = { selectedParticipant: "P01", inMarker: 5, outMarker: 9 };
    function open(path) {
      state.participants = [{ id: "P01", video_paths: [path] }];
      if (arguments.length > 1) return;
      restoreMarkers("P01");
      return [state.inMarker, state.outMarker];
    }
    """
    out = _probe(
        '[open("/a/P01.mp4", "keep"), persistMarkers(), open("/b/P01.mp4"), open("/a/P01.mp4")]',
        prelude=prelude,
        snippet=snippet,
    )
    assert out[2:] == [[None, None], [5, 9]]


# ---- Studio: trims after a restart ----

_STUDIO = read("studio.js")
_XREF = slice_between(
    _UTILS, "var createSheetXrefHelpers = ", "// Rounds rather than floors"
)
_SEEDING = "\n".join(
    [
        slice_between(_UTILS, "var parseTimestamp = ", "// ---- Math ----"),
        _XREF,
        slice_between(
            _STUDIO, "  function appendUnique(", "  // Re-attach to a background build"
        ),
    ]
)
_SEEDING_STUBS = """
var CLIPGEN_CONFIG = {annotationKeyphrases: ["!key"], ignoredTimestampTokens: ["x"], defaultDuration: 60};
var no = function () { return false; };
var isArtifactQueueLocked = no, renderArtifactQueue = no, updateCellClasses = no, renderLog = no;
var stampLog = function (x) { return x; };
var cellKey = function (p, r) { return p + "." + r; };
var findInQueue = function () { return -1; };
"""


def _seeded_queue(cell: str, artifacts: list[dict]) -> tuple[list, dict]:
    """Seed an empty queue from a manifest; returns its spans and overrides."""
    records = [
        {"id": f"a5c2s{i}", "file": f"{i}.mp4", "participant": "P01", "cellRow": 5}
        | {"type": "clip"}
        | artifact
        for i, artifact in enumerate(artifacts)
    ]
    row = {"rowNum": 5, "cells": {"P01": {"value": cell, "valid": True}}}
    state = {
        "sheetData": {"rows": [row]},
        "cellResults": {},
        "artifactQueue": [],
        "generatedArtifacts": [],
        "generatedReels": [],
    }
    manifest = {"ok": True, "artifacts": records, "reels": []}
    out = node_eval(
        _SEEDING,
        "var expandCellToSegments = createSheetXrefHelpers(function () { return state; }).expandCellToSegments;"
        "loadManifestState(true);"
        "console.log(JSON.stringify([state.artifactQueue.map(function (q) {"
        " return [q.start, q.end]; }), buildCellOverrides(state.artifactQueue)]));",
        _SEEDING_STUBS
        + f"var state = {json.dumps(state)}, manifest = {json.dumps(manifest)};"
        + "var apiGet = function () { return {then: function (f) {"
        " f(manifest); return {catch: no}; }}; };",
    )
    spans, overrides = json.loads(out[0])
    return spans, overrides


def test_restart_keeps_a_trim():
    trim = {"start": 70, "end": 80, "trimmedFrom": [60, 90]}
    whole = {"start": 200, "end": 210}
    spans, overrides = _seeded_queue("1:00-1:30, 3:20-3:30 !key", [trim, whole])
    assert spans == [[70, 80], [200, 210]]
    assert overrides == {"P01.5": [[70, 80, [60, 90]], [200, 210, None]]}


def test_restart_prefers_changed_sheet_times():
    """Only the segment whose sheet times changed loses its trim."""
    trims = [
        {"start": 70, "end": 80, "trimmedFrom": [60, 90]},
        {"start": 202, "end": 205, "trimmedFrom": [200, 210]},
    ]
    spans, _ = _seeded_queue("1:05-1:30, 3:20-3:30", trims)
    assert spans == [[65, 90], [202, 205]]


def test_restart_without_a_recorded_source_uses_the_sheet():
    spans, overrides = _seeded_queue("1:00-1:30", [{"start": 70, "end": 80}])
    assert spans == [[60, 90]]
    assert overrides == {}


def test_restart_follows_the_newest_record_of_a_segment():
    """An untrimmed remake in another format beats an older trim."""
    trim = {"start": 70, "end": 80, "trimmedFrom": [60, 90]}
    remake = {"id": "a5c2s0-gif", "type": "gif", "start": 60, "end": 90}
    spans, overrides = _seeded_queue("1:00-1:30", [trim, remake])
    assert spans == [[60, 90]]
    assert overrides == {}


# ---- Overview Reports: trims survive Generate clips ----

_REPORTS = "\n".join(
    [
        slice_between(_UTILS, "var parseTimestamp = ", "// ---- Math ----"),
        _XREF,
        slice_between(
            read("overview-reports.js"),
            "  function sheetCellsFor(",
            "  function cancelClips(",
        ),
    ]
)
_REPORTS_STUBS = """
var CLIPGEN_CONFIG = {annotationKeyphrases: ["!key"], ignoredTimestampTokens: ["x"], defaultDuration: 60};
var no = function () {}, clearNotice = no, renderClips = no, takeSnapshot = no;
var renderClipsProgress = no, showNotice = no, renderReportArea = no;
var rpState = {selected: "P01", gen: 1, active: true, clips: []};
var window = {ClipgenOverview: {
  trimOverrides: createSheetXrefHelpers(function () { return state; }).trimOverrides,
  refreshData: function () { state.sheetData = fresh; return Promise.resolve(state); },
}};
var apiGet = function () { return Promise.resolve({ok: true, artifacts: artifacts}); };
var posted = null;
var apiPostNDJSON = function (url, body) { posted = body; return Promise.resolve(); };
var settled = function () { return new Promise(function (r) { setTimeout(function () { r(posted); }, 20); }); };
"""


def _report_body(cell: str, artifacts: list[dict], loaded: str | None = None) -> dict:
    """The generate request for *cell*; *loaded* is the page's older copy of it."""

    def sheet(value: str) -> dict:
        cells = {"P01": {"value": value, "valid": True}}
        return {"rows": [{"rowNum": 5, "cells": cells}]}

    records = [
        {"participant": "P01", "cellRow": 5, "type": "clip"} | a for a in artifacts
    ]
    data = (
        f"var state = {{sheetData: {json.dumps(sheet(loaded or cell))}}},"
        f" fresh = {json.dumps(sheet(cell))}, artifacts = {json.dumps(records)};"
    )
    return node_eval_async(
        _REPORTS + _REPORTS_STUBS + data, "(generateClips(), settled())"
    )


_TRIM = {"start": 70, "end": 80, "trimmedFrom": [60, 90]}
_WHOLE = {"start": 200, "end": 210}


def test_report_keeps_a_trim():
    body = _report_body("1:00-1:30, 3:20-3:30", [_TRIM, _WHOLE])
    assert body["cells"] == ["P01.5"]
    assert body["overrides"] == {"P01.5": [[70, 80, [60, 90]], [200, 210, None]]}


def test_report_prefers_changed_sheet_times():
    """Per segment, and even when the page loaded before the sheet changed."""
    other = {"start": 202, "end": 205, "trimmedFrom": [200, 210]}
    body = _report_body(
        "1:05-1:30, 3:20-3:30", [_TRIM, other], loaded="1:00-1:30, 3:20-3:30"
    )
    assert body["overrides"] == {"P01.5": [[65, 90, None], [202, 205, [200, 210]]]}


def test_report_without_a_recorded_source_uses_the_sheet():
    assert "overrides" not in _report_body("1:00-1:30", [{"start": 70, "end": 80}])


def test_report_ignores_other_formats():
    """A later GIF at the sheet's times leaves the clip's trim alone."""
    gif = {"type": "gif", "start": 60, "end": 90}
    body = _report_body("1:00-1:30", [_TRIM, gif])
    assert body["overrides"] == {"P01.5": [[70, 80, [60, 90]]]}


# ---- Studio: trims survive a timeline viewer build ----

_VIEWER_BUILD = "\n".join(
    [
        slice_between(_UTILS, "var parseTimestamp = ", "// ---- Math ----"),
        _XREF,
        slice_between(
            read("studio-reel.js"),
            "  function runOverlayBuild(",
            "  function onBuildTimelineViewer(",
        ),
        slice_between(
            read("studio-reel.js"),
            "  function addSavedTrims(",
            "  var _highlightsBtnOrigHTML",
        ),
    ]
)
_VIEWER_STUBS = """
var CLIPGEN_CONFIG = {annotationKeyphrases: ["!key"], ignoredTimestampTokens: ["x"], defaultDuration: 60};
var no = function () {}, showBuildStatus = no, showBuildResult = no, hideBuildStatus = no;
var showToast = no, pathBasename = no, stampLog = no, toastError = no;
var state = {generatedViewers: []}, posts = [];
var apiGet = function (url) { return Promise.resolve(replies[url]); };
var apiPost = function (url, body) { posts.push([url, body]); return Promise.resolve({ok: true}); };
var settled = function () { return new Promise(function (r) { setTimeout(function () { r(posts); }, 20); }); };
"""


def _viewer_posts(cell: str, artifacts: list[dict], then: str = "") -> list:
    """What Studio posts for a timeline viewer build of one cell."""
    cells = {"P01": {"value": cell, "valid": True}}
    records = [
        {"participant": "P01", "cellRow": 5, "type": "clip"} | a for a in artifacts
    ]
    replies = {
        "api/sheet": {"participants": ["P01"], "rows": [{"rowNum": 5, "cells": cells}]},
        "api/sheet/baseline": {"baselines": {}},
        "api/manifest": {"artifacts": records},
    }
    return node_eval_async(
        _VIEWER_BUILD + _VIEWER_STUBS + f"var replies = {json.dumps(replies)};",
        f"(startTimelineViewerBuild(false), {then} settled())",
    )


def test_viewer_build_sends_saved_trims():
    [[url, body]] = _viewer_posts("1:00-1:30, 3:20-3:30", [_TRIM, _WHOLE])
    assert url == "api/timeline-viewer"
    assert body["overrides"] == {"P01.5": [[70, 80, [60, 90]], [200, 210, None]]}


def test_viewer_build_prefers_changed_sheet_times():
    other = {"start": 202, "end": 205, "trimmedFrom": [200, 210]}
    [[_, body]] = _viewer_posts("1:05-1:30, 3:20-3:30", [_TRIM, other])
    assert body["overrides"] == {"P01.5": [[65, 90, None], [202, 205, [200, 210]]]}


def test_viewer_build_without_a_recorded_source_uses_the_sheet():
    [[_, body]] = _viewer_posts("1:00-1:30", [{"start": 70, "end": 80}])
    assert body["overrides"] == {}


def test_viewer_build_cancelled_while_reading_sends_no_build():
    posts = _viewer_posts("1:00-1:30", [_TRIM], then="onCancelTimelineViewer(),")
    assert [url for url, _ in posts] == ["api/timeline-viewer/cancel"]
