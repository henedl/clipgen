"""Table-driven behaviour tests for pure frontend helpers, run through node.

``test_js_units.py`` spawns node per test; here each table is one spawn
(``node_table``), so a case costs a dict lookup. A case is ``name: (JS
expression, expected JSON value)``; ``undefined`` and ``NaN`` read as ``None``.

File-level helpers (``utils.js``, ``screenspace-utils.js``) load whole. Helpers
inside a page IIFE are sliced out by literal anchors, so a moved or renamed
helper fails loudly here.
"""

import json
from functools import cache
from types import SimpleNamespace
from typing import Any, cast
from unittest import mock

import pytest
from flask import Flask

import config
import files
import open_sheet
import server
import utils
from _frontend_source import NODE, node_table, read, slice_between

pytestmark = pytest.mark.skipif(NODE is None, reason="node not installed")

Cases = dict[str, tuple[str, Any]]


def _run(sources: list[str], cases: Cases) -> dict[str, Any]:
    return node_table(sources, {name: expr for name, (expr, _) in cases.items()})


# ---- utils.js ----

# A fake clock: createEtaTracker reads Date.now() on every update.
_ETA_CLOCK = """(function () {
  var realNow = Date.now, now = 0, t = createEtaTracker();
  Date.now = function () { return now; };
  var at = function (ms, progress) { now = ms; return t.update(progress); };
  try { %s } finally { Date.now = realNow; }
})()"""

# A range-like stub: min, data-step, live step, value; max is 400.
_STEP = """(function () {
  globalThis.Event = globalThis.Event || function () {};
  function nudge(min, declared, live, value, steps) {
    var fired = false;
    var c = { min: String(min), max: "400", step: String(live), value: String(value),
      dispatchEvent: function () { fired = true; },
      getAttribute: function () { return declared === null ? null : String(declared); } };
    stepNumberInput(c, steps);
    return [c.value, c.step, fired];
  }
  return %s;
})()"""

_TWO_PARTS = "[{cumulativeStart: 0, duration: 10}, {cumulativeStart: 10, duration: 5}]"
_SHEET_PIDS = '[{id: "P01"}, {id: "P02"}]'

UTILS_CASES: Cases = {
    # Timestamps: MM:SS, HH:MM:SS, bare seconds.
    "ts_mm_ss": ('parseTimestamp("1:23")', 83),
    "ts_hh_mm_ss": ('parseTimestamp("01:02:03")', 3723),
    "ts_bare_seconds": ('parseTimestamp("12.5")', 12.5),
    "ts_trims": ('parseTimestamp(" 2:05 ")', 125),
    "ts_empty": ('parseTimestamp("")', None),
    "ts_null": ("parseTimestamp(null)", None),
    "ts_garbage": ('parseTimestamp("abc")', None),
    "clock_two_parts_are_hh_mm": ('parseClockTimestamp("9:12")', 33120),
    "clock_three_parts": ('parseClockTimestamp("09:12:30")', 33150),
    "clock_one_part_rejected": ('parseClockTimestamp("45")', None),
    # ETA: null outside 0 < progress < 1 or without elapsed time.
    "eta_linear": ("estimateRemainingSec(30, 0.25)", 90),
    "eta_no_progress": ("estimateRemainingSec(30, 0)", None),
    "eta_done": ("estimateRemainingSec(30, 1)", None),
    "eta_no_elapsed": ("estimateRemainingSec(0, 0.5)", None),
    "eta_indeterminate": ("estimateRemainingSec(30, null)", None),
    "eta_label_none": ("formatEtaLabel(null)", ""),
    "eta_label_negative": ("formatEtaLabel(-1)", ""),
    "eta_label_5s_buckets": ("formatEtaLabel(42)", "~0:40 left"),
    "eta_label_never_zero": ("formatEtaLabel(1)", "~0:05 left"),
    "eta_label_10s_buckets": ("formatEtaLabel(95)", "~1:40 left"),
    "eta_label_30s_buckets": ("formatEtaLabel(610)", "~10:00 left"),
    "eta_tracker_first_estimate": (
        _ETA_CLOCK % "t.start(0); return at(10000, 0.5);",
        {"elapsedSec": 10, "remainingSec": 10},
    ),
    "eta_tracker_smooths_later_estimates": (
        _ETA_CLOCK % "t.start(0); at(10000, 0.5); return at(20000, 0.5).remainingSec;",
        13,
    ),
    "eta_tracker_waits_for_progress": (
        _ETA_CLOCK % "t.start(0); return at(10000, 0.01).remainingSec;",
        None,
    ),
    "eta_tracker_waits_for_elapsed": (
        _ETA_CLOCK % "t.start(0); return at(2000, 0.5).remainingSec;",
        None,
    ),
    # A paused task's clock holds, and the pause never counts as elapsed.
    "eta_tracker_pause_freezes_elapsed": (
        _ETA_CLOCK
        % """t.start(0); at(10000, 0.5); t.pause(); t.pause();
        var held = at(25000, 0.5).elapsedSec;
        t.resume(); t.resume();
        return [held, at(30000, 0.5).elapsedSec];""",
        [10, 15],
    ),
    "eta_tracker_reset_restarts_the_clock": (
        _ETA_CLOCK % "t.start(0); at(10000, 0.5); t.reset(); return at(12000, 0.5);",
        {"elapsedSec": 0, "remainingSec": None},
    ),
    # Math.
    "median_empty": ("median([])", 0),
    "median_odd": ("median([3, 1, 2])", 2),
    "median_even": ("median([4, 1, 3, 2])", 2.5),
    "stddev_single": ("stddev([5])", 0),
    "stddev_population": ("stddev([2, 4, 4, 4, 5, 5, 7, 9])", 2),
    "number_default_on_empty": ('numberOrDefault("", 7)', 7),
    "number_keeps_zero": ('numberOrDefault("0", 7)', 0),
    "int_reads_leading_digits": ('intOrDefault("12px", 3)', 12),
    "int_default_on_garbage": ('intOrDefault("x", 3)', 3),
    "truncate_adds_ellipsis": ('truncate("abcdef", 3)', "abc…"),
    "truncate_short_untouched": ('truncate("abc", 3)', "abc"),
    "truncate_null": ("truncate(null, 3)", ""),
    "toggle_removes": ("toggleInArray([1, 2], 2)", [1]),
    "toggle_appends": ("toggleInArray([1], 2)", [1, 2]),
    "artifact_duration": ('artifactDurationSec({start: "10", end: "25"})', 15),
    "artifact_duration_no_end": ("artifactDurationSec({start: 10})", 0),
    "artifact_duration_reversed": ("artifactDurationSec({start: 30, end: 10})", 0),
    "model_size_mb": ("formatModelSize(512.4)", "512 MB"),
    "model_size_gb": ("formatModelSize(1536)", "1.5 GB"),
    "plural_one": ('clipgenPluralUnit(1, "clip", "clips")', "1 clip"),
    "plural_zero": ('clipgenPluralUnit(0, "clip", "clips")', "0 clips"),
    # Shapes stand in for color, so no two detectors or default marks share one.
    "every_detector_has_its_own_glyph": (
        """_DETECTOR_TYPES.filter(function (t, i) {
          var glyph = DETECTOR_GLYPHS[t];
          return !GLYPHS[glyph] || _DETECTOR_TYPES.some(function (u, j) {
            return j !== i && DETECTOR_GLYPHS[u] === glyph;
          });
        })""",
        [],
    ),
    "default_marks_have_their_own_glyphs": (
        """Object.keys(MARK_CATEGORIES).map(markGlyph).filter(function (g, i, all) {
          return !GLYPHS[g] || all.indexOf(g) !== i;
        })""",
        [],
    ),
    "unknown_mark_is_a_bookmark": (
        'markGlyph("gone") === markGlyph("bookmark")',
        True,
    ),
    # Severity: case-insensitive label lookup.
    "severity_class_blank": ('severityClass("  ")', ""),
    "severity_class_unknown": ('severityClass("bogus")', "sev-unknown"),
    "severity_class_trims_and_folds": ('severityClass(" low ")', "sev-low"),
    "severity_rank_unknown": ('severityRank("nope")', None),
    "severity_rank_orders_most_severe_first": (
        (
            'severityRank("Critical") < severityRank("Low")'
            ' && severityRank("Low") < severityRank("Positive")'
        ),
        True,
    ),
    # Colors.
    "hex_short_form": ('hexToRgb("#abc")', {"r": 170, "g": 187, "b": 204}),
    "hex_no_hash": ('hexToRgb("FF0080")', {"r": 255, "g": 0, "b": 128}),
    "hex_invalid": ('hexToRgb("zzz")', None),
    "rgb_to_hex_clamps_and_rounds": ("rgbToHex(255.4, -3, 127.5)", "#ff0080"),
    "hex_to_rgba": ('hexToRgba("#ff0080", 0.5)', "rgba(255,0,128,0.5)"),
    "unique_values_trimmed_sorted": (
        (
            'uniqueFieldValues([{c: " b "}, {c: "a"}, {c: null}, {c: "b"}, {c: ""}],'
            ' "c", {trim: true})'
        ),
        ["a", "b"],
    ),
    # Multi-part recordings: a global second maps to the part that owns it.
    "part_first": (f"clipgenPartForGlobal({_TWO_PARTS}, 9.9)", 0),
    "part_boundary_belongs_to_next": (f"clipgenPartForGlobal({_TWO_PARTS}, 10)", 1),
    "part_past_end_clamps": (f"clipgenPartForGlobal({_TWO_PARTS}, 99)", 1),
    "part_empty_list": ("clipgenPartForGlobal([], 5)", 0),
    "part_custom_start_key": (
        (
            "clipgenPartForGlobal([{offset: 0, duration: 4}, {offset: 4, duration: 4}],"
            ' 5, "offset")'
        ),
        1,
    ),
    "pick_skips_unknown_hash": (
        (
            f'clipgenPickParticipant({_SHEET_PIDS}, {{hashPid: "P09", currentId: "P02",'
            ' storedId: "P01"})'
        ),
        "P02",
    ),
    "pick_hash_wins": (
        f'clipgenPickParticipant({_SHEET_PIDS}, {{hashPid: "P01", currentId: "P02"}})',
        "P01",
    ),
    "pick_none_present": (
        f'clipgenPickParticipant({_SHEET_PIDS}, {{storedId: "P07"}})',
        "",
    ),
    # Deep links: a bare token is the participant, the rest are key=value.
    "hash_participant_only": ('clipgenParseHash("#P07").participant', "P07"),
    "hash_tab_only": ('clipgenParseHash("#tab=friction").tab', "friction"),
    "hash_tab_only_has_no_participant": (
        'clipgenParseHash("#tab=friction").participant',
        "",
    ),
    "hash_combined": (
        'clipgenParseHash("#P07&tab=comments&seg=P07%3A42&c=cmt_ab12cd34&t=83.5")',
        {
            "participant": "P07",
            "tab": "comments",
            "seg": "P07:42",
            "task": "",
            "c": "cmt_ab12cd34",
            "t": 83.5,
        },
    ),
    "hash_task": ('clipgenParseHash("#P03&task=ss_1a2b3c4d").task', "ss_1a2b3c4d"),
    "hash_empty": ('clipgenParseHash("").t', None),
    "hash_bad_time_ignored": ('clipgenParseHash("#P07&t=soon").t', None),
    "hash_negative_time_ignored": ('clipgenParseHash("#P07&t=-4").t', None),
    "hash_unsafe_value_ignored": ('clipgenParseHash("#P07&seg=<b>").seg', ""),
    "hash_unknown_key_ignored": ('clipgenParseHash("#P07&zoom=2").participant', "P07"),
    "hash_build": (
        'clipgenBuildHash({participant: "P07", tab: "friction", t: 83.04})',
        "#P07&tab=friction&t=83",
    ),
    "hash_build_encodes_ids": (
        'clipgenBuildHash({participant: "P07", seg: "P07:42"})',
        "#P07&seg=P07%3A42",
    ),
    "hash_build_empty": ("clipgenBuildHash({})", ""),
    "hash_round_trip": (
        (
            'clipgenParseHash(clipgenBuildHash({participant: "P07", seg: "P07:42",'
            ' c: "cmt_1"})).seg'
        ),
        "P07:42",
    ),
    # Ruler ticks.
    "ticks_target_default": ("niceTimeInterval(60)", 10),
    "ticks_target_exact_fit": ("niceTimeInterval(8)", 1),
    "ticks_hour": ("niceTimeInterval(3600)", 600),
    "ticks_cap_at_largest_step": ("niceTimeInterval(1e6)", 3600),
    "ticks_max_ticks": ("niceTimeInterval(60, {maxTicks: 10})", 10),
    "ticks_max_ticks_cap": ("niceTimeInterval(1e6, {maxTicks: 10})", 3600),
    # stepNumberInput: [value, live step, fired input]. A typed value can leave a finer live step.
    "step_up": (_STEP % "nudge(0, null, 2, 10, 1)", ["12", "2", True]),
    "step_down_ten": (_STEP % "nudge(0, null, 1, 50, -10)", ["40", "1", True]),
    "step_clamps_max": (_STEP % "nudge(0, null, 5, 398, 10)", ["400", "5", True]),
    "step_at_min_is_silent": (_STEP % "nudge(0, null, 1, 0, -1)", ["0", "1", False]),
    "step_typed_snaps_up": (_STEP % "nudge(25, 5, 1, 137, 1)", ["140", "5", True]),
    "step_typed_snaps_down": (_STEP % "nudge(25, 5, 1, 137, -1)", ["135", "5", True]),
    "step_typed_snap_counts_once": (
        _STEP % "nudge(25, 5, 1, 137, 3)",
        ["150", "5", True],
    ),
    "step_on_declared": (_STEP % "nudge(25, 5, 5, 135, 1)", ["140", "5", True]),
    "step_unset_live_step": (_STEP % "nudge(0, 1, '', 30, 1)", ["31", "1", True]),
    "step_fine_up": (
        _STEP % "nudge(0.5, 0.01, 0.001, 0.755, 1)",
        ["0.76", "0.01", True],
    ),
    "step_fine_down": (
        _STEP % "nudge(0.5, 0.01, 0.001, 0.755, -1)",
        ["0.75", "0.01", True],
    ),
    "step_float_drift": (_STEP % "nudge(0, null, 0.1, 0.2, 1)", ["0.3", "0.1", True]),
    "step_any_falls_back_to_one": (
        _STEP % "nudge(0, null, 'any', 3, 1)",
        ["4", "any", True],
    ),
    "step_unbounded_empty": (
        (
            "(function () { globalThis.Event = globalThis.Event || function () {};"
            ' var c = {value: "", step: "", min: "", max: "", fired: 0,'
            " getAttribute: function () { return null; },"
            " dispatchEvent: function () { c.fired++; }};"
            " stepNumberInput(c, -1); return [c.value, c.fired]; })()"
        ),
        ["-1", 1],
    ),
}


@cache
def _utils_results() -> dict[str, Any]:
    return _run([read("utils.js")], UTILS_CASES)


@pytest.mark.parametrize("name", list(UTILS_CASES))
def test_utils_helper(name):
    assert _utils_results()[name] == UTILS_CASES[name][1]


PARITY_CELLS = [
    "1:23",
    "1:23-1:45",
    "01:02:03",
    "12:34:56-12:35:00",
    "1:23, 2:00-2:10",
    "1:23; 4:56",
    "1:23+2:34",
    "1:23\n2:34",
    "1.23-1.45",
    "0:00-0:10",
    "x",
    "X 0:30",
    "1:23,x,2:00",
    "!key 1:23",
    "1:23 !key",
    "abc",
    "",
    "5",
    # Malformed: both parsers must reject the token, not guess.
    "1:23-1:45.",
    "1:23\u20131:45",
    "-1:23",
    "-1:23-1:45",
    "1:2:3:4",
    "1:23-2",
    "1:23-1:45-2:00",
    "1:75",
    "1:60:00",
    "1:23, 9:99, 2:00",
    # A dangling dash is dropped, leaving a single time.
    "1:23-",
]


BASELINE_PARITY_CELLS = [
    ("09:13", "09:12"),
    ("09:13:30", "09:12:00"),
    ("09:13-09:14", "09:12"),
    ("9:59", "9:12"),
    ("09:12", "09:12"),
    ("09:13, 09:20-09:21 x", "09:12"),
    ("!key 09:13", "09:12"),
    # Before the baseline: dropped, the later time kept.
    ("09:00, 09:13", "09:12"),
    ("09:00-09:05", "09:12"),
    ("09:13-09:13", "09:12"),
    ("09:75", "09:12"),
    # Overnight: the recording started in the evening.
    ("01:30:00-01:32:00", "22:00"),
    ("01:30", "22:00"),
    ("23:55:00-00:05:00", "23:30"),
    ("23:59:30", "22:00"),
    # The wraparound window is 12 hours, inclusive; past it is a typo.
    ("10:00", "22:00"),
    ("10:00:01", "22:00"),
    ("07:00:00-07:05:00", "08:00"),
    # Two parts past 23 hours fall back to MM:SS.
    ("30:15", "30:00"),
    ("24:30-25:00", "24:00"),
    # Not a clock time in either reading.
    ("25:00:00", "09:12"),
    ("75:00", "09:12"),
    ("009:13", "09:12"),
    # A midnight baseline is still a baseline: two parts read as HH:MM.
    ("0:30", "00:00:00"),
    ("09:13", "00:00"),
    ("23:59:30", "0:00"),
    # An unreadable baseline drops the whole column.
    ("09:13", "soon"),
    ("09:13-09:14", "25:99"),
    ("1:23", "9"),
]


ALL_PARITY_CELLS = [(cell, "") for cell in PARITY_CELLS] + BASELINE_PARITY_CELLS


@cache
def _baseline_wire_values() -> dict[str, Any]:
    """What ``/studio/api/sheet/baseline`` sends for each baseline cell in the table."""
    values = sorted({baseline for _cell, baseline in ALL_PARITY_CELLS})
    pids = [f"P{index + 1:02d}" for index in range(len(values))]
    ctx = SimpleNamespace(
        header_row=["ID", *pids],
        id_cell=SimpleNamespace(col=1),
        num_participants=len(pids),
        baseline_row_idx=1,
        sheet_data=[["ID", *pids], ["Baseline time", *values]],
    )
    app = Flask(__name__)
    app.register_blueprint(server.studio_bp, url_prefix="/studio")
    with (
        mock.patch.object(
            open_sheet, "_current", open_sheet.OpenSheet(None, cast(Any, ctx))
        ),
        app.test_client() as client,
    ):
        sent = client.get("/studio/api/sheet/baseline").get_json()["baselines"]
    return {value: sent[pid] for pid, value in zip(pids, values, strict=True)}


@cache
def _parity_results() -> dict[str, Any]:
    duration = config.DEFAULT_DURATION_SECONDS
    wire = _baseline_wire_values()
    return node_table(
        [read("utils.js")],
        {
            f"{cell}|{baseline}": (
                f"parseClipSegmentsForCell({json.dumps(cell)},"
                f" {json.dumps(wire[baseline])}, {duration})"
            )
            for cell, baseline in ALL_PARITY_CELLS
        },
    )


@pytest.mark.parametrize(("cell", "baseline"), ALL_PARITY_CELLS)
def test_cell_parsing_matches_python(make_clip, cell, baseline):
    """The browser must place a sheet cell where Python will cut it.

    Python side: ``files.prepare_clip``, the reference. JS side:
    ``parseClipSegmentsForCell``, fed the baseline exactly as the Studio route
    sends it. A cell that fails means the JS drifted, or Python changed and the
    JS port is owed in the same change.

    A reversed range ("10:00-9:00") is left out: Python keeps the pair for a
    later stage to refuse, the JS reports a zero-length segment.
    """
    clip = make_clip(value=cell)
    if baseline:
        clip["timestamp_baseline"] = baseline
    expected = []
    for start, end in files.prepare_clip(clip)["times"]:
        start_seconds = utils.timestamp_to_seconds(start)
        end_seconds = utils.timestamp_to_seconds(end)
        assert start_seconds is not None and end_seconds is not None
        expected.append(
            {"startSeconds": start_seconds, "duration": end_seconds - start_seconds}
        )
    assert _parity_results()[f"{cell}|{baseline}"] == expected


# ---- screenspace-utils.js ----

_SQUARE = "[[0, 0], [4, 0], [4, 3], [0, 3]]"
# A 4x4 mask holding a 2x2 block at (1, 1).
_BLOCK_MASK = "new Uint8Array([0,0,0,0, 0,1,1,0, 0,1,1,0, 0,0,0,0])"
# A 3x1 RGBA strip: two near-identical reds, then blue.
_STRIP = "[250,0,0,255, 255,0,0,255, 0,0,255,255]"

SCREENSPACE_CASES: Cases = {
    # OpenCV HSV ranges: h 0-180, s/v 0-255.
    "hsv_red": ("rgbToHsv(255, 0, 0)", {"h": 0, "s": 255, "v": 255}),
    "hsv_green": ("rgbToHsv(0, 255, 0)", {"h": 60, "s": 255, "v": 255}),
    "hsv_blue": ("rgbToHsv(0, 0, 255)", {"h": 120, "s": 255, "v": 255}),
    "hsv_magenta_wraps_positive": (
        "rgbToHsv(255, 0, 255)",
        {"h": 150, "s": 255, "v": 255},
    ),
    "hsv_grey_has_no_hue": ("rgbToHsv(128, 128, 128)", {"h": 0, "s": 0, "v": 128}),
    "hsv_black": ("rgbToHsv(0, 0, 0)", {"h": 0, "s": 0, "v": 0}),
    "hsv_to_rgb_green": ("hsvToRgb(60, 255, 255)", {"r": 0, "g": 255, "b": 0}),
    "hsv_round_trip_within_rounding": (
        (
            "(function () { var c = rgbToHsv(200, 40, 90), b = hsvToRgb(c.h, c.s, c.v);"
            " return Math.max(Math.abs(b.r - 200), Math.abs(b.g - 40), Math.abs(b.b - 90)); })()"
            " <= 2"
        ),
        True,
    ),
    "tolerance_from_percent": ("colorTolerance(30)", {"h": 27, "s": 38, "v": 38}),
    "tolerance_back_to_percent": ("colorTolPct(colorTolerance(30))", 30),
    "tolerance_default_percent": ("colorTolPct(null)", 30),
    # Geometry.
    "rect_any_corner_order": (
        "normalizeRect(10, 20, 4, 5)",
        {"x": 4, "y": 5, "w": 6, "h": 15},
    ),
    "bounds": (
        "polygonBounds([[1, 2], [5, 0], [3, 7]])",
        {"x": 1, "y": 0, "w": 4, "h": 7},
    ),
    "area": (f"polygonArea({_SQUARE})", 12),
    "area_ignores_winding": (f"polygonArea({_SQUARE}.reverse())", 12),
    "contours_area_sums_parts": (f"contoursArea([{_SQUARE}, {_SQUARE}])", 24),
    "contours_bounds_span_parts": (
        f"contoursBounds([{_SQUARE}, [[10, 10], [12, 10], [12, 11]]])",
        {"x": 0, "y": 0, "w": 12, "h": 11},
    ),
    "simplify_drops_near_collinear": (
        "simplifyPolygon([[0, 0], [1, 0.01], [2, 0], [2, 2]], 0.1)",
        [[0, 0], [2, 0], [2, 2]],
    ),
    "simplify_zero_epsilon_keeps_all": (
        "simplifyPolygon([[0, 0], [1, 0.01], [2, 0], [2, 2]], 0).length",
        4,
    ),
    "simplify_contours_grows_epsilon_to_fit": (
        (
            "contoursTotalPoints(simplifyContours("
            "[[[0, 0], [1, 0.2], [2, 0], [3, 0.2], [4, 0], [4, 4], [0, 4]]], 0.01, 4))"
        ),
        4,
    ),
    "axis_rect_collapses_collinear_points": (
        "contoursToAxisRect([[[0, 0], [5, 0], [10, 0], [10, 4], [0, 4]]], 0.5)",
        {"x": 0, "y": 0, "w": 10, "h": 4},
    ),
    "axis_rect_rejects_a_triangle": (
        "contoursToAxisRect([[[0, 0], [10, 0], [0, 4]]], 0.5)",
        None,
    ),
    "axis_rect_rejects_a_skewed_quad": (
        "contoursToAxisRect([[[0, 0], [10, 2], [10, 6], [0, 4]]], 0.5)",
        None,
    ),
    "axis_rect_rejects_two_parts": (
        f"contoursToAxisRect([{_SQUARE}, {_SQUARE}], 0.5)",
        None,
    ),
    "drop_index_first": ("indexBefore([10, 20, 30], 5)", 0),
    "drop_index_middle": ("indexBefore([10, 20, 30], 25)", 2),
    "drop_index_end": ("indexBefore([10, 20, 30], 99)", 3),
    # Masks.
    "flood_fill_stops_at_a_color_edge": (
        f"Array.from(floodFillMask({_STRIP}, 3, 1, 0, 0, 10))",
        [1, 1, 0],
    ),
    "flood_fill_zero_tolerance": (
        f"Array.from(floodFillMask({_STRIP}, 3, 1, 0, 0, 0))",
        [1, 0, 0],
    ),
    "flood_fill_seed_off_canvas": (f"floodFillMask({_STRIP}, 3, 1, 3, 0, 10)", None),
    "mask_block_traces_to_its_corners": (
        f"maskToContours({_BLOCK_MASK}, 4, 4, 0)",
        [[[1, 1], [2, 1], [2, 2], [1, 2]]],
    ),
    "mask_min_area_drops_specks": (f"maskToContours({_BLOCK_MASK}, 4, 4, 50)", []),
    "mask_add": (
        "Array.from(combineShapeMasks(new Uint8Array([1, 0, 0]), [0, 1, 0], 'add'))",
        [1, 1, 0],
    ),
    "mask_subtract": (
        "Array.from(combineShapeMasks(new Uint8Array([1, 1, 0]), [0, 1, 0], 'subtract'))",
        [1, 0, 0],
    ),
    "mask_intersect": (
        "Array.from(combineShapeMasks(new Uint8Array([1, 1, 0]), [0, 1, 1], 'intersect'))",
        [0, 1, 0],
    ),
    # Task predicates.
    "paused_is_active": ('isTaskActive({status: "paused"})', True),
    "completed_is_not_active": ('isTaskActive({status: "completed"})', False),
    "failed_is_finished": ('isTaskFinished({status: "failed"})', True),
    "cancelled_is_not_finished": ('isTaskFinished({status: "cancelled"})', False),
    "queued_is_not_restorable": ('isTaskRestorable({status: "queued"})', False),
    "paused_is_restorable": ('isTaskRestorable({status: "paused"})', True),
    "result_time_point_at_zero": ("resultTime({timestamp: 0, start: 5})", 0),
    "result_time_span": ("resultTime({start: 5})", 5),
    "tool_label": ('toolLabel("color")', "Color"),
    "heatmap_sig_null_task": ("taskHeatmapSig(null)", ""),
    "heatmap_sig_changes_on_late_gif": (
        (
            'taskHeatmapSig({heatmap: "a.png"}) !== '
            'taskHeatmapSig({heatmap: "a.png", heatmap_gif: "a.gif"})'
        ),
        True,
    ),
    "scene_ref_default_threshold": (
        'sceneRefPayload({name: "n", timestamp: 3, threshold: ""})',
        {"name": "n", "timestamp": 3, "threshold": 0.75},
    ),
}


@cache
def _screenspace_results() -> dict[str, Any]:
    sources = [read("utils.js"), read("screenspace-utils.js")]
    return _run(sources, SCREENSPACE_CASES)


@pytest.mark.parametrize("name", list(SCREENSPACE_CASES))
def test_screenspace_helper(name):
    assert _screenspace_results()[name] == SCREENSPACE_CASES[name][1]


HSV_PARITY_COLORS = [
    (255, 0, 0),
    (0, 255, 0),
    (0, 0, 255),
    (255, 255, 0),
    (255, 0, 255),
    (200, 40, 90),
    (12, 180, 77),
    (128, 128, 128),
    (255, 255, 255),
    (0, 0, 0),
]


@cache
def _hsv_results() -> dict[str, Any]:
    return node_table(
        [read("screenspace-utils.js")],
        {
            str(rgb): f"rgbToHsv({rgb[0]}, {rgb[1]}, {rgb[2]})"
            for rgb in HSV_PARITY_COLORS
        },
    )


@pytest.mark.parametrize("rgb", HSV_PARITY_COLORS)
def test_picked_color_matches_opencv_hsv(rgb):
    """The eyedropper's HSV must be the HSV the server scans for."""
    import cv2
    import numpy as np

    pixel = np.array([[rgb[::-1]]], dtype=np.uint8)
    h, s, v = (int(x) for x in cv2.cvtColor(pixel, cv2.COLOR_BGR2HSV)[0, 0])
    picked = _hsv_results()[str(rgb)]
    # 8-bit OpenCV rounds hue in half-degrees; allow one step of drift.
    assert abs(picked["h"] - h) <= 1
    assert abs(picked["s"] - s) <= 1
    assert picked["v"] == v


# ---- Helpers inside page IIFEs ----

_ASSIGN_ROWS = slice_between(
    read("composer-timeline.js"),
    "  function assignRows(markers, maxRows) {",
    "  // Step-track ticks",
)
_CONVERGENCE = read("overview-convergence.js")
_ZONES = (
    'var cvState = { participants: ["P01", "P02", "P03"] };\n'
    + slice_between(
        _CONVERGENCE,
        "  function computeDuration(events) {",
        "  // Spreadsheet order first",
    )
    + slice_between(
        _CONVERGENCE,
        "  function computeConvergenceZones(",
        "  // --- Filter Pipeline ---",
    )
)
# Each platform's key handling is one closure over IS_MAC.
_HOTKEYS = (
    "var makeHotkeys = function (IS_MAC) {\n"
    + slice_between(
        read("hotkeys.js"),
        "  function normalizeEvent(e) {",
        "  // Render a combo into a key-cap",
    )
    + "  return { normalizeEvent: normalizeEvent, codeDigitCombo: codeDigitCombo,"
    " keyupBaseKey: keyupBaseKey, comboTokens: comboTokens };\n};\n"
    "var MAC = makeHotkeys(true), PC = makeHotkeys(false);\n"
)

_ROW_MARKERS = "[{start: 0, end: 10}, {start: 5, end: 8}, {start: 10, end: 12}, {start: 6, end: 7}]"
_ZONE_EVENTS = """[
  {participant: "P01", start: 10, end: 12},
  {participant: "P02", start: 15, end: 16},
  {participant: "P03", start: 100, end: 101},
  {participant: "P01", start: 103, end: 104, rawStart: 113, rawEnd: 114}
]"""
_ZONE_SUMMARY = (
    "computeConvergenceZones(%s, %d, %d).map(function (z) {"
    " return [z.start, z.end, z.participants.sort(), z.events.length]; })"
)

_REASONS = slice_between(
    read("transcripts-batch.js"),
    "  function _reasonSuffix(job) {",
    "  function _clipMarksToast(",
)

PAGE_CASES: Cases = {
    # A failed clip must not hide whose text was left out.
    "batch_reasons_keep_both": (
        '_reasonSuffix({error: "No video for P02", notice: "Text left out for P01."})',
        ". No video for P02. Text left out for P01",
    ),
    "batch_reasons_none": ("_reasonSuffix({})", ""),
    # Composer lanes: greedy rows, overflow shares the last row.
    "rows_overflow_collapses_onto_last": (
        f"assignRows({_ROW_MARKERS}, 2).map(function (m) {{ return [m.start, m._row]; }})",
        [[0, 0], [5, 1], [6, 1], [10, 0]],
    ),
    "rows_reuse_a_row_that_just_ended": (
        (
            "assignRows([{start: 0, end: 5}, {start: 5, end: 9}], 3)"
            ".map(function (m) { return m._row; })"
        ),
        [0, 0],
    ),
    "rows_leave_the_input_order_alone": (
        (
            "(function () { var input = [{start: 9, end: 10}, {start: 1, end: 2}];"
            " assignRows(input, 2); return input[0].start; })()"
        ),
        9,
    ),
    # Convergence: events from enough participants inside the window form a zone.
    "zones_split_when_farther_than_window": (
        _ZONE_SUMMARY % (_ZONE_EVENTS, 10, 2),
        [[10, 16, ["P01", "P02"], 2], [100, 104, ["P01", "P03"], 2]],
    ),
    "zones_need_distinct_participants": (_ZONE_SUMMARY % (_ZONE_EVENTS, 10, 3), []),
    "zones_same_participant_twice_is_not_convergence": (
        _ZONE_SUMMARY
        % (
            (
                '[{participant: "P01", start: 10, end: 11},'
                ' {participant: "P01", start: 12, end: 13}]'
            ),
            10,
            2,
        ),
        [],
    ),
    "zones_empty_input": ("computeConvergenceZones([], 10, 2)", []),
    "zone_strength_falls_with_spread": (
        f"Math.round(computeConvergenceZones({_ZONE_EVENTS}, 10, 2)[0].strength * 1e4)",
        5333,
    ),
    "zone_raw_times_use_unshifted_medians": (
        (
            f"(function () {{ var z = computeConvergenceZones({_ZONE_EVENTS}, 10, 2)[1];"
            " return [z.rawStart, z.rawEnd]; })()"
        ),
        [106.5, 107.5],
    ),
    "duration_keeps_a_floor": ("computeDuration([])", 60),
    "duration_uses_the_later_raw_end": (
        "computeDuration([{end: 100, rawEnd: 200}])",
        210,
    ),
    # Hotkeys: letters uppercase with explicit Shift; Mod is Cmd or Ctrl.
    "mac_cmd_letter": ('MAC.normalizeEvent({key: "a", metaKey: true})', "Mod+A"),
    "pc_ctrl_letter": ('PC.normalizeEvent({key: "s", ctrlKey: true})', "Mod+S"),
    "mac_ctrl_is_its_own_modifier": (
        'MAC.normalizeEvent({key: "s", ctrlKey: true})',
        "Ctrl+S",
    ),
    "shift_letter": ('MAC.normalizeEvent({key: "A", shiftKey: true})', "Shift+A"),
    "shifted_punctuation_is_its_own_key": (
        'MAC.normalizeEvent({key: "?", code: "Slash", shiftKey: true})',
        "?",
    ),
    "shifted_digit_maps_by_code": (
        'MAC.normalizeEvent({key: "!", code: "Digit1", shiftKey: true})',
        "Shift+1",
    ),
    "shifted_comma_maps_by_code": (
        'MAC.normalizeEvent({key: ";", code: "Comma", shiftKey: true})',
        "Shift+,",
    ),
    "space": ('MAC.normalizeEvent({key: " "})', "Space"),
    "named_key_keeps_shift": (
        'MAC.normalizeEvent({key: "ArrowLeft", shiftKey: true})',
        "Shift+ArrowLeft",
    ),
    "escape_is_reserved": ('MAC.normalizeEvent({key: "Escape"})', None),
    "dead_key_ignored": ('MAC.normalizeEvent({key: "Dead"})', None),
    "bare_modifier_ignored": ('MAC.normalizeEvent({key: "Shift"})', None),
    # ISO layouts type brackets with Option or AltGr; those modifiers drop.
    "mac_option_punctuation": ('MAC.normalizeEvent({key: "[", altKey: true})', "["),
    "pc_altgr_punctuation": (
        'PC.normalizeEvent({key: "[", ctrlKey: true, altKey: true})',
        "[",
    ),
    "alt_digit_keeps_alt": ('MAC.normalizeEvent({key: "1", altKey: true})', "Alt+1"),
    "azerty_digit_row": ('MAC.codeDigitCombo({key: "&", code: "Digit1"})', "1"),
    "digit_already_matched": ('MAC.codeDigitCombo({key: "1", code: "Digit1"})', None),
    "shifted_digit_has_no_second_lookup": (
        'MAC.codeDigitCombo({key: "!", code: "Digit1", shiftKey: true})',
        None,
    ),
    # keyup must name the same base key keydown did, or a held key leaks.
    "keyup_space": ('MAC.keyupBaseKey({key: " "})', "SPACE"),
    "keyup_letter": ('MAC.keyupBaseKey({key: "a", code: "KeyA"})', "A"),
    "keyup_shifted_comma": ('MAC.keyupBaseKey({key: "<", code: "Comma"})', ","),
    "keyup_shifted_digit": ('MAC.keyupBaseKey({key: "!", code: "Digit1"})', "1"),
    "keyup_named_key": ('MAC.keyupBaseKey({key: "ArrowLeft"})', "ArrowLeft"),
    "mac_keycap_glyphs": ('MAC.comboTokens("Mod+Shift+A")', ["⌘", "⇧", "A"]),
    "pc_keycap_words": ('PC.comboTokens("Mod+Shift+A")', ["Ctrl", "Shift", "A"]),
    "keycap_arrow_glyph": ('PC.comboTokens("Alt+ArrowLeft")', ["Alt", "←"]),
}


@cache
def _page_results() -> dict[str, Any]:
    sources = [read("utils.js"), _ASSIGN_ROWS, _ZONES, _HOTKEYS, _REASONS]
    return _run(sources, PAGE_CASES)


@pytest.mark.parametrize("name", list(PAGE_CASES))
def test_page_helper(name):
    assert _page_results()[name] == PAGE_CASES[name][1]


# ---- readPanel (screenspace-params.js) ----

# Stub rows: r(param, {type, value}, hidden) as the page tags them.
_PANEL = """
var ROWS = [], state = { tools: { shape: {
  params: { properties: {
    scale_min: { type: "number", default: 0.9 },
    scale_steps: { type: "integer", default: 3 },
    min_hold: { type: "number", default: 0 },
    region_box: { type: "object" }
  } },
  ui: { scale_min: { scale: 100 }, target_value: { default: null } }
} } };
globalThis.qsa = function () { return ROWS; };
function r(name, control, hidden) {
  return {
    getAttribute: function () { return name; },
    querySelector: function () { return control; },
    closest: function (sel) { return sel === ".param-row.hidden" && hidden ? this : null; }
  };
}
function panel() {
  ROWS = Array.prototype.slice.call(arguments);
  return readPanel("shape");
}
""" + slice_between(
    read("screenspace-params.js"),
    "  function paramSpec(",
    "  // ---- Advanced section ----",
)

PANEL_CASES: Cases = {
    "scaled_to_stored_units": (
        'panel(r("scale_min", {type: "range", value: "75"}))',
        {"scale_min": 0.75},
    ),
    "blank_number_is_the_default": (
        'panel(r("scale_min", {type: "number", value: ""}))',
        {"scale_min": 0.9},
    ),
    "blank_without_a_default_is_left_out": (
        'panel(r("target_value", {type: "number", value: ""}))',
        {},
    ),
    "integers_stay_whole": (
        'panel(r("scale_steps", {type: "number", value: "4.7"}))',
        {"scale_steps": 4},
    ),
    "checkbox": (
        'panel(r("exact", {type: "checkbox", checked: false, value: "on"}))',
        {"exact": False},
    ),
    "hidden_row_is_skipped": (
        'panel(r("scale_steps", {type: "number", value: "4"}, true))',
        {},
    ),
    "no_effect_default_is_left_out": (
        'panel(r("min_hold", {type: "number", value: "0"}))',
        {},
    ),
    "same_setting_changed_is_sent": (
        'panel(r("min_hold", {type: "number", value: "1.5"}))',
        {"min_hold": 1.5},
    ),
    "blank_text_is_left_out": ('panel(r("label", {type: "text", value: " "}))', {}),
    "object_settings_are_not_read": (
        'panel(r("region_box", {type: "number", value: "3"}))',
        {},
    ),
}


@cache
def _panel_results() -> dict[str, Any]:
    return _run([read("utils.js"), _PANEL], PANEL_CASES)


@pytest.mark.parametrize("name", list(PANEL_CASES))
def test_read_panel(name):
    assert _panel_results()[name] == PANEL_CASES[name][1]
