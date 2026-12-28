"""Reduce motion reaches every page through one attribute and one CSS rule."""

import json
import re
from pathlib import Path

import pytest

from _frontend_source import NODE, node_eval, slice_between

WEB = Path(__file__).resolve().parent.parent / "assets" / "web"


def _read(name: str) -> str:
    return (WEB / name).read_text(encoding="utf-8")


def test_every_page_starts_with_the_stored_choice() -> None:
    """The scripts that run before the first paint read what utils.js stores."""
    for name in ("_head.html", "boot.html", "utils.js"):
        source = _read(name)
        assert "clipgen-motion" in source, name
        assert "(prefers-reduced-motion: reduce)" in source, name
        assert "data-motion" in source, name


def test_one_rule_stops_motion() -> None:
    """Page CSS keys on the attribute, since a media query misses the setting."""
    tokens = _read("tokens.css")
    rule = re.search(r'html\[data-motion="reduce"\] \*,.*?\{(.*?)\}', tokens, re.DOTALL)
    assert rule
    for line in (
        "transition: none !important",
        "animation-duration: 0.01ms !important",
        "animation-iteration-count: 1 !important",
    ):
        assert line in rule.group(1)
    assert 'html[data-motion="reduce"]::view-transition-old(*)' in tokens
    for path in [*WEB.glob("*.css"), *WEB.glob("*.html")]:
        source = path.read_text(encoding="utf-8")
        assert "@media (prefers-reduced-motion" not in source, path.name
        # CSS cannot stop SVG's own animation elements.
        assert "<animate" not in source, path.name


def test_only_utils_asks_the_system() -> None:
    for path in WEB.glob("*.js"):
        if path.name != "utils.js":
            source = path.read_text(encoding="utf-8")
            assert "prefers-reduced-motion: reduce" not in source, path.name


def test_looping_previews_can_rest() -> None:
    """A loop added outside loopPreview would ignore the setting."""
    for name in ("gallery.js", "viewer.js"):
        for line in _read(name).splitlines():
            if "createLoopVideo(" in line and "var video" not in line:
                assert "loopPreview(createLoopVideo(" in line, line.strip()


# Just enough page for the viewer's list; `made` records each preview's file and tag.
_LIST_STUBS = r"""
var made = [];
var el = function (tag) {
  return { tag: tag, dataset: {}, appendChild: function (child) {
    if (child.src) made.push([child.src, child.tag]);
  } };
};
var list = el("div"), state = {};
var qs = function () { return list; };
var document = {
  createElement: el, createDocumentFragment: function () { return el("div"); },
};
var loopPreview = function (media) { return media; };
var lazyLoopVideo = function (src) { return { tag: "video", src: src }; };
var isVideoLoop = function (file) { return /\.webm$/.test(file); };
var formatTime = String, markerTypeClass = String;
var _ensureArtifactListDelegation = String, initClipThumbnails = String;
var orderedArtifactsForList = function () {
  return ["a.gif", "b.webp", "c.webm"].map(function (file) {
    return { type: "gif", file: file };
  });
};
"""


@pytest.mark.skipif(NODE is None, reason="node not installed")
def test_viewer_list_plays_webm_as_video() -> None:
    """An <img> cannot show a WebM file."""
    viewer = _read("viewer.js")
    snippet = slice_between(
        viewer, "function renderListImpl(", "function updateListVisibility("
    ) + slice_between(viewer, "function appendStillPreview(", "function showDetail(")
    probe = """
var updateListVisibility = String;
renderListImpl();
console.log(JSON.stringify(made));
"""
    assert json.loads(node_eval(snippet, probe, _LIST_STUBS)[0]) == [
        ["a.gif", "img"],
        ["b.webp", "img"],
        ["c.webm", "video"],
    ]


def test_settings_offers_two_choices() -> None:
    source = _read("settings-modal.js")
    row = source[source.index('name: "REDUCE_MOTION"') :]
    row = row[: row.index("default:")]
    assert "key: MOTION_STORAGE_KEY, apply: applyMotion" in row
    assert 'options: ["system", "on"]' in row
