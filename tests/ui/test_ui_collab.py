"""Two browsers in one study: presence and live sync, end to end.

Each person is a separate browser context (its own cookies and storage) at a
different window size, both on the session's live server with sharing forced
on for the test. Kept apart from the six click-through journeys on purpose:
those are capped, and this needs two pages at once.

Same double opt-in as the smoke: ``norecursedirs`` excludes the directory and
the module gate below refuses to run without ``CLIPGEN_UI_CHECK=1``.
"""

import json
import os
import urllib.request
from typing import Any

import pytest

if os.environ.get("CLIPGEN_UI_CHECK") != "1":
    pytest.skip(
        "The UI collaboration harness is opt-in. Run the /ui-check skill, or:\n"
        "  CLIPGEN_UI_CHECK=1 uv run --extra dev --extra ui pytest "
        "-c tests/pytest.ini tests/ui/test_ui_collab.py -p no:randomly",
        allow_module_level=True,
    )

import _ui_fixtures
import _ui_pages
import _ui_session
from _ui_pages import PageLog
from _ui_server import LiveServer

import collab
import config
import manifest

pytestmark = pytest.mark.ui

_WAIT_MS = 15_000
_PEOPLE = {
    "anna": {"id": "00000000000000aa", "name": "Anna Lind", "hue": 210},
    "ben": {"id": "00000000000000bb", "name": "Ben Karlsson", "hue": 30},
}
# The fixture's third line is unmarked, so marking it is a visible change.
_MARK_DOT = '#segmentList .segment-row[data-index="2"] .segment-mark'


def _api(live: LiveServer, path: str, method: str = "GET") -> Any:
    request = urllib.request.Request(live.origin + path, method=method)
    with urllib.request.urlopen(request, timeout=10) as reply:
        return json.loads(reply.read())


@pytest.fixture
def shared(live_server: LiveServer) -> Any:
    """Sharing on for one test; marks it made are removed afterwards."""
    before = {m["id"] for m in _api(live_server, "/transcripts/api/marks")["marks"]}
    with pytest.MonkeyPatch.context() as mp:
        mp.setattr(config, "COLLAB_FORCED", True)
        yield live_server
        collab.stop()
    for mark in _api(live_server, "/transcripts/api/marks")["marks"]:
        if mark["id"] not in before:
            _api(live_server, f"/transcripts/api/marks/{mark['id']}", "DELETE")
    manifest.save_manifest_section("comments", None)


def _open(
    browser: Any,
    live: LiveServer,
    who: str,
    viewport: dict[str, int],
    path: str = "/transcripts/#P01",
    ready: str = "#segmentList .segment-row",
) -> Any:
    context = _ui_session.new_context(browser, viewport=viewport)
    context.add_init_script(
        "localStorage.setItem('clipgen-collab', "
        + json.dumps(json.dumps(_PEOPLE[who]))
        + ");"
    )
    page = context.new_page()
    log = PageLog()
    _ui_pages.wire_listeners(page, log)
    page.goto(f"{live.origin}{path}")
    page.wait_for_selector(ready, timeout=_WAIT_MS)
    return context, page, log


def test_two_people_see_each_other_and_a_mark_travels(
    shared: LiveServer, browser: Any
) -> None:
    anna_ctx, anna, anna_log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}
    )
    ben_ctx, ben, ben_log = _open(
        browser, shared, "ben", {"width": 1024, "height": 700}
    )
    try:
        for page in (anna, ben):
            page.wait_for_function(
                "() => window.ClipgenCollab && window.ClipgenCollab.others().length === 1",
                timeout=_WAIT_MS,
            )
        # Each top bar shows the other person, and where they are.
        tooltip = anna.get_attribute(".collab-avatars .collab-avatar", "data-tooltip")
        assert tooltip.startswith("Ben Karlsson — Transcripts · P01")
        assert ben.inner_text(".collab-avatars .collab-avatar") == "AL"

        assert "marked" not in (ben.get_attribute(_MARK_DOT, "class") or "")
        anna.click(_MARK_DOT)
        # No reload, no poll: the change notice makes the other page refetch.
        ben.wait_for_selector(_MARK_DOT + ".marked", timeout=_WAIT_MS)

        anna.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-anna.png"))
        ben.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-ben.png"))
    finally:
        anna_ctx.close()
        ben_ctx.close()
    assert not anna_log.fatal, anna_log.fatal
    assert not ben_log.fatal, ben_log.fatal


def test_ghosts_show_where_the_other_person_is_and_q_hides_them(
    shared: LiveServer, browser: Any
) -> None:
    anna_ctx, anna, anna_log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}
    )
    ben_ctx, ben, ben_log = _open(
        browser, shared, "ben", {"width": 1024, "height": 700}
    )
    tag = '#segmentList .segment-row[data-index="1"] .collab-ghost-tag'
    try:
        for page in (anna, ben):
            page.wait_for_function(
                "() => window.ClipgenCollab && window.ClipgenCollab.others().length === 1",
                timeout=_WAIT_MS,
            )
        # Anna seeks to the second line; Ben sees her on it.
        anna.click('#segmentList .segment-row[data-index="1"] .segment-timestamp')
        ben.wait_for_selector(tag, timeout=_WAIT_MS)
        assert ben.get_attribute(tag, "data-tooltip") == "Anna Lind is here"
        # Both pills show a dot for the other person on this participant.
        assert ben.locator('.pill-wrap[data-pid="P01"] .collab-pill-dot').count() == 1

        # Q and the Collaborators button hide ghosts and comments here only.
        chip = '#segmentList .segment-row[data-index="1"] .segment-comment'
        assert ben.get_attribute("#collabToggle", "aria-pressed") == "true"
        ben.keyboard.press("q")
        ben.wait_for_selector('#collabToggle[aria-pressed="false"]', timeout=_WAIT_MS)
        assert not ben.is_visible(tag)
        assert ben.locator("html[data-collab-comments-off]").count() == 1
        ben.click("#collabToggle")
        ben.wait_for_selector('#collabToggle[aria-pressed="true"]', timeout=_WAIT_MS)
        assert ben.is_visible(tag)
        # The fly-out bubbles toggle one layer each.
        ben.hover("#collabToggle")
        ben.wait_for_selector("#commentsToggle", state="visible", timeout=_WAIT_MS)
        ben.wait_for_timeout(300)
        ben.screenshot(
            path=str(_ui_fixtures.SHOT_DIR / "collab-toggle-flyout.png"),
            clip={"x": 1024 - 260, "y": 0, "width": 260, "height": 140},
        )
        ben.click("#commentsToggle")
        ben.wait_for_selector('#commentsToggle[aria-pressed="false"]', timeout=_WAIT_MS)
        assert ben.is_visible(tag)
        ben.hover(chip.replace(" .segment-comment", ""))
        assert not ben.is_visible(chip)
        ben.hover("#collabToggle")
        ben.click("#commentsToggle")
        ben.click("#ghostToggle")
        ben.wait_for_selector('#ghostToggle[aria-pressed="false"]', timeout=_WAIT_MS)
        assert not ben.is_visible(tag)
        assert ben.get_attribute("#collabToggle", "aria-pressed") == "true"
        ben.click("#ghostToggle")
        ben.wait_for_selector('#ghostToggle[aria-pressed="true"]', timeout=_WAIT_MS)
        ben.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-ghosts.png"))
    finally:
        anna_ctx.close()
        ben_ctx.close()
    assert not anna_log.fatal, anna_log.fatal
    assert not ben_log.fatal, ben_log.fatal


def test_following_someone_goes_where_they_go(shared: LiveServer, browser: Any) -> None:
    anna_ctx, anna, anna_log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}
    )
    ben_ctx, ben, ben_log = _open(
        browser, shared, "ben", {"width": 1024, "height": 700}
    )
    try:
        for page in (anna, ben):
            page.wait_for_function(
                "() => window.ClipgenCollab && window.ClipgenCollab.others().length === 1",
                timeout=_WAIT_MS,
            )
        # Ben clicks Anna's avatar: a banner says so, and he stays on this page.
        ben.click(".collab-avatars .collab-avatar")
        ben.wait_for_selector(".collab-follow-banner:not(.hidden)", timeout=_WAIT_MS)
        assert ben.inner_text(".collab-follow-who") == "Following Anna Lind"

        # Anna opens the other participant; Ben's page follows without a click.
        anna.click('.pill-wrap[data-pid="P02"] .pill')
        ben.wait_for_function(
            "() => window.ClipgenCollab.context().pid === 'P02'", timeout=_WAIT_MS
        )
        ben.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-follow.png"))

        # Stop ends it: Anna moving on no longer moves Ben.
        ben.click(".collab-follow-banner button")
        ben.wait_for_selector(".collab-follow-banner", state="hidden", timeout=_WAIT_MS)
        anna.click('.pill-wrap[data-pid="P01"] .pill')
        anna.wait_for_function(
            "() => window.ClipgenCollab.context().pid === 'P01'", timeout=_WAIT_MS
        )
        ben.wait_for_timeout(600)
        assert ben.evaluate("() => window.ClipgenCollab.context().pid") == "P02"
    finally:
        anna_ctx.close()
        ben_ctx.close()
    assert not anna_log.fatal, anna_log.fatal
    assert not ben_log.fatal, ben_log.fatal


def test_a_cursor_lands_on_the_same_line_in_a_smaller_window(
    shared: LiveServer, browser: Any
) -> None:
    anna_ctx, anna, anna_log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}
    )
    ben_ctx, ben, ben_log = _open(
        browser, shared, "ben", {"width": 1024, "height": 700}
    )
    line = '#segmentList .segment-row[data-index="2"]'
    try:
        for page in (anna, ben):
            page.wait_for_function(
                "() => window.ClipgenCollab && window.ClipgenCollab.others().length === 1",
                timeout=_WAIT_MS,
            )
        # The same line sits at different pixels in the two windows.
        there = anna.locator(line + " .segment-text").bounding_box()
        here = ben.locator(line).bounding_box()
        assert there and here
        assert abs(there["x"] - here["x"]) > 50
        anna.mouse.move(there["x"] + 20, there["y"] + there["height"] / 2)
        anna.mouse.move(there["x"] + 30, there["y"] + there["height"] / 2)
        ben.wait_for_selector(".collab-cursor:not(.is-hidden)", timeout=_WAIT_MS)
        ben.wait_for_function(
            """(line) => {
              const cursor = document.querySelector('.collab-cursor');
              const row = document.querySelector(line).getBoundingClientRect();
              const at = new DOMMatrix(getComputedStyle(cursor).transform);
              return at.m41 >= row.left && at.m41 <= row.right
                && at.m42 >= row.top && at.m42 <= row.bottom;
            }""",
            arg=line,
            timeout=_WAIT_MS,
        )
        assert ben.inner_text(".collab-cursor-name") == "Anna Lind"
        ben.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-cursor.png"))

        # Leaving the window takes the cursor away.
        anna.mouse.move(-1, -1)
        anna.evaluate("() => window.dispatchEvent(new Event('blur'))")
        ben.wait_for_selector(".collab-cursor", state="detached", timeout=_WAIT_MS)
    finally:
        anna_ctx.close()
        ben_ctx.close()
    assert not anna_log.fatal, anna_log.fatal
    assert not ben_log.fatal, ben_log.fatal


_COMMENT_BTN = '#segmentList .segment-row[data-index="1"] .segment-comment'


def test_a_comment_thread_travels_both_ways(shared: LiveServer, browser: Any) -> None:
    anna_ctx, anna, anna_log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}
    )
    ben_ctx, ben, ben_log = _open(
        browser, shared, "ben", {"width": 1024, "height": 700}
    )
    try:
        # Every line's comment button is a Tab stop when the line's time is one.
        anna.wait_for_selector(_COMMENT_BTN)
        stops = """() => [...document.querySelectorAll('#segmentList .segment-row')].map(
            r => [r.querySelector('.segment-timestamp').tabIndex,
                  r.querySelector('.segment-comment').tabIndex])"""
        for _ in range(2):
            pairs = anna.evaluate(stops)
            assert [0, 0] in pairs and all(a == b for a, b in pairs), pairs
            anna.evaluate("() => window.ClipgenTranscripts.loadTranscript('P01')")
            anna.wait_for_timeout(400)

        anna.click(_COMMENT_BTN)
        anna.fill(".collab-compose-input", "Why here?")
        anna.click(".collab-compose button[type=submit]")

        # Ben's line grows a count without a reload, and the thread opens on it.
        ben.wait_for_selector(_COMMENT_BTN + ".has-comments", timeout=_WAIT_MS)
        # His Activity button lights up and names what happened.
        ben.wait_for_selector("#activityBtn.has-badge", timeout=_WAIT_MS)
        ben.click("#activityBtn")
        ben.wait_for_selector(".collab-feed-row.is-unread", timeout=_WAIT_MS)
        assert ben.inner_text(".collab-feed-row.is-unread .collab-feed-what") == (
            "Anna Lind commented on P01 \u00b7 0:02"
        )
        ben.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-feed.png"))
        ben.keyboard.press("Escape")
        ben.click(_COMMENT_BTN)
        ben.wait_for_selector(".collab-comment-body", timeout=_WAIT_MS)
        assert ben.inner_text(".collab-comment-body") == "Why here?"
        assert ben.inner_text(".collab-comment-author") == "Anna Lind"
        ben.fill(".collab-compose-input", "Wrong page.")
        ben.click(".collab-compose button[type=submit]")

        # Anna's open thread shows the reply as it lands.
        anna.wait_for_function(
            "() => document.querySelectorAll('.collab-comment-body').length === 2",
            timeout=_WAIT_MS,
        )
        assert anna.inner_text(_COMMENT_BTN + " .collab-count") == "2"
        # Only your own comment offers Edit and Delete.
        actions = anna.locator(".collab-comment").nth(1).locator(".collab-link-btn")
        assert actions.all_inner_texts() == ["Copy link"]

        anna.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-thread.png"))
        # The page-level list shows the thread and jumps back to it.
        anna.keyboard.press("Escape")
        anna.click("#collabCommentsBtn")
        assert "Why here?" in anna.inner_text(".collab-list-item")
        anna.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-thread-list.png"))
    finally:
        anna_ctx.close()
        ben_ctx.close()
    assert not anna_log.fatal, anna_log.fatal
    assert not ben_log.fatal, ben_log.fatal


def test_the_comment_cursor_opens_a_thread_instead_of_seeking(
    shared: LiveServer, browser: Any
) -> None:
    ctx, page, log = _open(browser, shared, "anna", {"width": 1280, "height": 800})
    row = '#segmentList .segment-row[data-index="2"]'
    try:
        # The button sits beside "?"; Shift+M arms the same mode.
        assert page.evaluate(
            "() => document.getElementById('collabCommentModeBtn').nextElementSibling"
            ".hasAttribute('data-hotkeys-help')"
        )
        page.keyboard.press("Shift+M")
        page.wait_for_selector("html[data-collab-commenting]", timeout=_WAIT_MS)
        page.hover(row + " .segment-text")
        page.wait_for_selector(row + ".collab-comment-hover", timeout=_WAIT_MS)
        page.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-comment-cursor.png"))
        page.click(row + " .segment-text")
        page.wait_for_selector(".collab-thread", timeout=_WAIT_MS)
        # One-shot, and the row's own click (a seek) never ran.
        assert page.locator("html[data-collab-commenting]").count() == 0
        assert "active" not in (page.get_attribute(row, "class") or "")
        page.fill(".collab-compose-input", "Cursor note.")
        page.click(".collab-compose button[type=submit]")
        page.wait_for_selector(row + " .segment-comment.has-comments", timeout=_WAIT_MS)
        # The button arms and Escape disarms.
        page.keyboard.press("Escape")
        page.click("#collabCommentModeBtn")
        assert page.get_attribute("#collabCommentModeBtn", "aria-pressed") == "true"
        page.keyboard.press("Escape")
        page.wait_for_selector(
            '#collabCommentModeBtn[aria-pressed="false"]', timeout=_WAIT_MS
        )
    finally:
        ctx.close()
    assert not log.fatal, log.fatal


_FRAME_READY = (
    "() => { var S = window.ClipgenScreenspace; var c = document.getElementById("
    "'overlayCanvas'); return S && S.state.videoInfo && c && c.offsetWidth > 0; }"
)


def test_screenspace_frame_and_result_comments_reach_the_other_browser(
    shared: LiveServer, browser: Any
) -> None:
    where = {"path": "/screenspace/#P01", "ready": "#frameContainer"}
    anna_ctx, anna, anna_log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}, **where
    )
    ben_ctx, ben, ben_log = _open(
        browser, shared, "ben", {"width": 1280, "height": 800}, **where
    )
    try:
        for page in (anna, ben):
            page.wait_for_function(_FRAME_READY, timeout=_WAIT_MS)
        # A frame point: the press never reaches the region editor.
        regions_before = anna.evaluate(
            "() => Object.keys(window.ClipgenScreenspace.state.regions || {}).length"
        )
        anna.keyboard.press("Shift+M")
        box = anna.locator("#overlayCanvas").bounding_box()
        assert box is not None
        # High in the frame: lower down, the tool panel can cover the canvas.
        anna.mouse.click(box["x"] + box["width"] * 0.6, box["y"] + box["height"] * 0.2)
        anna.wait_for_selector(".collab-thread", timeout=_WAIT_MS)
        assert anna.locator(".collab-comment-points .is-draft").count() == 1
        anna.fill(".collab-compose-input", "This button.")
        anna.click(".collab-compose button[type=submit]")
        anna.wait_for_selector(".collab-comment-body", timeout=_WAIT_MS)
        assert (
            anna.evaluate(
                "() => Object.keys(window.ClipgenScreenspace.state.regions || {}).length"
            )
            == regions_before
        )
        anna.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-frame-comment.png"))
        anna.keyboard.press("Escape")

        # Ben sees it on his timeline and on the frame at the same time.
        ben.wait_for_selector(
            ".collab-comment-rail .collab-comment-marker", timeout=_WAIT_MS
        )
        ben.wait_for_selector(
            ".collab-comment-points .collab-comment-marker", timeout=_WAIT_MS
        )
        ben.click(".collab-comment-rail .collab-comment-marker")
        ben.wait_for_selector(".collab-comment-body", timeout=_WAIT_MS)
        assert ben.inner_text(".collab-comment-body") == "This button."
        ben.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-timeline-comment.png"))
        ben.keyboard.press("Escape")

        # A result row, through the cursor; Ben's row grows a badge.
        anna.click('.rp-tab[data-tab="queue"]')
        anna.click("#taskList .task-card")
        anna.wait_for_selector("#resultsList .result-row", timeout=_WAIT_MS)
        anna.keyboard.press("Shift+M")
        anna.locator("#resultsList .result-row").first.click()
        anna.wait_for_selector(".collab-thread", timeout=_WAIT_MS)
        anna.fill(".collab-compose-input", "Missed a change here.")
        anna.click(".collab-compose button[type=submit]")
        anna.wait_for_selector(".collab-comment-body", timeout=_WAIT_MS)
        anna.keyboard.press("Escape")
        ben.click('.rp-tab[data-tab="queue"]')
        ben.click("#taskList .task-card")
        ben.wait_for_selector(
            "#resultsList .result-row .collab-comment-badge.has-comments",
            timeout=_WAIT_MS,
        )
        # The result's time also lands on the timeline.
        ben.wait_for_function(
            "() => document.querySelectorAll('.collab-comment-rail "
            ".collab-comment-marker').length === 2",
            timeout=_WAIT_MS,
        )
    finally:
        anna_ctx.close()
        ben_ctx.close()
    assert not anna_log.fatal, anna_log.fatal
    assert not ben_log.fatal, ben_log.fatal


def _post(live: LiveServer, path: str, body: dict[str, Any]) -> Any:
    request = urllib.request.Request(
        live.origin + path,
        data=json.dumps(body).encode(),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=10) as reply:
        return json.loads(reply.read())


def test_studio_stash_and_clip_comments(shared: LiveServer, browser: Any) -> None:
    # Studio queues cut clips at load; the click below would then unqueue the cell.
    manifest.save_manifest_section("clips", None)
    item = {"participant": "P01", "row": 6, "segIdx": 0, "start": 1, "end": 4}
    stash = _post(shared, "/studio/api/stashes", {"items": [item], "name": "Best bits"})
    stash_id = stash["stash"]["id"]
    card = f'.stash-card[data-stash-id="{stash_id}"]'
    where = {"path": "/studio/", "ready": card}
    anna_ctx, anna, anna_log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}, **where
    )
    ben_ctx, ben, ben_log = _open(
        browser, shared, "ben", {"width": 1280, "height": 800}, **where
    )
    try:
        # A click on the stash would recall it; the cursor opens a thread instead.
        anna.keyboard.press("Shift+M")
        anna.click(card + " .stash-card-info")
        anna.wait_for_selector(".collab-thread", timeout=_WAIT_MS)
        anna.fill(".collab-compose-input", "Use this one.")
        anna.click(".collab-compose button[type=submit]")
        anna.wait_for_selector(".collab-comment-body", timeout=_WAIT_MS)
        anna.keyboard.press("Escape")
        ben.wait_for_selector(
            card + " .collab-comment-badge.has-comments", timeout=_WAIT_MS
        )
        ben.click(card + " .collab-comment-badge")
        ben.wait_for_selector(".collab-comment-body", timeout=_WAIT_MS)
        assert ben.inner_text(".collab-comment-body") == "Use this one."
        ben.keyboard.press("Escape")

        # A queue card's thread follows its clip.
        anna.click('#sheetGrid .ts-cell.valid-ts[data-row="6"][data-participant="P01"]')
        queue_card = "#artifactsList .queue-card[data-clip-key]"
        anna.wait_for_selector(queue_card, timeout=_WAIT_MS)
        assert anna.get_attribute(queue_card, "data-clip-key") == "sheet:6:P01:0"
        anna.keyboard.press("Shift+M")
        anna.click(queue_card + " .queue-card-meta")
        anna.wait_for_selector(".collab-thread", timeout=_WAIT_MS)
        anna.fill(".collab-compose-input", "Trim the start.")
        anna.click(".collab-compose button[type=submit]")
        anna.wait_for_selector(
            queue_card + " .collab-comment-badge.has-comments", timeout=_WAIT_MS
        )
        anna.keyboard.press("Escape")
        anna.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-studio-comments.png"))
        # The Studio list shows both threads.
        anna.click("#collabCommentsBtn")
        assert anna.locator(".collab-list-item").count() == 2
    finally:
        anna_ctx.close()
        ben_ctx.close()
        _post(shared, "/studio/api/stashes", {"action": "delete", "id": stash_id})
    assert not anna_log.fatal, anna_log.fatal
    assert not ben_log.fatal, ben_log.fatal


_BAR_ORDER = (
    "() => { var list = document.getElementById('collabCommentsBtn');"
    " var mode = list && list.nextElementSibling;"
    " var help = mode && mode.nextElementSibling;"
    " return [list && list.className, mode && mode.id,"
    " help && help.hasAttribute('data-hotkeys-help')]; }"
)


@pytest.mark.parametrize("name", list(_ui_pages.PAGES))
def test_the_comment_bar_sits_before_help_on_every_page(
    shared: LiveServer, browser: Any, name: str
) -> None:
    fragment = _ui_pages.PAGES[name][0]
    where = {"path": f"/{name}/{fragment}", "ready": "[data-hotkeys-help]"}
    ctx, page, log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}, **where
    )
    try:
        if name == "overview":
            # No comment targets here yet, so no bar.
            assert (
                page.locator("#collabCommentsBtn, #collabCommentModeBtn").count() == 0
            )
            return
        page.wait_for_selector("#collabCommentModeBtn", timeout=_WAIT_MS)
        list_cls, mode_id, help_next = page.evaluate(_BAR_ORDER)
        assert mode_id == "collabCommentModeBtn"
        assert help_next is True
        assert "collab-bar-btn" in list_cls.split()
        assert (
            "collab-bar-btn"
            in (page.get_attribute("#collabCommentModeBtn", "class") or "").split()
        )
        bar = page.locator("#collabCommentModeBtn").locator("xpath=..")
        bar.screenshot(path=str(_ui_fixtures.SHOT_DIR / f"collab-bar-{name}.png"))
    finally:
        ctx.close()
    assert not log.fatal, log.fatal


_COMPOSER_READY = (
    "() => { var c = document.getElementById('coAnnotateCanvas');"
    " return c && c.offsetWidth > 0; }"
)


def test_composer_cut_and_frame_comments_reach_the_other_browser(
    shared: LiveServer, browser: Any
) -> None:
    where = {"path": "/composer/#P01", "ready": "#coCutList .co-cut-item"}
    anna_ctx, anna, anna_log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}, **where
    )
    ben_ctx, ben, ben_log = _open(
        browser, shared, "ben", {"width": 1280, "height": 800}, **where
    )
    cut = '#coCutList .co-cut-item[data-cut-id="ui-cut-1"]'
    try:
        # A cut row: the click would select and seek; the cursor opens a thread.
        anna.keyboard.press("Shift+M")
        anna.click(cut + " .co-cut-times")
        anna.wait_for_selector(".collab-thread", timeout=_WAIT_MS)
        anna.fill(".collab-compose-input", "Start a beat later.")
        anna.click(".collab-compose button[type=submit]")
        anna.wait_for_selector(".collab-comment-body", timeout=_WAIT_MS)
        anna.keyboard.press("Escape")
        ben.wait_for_selector(
            cut + " .collab-comment-badge.has-comments", timeout=_WAIT_MS
        )
        # The cut's start also lands on the timeline.
        ben.wait_for_selector(
            "#coTimelineWrapper .collab-comment-marker", timeout=_WAIT_MS
        )

        # A frame point never reaches the annotation tools.
        for page in (anna, ben):
            page.wait_for_function(_COMPOSER_READY, timeout=_WAIT_MS)
        annotations = anna.evaluate(
            "() => window.ClipgenComposer.state.annotations.length"
        )
        anna.keyboard.press("Shift+M")
        box = anna.locator("#coAnnotateCanvas").bounding_box()
        assert box is not None
        anna.mouse.click(box["x"] + box["width"] * 0.5, box["y"] + box["height"] * 0.3)
        anna.wait_for_selector(".collab-thread", timeout=_WAIT_MS)
        assert anna.locator(".collab-comment-points .is-draft").count() == 1
        anna.fill(".collab-compose-input", "This dialog.")
        anna.click(".collab-compose button[type=submit]")
        anna.wait_for_selector(".collab-comment-body", timeout=_WAIT_MS)
        anna.keyboard.press("Escape")
        assert (
            anna.evaluate("() => window.ClipgenComposer.state.annotations.length")
            == annotations
        )
        ben.wait_for_selector(
            ".collab-comment-points .collab-comment-marker", timeout=_WAIT_MS
        )
        ben.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-composer-comments.png"))
    finally:
        anna_ctx.close()
        ben_ctx.close()
    assert not anna_log.fatal, anna_log.fatal
    assert not ben_log.fatal, ben_log.fatal


def test_workflow_node_comments_reach_the_other_browser(
    shared: LiveServer, browser: Any
) -> None:
    node = '#wfWorld .wf-node[data-node-id="n1"]'
    where = {"path": "/workflows/", "ready": node}
    anna_ctx, anna, anna_log = _open(
        browser, shared, "anna", {"width": 1440, "height": 900}, **where
    )
    ben_ctx, ben, ben_log = _open(
        browser, shared, "ben", {"width": 1280, "height": 800}, **where
    )
    try:
        anna.keyboard.press("Shift+M")
        anna.click(node + " .wf-node-domain")
        anna.wait_for_selector(".collab-thread", timeout=_WAIT_MS)
        anna.fill(".collab-compose-input", "Which participant?")
        anna.click(".collab-compose button[type=submit]")
        anna.wait_for_selector(
            node + " .wf-node-title .collab-comment-badge.has-comments",
            timeout=_WAIT_MS,
        )
        anna.keyboard.press("Escape")
        badge = node + " .wf-node-title .collab-comment-badge.has-comments"
        ben.wait_for_selector(badge, timeout=_WAIT_MS)
        ben.click(badge)
        ben.wait_for_selector(".collab-comment-body", timeout=_WAIT_MS)
        assert ben.inner_text(".collab-comment-body") == "Which participant?"
        ben.screenshot(path=str(_ui_fixtures.SHOT_DIR / "collab-workflow-comments.png"))
    finally:
        anna_ctx.close()
        ben_ctx.close()
    assert not anna_log.fatal, anna_log.fatal
    assert not ben_log.fatal, ben_log.fatal


def test_a_solo_page_loads_nothing_collaborative(
    live_server: LiveServer, browser_context: Any
) -> None:
    page = browser_context.new_page()
    requested: list[str] = []
    page.on("request", lambda request: requested.append(request.url))
    try:
        page.goto(f"{live_server.origin}/transcripts/")
        page.wait_for_selector("#segmentList .segment-row", timeout=_WAIT_MS)
        assert page.evaluate("() => typeof window.ClipgenCollab") == "undefined"
        assert (
            page.evaluate("() => document.documentElement.hasAttribute('data-collab')")
            is False
        )
        assert not [url for url in requested if "collab" in url]
    finally:
        page.close()
