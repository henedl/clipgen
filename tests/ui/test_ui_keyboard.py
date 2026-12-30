"""Keyboard-only journeys: every action here once needed a mouse."""

from __future__ import annotations

from collections.abc import Generator
from contextlib import contextmanager
from typing import TYPE_CHECKING, Any

import _ui_fixtures
import _ui_pages
import pytest
from _ui_pages import PageLog

if TYPE_CHECKING:
    from _ui_server import LiveServer

pytestmark = pytest.mark.ui

_FOCUS = """() => {
  const e = document.activeElement, s = getComputedStyle(e);
  return { cls: e.className, text: e.textContent, tag: e.tagName, id: e.id,
           ring: s.outlineStyle === 'none' ? 0 : parseFloat(s.outlineWidth) };
}"""


@contextmanager
def _page(context: Any, live: LiveServer, name: str) -> Generator[Any]:
    log = PageLog()
    page = context.new_page()
    _ui_pages.wire_listeners(page, log)
    try:
        _ui_pages.open_and_settle(page, live.origin, name, log)
        yield page
    finally:
        page.screenshot(path=str(_ui_fixtures.SHOT_DIR / f"keyboard-{name}.png"))
        page.close()
    assert not log.fatal, log


def _tab_to(page: Any, selector: str, limit: int = 90) -> None:
    """Press Tab until the focused element matches."""
    for _ in range(limit):
        page.keyboard.press("Tab")
        if page.evaluate("s => document.activeElement.matches(s)", selector):
            return
    pytest.fail(f"Tab never reached {selector}")


def test_transcript_rows_and_top_bar(
    live_server: LiveServer, browser_context: Any
) -> None:
    with _page(browser_context, live_server, "transcripts") as page:
        # Space presses the focused top-bar button and leaves the video alone.
        _tab_to(page, "#themeToggle")
        assert page.evaluate(_FOCUS)["ring"] == 2
        page.keyboard.press("Space")
        assert page.evaluate("() => document.querySelector('#videoPlayer').paused")
        page.wait_for_selector('#themeToggle[aria-expanded="true"]')
        page.keyboard.press("Escape")

        # One row takes Tab; Down keeps the same button on the next line.
        assert page.locator('#segmentList .segment-mark[tabindex="0"]').count() == 1
        _tab_to(page, "#segmentList .segment-timestamp")
        row = "() => document.activeElement.closest('.segment-row').dataset.index"
        first = int(page.evaluate(row))
        page.keyboard.press("ArrowDown")
        assert int(page.evaluate(row)) == first + 1
        assert "segment-timestamp" in page.evaluate(_FOCUS)["cls"]
        page.keyboard.press("Enter")
        page.wait_for_function(
            "() => Math.abs(document.querySelector('#videoPlayer').currentTime"
            " - document.activeElement.closest('.segment-row').dataset.start) < 0.75"
        )
        page.evaluate("() => document.querySelector('#videoPlayer').pause()")

        # Escape and Enter return to the line, also after the reload.
        for key in ("Escape", "Enter"):
            page.keyboard.press("e")
            page.wait_for_selector(".segment-text-editing")
            with page.expect_response("**/api/transcript/*"):
                page.keyboard.press(key)
            page.wait_for_timeout(200)
            assert "segment-timestamp" in page.evaluate(_FOCUS)["cls"]
            assert int(page.evaluate(row)) == first + 1

        # Enter in the label field returns to the mark.
        page.keyboard.press("Shift+Tab")
        assert "segment-mark" in page.evaluate(_FOCUS)["cls"]
        if "marked" not in page.evaluate(_FOCUS)["cls"]:
            with page.expect_response("**/api/marks"):
                page.keyboard.press("Enter")
            page.wait_for_timeout(200)
        page.keyboard.press("Enter")
        _tab_to(page, ".mark-popover-label", 12)
        label = page.input_value(".mark-popover-label")
        page.keyboard.type("x")
        with page.expect_response("**/api/marks/*"):
            page.keyboard.press("Enter")
        assert "segment-mark" in page.evaluate(_FOCUS)["cls"]
        page.keyboard.press("Enter")
        _tab_to(page, ".mark-popover-label", 12)
        assert page.input_value(".mark-popover-label") != label
        page.fill(".mark-popover-label", label)
        page.keyboard.press("Enter")


def test_mouse_click_shows_no_outline(
    live_server: LiveServer, browser_context: Any
) -> None:
    with _page(browser_context, live_server, "transcripts") as page:
        page.click("#searchInput")
        focus = page.evaluate(_FOCUS)
        assert (focus["id"], focus["ring"]) == ("searchInput", 0)
        page.keyboard.press("Tab")
        assert page.evaluate(_FOCUS)["ring"] == 2
        # Space after clicking a line's time plays, even once another key was pressed.
        page.click(".segment-timestamp")
        page.evaluate(
            "() => document.activeElement.addEventListener('click', () => { window.pressed = true })"
        )
        page.keyboard.press("Shift")
        page.keyboard.press("Space")
        assert page.evaluate("!window.pressed")
        assert "segment-timestamp" in page.evaluate("document.activeElement.className")
        assert page.evaluate(_FOCUS)["ring"] == 0
        # A re-render leaves the clicked time alone, so Space still plays.
        page.click(".segment-timestamp")
        page.keyboard.press("Shift")
        page.evaluate("() => window.ClipgenTranscripts.renderSegments()")
        assert page.evaluate(_FOCUS)["tag"] == "BODY"


def test_workflows_palette_adds_a_node(
    live_server: LiveServer, browser_context: Any
) -> None:
    with _page(browser_context, live_server, "workflows") as page:
        before = page.locator(".wf-node").count()
        _tab_to(page, ".wf-palette-item")
        page.keyboard.press("Enter")
        page.keyboard.press("Space")
        assert page.locator(".wf-node").count() == before + 2
        spots = page.evaluate(
            "() => window.ClipgenWorkflows.state.nodes.slice(-2).map(n => n.position.x)"
        )
        assert spots[0] != spots[1]
        # Leave the fixture blueprint as it was.
        for _ in range(2):
            page.keyboard.press("Delete")
            page.evaluate(
                "() => { const s = window.ClipgenWorkflows.state;"
                " if (s.nodes.length) s.selection = [s.nodes[s.nodes.length - 1].id]; }"
            )
        page.wait_for_timeout(1200)


def test_settings_tab_reaches_controls(
    live_server: LiveServer, browser_context: Any
) -> None:
    with _page(browser_context, live_server, "studio") as page:
        page.evaluate("() => window.openSettingsModal({ initialTab: 'Accessibility' })")
        _tab_to(page, ".settings-control input.settings-toggle")
        page.keyboard.press("ArrowDown")
        page.keyboard.press("ArrowUp")
        # Arrows land on the switch itself, which announces on or off.
        focus = page.evaluate(_FOCUS)
        assert (focus["cls"], focus["ring"]) == ("settings-toggle", 2)

        # The Summaries row holds several switches; keys act on the focused one.
        page.evaluate("() => window.openSettingsModal({ initialTab: 'Summaries' })")
        states = "() => [...document.querySelectorAll('.settings-step input')].map(i => i.checked)"
        page.wait_for_selector(".settings-step input")
        _tab_to(page, ".settings-step input")
        page.keyboard.press("Tab")
        assert page.evaluate(_FOCUS)["ring"] == 2
        before = page.evaluate(states)
        page.keyboard.press("ArrowLeft")
        assert page.evaluate(states) == [before[0], False, *before[2:]]
        page.keyboard.press("ArrowRight")
        assert page.evaluate(states) == [before[0], True, *before[2:]]
        page.keyboard.press("Enter")
        assert page.evaluate(states) == [before[0], False, *before[2:]]
        page.keyboard.press("Space")
        assert page.evaluate(states) == [before[0], True, *before[2:]]
        if not before[1]:
            page.keyboard.press("ArrowLeft")
        # Its Redact chip opens Transcription and takes the focus along.
        page.keyboard.press("Shift+Tab")
        page.keyboard.press("Shift+Tab")
        assert "settings-step--link" in page.evaluate(_FOCUS)["cls"]
        page.keyboard.press("Enter")
        assert (
            page.evaluate(
                "() => document.activeElement.closest('.settings-row').dataset.setting"
            )
            == "TRANSCRIBE_REDACT"
        )

        page.evaluate("() => window.openSettingsModal({ initialTab: 'Hotkeys' })")
        _tab_to(page, ".settings-tab-panel .hotkey-chips")
        page.keyboard.press("Enter")
        page.wait_for_selector(".hotkey-recording, .hotkey-chip-recording")
        page.keyboard.press("Escape")


def test_studio_trim_and_divider(live_server: LiveServer, browser_context: Any) -> None:
    with _page(browser_context, live_server, "studio") as page:
        # An earlier test may have queued this cell; a second click removes it.
        if page.locator(".queue-card-duration--editable").count() == 0:
            page.click('#sheetGrid .ts-cell.valid-ts[data-participant="P01"]')
        _tab_to(page, "#panelDivider")
        height = "() => document.querySelector('#bottomPanel').offsetHeight"
        before = page.evaluate(height)
        page.keyboard.press("ArrowUp")
        page.wait_for_timeout(400)
        assert page.evaluate(height) == before + 16
        page.keyboard.press("ArrowDown")

        _tab_to(page, ".queue-card-duration--editable")
        page.keyboard.press("Enter")
        assert "trim-time" in page.evaluate(_FOCUS)["cls"]
        page.keyboard.press("Enter")
        assert page.evaluate(_FOCUS)["tag"] == "INPUT"
        page.keyboard.press("Enter")
        _tab_to(page, ".trim-add-btn", 6)
        page.keyboard.press("Enter")
        page.keyboard.press("Escape")
        assert page.locator(".trim-popover").count() == 0
        assert "queue-card-duration" in page.evaluate(_FOCUS)["cls"]


_MASKED = """() => [...document.querySelectorAll('button, a[href], input, [tabindex]')]
  .filter(e => getComputedStyle(e).maskImage !== 'none').map(e => e.className)"""


@pytest.mark.parametrize("name", _ui_pages.PAGES)
def test_no_mask_hides_outlines(
    live_server: LiveServer, browser_context: Any, name: str
) -> None:
    with _page(browser_context, live_server, name) as page:
        assert page.evaluate(_MASKED) == []
        if name == "overview":
            for tab, button in (
                ("convergence", ".cv-offset-lock-btn"),
                ("metadata", ".md-section-chevron"),
            ):
                page.click(f'.preview-tab[data-tab="{tab}"]')
                page.wait_for_selector(button)
                assert page.evaluate(_MASKED) == []
                _tab_to(page, button)
                assert page.evaluate(_FOCUS)["ring"] == 2


def test_sample_button_follows_region(
    live_server: LiveServer, browser_context: Any
) -> None:
    with _page(browser_context, live_server, "screenspace") as page:
        page.evaluate(
            "() => { const s = window.ClipgenScreenspace;"
            " s.state.activeWorkflow = 'color'; s.renderWorkflowParams(); }"
        )
        button = page.locator("#colorSampleBtn")
        assert button.is_hidden()
        page.locator(".region-chip").first.click()
        assert button.inner_text() == 'From region "toolbar"'
        # A rebuilt panel keeps the label.
        page.evaluate("() => window.ClipgenScreenspace.renderWorkflowParams()")
        assert button.inner_text() == 'From region "toolbar"'
        page.keyboard.press("Escape")
        assert button.is_hidden()
