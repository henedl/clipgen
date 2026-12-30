"""Small buttons react to the mouse over a larger, unseen area."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

import pytest

if TYPE_CHECKING:
    from _ui_server import LiveServer

pytestmark = pytest.mark.ui

# Selector -> smallest clickable width and height, in px at the default text size.
_PAGES = {
    "studio": {".sort-btn": (24, 24)},
    "transcripts": {
        ".pill-trigger": (24, 24),
        ".pill-chevron-btn": (22, 24),
        ".segment-mark": (24, 24),
    },
    "workflows": {".wf-node-mute": (24, 24), ".wf-port-dot": (24, 21)},
    "overview": {".cv-offset-lock-btn": (24, 24)},
}

_AREA = """el => {
  const r = el.getBoundingClientRect(), x = r.x + r.width / 2, y = r.y + r.height / 2;
  const reach = (dx, dy) => {
    let n = 0;
    while (n < 40 && el.contains(document.elementFromPoint(x + dx * n, y + dy * n))) n += 0.25;
    return n;
  };
  return [reach(-1, 0) + reach(1, 0), reach(0, -1) + reach(0, 1)];
}"""


@pytest.mark.parametrize("name", _PAGES)
def test_click_areas(live_server: LiveServer, browser_context: Any, name: str) -> None:
    page = browser_context.new_page()
    try:
        page.goto(f"{live_server.origin}/{name}/")
        if name == "overview":
            page.click('.preview-tab[data-tab="convergence"]')
        for selector, (width, height) in _PAGES[name].items():
            area = page.locator(selector).first
            area.wait_for()
            page.wait_for_timeout(300)
            got = area.evaluate(_AREA)
            assert got[0] >= width and got[1] >= height, (selector, got)
    finally:
        page.close()
