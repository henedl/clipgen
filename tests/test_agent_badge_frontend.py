"""The agent provenance badge: one helper, drawn wherever agent-made records show."""

from pathlib import Path

import pytest

WEB = Path(__file__).resolve().parent.parent / "assets" / "web"

# Each surface that lists a record type an agent can create.
_SITES = {
    "screenspace-tasks.js": "task.created_by",
    "screenspace-overlay-interaction.js": ".created_by",
    "transcripts.js": "markObj.created_by",
    "transcripts-agents.js": "data.created_by",
    "studio-intake.js": "members[mi].created_by",
    "overview-reports.js": "a.created_by",
}


def _read(name: str) -> str:
    return (WEB / name).read_text(encoding="utf-8")


def test_helper_reads_the_tag_and_uses_the_icon_file():
    source = _read("utils.js")
    start = source.index("var agentBadge = function")
    body = source[start : source.index("\n};", start)]
    assert 'indexOf("agent:") !== 0' in body
    assert "return null" in body
    assert 'iconMaskSpan("octicon/agent-16"' in body
    assert "data-tooltip" in body and "aria-label" in body
    assert (WEB.parent / "icons" / "octicon" / "agent-16.svg").is_file()


@pytest.mark.parametrize("name", sorted(_SITES))
def test_each_surface_draws_the_badge(name):
    source = _read(name)
    assert "agentBadge(" in source
    assert _SITES[name] in source


def test_badge_style_is_shared_and_token_only():
    css = _read("tokens.css")
    start = css.index(".agent-badge {")
    block = css[start : css.index("/* Brand mark", start)]
    assert "var(--fg-muted)" in block
    assert "var(--icon-size-sm)" in block
    assert "px" not in block and "#" not in block
