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


# ---- Agent access in Settings, and the activity chip ----


def test_topnav_chip_exists_only_while_agents_may_connect():
    source = _read("topnav.js")
    gate = source.index('hasAttribute("data-agent-access")')
    # The gate also yields to the collaboration feed, which lists agent calls.
    assert "buildAgentChip()" in source[gate : gate + 320]
    chip = source[source.index("function buildAgentChip") :]
    assert 'makeIconButton("agentBtn", "Agent activity", "octicon/agent-16")' in chip
    # The pages hold no agent token: the chip polls the page's own route.
    assert '"/api/agent/status?since="' in source
    assert "/agent/api/" not in source


def test_chip_tells_pages_about_writes_but_not_about_history():
    source = _read("topnav.js")
    poll = source[source.index("function pollAgentActivity") :]
    poll = poll[: poll.index("function announceAgentWrites")]
    # The first answer is what happened before the page opened.
    assert poll.index("if (first) return false;") < poll.index("announceAgentWrites(")
    assert 'new CustomEvent("clipgen:agent-write"' in source


@pytest.mark.parametrize(
    ("name", "reloads"),
    [
        (
            "screenspace.js",
            ["kinds.region", "loadRegions()", "kinds.task", "loadTasks()"],
        ),
        ("transcripts.js", ["kinds.mark", "loadTranscript(pid)", "kinds.analysis"]),
    ],
)
def test_pages_refetch_what_an_agent_wrote(name, reloads):
    source = _read(name)
    start = source.index('addEventListener("clipgen:agent-write"')
    handler = source[start : start + 700]
    for needle in reloads:
        assert needle in handler, needle


def test_settings_draws_the_agent_switch_with_consent_and_command():
    source = _read("settings-modal.js")
    assert 'gitem.type === "agent_switch"' in source
    row = source[source.index("function _buildAgentSwitchRow") :]
    row = row[: row.index("var FIT_LABELS")]
    assert "s.description" in row
    assert "data.command" in row and "data.forced" in row
    assert "window.location.reload()" in row
