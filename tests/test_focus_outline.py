"""One focus outline for every page (assets/web/tokens.css)."""

import re

import pytest

from _frontend_source import WEB

_COMMENT_RE = re.compile(r"/\*.*?\*/", re.DOTALL)
_RULE_RE = re.compile(r"([^{}]+)\{([^{}]*)\}")


def _rules(name: str) -> list[tuple[str, str]]:
    css = _COMMENT_RE.sub("", (WEB / name).read_text(encoding="utf-8"))
    return [(sel.strip(), body) for sel, body in _RULE_RE.findall(css)]


def test_shared_outline_covers_everything() -> None:
    shared = [
        sel
        for sel, body in _rules("tokens.css")
        if "outline: var(--focus-ring) !important" in body
    ]
    assert len(shared) == 1
    assert ":not([data-mouse])" in shared[0]
    assert '[data-contrast="more"]' in shared[0]


@pytest.mark.parametrize("path", sorted(WEB.glob("*.css")), ids=lambda p: p.name)
def test_pages_leave_the_outline_alone(path) -> None:
    """tokens.css hides the browser's own ring, so no page needs outline: none."""
    allowed = {":where(:focus)"}
    offenders = [
        sel
        for sel, body in _rules(path.name)
        if re.search(r"outline:\s*(none|0)\b", body)
        and sel not in allowed
        and "data-collab-ghosts-off" not in sel
    ]
    assert not offenders, f"{path.name}: {offenders}"
