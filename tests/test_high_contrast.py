"""High contrast colors meet their targets in both themes.

Reads the theme blocks of ``assets/web/tokens.css`` the way the cascade does and
measures the pairs. Text needs 7:1, borders and marks 3:1, disabled text 4.5:1.
"""

import re

import pytest
from _frontend_source import WEB

_CSS = re.sub(
    r"/\*.*?\*/", "", (WEB / "tokens.css").read_text(encoding="utf-8"), flags=re.DOTALL
)
_LIGHT = 'html[data-theme="light"]'
_CASCADE = {
    "dark": [":root", 'html[data-contrast="more"]:not([data-theme="light"])'],
    "light": [":root", _LIGHT, 'html[data-contrast="more"][data-theme="light"]'],
}
_SURFACES = ("--bg", "--bg-elevated", "--bg-input", "--bg-hover", "--bg-active")
_TINTED = ("--color-selected", "--color-accent-hover", "--color-accent-highlight")
_SEVERITIES = ("critical", "high", "medium", "positive", "very-positive", "na")
_MARKS = re.compile(
    r"--(?:color-(?:clip|screen|gif|friction|task-|pulse)|stream-|cat-|region-)"
)

Rgb = tuple[float, ...]


def _tokens(theme: str) -> dict[str, str]:
    merged: dict[str, str] = {}
    for selector in _CASCADE[theme]:
        body = re.search(re.escape(selector) + r"\s*\{(.*?)\n\}", _CSS, re.DOTALL)
        assert body, selector
        merged.update(re.findall(r"(--[\w-]+)\s*:\s*([^;]+);", body.group(1)))
    return merged


def _rgb(tokens: dict[str, str], name: str) -> Rgb:
    value = tokens[name].strip()
    alias = re.fullmatch(r"var\((--[\w-]+)\)", value)
    if alias:
        return _rgb(tokens, alias.group(1))
    assert re.fullmatch(r"#[0-9a-fA-F]{6}", value), f"{name} is not solid: {value}"
    return tuple(int(value[i : i + 2], 16) for i in (1, 3, 5))


def _luminance(color: Rgb) -> float:
    linear = [
        c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
        for c in (v / 255 for v in color)
    ]
    return 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]


def _ratio(a: Rgb, b: Rgb) -> float:
    low, high = sorted((_luminance(a), _luminance(b)))
    return (high + 0.05) / (low + 0.05)


@pytest.mark.parametrize("theme", ["dark", "light"])
def test_colors_meet_targets(theme: str) -> None:
    tokens = _tokens(theme)
    pairs: list[tuple[str, str, float]] = []
    for text in ("--fg", "--fg-muted", "--fg-faint", "--fg-dim", "--accent"):
        pairs += [(text, bg, 7) for bg in _SURFACES + _TINTED]
    for text in ("--success", "--danger", "--accent-hover"):
        pairs += [(text, bg, 7) for bg in _SURFACES]
    pairs += [("--fg-disabled", bg, 4.5) for bg in _SURFACES]
    pairs += [("--accent-fg", bg, 7) for bg in ("--accent", "--accent-hover")]
    pairs += [("--cell-data-fg", "--cell-data", 7)]
    marks = [name for name in tokens if _MARKS.match(name)]
    assert len(marks) > 30
    for line in ["--border", "--border-strong", "--hairline", *marks]:
        pairs += [(line, bg, 3) for bg in _SURFACES + _TINTED]
    low = [
        f"{a} on {b}: {ratio:.2f} < {need}"
        for a, b, need in pairs
        if (ratio := _ratio(_rgb(tokens, a), _rgb(tokens, b))) < need
    ]
    # Severity labels sit on an 18% tint of their own color.
    for name in _SEVERITIES:
        color = _rgb(tokens, f"--severity-{name}")
        for surface in ("--bg", "--bg-elevated", "--bg-input"):
            under = _rgb(tokens, surface)
            tint = tuple(0.18 * c + 0.82 * u for c, u in zip(color, under, strict=True))
            if (ratio := _ratio(color, tint)) < 7:
                low.append(f"--severity-{name} on its tint: {ratio:.2f} < 7")
    assert not low, "\n".join(low)


def test_every_page_starts_with_the_stored_choice() -> None:
    """The scripts that run before the first paint read what utils.js stores."""
    for name in ("_head.html", "boot.html", "utils.js"):
        source = (WEB / name).read_text(encoding="utf-8")
        assert "clipgen-contrast" in source, name
        assert "(prefers-contrast: more)" in source, name
        assert "data-contrast" in source, name
