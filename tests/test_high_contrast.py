"""High contrast and Color-blind safe colors meet their targets in both themes.

Reads the theme blocks of ``assets/web/tokens.css`` the way the cascade does and
measures the pairs. With High contrast, text needs 7:1, borders and marks 3:1,
disabled text 4.5:1. Color-blind safe colors alone need 4.5:1 for severity text
and 3:1 for marks.
"""

import math
import re
from itertools import combinations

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
_CVD = {
    "dark": 'html[data-cvd="on"]:not([data-theme="light"])',
    "light": 'html[data-cvd="on"][data-theme="light"]',
}
_CVD_DETECTORS = f"{_CVD['dark']},\n{_CVD['light']}"
_CVD_CONTRAST = {
    "dark": 'html[data-cvd="on"][data-contrast="more"]:not([data-theme="light"])',
    "light": 'html[data-cvd="on"][data-contrast="more"][data-theme="light"]',
}
_SURFACES = ("--bg", "--bg-elevated", "--bg-input", "--bg-hover", "--bg-active")
_TINTED = ("--color-selected", "--color-accent-hover", "--color-accent-highlight")
_SEVERITIES = ("critical", "high", "medium", "positive", "very-positive", "na")
_MARKS = re.compile(
    r"--(?:color-(?:clip|screen|gif|friction|task-|pulse)|stream-|cat-|region-)"
)

Rgb = tuple[float, ...]


def _tokens(theme: str, *, contrast: bool = True, cvd: bool = False) -> dict[str, str]:
    selectors = _CASCADE[theme] if contrast else _CASCADE[theme][:-1]
    if cvd:
        selectors = [*selectors, _CVD[theme], _CVD_DETECTORS]
        if contrast:
            selectors.append(_CVD_CONTRAST[theme])
    merged: dict[str, str] = {}
    for selector in selectors:
        body = re.search(
            r"^" + re.escape(selector) + r"\s*\{(.*?)\n\}",
            _CSS,
            re.DOTALL | re.MULTILINE,
        )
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


def _low_severities(tokens: dict[str, str], need: float) -> list[str]:
    """Severity labels sit on an 18% tint of their own color."""
    low = []
    for name in _SEVERITIES:
        if tokens[f"--severity-{name}"].startswith("rgba"):
            continue
        color = _rgb(tokens, f"--severity-{name}")
        for surface in ("--bg", "--bg-elevated", "--bg-input"):
            under = _rgb(tokens, surface)
            tint = tuple(0.18 * c + 0.82 * u for c, u in zip(color, under, strict=True))
            if (ratio := _ratio(color, tint)) < need:
                low.append(f"--severity-{name} on its tint: {ratio:.2f} < {need}")
    return low


@pytest.mark.parametrize("cvd", [False, True])
@pytest.mark.parametrize("theme", ["dark", "light"])
def test_colors_meet_targets(theme: str, cvd: bool) -> None:
    tokens = _tokens(theme, cvd=cvd)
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
    low += _low_severities(tokens, 7)
    assert not low, "\n".join(low)


@pytest.mark.parametrize("theme", ["dark", "light"])
def test_cvd_colors_meet_targets(theme: str) -> None:
    tokens = _tokens(theme, contrast=False, cvd=True)
    changed = [n for n in tokens if re.match(r"--(?:region-color-|color-task-)", n)]
    assert len(changed) == 22
    low = [
        f"{mark} on {bg}: {ratio:.2f} < 3"
        for mark in [*changed, "--success", "--danger"]
        for bg in _SURFACES
        if (ratio := _ratio(_rgb(tokens, mark), _rgb(tokens, bg))) < 3
    ]
    low += _low_severities(tokens, 4.5)
    assert not low, "\n".join(low)


# Machado et al. 2009, full strength, on linear RGB.
_SIMULATIONS = {
    "none": ((1, 0, 0), (0, 1, 0), (0, 0, 1)),
    "protanopia": (
        (0.152286, 1.052583, -0.204868),
        (0.114503, 0.786281, 0.099216),
        (-0.003882, -0.048116, 1.051998),
    ),
    "deuteranopia": (
        (0.367322, 0.860646, -0.227968),
        (0.280085, 0.672501, 0.047413),
        (-0.011820, 0.042940, 0.968881),
    ),
    "tritanopia": (
        (1.255528, -0.076749, -0.178779),
        (-0.078411, 0.930809, 0.147602),
        (0.004733, 0.691367, 0.303900),
    ),
}


def _oklab(color: Rgb, matrix: tuple[tuple[float, ...], ...]) -> Rgb:
    linear = [
        c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
        for c in (v / 255 for v in color)
    ]
    r, g, b = (
        min(1.0, max(0.0, sum(m * c for m, c in zip(row, linear, strict=True))))
        for row in matrix
    )
    lms = (
        (0.4122 * r + 0.5363 * g + 0.0514 * b) ** (1 / 3),
        (0.2119 * r + 0.6807 * g + 0.1074 * b) ** (1 / 3),
        (0.0883 * r + 0.2817 * g + 0.6300 * b) ** (1 / 3),
    )
    return (
        0.2105 * lms[0] + 0.7936 * lms[1] - 0.0041 * lms[2],
        1.9780 * lms[0] - 2.4286 * lms[1] + 0.4506 * lms[2],
        0.0259 * lms[0] + 0.7828 * lms[1] - 0.8087 * lms[2],
    )


@pytest.mark.parametrize(
    ("theme", "contrast", "severity_gap"),
    [("dark", False, 13), ("light", False, 6.5), ("dark", True, 8), ("light", True, 7)],
)
def test_cvd_colors_stay_apart(theme: str, contrast: bool, severity_gap: float) -> None:
    """Severity and region colors differ under each simulation (OKLab x 100)."""
    tokens = _tokens(theme, contrast=contrast, cvd=True)
    severities = [f"--severity-{name}" for name in _SEVERITIES if name != "na"]
    regions = [f"--region-color-{i}" for i in range(1, 9)]
    close = [
        f"{a} and {b}, {kind}: {gap:.1f} < {need}"
        for names, need in ((severities, severity_gap), (regions, 10.5))
        for a, b in combinations(names, 2)
        for kind, matrix in _SIMULATIONS.items()
        if (
            gap := 100
            * math.dist(
                _oklab(_rgb(tokens, a), matrix), _oklab(_rgb(tokens, b), matrix)
            )
        )
        < need
    ]
    assert not close, "\n".join(close)


def test_every_page_starts_with_the_stored_choice() -> None:
    """The scripts that run before the first paint read what utils.js stores."""
    for name in ("_head.html", "boot.html", "utils.js"):
        source = (WEB / name).read_text(encoding="utf-8")
        assert "clipgen-contrast" in source, name
        assert "(prefers-contrast: more)" in source, name
        assert "data-contrast" in source, name
        assert "clipgen-cvd" in source, name
        assert "data-cvd" in source, name
