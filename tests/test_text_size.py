"""The Text size choices agree everywhere, and the default changes nothing."""

import re

from _frontend_source import WEB

_SIZES = {
    "large": "max(18px, 112.5%)",
    "larger": "max(20px, 125%)",
    "largest": "max(24px, 150%)",
}


def _read(name: str) -> str:
    return (WEB / name).read_text(encoding="utf-8")


def test_every_choice_has_one_root_size() -> None:
    row = (
        _read("settings-modal.js").split('name: "TEXT_SIZE"', 1)[1].split("},\n", 1)[0]
    )
    options = re.search(r"options: \[(.*?)\]", row)
    assert options
    assert re.findall(r'"(\w+)"', options.group(1)) == ["default", *_SIZES]
    # boot.html loads no stylesheet, so it repeats the sizes.
    for name in ("tokens.css", "boot.html"):
        rules = re.findall(
            r'html\[data-text-size="(\w+)"\]\s*\{ font-size: (.+?); \}', _read(name)
        )
        assert dict(rules) == _SIZES, name


def test_pages_apply_the_stored_choice_before_paint() -> None:
    for name in ("_head.html", "boot.html", "utils.js"):
        source = _read(name)
        assert "clipgen-text-size" in source, name
        assert '("data-text-size", ' in source, name


def test_exports_ignore_the_choice() -> None:
    """Exports inline utils.js, so it must not apply the choice on load."""
    assert not re.search(r"^applyTextSize\(", _read("utils.js"), re.MULTILINE)


def test_page_text_has_no_pixel_size() -> None:
    """Text in px ignores the choice. Exports and start artwork are exempt."""
    exempt = {"viewer.css", "gallery.css", "export-chrome.css", "start-overlay.css"}
    for path in sorted(WEB.glob("*.css")):
        if path.name in exempt:
            continue
        rules = re.findall(r"([^{}]+)\{([^{}]*)\}", path.read_text(encoding="utf-8"))
        for selector, body in rules:
            root = re.search(r"\bhtml(\[data-text-size=[^\]]+\])?\s*$", selector)
            sized = re.search(r"font(-size)?:[^;]*\d(\.\d+)?px", body)
            assert root or not sized, f"{path.name}: {selector.strip()}"


def test_canvas_text_follows_the_choice() -> None:
    """Canvas ignores rem. Composer annotations stay, since exports burn them in."""
    for path in sorted(WEB.glob("*.js")):
        source = path.read_text(encoding="utf-8")
        if ".font = " not in source or path.name == "composer-annotate.js":
            continue
        assert "canvasTextScale()" in source, path.name
        fixed = re.findall(r'\.font = "[^"]*\d+px.*', source)
        assert not fixed, f"{path.name}: {fixed}"
