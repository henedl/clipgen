"""Follow system reaches every page, and theme commands never open the menu."""

from pathlib import Path

import desktop_menu

WEB = Path(__file__).resolve().parent.parent / "assets" / "web"


def _read(name: str) -> str:
    return (WEB / name).read_text(encoding="utf-8")


def test_every_page_starts_with_the_stored_choice() -> None:
    """The scripts that run before the first paint read what utils.js stores."""
    for name in ("_head.html", "boot.html", "utils.js"):
        source = _read(name)
        assert "clipgen-theme" in source, name
        assert '=== "system"' in source, name
        assert "(prefers-color-scheme: light)" in source, name


def test_commands_switch_without_the_menu() -> None:
    """Clicking the button would open the menu instead."""
    assert "window.toggleThemePreference()" in desktop_menu._JS_TOGGLE_THEME
    palette = _read("command-palette.js")
    command = palette[palette.index('id: "global:theme"') :]
    assert "toggleThemePreference()" in command[: command.index("global:start")]


def test_exports_keep_the_direct_button() -> None:
    """Exports have no top bar, so their button must not announce a menu."""
    for name in ("viewer.html", "gallery.html", "timeline-viewer.html"):
        button = _read(name).split('id="themeToggle"')[1].split(">")[0]
        assert "aria-haspopup" not in button, name
