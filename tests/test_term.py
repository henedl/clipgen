import re

import pytest

import term

_ANSI = re.compile(r"\x1b\[[0-9;]*m")


def _plain(text: str) -> str:
    return _ANSI.sub("", text)


@pytest.fixture(autouse=True)
def _narrow(monkeypatch):
    monkeypatch.setattr(term, "width", lambda: 60)


def test_sgr_resolves_theme_names_and_hex() -> None:
    assert term.sgr("error") == "1;31"
    assert term.sgr("bold #FF8C00") == "1;38;2;255;140;0"
    assert term.sgr("unknown words") == ""


def test_paint_leaves_unstyled_text_alone() -> None:
    assert term.paint("x", None) == "x"
    assert term.paint("x", "dim") == "\x1b[2mx\x1b[0m"


def test_table_truncates_and_folds() -> None:
    out = _plain(
        term.table(
            [
                {"name": "Row", "justify": "right", "width": 4},
                {"name": "Desc", "max_width": 6},
                {"name": "P01", "max_width": 5, "overflow": "fold"},
            ],
            [["1", "a long description", "1:00 2:00"]],
        )
    ).splitlines()
    assert out[0].split() == ["Row", "Desc", "P01"]
    assert out[2] == "   1  a lon…  1:00"
    assert out[3].strip() == "2:00"


def test_table_fits_the_terminal() -> None:
    out = term.table([{"name": "A"}, {"name": "B"}], [["x" * 50, "y" * 50]])
    assert all(len(line) <= 60 for line in _plain(out).splitlines())


def test_panel_wraps_and_styles_the_prefix() -> None:
    out = term.panel([("word " * 20, None)], "red", ("! ERROR ", "bold red"))
    lines = _plain(out).splitlines()
    assert lines[0].startswith("╭") and lines[-1].startswith("╰")
    assert lines[1].startswith("│ ! ERROR word")
    assert len({len(line) for line in lines}) == 1
    assert "\x1b[1;31m! ERROR " in out


def test_progress_line_counts_and_trims() -> None:
    bar = term.Progress()
    bar.add_task("x" * 200, total=4)
    bar.update(advance=1)
    bar.update(completed=2, description="Cutting")
    line = _plain(bar.line())
    assert "Cutting" in line and "2/4" in line and "50%" in line
    bar.update(description="y" * 200)
    assert len(_plain(bar.line())) <= 60


def test_panel_splits_multi_line_messages() -> None:
    out = term.panel(
        [("first line\nsecond, longer line", None), ("  detail", "dim")], "red"
    )
    lines = _plain(out).splitlines()
    assert [line.strip("│ ") for line in lines[1:-1]] == [
        "first line",
        "second, longer line",
        "detail",
    ]
    assert len({len(line) for line in lines}) == 1


def test_ansi_needs_no_setup_off_windows(monkeypatch) -> None:
    monkeypatch.setattr(term.sys, "platform", "darwin")
    term.ansi_ok.cache_clear()
    try:
        assert term.ansi_ok()
    finally:
        term.ansi_ok.cache_clear()


def test_outer_bar_stays_live_after_a_nested_one(monkeypatch, capsys) -> None:
    monkeypatch.setattr(term.Progress, "_loop", lambda _self: None)
    with term.Progress() as outer:
        with term.Progress():
            pass
        assert term._bars == [outer]
        capsys.readouterr()
        term.write("message")
        assert capsys.readouterr().out == "\r\x1b[2Kmessage\n"
    assert term._bars == []


def test_table_keeps_many_columns_and_line_breaks_in_shape() -> None:
    names = ["Description", *(f"P{n:02}" for n in range(1, 9))]
    row = ["one\ntwo", *["1:23-1:45"] * 8]
    lines = _plain(term.table([{"name": n} for n in names], [row])).splitlines()
    assert len(lines) == 3
    assert {len(line) for line in lines} == {len(lines[0])}
    assert len(lines[0]) <= 60


def test_failed_block_ends_with_a_cross(capsys) -> None:
    with pytest.raises(RuntimeError), term.Progress() as bar:
        bar.add_task("Cutting", total=4)
        raise RuntimeError
    last = _plain(capsys.readouterr().out).splitlines()[-1]
    assert "✗ Cutting" in last and "✓" not in last


def test_spinner_without_a_total_fits_the_terminal() -> None:
    bar = term.Progress()
    bar.add_task("Opening document: " + "x" * 200)
    assert len(_plain(bar.line())) <= 60
