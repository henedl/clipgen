"""Terminal output: ANSI styles, boxed messages, tables and a live progress bar.

Stdlib only. Callers decide whether styling is on (``utils.use_styling``); every
function here styles unconditionally.
"""

from __future__ import annotations

import functools
import shutil
import sys
import textwrap
import threading
import time
from typing import Any, Self

# Theme names map to space-separated style words; see sgr() for the vocabulary.
STYLES: dict[str, str] = {
    "error": "bold red",
    "error.prefix": "bold red",
    "error.detail": "dim",
    "warning": "bold yellow",
    "warning.prefix": "bold yellow",
    "warning.detail": "dim",
    "success": "bold green",
    "success.prefix": "bold green",
    "info": "cyan",
    "verbose": "dim",
    "debug": "magenta",
    "mode.spreadsheet": "bold blue",
    "mode.selection": "bold cyan",
    "mode.reel": "bold green",
    "mode.reellate": "bold magenta",
    "mode.format": "bold yellow",
    "mode.chronologic": "bold green",
    "mode.browse": "bold white",
    "mode.batch": "bold purple",
    "mode.range": "bold plum3",
    "mode.category": "bold cyan",
    "mode.line": "bold orange3",
    "mode.cell": "bold light_pink3",
    "mode.participant": "bold cyan",
    "mode.keyword": "bold cyan",
    "mode.severity": "bold #FF8C00",
    "mode.regenerate": "bold green",
    "severity.critical": "bold #8B0000",
    "severity.high": "bold red",
    "severity.medium": "bold #FF8C00",
    "severity.low": "bold yellow",
    "severity.na": "bold cyan",
    "severity.positive": "bold #90EE90",
    "severity.very_positive": "bold green",
}

_CODES = {
    "bold": "1",
    "dim": "2",
    "red": "31",
    "green": "32",
    "yellow": "33",
    "blue": "34",
    "magenta": "35",
    "purple": "35",
    "cyan": "36",
    "white": "37",
    "orange3": "38;5;172",
    "light_pink3": "38;5;174",
    "plum3": "38;5;176",
}

_SPINNER = "⠋⠙⠹⠸⠼⠴⠦⠧⠇⠏"


def sgr(style: str) -> str:
    """SGR parameters for a theme name or style words; ``#RRGGBB`` is 24-bit."""
    codes = []
    for word in STYLES.get(style, style).split():
        if word.startswith("#") and len(word) == 7:
            r, g, b = (int(word[i : i + 2], 16) for i in (1, 3, 5))
            codes.append(f"38;2;{r};{g};{b}")
        elif word in _CODES:
            codes.append(_CODES[word])
    return ";".join(codes)


@functools.cache
def ansi_ok() -> bool:
    """Whether stdout's console takes escape codes; turns them on in a Windows console.

    Windows 10's console host prints escape codes literally until
    ENABLE_VIRTUAL_TERMINAL_PROCESSING is set on the output handle.
    """
    if sys.platform != "win32":
        return True
    import ctypes

    kernel32 = ctypes.windll.kernel32
    handle = kernel32.GetStdHandle(-11)  # STD_OUTPUT_HANDLE
    mode = ctypes.c_uint32()
    if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
        return False
    return bool(mode.value & 0x0004) or bool(
        kernel32.SetConsoleMode(handle, mode.value | 0x0004)
    )


def paint(text: str, style: str | None) -> str:
    """Wrap *text* in the escape codes for *style*."""
    code = sgr(style) if style else ""
    return f"\x1b[{code}m{text}\x1b[0m" if code else text


def width() -> int:
    """Terminal columns, 80 when unknown."""
    return shutil.get_terminal_size((80, 24)).columns


def write(text: str) -> None:
    """Write one line to stdout, clearing a live progress bar's line first."""
    with _write_lock:
        if _bars:
            sys.stdout.write("\r\x1b[2K")
        sys.stdout.write(text + "\n")
        sys.stdout.flush()


def _trim(text: str, room: int) -> str:
    """Cut *text* to *room* columns, ending in an ellipsis."""
    return text if len(text) <= room else text[: max(0, room - 1)] + "…"


def panel(
    lines: list[tuple[str, str | None]],
    border: str,
    prefix: tuple[str, str | None] = ("", None),
) -> str:
    """A rounded box around styled lines; *prefix* leads the first line in its own style."""
    inner = max(10, width() - 4)
    lead, lead_style = prefix
    wrapped: list[tuple[str, str | None]] = []
    for n, (text, style) in enumerate(lines):
        text = lead + text if n == 0 else text
        # Wrap each line on its own; a newline inside a part breaks the border.
        for line in text.splitlines() or [""]:
            for part in textwrap.wrap(line, inner) or [""]:
                wrapped.append((part, style))
    span = max(len(text) for text, _ in wrapped)
    edge = paint("│", border)
    out = [paint("╭" + "─" * (span + 2) + "╮", border)]
    for n, (text, style) in enumerate(wrapped):
        text = text.ljust(span)
        if n == 0 and lead and text.startswith(lead):
            body = paint(lead, lead_style) + paint(text[len(lead) :], style)
        else:
            body = paint(text, style)
        out.append(f"{edge} {body} {edge}")
    out.append(paint("╰" + "─" * (span + 2) + "╯", border))
    return "\n".join(out)


def table(
    columns: list[dict[str, Any]],
    rows: list[list[str]],
    title: str | None = None,
    striped: bool = True,
) -> str:
    """Render rows as aligned columns under a bold header.

    A column dict takes ``name`` plus optional ``justify`` ("right"),
    ``style``, ``width``, ``min_width``, ``max_width`` and ``overflow``
    ("ellipsis" truncates, "fold" wraps).
    """
    widths = []
    for i, col in enumerate(columns):
        natural = max([len(col["name"])] + [len(r[i]) for r in rows])
        w = col.get("width") or min(natural, col.get("max_width") or natural)
        widths.append(max(w, col.get("min_width", 0)))
    # Shrink the widest columns until the table fits the terminal.
    limit = width() - 2 * (len(columns) - 1)
    while sum(widths) > limit and max(widths) > 4:
        widths[widths.index(max(widths))] -= 1

    def cells(values: list[str]) -> list[list[str]]:
        out = []
        for col, w, value in zip(columns, widths, values, strict=True):
            value = value.replace("\n", " ")
            if len(value) > w and col.get("overflow") == "fold":
                out.append(textwrap.wrap(value, w) or [""])
            else:
                out.append([_trim(value, w)])
        return out

    def render(values: list[str], row_style: str | None) -> list[str]:
        parts = cells(values)
        lines = []
        for n in range(max(len(p) for p in parts)):
            line = []
            for col, w, p in zip(columns, widths, parts, strict=True):
                text = p[n] if n < len(p) else ""
                text = text.rjust(w) if col.get("justify") == "right" else text.ljust(w)
                line.append(paint(text, col.get("style") or row_style))
            lines.append("  ".join(line).rstrip())
        return lines

    out = [paint(title, "bold")] if title else []
    out.append(
        "  ".join(
            paint(_trim(c["name"], w).ljust(w), "bold cyan")
            for c, w in zip(columns, widths, strict=True)
        )
    )
    out.append(paint("─" * (sum(widths) + 2 * (len(columns) - 1)), "dim"))
    for n, row in enumerate(rows):
        out += render(row, "dim" if striped and n % 2 else None)
    return "\n".join(out)


_write_lock = threading.Lock()
# Running bars, outermost first; only the last one draws.
_bars: list[Progress] = []


class Progress:
    """One live progress line: spinner, description, bar, count, percent, elapsed.

    Mirrors the slice of rich's Progress the pipeline uses: ``add_task``,
    ``update``, ``start``/``stop`` (to pause around a prompt), and ``with``.
    """

    def __init__(self) -> None:
        self.description = ""
        self.total: float | None = None
        self.completed = 0.0
        self._started = time.monotonic()
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None

    def add_task(self, description: str, total: float | None = None) -> int:
        self.description, self.total, self.completed = description, total, 0.0
        return 0

    def update(
        self,
        task: int = 0,
        *,
        advance: float = 0,
        completed: float | None = None,
        description: str | None = None,
    ) -> None:
        if completed is not None:
            self.completed = completed
        self.completed += advance
        if description is not None:
            self.description = description

    def start(self) -> None:
        with _write_lock:
            _bars.append(self)
        self._stop.clear()
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()

    def stop(self) -> None:
        self._stop.set()
        if self._thread is not None:
            self._thread.join()
            self._thread = None
        with _write_lock:
            sys.stdout.write("\r\x1b[2K")
            sys.stdout.flush()
            if self in _bars:
                _bars.remove(self)

    def __enter__(self) -> Self:
        self.start()
        return self

    def __exit__(self, kind: object, *exc: object) -> None:
        self.stop()
        write(self.line(final=True, failed=kind is not None))

    def _loop(self) -> None:
        frame = 0
        while not self._stop.wait(0.1):
            with _write_lock:
                if _bars[-1] is self:
                    sys.stdout.write("\r\x1b[2K" + self.line(frame))
                    sys.stdout.flush()
            frame += 1

    def line(self, frame: int = 0, final: bool = False, failed: bool = False) -> str:
        """The rendered status line; *final* swaps the spinner for a check or cross."""
        mark = paint("✓" if final else _SPINNER[frame % 10], "green")
        if failed:
            mark = paint("✗", "red")
        # A wrapped line breaks the carriage-return redraw, so trim the description.
        if self.total is None:
            return f"{mark} {_trim(self.description, width() - 3)}"
        done = min(self.completed, self.total)
        frac = done / self.total if self.total else 1.0
        size = min(40, max(10, width() // 3))
        filled = round(size * frac)
        bar = paint("━" * filled, "magenta") + paint("━" * (size - filled), "dim")
        secs = int(time.monotonic() - self._started)
        elapsed = f"{secs // 3600}:{secs // 60 % 60:02d}:{secs % 60:02d}"
        tail = f"{int(done)}/{int(self.total)} {frac:4.0%} "
        desc = _trim(self.description, width() - size - len(tail) - len(elapsed) - 5)
        return f"{mark} {desc} {bar} {tail}{paint(elapsed, 'yellow')}"
