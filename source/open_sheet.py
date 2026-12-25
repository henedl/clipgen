"""The open spreadsheet, held once for every web tool.

``open_worksheet`` parses first and assigns once, so a sheet that fails to
parse leaves the old one open. Read ``current()`` once per request; a second
read may already be another sheet.
"""

import time
from typing import Any, NamedTuple

import collab
import spreadsheet


class OpenSheet(NamedTuple):
    worksheet: Any = None
    context: spreadsheet.SheetContext | None = None
    # Poll cursor for /api/sheet: grows on every open, never repeats after a restart.
    version: int = 0


_current = OpenSheet()


def current() -> OpenSheet:
    """The open sheet; its fields are None while none is open."""
    return _current


def open_worksheet(worksheet: Any) -> None:
    """Parse *worksheet* and make it the open sheet; None closes the open one."""
    global _current
    context = None
    if worksheet is not None:
        context = spreadsheet.build_sheet_context(worksheet)
        if context is None:
            raise ValueError("Could not parse the spreadsheet")
    version = max(_current.version + 1, time.time_ns() // 1_000_000)
    _current = OpenSheet(worksheet, context, version)
    collab.bump("sheet")
