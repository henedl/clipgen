"""Put a sheet in ``open_sheet`` without parsing one."""

import open_sheet


def set_sheet(monkeypatch, **fields):
    """Replace *fields* (``worksheet``, ``context``) of the open sheet for one test."""
    sheet = open_sheet.current()
    fields["version"] = sheet.version + 1
    monkeypatch.setattr(open_sheet, "_current", sheet._replace(**fields))
