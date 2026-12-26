"""Persistent per-user clipgen state: Start overlay settings and window geometry.

Also owns the generic config-dir JSON helpers (:func:`config_json_path`,
:func:`load_config_json`, :func:`save_config_json`, :func:`remove_config_json`)
that ``settings.py`` uses for ``studio_settings.json`` — the settings modal's
values are application preferences, so they live beside ``start.json`` rather
than in whichever output directory happens to be open.

Stores last-used input/output directories and last-used spreadsheet so the
frontend Start overlay can prefill its inputs across launches, plus the desktop
window's last size and position, the per-source source-video filename overrides
the Start overlay's preview rows edit, and the remote hosts the user joined. Two
independent user-facing toggles gate the recording: ``persist_enabled`` for the
project history and ``remember_window`` for the window rect. When one is off its
recording helpers short-circuit, but the flag itself is still written so the
toggle survives sessions. Filename overrides and remote hosts are ungated by
both — they are configuration, not history (see :func:`set_filename_override`).

Settings file location:

- Windows: ``%LOCALAPPDATA%\\clipgen\\start.json`` (fallback:
  ``~/AppData/Local/clipgen/start.json`` when ``LOCALAPPDATA`` is unset)
- macOS / Linux: ``~/.config/clipgen/start.json``

Every mutating helper holds ``_write_lock`` across its whole load-mutate-save
sequence. ``save_start_settings`` rewrites the entire dict, so two interleaved
read-modify-write cycles silently drop one side's field — and the writers are
genuinely concurrent: the Start overlay records from Flask request threads while
``desktop.py`` records window geometry from a debounce timer thread.
"""

import json
from collections.abc import Generator
from contextlib import contextmanager
import os
import sys
import threading
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import utils


RECENTS_CAP = 12

# Held across load -> mutate -> save; locking the halves separately still interleaves.
_write_lock = threading.Lock()


@contextmanager
def _settings_lock() -> Generator[None]:
    """In-process lock plus the cross-process file lock on start.json."""
    with _write_lock, utils.file_lock(_settings_path()):
        yield


def config_dir() -> Path:
    """Return the per-user clipgen config directory for this platform.

    Public because it is the canonical answer to "where does per-user clipgen
    state live": desktop.py keeps the webview profile alongside start.json, and
    cli.py searches here for credentials.json.
    """
    if sys.platform == "win32":
        local_appdata = os.environ.get("LOCALAPPDATA")
        if local_appdata:
            return Path(local_appdata) / "clipgen"
        return Path.home() / "AppData" / "Local" / "clipgen"
    return Path.home() / ".config" / "clipgen"


def _settings_path() -> Path:
    return config_json_path("start.json")


def config_json_path(filename: str) -> Path:
    """Resolve *filename* inside the per-user config directory."""
    return config_dir() / filename


def _read_json_file(path: Path, label: str) -> Any:
    """Parsed JSON from *path*, or None when missing or unreadable."""
    if not path.is_file():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        # ValueError covers bad JSON and bytes that are not UTF-8.
        utils.warning_print(f"Could not read {label}; using defaults.")
        return None


def load_config_json(filename: str, *, default: Any = None) -> Any:
    """Read a JSON file from the config dir, returning *default* if unusable."""
    data = _read_json_file(config_json_path(filename), filename)
    if data is None:
        return default
    # A dict default means callers index it; any other shape counts as unusable.
    if isinstance(default, dict) and not isinstance(data, dict):
        utils.warning_print(f"{filename} is not a JSON object; using defaults.")
        return default
    return data


def save_config_json(filename: str, data: Any) -> Path | None:
    """Write *data* as JSON into the config dir. Returns the path, or None."""
    return utils.write_json_atomic(config_json_path(filename), data, filename)


def remove_config_json(filename: str) -> None:
    """Delete a config-dir JSON file and any stale .tmp sibling."""
    path = config_json_path(filename)
    for candidate in (path, path.with_suffix(path.suffix + ".tmp")):
        try:
            candidate.unlink(missing_ok=True)
        except OSError:
            pass


def _server_record_path(port: int) -> Path:
    return config_dir() / "servers" / f"{port}.json"


def save_server_record(port: int, token: str = "", host: str = "127.0.0.1") -> None:
    """Record a live server so local clients can find its address and port."""
    record: dict[str, Any] = {
        "pid": os.getpid(),
        "host": host,
        "port": port,
        "started_at": datetime.now(UTC).isoformat(),
    }
    if token:
        record["token"] = token
    path = _server_record_path(port)
    tmp = path.with_suffix(".json.tmp")
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            path.parent.chmod(0o700)
        except OSError:
            pass
        # The token grants agent access: created private, never tightened after.
        tmp.unlink(missing_ok=True)
        fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(record, handle)
        os.replace(tmp, path)
    except OSError as exc:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        utils.warning_print(f"Could not write server record: {exc}")


def load_server_records() -> list[dict[str, Any]]:
    """Every recorded server; a record can outlive a crashed process."""
    records: list[dict[str, Any]] = []
    for path in sorted((config_dir() / "servers").glob("*.json")):
        data = _read_json_file(path, "server record")
        if isinstance(data, dict) and isinstance(data.get("port"), int):
            records.append(data)
    return records


def remove_server_record(port: int) -> None:
    """Forget a server that is shutting down."""
    try:
        _server_record_path(port).unlink(missing_ok=True)
    except OSError:
        pass


def _defaults() -> dict[str, Any]:
    return {
        "persist_enabled": True,
        "last_input": "",
        "last_output": "",
        "recent_inputs": [],
        "recent_outputs": [],
        "last_spreadsheet": None,
        "recent_spreadsheets": [],
        # (name, input, output, spreadsheet|None, last_opened); the "Recently opened" rail restores all at once.
        "recent_projects": [],
        # Desktop window rect: {"x", "y", "width", "height"} or None for
        # "use the defaults". See desktop.py.
        "window": None,
        # Independent of persist_enabled: a window rect is not project history.
        "remember_window": True,
        # {"<type>|<id_or_path>|<worksheet>": {pid: name}}; independent of persist_enabled (see set_filename_override).
        "filename_overrides": {},
        # [{url, name, last_used}], newest first; ungated, like filename overrides.
        "remote_hosts": [],
    }


def load_start_settings() -> dict[str, Any]:
    """Return the persisted settings, falling back to defaults on missing/corrupt file."""
    data = _read_json_file(_settings_path(), "start settings")
    if data is None:
        return _defaults()
    if not isinstance(data, dict):
        utils.warning_print("Start settings file is not a JSON object; using defaults.")
        return _defaults()
    merged = _defaults()
    merged.update(data)
    return merged


def save_start_settings(settings: dict[str, Any]) -> None:
    """Persist *settings* to the platform config path via atomic replace."""
    utils.write_json_atomic(_settings_path(), settings, "start settings")


def _prepend_dedup(items: list[Any], new_item: Any, key: Any = None) -> list[Any]:
    if key is None:
        deduped = [x for x in items if x != new_item]
    else:
        # Drop non-dict entries so a malformed file cannot crash the boot-build thread.
        new_key = key(new_item)
        deduped = [x for x in items if isinstance(x, dict) and key(x) != new_key]
    return [new_item] + deduped[: RECENTS_CAP - 1]


def _record_recent_dir(path: str, last_key: str, recents_key: str) -> None:
    """Store *path* under *last_key* and at the head of *recents_key*."""
    with _settings_lock():
        settings = load_start_settings()
        if not settings.get("persist_enabled"):
            return
        if not path:
            return
        settings[last_key] = path
        settings[recents_key] = _prepend_dedup(settings.get(recents_key, []), path)
        save_start_settings(settings)


def record_recent_input(path: str) -> None:
    """Record *path* as the last-used input directory."""
    _record_recent_dir(path, "last_input", "recent_inputs")


def record_recent_output(path: str) -> None:
    """Record *path* as the last-used output directory."""
    _record_recent_dir(path, "last_output", "recent_outputs")


def record_recent_spreadsheet(
    type_: str, id_or_path: str, label: str, worksheet: str = ""
) -> None:
    """Record a spreadsheet selection as last/recent."""
    with _settings_lock():
        settings = load_start_settings()
        if not settings.get("persist_enabled"):
            return
        if type_ not in ("google", "excel") or not id_or_path:
            return
        entry = {
            "type": type_,
            "id_or_path": id_or_path,
            "label": label or id_or_path,
            "worksheet": worksheet,
        }
        settings["last_spreadsheet"] = entry
        settings["recent_spreadsheets"] = _prepend_dedup(
            settings.get("recent_spreadsheets", []),
            entry,
            key=lambda x: (x.get("type"), x.get("id_or_path")),
        )
        save_start_settings(settings)


def _spreadsheet_key(spreadsheet: dict[str, Any] | None) -> tuple[str, str] | None:
    if not spreadsheet:
        return None
    type_ = spreadsheet.get("type") or ""
    id_or_path = spreadsheet.get("id_or_path") or ""
    if not type_ or not id_or_path:
        return None
    return (type_, id_or_path)


def _project_key(project: dict[str, Any]) -> tuple[Any, Any, tuple[str, str] | None]:
    return (
        project.get("input"),
        project.get("output"),
        _spreadsheet_key(project.get("spreadsheet")),
    )


def record_project_session(
    input_dir: str,
    output_dir: str,
    spreadsheet: dict[str, Any] | None = None,
    name: str | None = None,
) -> None:
    """Record an "Open workspace" event as a full project session.

    A project is identified by the triple ``(input, output, spreadsheet_key)``
    where ``spreadsheet_key`` is ``(type, id_or_path)`` or ``None``. Re-opening
    the same triple moves the entry to the front rather than duplicating it.

    *name* is the user's optional label for the project. It is metadata, never
    part of the identity triple, and is tri-state: ``None`` keeps whatever the
    matching entry already had, ``""`` clears it, and a non-empty string sets
    it. The carry-over matters because only the Start overlay knows the name —
    the CLI-launch and Studio sheet-switch call sites pass nothing, and without
    it every relaunch would silently wipe the label.
    """
    with _settings_lock():
        settings = load_start_settings()
        if not settings.get("persist_enabled"):
            return
        if not input_dir or not output_dir:
            return
        projects: list[Any] = settings.get("recent_projects", [])
        entry: dict[str, Any] = {
            "name": "",
            "input": input_dir,
            "output": output_dir,
            "spreadsheet": spreadsheet if spreadsheet else None,
            "last_opened": datetime.now(UTC).isoformat(),
        }
        if name is None:
            key = _project_key(entry)
            for existing in projects:
                if isinstance(existing, dict) and _project_key(existing) == key:
                    entry["name"] = existing.get("name") or ""
                    break
        else:
            entry["name"] = name.strip()
        settings["recent_projects"] = _prepend_dedup(projects, entry, key=_project_key)
        save_start_settings(settings)


def _override_key(type_: str, id_or_path: str, worksheet: str = "") -> str:
    """Identity of the source a set of filename overrides belongs to.

    The worksheet is part of the key on purpose: one workbook can hold several
    studies, and a ``P01`` override for one of them must not leak into another.
    Mind maps (``type_ == "mindnode"``) have no worksheet and key on the bundle
    path alone.
    """
    return f"{type_}|{id_or_path}|{worksheet or ''}"


def filename_overrides(
    type_: str, id_or_path: str, worksheet: str = ""
) -> dict[str, str]:
    """Return ``{participant: filename}`` overrides for one spreadsheet/mind map.

    These win over the spreadsheet's own ``Filename`` row; see
    ``spreadsheet.participant_filename_overrides``.
    """
    if not type_ or not id_or_path:
        return {}
    stored = load_start_settings().get("filename_overrides")
    if not isinstance(stored, dict):
        return {}
    entry = stored.get(_override_key(type_, id_or_path, worksheet))
    if not isinstance(entry, dict):
        return {}
    return {str(k): str(v) for k, v in entry.items() if v}


def set_filename_override(
    type_: str, id_or_path: str, worksheet: str, participant: str, value: str
) -> dict[str, str]:
    """Set (or, with an empty *value*, clear) one participant's filename override.

    Returns the source's full override map after the write, so a caller can
    re-resolve without a second read.

    Ungated by ``persist_enabled``: that toggle is about the project history the
    Start overlay collects, while an override is functional configuration — it
    decides which file a participant's clips are cut from. Dropping it on the
    floor because recents are off would silently resurrect the naming mismatch
    the user just fixed.
    """
    with _settings_lock():
        settings = load_start_settings()
        if not type_ or not id_or_path or not participant:
            return {}
        stored = settings.get("filename_overrides")
        if not isinstance(stored, dict):
            stored = {}
        key = _override_key(type_, id_or_path, worksheet)
        entry = stored.get(key)
        entry = dict(entry) if isinstance(entry, dict) else {}
        cleaned = (value or "").strip()
        if cleaned:
            entry[participant] = cleaned
        else:
            entry.pop(participant, None)
        if entry:
            stored[key] = entry
        else:
            stored.pop(key, None)  # do not accrete empty source dicts
        settings["filename_overrides"] = stored
        save_start_settings(settings)
        return entry


def record_remote_host(url: str, name: str = "") -> list[dict[str, Any]]:
    """Put a host the user joined at the head of the saved list; returns the list."""
    with _settings_lock():
        settings = load_start_settings()
        hosts = settings.get("remote_hosts")
        entry = {
            "url": url,
            "name": name,
            "last_used": datetime.now(UTC).isoformat(timespec="seconds"),
        }
        settings["remote_hosts"] = _prepend_dedup(
            hosts if isinstance(hosts, list) else [],
            entry,
            key=lambda x: x.get("url"),
        )
        save_start_settings(settings)
        return settings["remote_hosts"]


def forget_remote_host(url: str) -> list[dict[str, Any]]:
    """Drop one saved host; returns the remaining list."""
    with _settings_lock():
        settings = load_start_settings()
        hosts = settings.get("remote_hosts")
        kept = [
            h
            for h in (hosts if isinstance(hosts, list) else [])
            if isinstance(h, dict) and h.get("url") != url
        ]
        settings["remote_hosts"] = kept
        save_start_settings(settings)
        return kept


def load_window_geometry() -> dict[str, int] | None:
    """Return the persisted desktop window rect, or None if absent/malformed.

    Shape only: the caller owns every judgement about whether the rect is
    *usable* (min size, on-screen), because that needs screen geometry this
    module has no business knowing about.
    """
    window = load_start_settings().get("window")
    if not isinstance(window, dict):
        return None
    rect: dict[str, int] = {}
    for key in ("x", "y", "width", "height"):
        value = window.get(key)
        # bool is an int subclass and would sail through int(); reject it.
        if not isinstance(value, (int, float)) or isinstance(value, bool):
            return None
        rect[key] = int(value)
    return rect


def record_window_geometry(x: int, y: int, width: int, height: int) -> None:
    """Record the desktop window's rect for the next launch.

    Gated on ``remember_window``, not ``persist_enabled`` — see ``_defaults``.
    """
    with _settings_lock():
        settings = load_start_settings()
        if not settings.get("remember_window"):
            return
        if width <= 0 or height <= 0:
            return
        settings["window"] = {
            "x": int(x),
            "y": int(y),
            "width": int(width),
            "height": int(height),
        }
        save_start_settings(settings)


def clear_window_geometry() -> None:
    """Forget the stored window rect so the next launch uses the defaults.

    Ungated by ``persist_enabled``, like ``set_persist_enabled``: an explicit
    reset has to take effect whatever the toggle says.
    """
    with _settings_lock():
        settings = load_start_settings()
        settings["window"] = None
        save_start_settings(settings)


def set_persist_enabled(enabled: bool) -> None:
    """Toggle the persist_enabled flag and save."""
    with _settings_lock():
        settings = load_start_settings()
        settings["persist_enabled"] = bool(enabled)
        save_start_settings(settings)


def set_remember_window(enabled: bool) -> None:
    """Toggle the remember_window flag and save.

    Turning it off also drops the stored rect, so the next launch opens at the
    default rather than at whatever was last recorded.
    """
    with _settings_lock():
        settings = load_start_settings()
        settings["remember_window"] = bool(enabled)
        if not enabled:
            settings["window"] = None
        save_start_settings(settings)
