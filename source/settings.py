"""The user's settings: load, check, change and save ``studio_settings.json``.

The file sits in the per-user config dir beside ``start.json``: settings belong
to the person, so opening another project keeps them. It holds only values that
differ from ``config.SETTING_DEFAULTS``. The live values are ``config``'s own
attributes, described by ``config.STUDIO_SETTINGS``. Flask-free: ``server.py``
owns the routes and stops the work a changed switch ends.
"""

import copy
import math
import re
import string
from pathlib import Path
from typing import Any
from urllib.parse import urlsplit

import config
import start_settings
import utils
import video

# Values the file keeps while this run uses another: a flag's, or a missing card's.
_kept: dict[str, Any] = {}

# A reset never flips the AI switches, vision, agent access or sharing back.
_RESET_KEEPS = ("AI", "Vision", "Agents", "Sharing")

# Structure only: the actions live in assets/web/hotkeys.js, and unknown ids do nothing.
HOTKEY_ID_RE = re.compile(r"^[a-z][a-zA-Z0-9]*(\.[a-zA-Z0-9]+)+$")
HOTKEY_COMBO_RE = re.compile(
    r"^((Mod|Ctrl|Alt|Shift)\+)*([\x21-\x7E]|[A-Za-z][A-Za-z0-9]+)$"
)
HOTKEY_RESERVED_KEYS = ("Escape", "Tab")

CARD_EXTS = (".png", ".jpg", ".jpeg", ".webp")
_MAX_SHARED_FOLDERS = 20
_MAX_HOST_NAMES = 20
_MARK_KEY_RE = re.compile(r"^[a-z0-9_]+$")
_COLOR_RE = re.compile(r"^#[0-9a-fA-F]{6}$")

# Shapes that a single typed value can't express; the Settings page edits them.
TEXT_REFUSED_TYPES = ("hotkeys", "folder_list", "mark_categories")
# What ``--set`` calls the built-in card choices.
_CARD_WORDS = {
    "default": "",
    "color": config.CARD_IMAGE_COLOR,
    "none": config.CARD_IMAGE_NONE,
    "off": config.CARD_IMAGE_NONE,
}


# ---- Checking a value ----


def _check_hotkeys(value: Any) -> dict[str, str] | None:
    """Clean a hotkey-overrides payload; None when its shape is wrong.

    Keys are action ids. Values are ``""`` (shortcut off) or combos like
    ``Mod+Shift+Z`` split by spaces. Escape and Tab stay reserved.
    """
    if not isinstance(value, dict):
        return None
    cleaned: dict[str, str] = {}
    for action, combos in value.items():
        if not isinstance(action, str) or not HOTKEY_ID_RE.match(action):
            return None
        if not isinstance(combos, str):
            return None
        for combo in combos.split():
            if not HOTKEY_COMBO_RE.match(combo):
                return None
            if combo.split("+")[-1] in HOTKEY_RESERVED_KEYS:
                return None
        cleaned[action] = combos.strip()
    return cleaned


def _check_folders(value: Any) -> list[str] | None:
    """Clean a list of absolute folder paths; None when the shape is wrong."""
    if not isinstance(value, list) or len(value) > _MAX_SHARED_FOLDERS:
        return None
    folders: list[str] = []
    for item in value:
        if not isinstance(item, str):
            return None
        text = item.strip()
        if not text:
            continue
        path = Path(text).expanduser()
        if not path.is_absolute():
            return None
        if str(path) not in folders:
            folders.append(str(path))
    return folders


def card_images_dir() -> Path:
    """Folder of uploaded card images, shared by titlecards and endcards."""
    return utils.get_effective_output_dir() / config.TITLECARD_IMAGES_DIRNAME


def _is_card_name(value: Any) -> bool:
    """A bare image filename, whether or not this output folder holds it."""
    if not isinstance(value, str) or Path(value).name != value:
        return False
    return Path(value).suffix.lower() in CARD_EXTS


def _is_card_choice(value: Any) -> bool:
    """A built-in card choice, or an image this output folder holds."""
    if value in ("", config.CARD_IMAGE_COLOR, config.CARD_IMAGE_NONE):
        return True
    return _is_card_name(value) and (card_images_dir() / value).is_file()


def _check_marks(value: Any) -> dict[str, dict[str, str]] | None:
    """Clean a ``MARK_CATEGORIES`` value; None when its shape is wrong."""
    if not isinstance(value, dict):
        return None
    cleaned: dict[str, dict[str, str]] = {}
    for raw_key, raw_entry in value.items():
        if not isinstance(raw_key, str):
            return None
        key = raw_key.strip()
        if not key or not _MARK_KEY_RE.match(key):
            return None
        if not isinstance(raw_entry, dict):
            return None
        label = str(raw_entry.get("label", "")).strip()
        color = str(raw_entry.get("color", "")).strip()
        if not label or not _COLOR_RE.match(color):
            return None
        cleaned[key] = {"label": label, "color": color}
    return cleaned


def _prompt_error(text: str, placeholders: list[str]) -> str | None:
    """Why a user-edited thinking-agent prompt can't be saved, or None.

    A prompt with *placeholders* goes through ``.format()``, so it must hold each
    one and no other. One without (the ``*_SYSTEM`` strings) takes any text.
    """
    if not placeholders:
        return None
    allowed = set(placeholders)
    used: set[str] = set()
    try:
        for _literal, field_name, _spec, _conv in string.Formatter().parse(text):
            if field_name:
                # Strip any attribute/index access, e.g. "{a.b}" / "{a[0]}".
                used.add(re.split(r"[.\[]", field_name, maxsplit=1)[0])
    except (ValueError, IndexError):
        return "unbalanced { } braces — escape literal braces as {{ and }}"
    missing = allowed - used
    if missing:
        return "missing required placeholder(s): " + ", ".join(
            "{" + p + "}" for p in sorted(missing)
        )
    # Ground truth: .format() catches stray positional {} and nested format-spec
    # references parse() misses.
    try:
        text.format(**dict.fromkeys(placeholders, ""))
    except (KeyError, IndexError, ValueError) as exc:
        bad = exc.args[0] if exc.args else exc
        return f"references an unknown placeholder ({bad}); allowed: " + ", ".join(
            "{" + p + "}" for p in placeholders
        )
    return None


def _to_bool(value: Any) -> bool:
    """Bools pass through; strings like 'true'/'1'/'yes'/'on' are True."""
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in ("true", "1", "yes", "on")


def check(name: str, value: Any) -> tuple[bool, Any, str | None]:
    """Check *value* for the setting *name*: saved, typed or sent by the page.

    Returns ``(ok, cleaned, error)``. The type follows the default. A number
    that will not parse gives no error: the Settings page skips it.
    """
    meta = config.STUDIO_SETTINGS.get(name, {})
    stype = meta.get("type")
    if stype == "hotkeys":
        hotkeys = _check_hotkeys(value)
        if hotkeys is None:
            return False, None, f"Invalid {name} payload"
        return True, hotkeys, None
    if stype == "card_picker":
        if not _is_card_choice(value):
            return False, None, f"Invalid {name} payload"
        return True, value, None
    if stype == "folder_list":
        folders = _check_folders(value)
        if folders is None:
            return False, None, f"Invalid {name}: expected absolute folder paths"
        return True, folders, None
    if stype == "mark_categories":
        marks = _check_marks(value)
        if marks is None:
            return False, None, f"Invalid {name} payload"
        return True, marks, None
    if stype == "prompt":
        text = str(value)
        err = _prompt_error(text, meta.get("placeholders") or [])
        if err is not None:
            return False, None, f"Invalid {name}: {err}"
        return True, text, None
    if stype == "multi_select":
        options = meta.get("options") or []
        picked = value.split(",") if isinstance(value, str) else value
        if not isinstance(picked, list):
            return False, None, f"Invalid {name}: expected a list"
        picked = [str(v).strip() for v in picked if str(v).strip()]
        bad = [v for v in picked if v not in options]
        if bad:
            return False, None, f"Invalid {name}: expected some of {', '.join(options)}"
        return True, [o for o in options if o in picked], None
    if stype == "host_list":
        typed = value.split(",") if isinstance(value, str) else value
        if not isinstance(typed, list) or len(typed) > _MAX_HOST_NAMES:
            return False, None, f"Invalid {name}: expected a list of names"
        # Imported here: collab pulls in urllib.request, which few runs need.
        import collab

        hosts: list[str] = []
        for entry in (str(v).strip() for v in typed):
            host = collab.host_name(entry)
            if entry and not host:
                return False, None, f"Invalid {name}: {entry} is not a hostname"
            if host and host not in hosts:
                hosts.append(host)
        return True, hosts, None
    if name in ("TITLECARD_COLOR", "ENDCARD_COLOR"):
        color = str(value)
        if not _COLOR_RE.match(color):
            return False, None, f"Invalid {name}: expected a #rrggbb hex color"
        return True, color, None
    if stype == "model_select" and meta.get("provider") == "whisper":
        import transcripts

        text = str(value).strip()
        known = [str(m["name"]) for m in transcripts.WHISPER_MODELS]
        # A Hugging Face repo id (owner/name) also loads.
        if text not in known and "/" not in text:
            return False, None, f"Invalid {name}: expected one of {', '.join(known)}"
        return True, text, None
    if name == "SOURCE_FILENAME_PATTERN":
        text = str(value).strip()
        err = utils.validate_source_filename_pattern(text)
        if err is not None:
            return False, None, f"Invalid {name}: {err}"
        return True, text, None

    expected_type = type(config.SETTING_DEFAULTS[name])
    try:
        if expected_type is bool:
            coerced: Any = _to_bool(value)
        elif expected_type is int:
            coerced = int(value)
        elif expected_type is float:
            coerced = float(value)
        else:
            coerced = str(value)
    except (ValueError, TypeError):
        return False, None, None
    options = meta.get("options")
    if stype == "select" and options and coerced not in options:
        shown = ", ".join(str(o) for o in options)
        return False, None, f"Invalid {name}: expected one of {shown}"
    if expected_type in (int, float) and isinstance(coerced, (int, float)):
        if not math.isfinite(coerced):
            return False, None, f"Invalid {name}: expected a number"
        low, high = meta.get("min"), meta.get("max")
        if low is not None and coerced < low:
            return False, None, f"Invalid {name}: must be at least {low}"
        if high is not None and coerced > high:
            return False, None, f"Invalid {name}: must be at most {high}"
    if meta.get("format") == "url" and isinstance(coerced, str):
        coerced = coerced.strip()
        parts = urlsplit(coerced)
        if parts.scheme not in ("http", "https") or not parts.netloc:
            return False, None, f"Invalid {name}: expected an http:// address"
    return True, coerced, None


def pin(name: str, value: Any) -> None:
    """Set a setting for this run; saved settings cannot replace it."""
    config.CLI_PINNED.add(name)
    setattr(config, name, value)


def parse_text(name: str, raw: str) -> tuple[bool, Any, str | None]:
    """Check typed text (``--set``, the settings grid) for the setting *name*."""
    if name not in config.SETTING_DEFAULTS:
        return False, None, f"Unknown setting {name}."
    stype = config.STUDIO_SETTINGS.get(name, {}).get("type")
    if stype in TEXT_REFUSED_TYPES:
        return False, None, f"Change {name} in Settings."
    if stype == "card_picker":
        text = raw.strip()
        choice = _CARD_WORDS.get(text.lower(), text)
        if not text or not _is_card_choice(choice):
            return False, None, f"Invalid {name}: none, default, color or an upload"
        return True, choice, None
    ok, value, error = check(name, raw)
    if not ok:
        return False, None, error or f"Invalid {name}: {raw!r}."
    return True, value, None


# ---- The saved file ----


def path() -> Path:
    """Where the settings are saved."""
    return start_settings.config_json_path(config.STUDIO_SETTINGS_FILENAME)


def saved_values(*names: str) -> dict[str, Any]:
    """What each of *names* is this run: a flag's value, the saved one, or the default.

    For the command line, which follows only a few saved settings.
    """
    data = start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME, default={})
    values: dict[str, Any] = {}
    for name in names:
        values[name] = copy.deepcopy(config.SETTING_DEFAULTS[name])
        if name in config.CLI_PINNED:
            values[name] = getattr(config, name)
        elif name in data:
            ok, value, _ = check(name, data[name])
            if ok:
                values[name] = value
    return values


def load() -> dict[str, Any]:
    """Apply the saved settings to ``config``; return the ones applied.

    A value that fails its check is skipped. A flag's value wins for this run.
    """
    data = start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME, default={})
    applied: dict[str, Any] = {}
    with config.SETTINGS_LOCK:
        for name, saved in data.items():
            if name not in config.STUDIO_SETTINGS:
                continue
            ok, value, _ = check(name, saved)
            card = config.STUDIO_SETTINGS[name].get("type") == "card_picker"
            if not ok and card and _is_card_name(saved):
                # Another project's upload: use the bundled card until it opens.
                _kept[name] = saved
                ok, value = True, ""
            elif ok and name in config.CLI_PINNED:
                _kept[name] = value
            if ok and name not in config.CLI_PINNED:
                setattr(config, name, value)
                applied[name] = value
    return applied


def save() -> None:
    """Write every setting that differs from its default; no file when none does."""
    changed: dict[str, Any] = {}
    for name in config.STUDIO_SETTINGS:
        default = config.SETTING_DEFAULTS[name]
        # A flag's value is for this run only.
        live = default if name in config.CLI_PINNED else getattr(config, name)
        value = _kept.get(name, live)
        if value != default:
            changed[name] = value
    if changed:
        start_settings.save_config_json(config.STUDIO_SETTINGS_FILENAME, changed)
    else:
        start_settings.remove_config_json(config.STUDIO_SETTINGS_FILENAME)


def revalidate_cards() -> None:
    """Re-check card picks against the open output folder's uploads."""
    with config.SETTINGS_LOCK:
        for name, meta in config.STUDIO_SETTINGS.items():
            if meta.get("type") != "card_picker" or name in config.CLI_PINNED:
                continue
            wanted = _kept.pop(name, getattr(config, name))
            if not _is_card_choice(wanted):
                _kept[name] = wanted
                wanted = ""
            setattr(config, name, wanted)


def revert_unsupported() -> None:
    """Drop saved choices this ffmpeg can't carry out, with a warning.

    ``cli.main`` checks flags and defaults before the saved file loads. By now
    the server is starting, so this warns instead of exiting.
    """
    webp_names = [
        name
        for name in ("SCREENSHOT_FORMAT", "GIF_FORMAT")
        if str(getattr(config, name)).lower() == ".webp"
    ]
    if webp_names and not video.check_webp_support():
        with config.SETTINGS_LOCK:
            for name in webp_names:
                setattr(config, name, config.SETTING_DEFAULTS[name])
        utils.warning_print(
            f"{', '.join(webp_names)} set to .webp but ffmpeg lacks libwebp; "
            f"reverting to the default format."
        )
    if config.GIF_FORMAT.lower() == ".webm" and not video.check_vp9_support():
        with config.SETTINGS_LOCK:
            config.GIF_FORMAT = config.SETTING_DEFAULTS["GIF_FORMAT"]
        utils.warning_print(
            "GIF_FORMAT set to .webm but ffmpeg lacks libvpx-vp9; "
            "reverting to the default format."
        )
    if (
        config.TITLECARD_IMAGE != config.CARD_IMAGE_NONE
        and not video.check_drawtext_support()
    ):
        with config.SETTINGS_LOCK:
            config.TITLECARD_IMAGE = config.CARD_IMAGE_NONE
        utils.warning_print(
            "Titlecards are enabled but ffmpeg lacks the drawtext filter; "
            "disabling titlecards for this run."
        )


# ---- The Settings page ----


def records() -> list[dict[str, Any]]:
    """Every setting as the Settings page draws it."""
    return [
        {
            "name": name,
            "value": getattr(config, name),
            "default": config.SETTING_DEFAULTS[name],
            "label": meta["label"],
            "description": meta["description"],
            "tab": meta.get("tab", "General"),
            "group": meta.get("group", ""),
            "advanced": bool(meta.get("advanced")),
            "type": meta.get("type", "str"),
            "options": meta.get("options"),
            "optionLabels": meta.get("option_labels"),
            "min": meta.get("min"),
            "max": meta.get("max"),
            "step": meta.get("step"),
            "provider": meta.get("provider"),
            "kind": meta.get("kind"),
            # Which AI switch greys this row, if any.
            "ai": meta.get("ai"),
            "emptyLabel": meta.get("emptyLabel"),
            "placeholders": meta.get("placeholders"),
            # A guest browser sees these read-only.
            "hostOnly": name not in config.GUEST_SETTINGS,
        }
        for name, meta in config.STUDIO_SETTINGS.items()
    ]


def _release(name: str) -> None:
    """Let a change replace a flag's value and whatever the file kept."""
    config.CLI_PINNED.discard(name)
    _kept.pop(name, None)


def _reset(directive: Any) -> tuple[dict[str, Any], str | None, dict[str, Any]]:
    """Put every setting, or one tab's, back to its default; see :func:`apply`."""
    if directive == "all":
        tab = None
    elif isinstance(directive, str) and directive.startswith("tab:"):
        tab = directive[len("tab:") :]
    else:
        return {}, f"Invalid reset directive: {directive!r}", {}
    applied: dict[str, Any] = {}
    skipped: list[str] = []
    with config.SETTINGS_LOCK:
        for name, meta in config.STUDIO_SETTINGS.items():
            if tab is not None and meta.get("tab", "General") != tab:
                continue
            if meta.get("group") in _RESET_KEEPS:
                # A hidden setting has no row to name.
                if meta.get("type") != "hidden":
                    skipped.append(name)
                continue
            _release(name)
            applied[name] = copy.deepcopy(config.SETTING_DEFAULTS[name])
            setattr(config, name, applied[name])
    save()
    return applied, None, {"skipped": skipped}


def _refuse_unsupported(values: dict[str, Any]) -> tuple[str, str] | None:
    """The setting and message for a choice this ffmpeg can't carry out."""
    for name in ("SCREENSHOT_FORMAT", "GIF_FORMAT"):
        if name not in values:
            continue
        new_value = str(values[name]).lower()
        # A stored value must not block edits to other settings.
        if new_value == str(getattr(config, name)).lower():
            continue
        if new_value == ".webp" and not video.check_webp_support():
            return name, (
                f"WebP not available: ffmpeg has no libwebp encoder. "
                f"Install an ffmpeg build with libwebp to set {name} to .webp."
            )
        if new_value == ".webm" and not video.check_vp9_support():
            return name, (
                f"WebM not available: ffmpeg has no libvpx-vp9 encoder. "
                f"Install an ffmpeg build with libvpx to set {name} to .webm."
            )
    off = config.CARD_IMAGE_NONE
    if (
        values.get("TITLECARD_IMAGE", off) != off
        and config.TITLECARD_IMAGE == off
        and not video.check_drawtext_support()
    ):
        return "TITLECARD_IMAGE", (
            "Titlecards not available: ffmpeg lacks the drawtext filter "
            "(requires libfreetype). Install an ffmpeg build with libfreetype to enable titlecards."
        )
    return None


def apply(
    data: dict[str, Any], *, local: bool
) -> tuple[dict[str, Any], str | None, dict[str, Any]]:
    """Check, set and save a change from the Settings page, or a reset.

    *local* is False for a guest's browser. Returns ``(applied, error, extra)``.
    ``extra`` holds reply fields: ``setting`` names a refused key, ``skipped``
    the ones a reset kept. One bad value changes nothing.
    """
    if data.get("reset") is not None:
        if not local:
            message = "Only the host computer can reset settings."
            return {}, message, {"reason": "host_only"}
        return _reset(data["reset"])

    values = data.get("settings")
    if not isinstance(values, dict):
        return {}, "Invalid settings payload", {}
    refused = _refuse_unsupported(values)
    if refused is not None:
        name, error = refused
        return {}, error, {"setting": name}

    applied: dict[str, Any] = {}
    for name, value in values.items():
        if name not in config.STUDIO_SETTINGS:
            continue
        ok, cleaned, error = check(name, value)
        if error is not None:
            return {}, error, {"setting": name}
        if not ok:
            continue
        if not local and name not in config.GUEST_SETTINGS:
            # The page sends every key; only a real change is refused.
            if cleaned != getattr(config, name):
                message = "Only the host computer can change this setting."
                return {}, message, {"setting": name, "reason": "host_only"}
            continue
        applied[name] = cleaned
    with config.SETTINGS_LOCK:
        for name, value in applied.items():
            if value != getattr(config, name):
                _release(name)
            setattr(config, name, value)
    save()
    return applied, None, {}
