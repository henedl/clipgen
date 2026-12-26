"""The user's settings: load, check, change and save ``studio_settings.json``.

The file sits in the per-user config dir beside ``start.json``: settings belong
to the person, so opening another project keeps them. It holds only values that
differ from ``config.SETTING_DEFAULTS``. The live values are ``config``'s own
attributes, described by ``config.STUDIO_SETTINGS``. Flask-free: ``server.py``
owns the routes and stops the work a changed switch ends.
"""

import copy
import re
from pathlib import Path
from typing import Any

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


def check(name: str, value: Any) -> tuple[bool, Any, str | None]:
    """Check *value* for the setting *name*, for a saved file and a change alike.

    Returns ``(ok, cleaned, error)``. A number that will not parse gives no
    error: the Settings page skips it.
    """
    meta = config.STUDIO_SETTINGS[name]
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
    return utils.coerce_setting(name, value, config.SETTING_DEFAULTS[name], meta)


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
