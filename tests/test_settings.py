"""One rule set for saved settings, whichever side reads the file."""

import argparse
import copy
from pathlib import Path

import pytest

import cli
import config
import settings
import start_settings
import video

_READ_BY_BOTH = (
    "AI_ENABLED",
    "AI_TRANSCRIPTION_ENABLED",
    "COLLAB_ENABLED",
    "COLLAB_ALLOWED_NAMES",
    "MARK_CATEGORIES",
)


@pytest.fixture(autouse=True)
def _start_from_defaults(monkeypatch):
    monkeypatch.setattr(config, "BIND_HOST", config.BIND_HOST)
    for name in config.STUDIO_SETTINGS:
        default = copy.deepcopy(config.SETTING_DEFAULTS[name])
        monkeypatch.setattr(config, name, default)


def _save(**values):
    start_settings.save_config_json(config.STUDIO_SETTINGS_FILENAME, values)


def _saved():
    return start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME, default={})


def test_the_suite_never_reaches_the_real_settings_file():
    assert Path.home() != Path("~").expanduser()
    assert Path.home() in start_settings.config_dir().parents


def _read_by_cli() -> dict:
    cli._apply_ai_switches(argparse.Namespace())
    cli._apply_share_settings(argparse.Namespace(host=None))
    return {
        "AI_ENABLED": config.AI_ENABLED,
        "AI_TRANSCRIPTION_ENABLED": config.AI_TRANSCRIPTION_ENABLED,
        "COLLAB_ENABLED": config.BIND_HOST == "0.0.0.0",
        "COLLAB_ALLOWED_NAMES": config.COLLAB_ALLOWED_NAMES,
        "MARK_CATEGORIES": settings.saved_values("MARK_CATEGORIES")["MARK_CATEGORIES"],
    }


@pytest.mark.parametrize(
    "bad", [None, "banana", 7, [], ["ok.example", "not a host"], {"Bad Key": 1}]
)
def test_cli_and_app_agree_on_a_bad_saved_value(bad):
    _save(**dict.fromkeys(_READ_BY_BOTH, bad))
    by_cli = _read_by_cli()
    settings.load()
    assert by_cli == {name: getattr(config, name) for name in _READ_BY_BOTH}


def test_allowed_names_survive_a_save_after_the_cli_read_them():
    """The command line sets them first; they must not become the default."""
    _save(COLLAB_ALLOWED_NAMES=["lab.example"])
    _read_by_cli()
    settings.load()
    settings.save()
    assert _saved() == {"COLLAB_ALLOWED_NAMES": ["lab.example"]}


def test_a_card_flag_keeps_the_card_another_project_saved():
    _save(TITLECARD_IMAGE="mine.png")
    settings.pin("TITLECARD_IMAGE", "")
    settings.load()
    settings.save()
    assert _saved() == {"TITLECARD_IMAGE": "mine.png"}


def test_only_changed_settings_reach_the_file():
    config.REENCODING = not config.SETTING_DEFAULTS["REENCODING"]
    settings.save()
    assert _saved() == {"REENCODING": config.REENCODING}
    config.REENCODING = not config.REENCODING
    settings.save()
    assert not settings.path().is_file()


def test_a_card_flag_takes_only_images(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    settings.card_images_dir().mkdir()
    for name in ("card.png", "notes.txt"):
        (settings.card_images_dir() / name).write_bytes(b"x")
    assert settings.parse_text("TITLECARD_IMAGE", "card.png") == (
        True,
        "card.png",
        None,
    )
    assert settings.parse_text("TITLECARD_IMAGE", "notes.txt")[0] is False


_FORMATS = [
    ("SCREENSHOT_FORMAT", ".webp", "libwebp"),
    ("GIF_FORMAT", ".webp", "libwebp"),
    ("GIF_FORMAT", ".webm", "libvpx-vp9"),
]


@pytest.fixture
def bare_ffmpeg(monkeypatch):
    """An ffmpeg without the WebP and WebM encoders."""
    monkeypatch.setattr(video, "check_webp_support", lambda: False)
    monkeypatch.setattr(video, "check_vp9_support", lambda: False)


@pytest.mark.parametrize("name, ext, encoder", _FORMATS)
def test_a_saved_format_ffmpeg_lacks_falls_back(
    bare_ffmpeg, capsys, name, ext, encoder
):
    _save(**{name: ext})
    settings.load()
    settings.revert_unsupported()
    assert getattr(config, name) == config.SETTING_DEFAULTS[name]
    assert encoder in capsys.readouterr().out


@pytest.mark.parametrize("name, ext, encoder", _FORMATS)
def test_a_new_format_ffmpeg_lacks_is_refused(bare_ffmpeg, name, ext, encoder):
    applied, error, extra = settings.apply({"settings": {name: ext}}, local=True)
    assert applied == {}
    assert error is not None and encoder in error
    assert extra == {"setting": name}
    # Already stored: it must not block saving something else.
    setattr(config, name, ext)
    change = {"settings": {name: ext, "WEBP_QUALITY": 70}}
    assert settings.apply(change, local=True)[1] is None


@pytest.mark.parametrize("name, ext, encoder", _FORMATS)
def test_a_format_flag_ffmpeg_lacks_stops_the_run(
    bare_ffmpeg, monkeypatch, capsys, name, ext, encoder
):
    monkeypatch.setattr(video, "check_ffmpeg_tools_available", lambda: True)
    argv = ["clipgen.py", "--gallery", "--no-input", "--set", f"{name}={ext}"]
    monkeypatch.setattr("sys.argv", argv)
    with pytest.raises(SystemExit) as stop:
        cli.main()
    assert stop.value.code == 1
    assert encoder in capsys.readouterr().out
