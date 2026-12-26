"""One rule set for saved settings, whichever side reads the file."""

import argparse
import copy
from pathlib import Path

import pytest

import cli
import cli_event_clips
import config
import settings
import start_settings
import utils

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
        "MARK_CATEGORIES": cli_event_clips._saved_mark_categories(),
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
    utils.pin_setting("TITLECARD_IMAGE", "")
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
