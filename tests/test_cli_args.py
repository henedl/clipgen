import os
import sys
from argparse import Namespace
from pathlib import Path
from unittest.mock import Mock

import pytest

import cli
import app
import utils


def _base_args(**overrides):
    args = {
        "batch": False,
        "lines": None,
        "range": None,
        "category": None,
        "cell": None,
        "participant": None,
        "keyword": False,
        "severity": None,
        "mixed": None,
        "reel": None,
        "chronologic": None,
        "highlights": None,
        "screen": False,
        "gif": False,
        "no_input": False,
        "verbose": False,
        "spreadsheet": None,
        "viewer": False,
        "open": None,
        "transcribe_sources": False,
        "ss_task": None,
        "ss_list": None,
        "ss_target_color": None,
        "ss_tolerance": None,
        "ss_threshold": None,
        "ss_reference_timestamp": None,
        "ss_text": None,
        "ss_fuzzy_threshold": None,
        "ss_operator": None,
        "ss_target_value": None,
        "ss_range_min": None,
        "ss_range_max": None,
        "ss_speedup": None,
        "ss_output_format": None,
        "ss_span": None,
        "ss_interval": None,
        "ss_event_label": None,
        "analyze": None,
        "export": False,
    }
    args.update(overrides)
    return Namespace(**args)


def test_parse_arguments_rejects_conflicting_mode_flags(monkeypatch):
    monkeypatch.setattr("sys.argv", ["clipgen.py", "-b", "-l", "5"])
    with pytest.raises(SystemExit) as exc:
        cli.parse_arguments()
    assert exc.value.code == 2


def test_parse_arguments_rejects_conflicting_output_flags(monkeypatch):
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--screen", "--gif"])
    with pytest.raises(SystemExit) as exc:
        cli.parse_arguments()
    assert exc.value.code == 2


def test_parse_arguments_export_flag(monkeypatch):
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--export"])
    args = cli.parse_arguments()
    assert getattr(args, "export", False) is True


def test_export_dispatch_calls_run_cli_export(monkeypatch):
    """--export must dispatch to data_export.run_cli_export and exit cleanly."""
    import data_export

    args = _base_args(export=True)
    called = {}

    def fake_run():
        called["yes"] = True
        return 0

    monkeypatch.setattr(data_export, "run_cli_export", fake_run)
    with pytest.raises(SystemExit) as exc:
        cli._dispatch_standalone_mode(args, cli_mode=True, gallery_arg=None)
    assert exc.value.code == 0
    assert called.get("yes") is True


def test_export_conflicts_with_studio(monkeypatch):
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--export", "--open"])
    args = cli.parse_arguments()
    with pytest.raises(SystemExit) as exc:
        cli._validate_mode_conflicts(args)
    assert exc.value.code == 1


@pytest.mark.parametrize(
    "argv",
    [
        ["clipgen.py", "--profile", "--ss-task", "change", "P01"],
        ["clipgen.py", "--profile", "--open", "screenspace"],
        ["clipgen.py", "--profile-output", "/tmp/p.json", "--open", "screenspace"],
    ],
)
def test_profile_combines_with_modes(monkeypatch, argv):
    """--profile is a run option like -v: never a mode conflict."""
    monkeypatch.setattr("sys.argv", argv)
    args = cli.parse_arguments()
    assert args.profile is True or args.profile_output
    cli._validate_mode_conflicts(args)  # must not SystemExit


def test_profile_flag_enables_profiling(monkeypatch):
    import atexit

    import config
    import profiling

    monkeypatch.setattr(config, "PROFILING", False)
    monkeypatch.setattr(atexit, "register", lambda fn: fn)  # no process-exit hook
    args = _base_args(profile=True)
    cli._apply_config_overrides(args, cli_mode=True)
    assert config.PROFILING is True
    profiling.reset()


def test_set_flag_pins_config(monkeypatch):
    import config

    monkeypatch.setattr(config, "AUDIO_NORMALIZE", True)
    monkeypatch.setattr(config, "TRANSCRIBE_MODEL", "base")
    args = _base_args(set_pairs=["audio_normalize=false", "TRANSCRIBE_MODEL=small"])
    cli._apply_config_overrides(args, cli_mode=True)
    assert config.AUDIO_NORMALIZE is False
    assert config.TRANSCRIBE_MODEL == "small"
    assert config.CLI_PINNED == {"AUDIO_NORMALIZE": True, "TRANSCRIBE_MODEL": "base"}


@pytest.mark.parametrize(
    "pair,attr,expected",
    [
        ("TRANSCRIBE_VAD_THRESHOLD=0", "TRANSCRIBE_VAD_THRESHOLD", 0.0),
        (
            "TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD=2.5",
            "TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD",
            2.5,
        ),
        ("LLM_SUMMARY_MODEL=gemma3:4b", "LLM_SUMMARY_MODEL", "gemma3:4b"),
        ("TRANSCRIBE_FORMAT=vtt", "TRANSCRIBE_FORMAT", "vtt"),
        ("FILMSTRIP_ENABLED=yes", "FILMSTRIP_ENABLED", True),
        ("GALLERY_BUNDLE_ENABLED=1", "GALLERY_BUNDLE_ENABLED", True),
        ("ENDCARD_IMAGE=none", "ENDCARD_IMAGE", "__none__"),
        ("TRANSCRIBE_SPEAKERS=4", "TRANSCRIBE_SPEAKERS", 4),
        ("TITLECARD_IMAGE=default", "TITLECARD_IMAGE", ""),
        ("TITLECARD_IMAGE=off", "TITLECARD_IMAGE", "__none__"),
        (
            "SCREENSPACE_HEATMAP_TOOLS=change, flow",
            "SCREENSPACE_HEATMAP_TOOLS",
            ["flow", "change"],
        ),
        ("SCREENSPACE_HEATMAP_TOOLS=", "SCREENSPACE_HEATMAP_TOOLS", []),
        ("TRANSCRIBE_MODEL=small", "TRANSCRIBE_MODEL", "small"),
        ("TRANSCRIBE_MODEL=org/whisper-x", "TRANSCRIBE_MODEL", "org/whisper-x"),
    ],
)
def test_set_flag_coerces_by_type(monkeypatch, pair, attr, expected):
    import config

    monkeypatch.setattr(config, attr, getattr(config, attr))
    cli._apply_config_overrides(_base_args(set_pairs=[pair]), cli_mode=True)
    assert getattr(config, attr) == expected


@pytest.mark.parametrize(
    "pair,message",
    [
        ("NOPE=1", "Unknown setting NOPE"),
        ("TRANSCRIBE_FORMAT=docx", "expected one of off, md, srt, vtt"),
        ("WEBP_QUALITY=500", "must be at most 100"),
        ("TRANSCRIBE_SPEAKERS=1", "expected one of 0, 2, 3"),
        ("HOTKEY_OVERRIDES=x", "in Settings"),
        ("SCREENSPACE_HEATMAP_TOOLS=boundary", "expected some of template"),
        ("TITLECARD_IMAGE=missing.png", "none, default, color or an upload"),
        ("TRANSCRIBE_MODEL", "KEY=VALUE"),
        ("TRANSCRIBE_MODEL=bogus", "expected one of tiny, base"),
    ],
)
def test_set_flag_rejects_bad_pairs(monkeypatch, capsys, pair, message):
    with pytest.raises(SystemExit) as exc:
        cli._apply_config_overrides(_base_args(set_pairs=[pair]), cli_mode=True)
    assert exc.value.code == 2
    assert message in capsys.readouterr().out


@pytest.mark.parametrize(
    "argv_extra,expected",
    [([], None), (["--transcribe"], "md"), (["--transcribe", "vtt"], "vtt")],
)
def test_transcribe_flag_takes_a_format(monkeypatch, argv_extra, expected):
    import config

    monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", "off")
    monkeypatch.setattr("sys.argv", ["clipgen.py", "-b", *argv_extra])
    args = cli.parse_arguments()
    assert args.transcribe == expected
    cli._apply_config_overrides(args, cli_mode=True)
    assert config.TRANSCRIBE_FORMAT == (expected or "off")


def test_set_help_lists_settings(capsys):
    with pytest.raises(SystemExit) as exc:
        cli._apply_config_overrides(_base_args(set_pairs=["help"]), cli_mode=True)
    assert exc.value.code == 0
    out = capsys.readouterr().out
    assert "TRANSCRIBE_MODEL" in out and "FILMSTRIP_ENABLED" in out
    assert "HOTKEY_OVERRIDES" not in out


def test_profile_output_enables_profiling(monkeypatch, tmp_path):
    import atexit

    import config
    import profiling

    monkeypatch.setattr(config, "PROFILING", False)
    monkeypatch.setattr(config, "PROFILE_OUTPUT", "")
    monkeypatch.setattr(atexit, "register", lambda fn: fn)  # no process-exit hook
    args = _base_args(profile_output=str(tmp_path / "p.json"))
    cli._apply_config_overrides(args, cli_mode=True)
    assert config.PROFILING is True
    assert config.PROFILE_OUTPUT == str(tmp_path / "p.json")
    profiling.reset()


def test_profile_sample_parses_rate_and_starts_sampler(monkeypatch):
    import atexit

    import config
    import profiling

    monkeypatch.setattr("sys.argv", ["clipgen.py", "--profile-sample", "--open"])
    assert cli.parse_arguments().profile_sample == 100
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--profile-sample", "250"])
    assert cli.parse_arguments().profile_sample == 250
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--open"])
    assert cli.parse_arguments().profile_sample is None

    started = []
    monkeypatch.setattr(config, "PROFILING", False)
    monkeypatch.setattr(config, "PROFILE_SAMPLE", 0)
    monkeypatch.setattr(atexit, "register", lambda fn: fn)  # no process-exit hook
    monkeypatch.setattr(
        profiling.sampler, "start", lambda hz, **_kw: started.append(hz) or True
    )
    cli._apply_config_overrides(_base_args(profile_sample=250), cli_mode=True)
    assert config.PROFILING is True
    assert config.PROFILE_SAMPLE == 250
    assert started == [250]
    profiling.reset()


def test_profile_flag_default_leaves_profiling_off(monkeypatch):
    import config

    monkeypatch.setattr(config, "PROFILING", False)
    args = _base_args()
    cli._apply_config_overrides(args, cli_mode=True)
    assert config.PROFILING is False


@pytest.mark.parametrize(
    "flag,expected_default_page",
    [
        ("studio", "studio"),
        ("screenspace", "screenspace"),
        ("transcripts", "transcripts"),
    ],
)
def test_web_mode_without_spreadsheet_dispatches_standalone(
    monkeypatch, flag, expected_default_page
):
    """--open PAGE without -s launches the combined
    server with worksheet=None and the right default page."""
    import server

    captured = {}

    def fake_start(
        *,
        worksheet=None,
        port=None,
        default_page="studio",
        gspread_client=None,
        gspread_client_factory=None,
        worksheet_factory=None,
        open_browser=True,
        until=None,
    ):
        captured["worksheet"] = worksheet
        captured["default_page"] = default_page
        captured["gspread_client"] = gspread_client
        captured["gspread_client_factory"] = gspread_client_factory
        captured["worksheet_factory"] = worksheet_factory

    monkeypatch.setattr(server, "start_combined_server", fake_start)
    # Skip persisted-dir application in this isolated test
    monkeypatch.setattr(cli, "_maybe_apply_persisted_dirs", lambda _args: None)

    # Silent auth is deferred to the boot-build thread: dispatch must forward
    # the helper as a factory, never call it on the launch path.
    def fail_silent_auth():
        pytest.fail("silent auth must not run during dispatch")

    monkeypatch.setattr(cli, "_try_silent_google_auth", fail_silent_auth)

    args = _base_args(open=flag)
    result = cli._dispatch_standalone_mode(args, cli_mode=False, gallery_arg=None)

    assert result is True
    assert captured["worksheet"] is None
    assert captured["default_page"] == expected_default_page
    assert captured["gspread_client"] is None
    assert captured["gspread_client_factory"] is fail_silent_auth
    # No -s argument → nothing for the boot thread to open.
    assert captured["worksheet_factory"] is None


def test_studio_with_spreadsheet_does_not_short_circuit(monkeypatch):
    """If -s is provided, the standalone short-circuit must not fire."""
    import server

    monkeypatch.setattr(
        server,
        "start_combined_server",
        lambda **_: pytest.fail("standalone path should not be taken"),
    )
    monkeypatch.setattr(cli, "_maybe_apply_persisted_dirs", lambda _args: None)

    args = _base_args(open="studio", spreadsheet="mystudy")
    result = cli._dispatch_standalone_mode(args, cli_mode=False, gallery_arg=None)
    assert result is False


def test_maybe_apply_persisted_dirs_uses_last_known(monkeypatch, tmp_path):
    """Persisted dirs are applied when CLI didn't set them and the path still exists."""
    import config
    import start_settings

    last_in = tmp_path / "in"
    last_out = tmp_path / "out"
    last_in.mkdir()
    last_out.mkdir()

    monkeypatch.setattr(
        start_settings,
        "load_start_settings",
        lambda: {
            "persist_enabled": True,
            "last_input": str(last_in),
            "last_output": str(last_out),
        },
    )
    monkeypatch.setattr(config, "INPUT_DIR", "")
    monkeypatch.setattr(config, "OUTPUT_DIR", "")

    args = _base_args(studio=True)
    args.input = None
    args.output = None
    cli._maybe_apply_persisted_dirs(args)

    assert config.INPUT_DIR == str(last_in)
    assert config.OUTPUT_DIR == str(last_out)


def test_maybe_apply_persisted_dirs_skips_when_disabled(monkeypatch):
    import config
    import start_settings

    monkeypatch.setattr(
        start_settings,
        "load_start_settings",
        lambda: {
            "persist_enabled": False,
            "last_input": "/anything",
            "last_output": "/anything",
        },
    )
    monkeypatch.setattr(config, "INPUT_DIR", "")
    monkeypatch.setattr(config, "OUTPUT_DIR", "")

    args = _base_args()
    args.input = None
    args.output = None
    cli._maybe_apply_persisted_dirs(args)

    assert config.INPUT_DIR == ""
    assert config.OUTPUT_DIR == ""


def test_parse_cli_mode_args_parses_mixed_line_separators():
    args = _base_args(lines="1, 4+5")
    parsed = cli.parse_cli_mode_args(args)
    assert parsed.line_numbers == [1, 4, 5]


def _mock_main_side_effects(monkeypatch, tmp_path):
    """Silence the I/O-heavy parts of cli.main() so tests can drive dispatch.

    Both launch paths must be stubbed. ``desktop.launch`` is the one that bites:
    the frozen-no-argv tests below reproduce a Finder double-click exactly, which
    is the real trigger for a native window, so leaving it live blocks the whole
    run inside ``webview.start()`` — a visible window and no test output.
    ``captured["launcher"]`` records which path dispatch actually chose.
    """
    import os as _os

    import desktop
    import server
    import utils
    import video

    monkeypatch.setattr(cli, "setup_encoding", lambda: None)
    monkeypatch.setattr(cli, "get_runtime_working_dir", lambda: str(tmp_path))
    monkeypatch.setattr(_os, "chdir", lambda _p: None)
    monkeypatch.setattr(utils, "validate_runtime_directories", lambda: None)
    monkeypatch.setattr(video, "check_ffmpeg_tools_available", lambda: True)
    monkeypatch.setattr(video, "check_webp_support", lambda: True)
    monkeypatch.setattr(cli, "_maybe_apply_persisted_dirs", lambda _args: None)

    captured: dict[str, object] = {}

    def _record(launcher):
        def fake(*, worksheet=None, port=None, default_page="studio", **_kw):
            captured["launcher"] = launcher
            captured["worksheet"] = worksheet
            captured["default_page"] = default_page

        return fake

    monkeypatch.setattr(server, "start_combined_server", _record("browser"))
    monkeypatch.setattr(desktop, "launch", _record("desktop"))
    return captured


@pytest.mark.parametrize(
    ("argv", "project", "warned"),
    [
        (["--ss-task", "change", "P01"], "", True),
        (["--ss-run-task", "ss_1"], "", True),
        (["--analyze", "summary"], "", True),
        (["--ss-task", "change", "P01"], "other", False),
        (["--ss-list", "tasks"], "", False),
    ],
)
def test_a_saving_run_warns_about_an_open_app(
    monkeypatch, tmp_path, capsys, argv, project, warned
):
    """Printed before the run starts, and only for the same project."""
    import agent_client
    import config

    _mock_main_side_effects(monkeypatch, tmp_path)
    monkeypatch.setattr(config, "OUTPUT_DIR", "")
    opened = str(tmp_path / project)
    monkeypatch.setattr(agent_client, "live_servers", lambda: [{"output_dir": opened}])
    monkeypatch.setattr("sys.argv", ["clipgen.py", *argv, "-o", str(tmp_path)])
    before_run = []
    monkeypatch.setattr(
        cli,
        "_dispatch_standalone_mode",
        lambda *_a: before_run.append(capsys.readouterr()) or True,
    )

    with pytest.raises(SystemExit):
        cli.main()

    assert ("Close clipgen first" in "".join(before_run[0])) is warned


def test_frozen_no_args_launches_studio(monkeypatch, tmp_path):
    """Double-clicking the .app/.exe (frozen, no argv) should land in Studio."""
    captured = _mock_main_side_effects(monkeypatch, tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen"])
    monkeypatch.setattr("sys.frozen", True, raising=False)

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured.get("default_page") == "studio"
    assert captured.get("worksheet") is None
    # A double-click is the one case that opens a native window.
    assert captured.get("launcher") == "desktop"


def test_frozen_with_explicit_flag_is_respected(monkeypatch, tmp_path):
    """Frozen binary invoked with an explicit flag must not be overridden."""
    captured = _mock_main_side_effects(monkeypatch, tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen", "--open", "screenspace"])
    monkeypatch.setattr("sys.frozen", True, raising=False)

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured.get("default_page") == "screenspace"
    # Explicit CLI use of a frozen binary stays on the browser path — the window
    # is reserved for the argument-less double-click.
    assert captured.get("launcher") == "browser"


def test_frozen_no_args_with_browser_flag_uses_browser(monkeypatch, tmp_path):
    """--window browser is the escape hatch out of the desktop window."""
    captured = _mock_main_side_effects(monkeypatch, tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen", "--window", "browser"])
    monkeypatch.setattr("sys.frozen", True, raising=False)

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured.get("launcher") == "browser"


def test_desktop_flag_from_source_opens_window(monkeypatch, tmp_path):
    """--window desktop alone means Studio in a window, like a double-click."""
    captured = _mock_main_side_effects(monkeypatch, tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--window", "desktop"])
    monkeypatch.delattr("sys.frozen", raising=False)

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured.get("launcher") == "desktop"
    assert captured.get("default_page") == "studio"


def test_web_frontend_from_source_defaults_to_browser(monkeypatch, tmp_path):
    """A plain source-checkout launch keeps the pre-existing browser behaviour."""
    captured = _mock_main_side_effects(monkeypatch, tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--open", "composer"])
    monkeypatch.delattr("sys.frozen", raising=False)

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured.get("launcher") == "browser"
    assert captured.get("default_page") == "composer"


def test_frozen_no_args_threads_into_standalone_branch(monkeypatch, tmp_path):
    """Frozen-no-argv must dispatch through the no-spreadsheet branch in
    _dispatch_standalone_mode, not the later --open + -s branch that goes
    through worksheet selection."""
    import excel_io

    captured = _mock_main_side_effects(monkeypatch, tmp_path)
    monkeypatch.setattr(
        cli,
        "select_worksheet",
        lambda *_a, **_kw: pytest.fail(
            "frozen-no-args path must short-circuit before worksheet selection"
        ),
    )
    monkeypatch.setattr(
        excel_io,
        "prompt_for_excel_fallback",
        lambda *_a, **_kw: pytest.fail(
            "frozen-no-args path must not reach Excel fallback prompt"
        ),
    )
    monkeypatch.setattr(
        cli,
        "_try_silent_google_auth",
        lambda: pytest.fail(
            "silent auth is deferred to the boot-build thread; the launch path "
            "must not call it"
        ),
    )
    monkeypatch.setattr("sys.argv", ["clipgen"])
    monkeypatch.setattr("sys.frozen", True, raising=False)

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured.get("default_page") == "studio"
    assert captured.get("worksheet") is None


def test_parse_cli_mode_args_rejects_reversed_range():
    args = _base_args(range="10-1")
    with pytest.raises(SystemExit) as exc:
        cli.parse_cli_mode_args(args)
    assert exc.value.code == 1


def test_parse_cli_mode_args_accepts_valid_range():
    args = _base_args(range="5-10")
    parsed = cli.parse_cli_mode_args(args)
    assert parsed.range_start == 5
    assert parsed.range_end == 10


def test_parse_cli_mode_args_delegates_cell_parsing(monkeypatch):
    args = _base_args(cell="P01.11, P02.12")
    expected = [("P01", 11), ("P02", 12)]
    monkeypatch.setattr(
        cli.spreadsheet,
        "parse_cell_specifications",
        lambda value: expected if value == "P01.11, P02.12" else [],
    )
    parsed = cli.parse_cli_mode_args(args)
    assert parsed.cell_specs == expected


def test_run_cli_mode_rejects_reel_with_gif():
    args = _base_args(reel="11, P01", gif=True)
    with pytest.raises(SystemExit) as exc:
        cli.run_cli_mode(None, args, cli.CliModeArgs(None, None, None, None))
    assert exc.value.code == 1


@pytest.mark.parametrize(
    "args_overrides,parsed_kwargs,mode,gen_kwargs,process_attr,process_kwargs",
    [
        (
            {"batch": True, "no_input": True},
            {},
            "batch",
            {},
            "process_clips",
            {"output_format": "clip", "include_severity": False},
        ),
        (
            {"lines": "5", "screen": True, "no_input": True},
            {"line_numbers": [5]},
            "line",
            {"line_numbers": [5]},
            "process_clips",
            {"output_format": "screen", "include_severity": False},
        ),
        (
            {"category": "Observations,Onboarding", "no_input": True},
            {},
            "category",
            {"categories": ["Observations", "Onboarding"]},
            "process_clips",
            {"output_format": "clip", "include_severity": False},
        ),
        (
            {"reel": "11, P01.5", "no_input": True},
            {},
            "reel",
            {"reel_input": "11, P01.5"},
            "process_reel",
            None,
        ),
    ],
    ids=["batch", "line_screen", "category", "reel"],
)
def test_run_cli_mode_dispatch(
    monkeypatch,
    make_clip,
    args_overrides,
    parsed_kwargs,
    mode,
    gen_kwargs,
    process_attr,
    process_kwargs,
):
    args = _base_args(**args_overrides)
    clips = [make_clip()]
    generate_list = Mock(return_value=clips)
    process_fn = Mock(return_value=(1, []))
    completion = Mock()

    monkeypatch.setattr(cli.spreadsheet, "generate_list", generate_list)
    monkeypatch.setattr(app, process_attr, process_fn)
    monkeypatch.setattr(app, "_print_completion_message", completion)

    parsed_defaults = {
        "line_numbers": None,
        "range_start": None,
        "range_end": None,
        "cell_specs": None,
    }
    parsed_defaults.update(parsed_kwargs)

    cli.run_cli_mode(None, args, cli.CliModeArgs(**parsed_defaults))

    generate_list.assert_called_once_with(None, mode, **gen_kwargs)
    if process_kwargs is None:
        assert process_fn.call_count == 1
        assert process_fn.call_args[0][0] is clips
    else:
        process_fn.assert_called_once_with(clips, **process_kwargs)
    completion.assert_called_once()


# ---- Excel auth-skipping ----


@pytest.mark.parametrize(
    "value,expected",
    [
        ("excel", True),
        ("  excel  ", True),
        ("notes.xlsx", True),
        ("path/to/file.XLSX", True),
        (None, False),
        ("my-spreadsheet", False),
    ],
)
def test_is_excel_spreadsheet_arg(value, expected):
    assert cli._is_excel_spreadsheet_arg(value) is expected


def test_select_worksheet_url_skips_drive_listing(monkeypatch):
    """A `-s <url>` open must not pay the rate-limited Drive listing round-trip:
    get_all_spreadsheets is deferred and only fetched by paths that need it."""
    import google_api

    monkeypatch.setattr(
        google_api,
        "get_all_spreadsheets",
        lambda _c: pytest.fail("Drive listing must be skipped for URL opens"),
    )
    sentinel = object()
    seen = {}

    def fake_open_by_url(_client, url, **_kw):
        seen["url"] = url
        return sentinel

    monkeypatch.setattr(app, "open_spreadsheet_by_url", fake_open_by_url)
    monkeypatch.setattr(app, "_is_excel_worksheet", lambda _w: False)

    args = _base_args(spreadsheet="http://example.com/sheet")
    result = cli.select_worksheet(Mock(), args, cli_mode=True)

    assert result is sentinel
    assert seen["url"] == "http://example.com/sheet"


# ---- Single-xlsx fallback in CLI mode ----


def test_single_xlsx_fallback_path_requires_exactly_one(monkeypatch):
    import excel_io

    monkeypatch.setattr(excel_io, "list_excel_in_cwd", list)
    assert cli._single_xlsx_fallback_path("reason") is None

    monkeypatch.setattr(excel_io, "list_excel_in_cwd", lambda: ["a.xlsx", "b.xlsx"])
    assert cli._single_xlsx_fallback_path("reason") is None

    monkeypatch.setattr(excel_io, "list_excel_in_cwd", lambda: ["only.xlsx"])
    assert cli._single_xlsx_fallback_path("reason") == "only.xlsx"


def test_select_worksheet_cli_falls_back_to_single_xlsx(monkeypatch):
    """No -s and no Drive match in CLI mode uses the sole local .xlsx."""
    import excel_io
    import google_api

    monkeypatch.setattr(google_api, "get_all_spreadsheets", lambda _c: [])
    monkeypatch.setattr(app, "open_spreadsheet_by_name", lambda *_a, **_kw: None)
    sentinel = object()
    monkeypatch.setattr(excel_io, "list_excel_in_cwd", lambda: ["only.xlsx"])
    monkeypatch.setattr(excel_io, "open_excel_workbook", lambda _path: sentinel)
    monkeypatch.setattr(app, "_is_excel_worksheet", lambda _w: True)

    result = cli.select_worksheet(Mock(), _base_args(), cli_mode=True)
    assert result is sentinel


def test_select_worksheet_cli_ambiguous_xlsx_still_exits(monkeypatch, capsys):
    """Zero or several local .xlsx files keep the hard error (now mentioning -s excel)."""
    import excel_io
    import google_api

    monkeypatch.setattr(google_api, "get_all_spreadsheets", lambda _c: [])
    monkeypatch.setattr(app, "open_spreadsheet_by_name", lambda *_a, **_kw: None)
    monkeypatch.setattr(excel_io, "list_excel_in_cwd", lambda: ["a.xlsx", "b.xlsx"])
    monkeypatch.setattr(
        excel_io,
        "open_excel_workbook",
        lambda _path: pytest.fail("must not open an ambiguous Excel file"),
    )

    with pytest.raises(SystemExit):
        cli.select_worksheet(Mock(), _base_args(), cli_mode=True)
    assert "-s excel" in capsys.readouterr().out


# ---- --transcribe-sources flag parsing ----


@pytest.mark.parametrize(
    "argv_extra,expected",
    [
        ([], (False, None)),
        (["--transcribe-sources"], (True, None)),
        (["--transcribe-sources", "--participants", "P01,P03"], (True, "P01,P03")),
    ],
)
def test_transcribe_sources_flag(monkeypatch, argv_extra, expected):
    monkeypatch.setattr("sys.argv", ["clipgen.py", *argv_extra])
    args = cli.parse_arguments()
    assert (args.transcribe_sources, args.participants) == expected


def test_transcribe_sources_keeps_words_and_speaker_choice(monkeypatch, tmp_path):
    """Word timings are stored, and each participant's speaker switch decides."""
    import config
    import transcripts

    source = tmp_path / "study_P01.mp4"
    source.touch()
    words = [{"start": 0.0, "end": 1.0, "text": "hi"}]
    monkeypatch.setattr(
        cli.spreadsheet, "build_sheet_context", lambda _ws: Mock(study_name="study")
    )
    monkeypatch.setattr(
        cli.spreadsheet, "get_participant_list", lambda *_a: ["P01", "P02"]
    )
    monkeypatch.setattr(
        cli.spreadsheet, "participant_filename_overrides", lambda _ctx: {}
    )
    monkeypatch.setattr(
        cli.files, "resolve_source_video_paths", lambda *_a, **_k: [source]
    )

    def transcribe(*_a, **_k):
        # The app saves a correction and flips switches while the model works.
        live = transcripts.load_transcripts_manifest()
        if "segments" not in live["source_transcripts"]["P01"]:
            live["source_transcripts"]["P01"] = {
                "speakers": {"enabled": True},
                "redaction": {"enabled": False},
            }
        live["source_transcripts"]["P02"] = {"speakers": {"enabled": False}}
        transcripts.save_transcripts_manifest(
            live["source_transcripts"], [{"id": "c1", "from": "a", "to": "b"}]
        )
        return {
            "segments": [{"start": 0.0, "end": 1.0, "text": "hi", "words": words}],
            "language": "en",
            "model": "tiny",
            "source_file": source.name,
        }

    monkeypatch.setattr(cli.transcripts, "transcribe_video", transcribe)
    monkeypatch.setattr(
        cli.transcripts,
        "label_speakers",
        lambda *_a, **_k: {"enabled": True, "count": 1, "labels": {}},
    )
    # The pills beat the setting both ways.
    monkeypatch.setattr(config, "TRANSCRIBE_SPEAKERS", 0)
    transcripts.save_transcripts_manifest(
        {
            "P01": {"speakers": {"enabled": False}},
            "P02": {"speakers": {"enabled": True}},
        },
        [],
    )

    cli._run_transcribe_sources(None, _base_args(participants=None))

    manifest = transcripts.load_transcripts_manifest()
    assert [c["id"] for c in manifest["corrections"]] == ["c1"]
    saved = manifest["source_transcripts"]
    assert saved["P01"]["segments"][0]["words"] == words
    assert saved["P01"]["speakers"]["count"] == 1
    assert saved["P01"]["redaction"] == {"enabled": False}
    assert saved["P02"]["speakers"] == {"enabled": False}


# ---- --settings flag ----


@pytest.mark.parametrize(
    "argv_extra,expected",
    [
        ([], False),
        (["--settings"], True),
    ],
)
def test_settings_flag_parses(monkeypatch, argv_extra, expected):
    monkeypatch.setattr("sys.argv", ["clipgen.py", *argv_extra])
    args = cli.parse_arguments()
    assert args.settings is expected


# ---- --version flag ----


def test_version_flag_prints_bare_version_and_exits(monkeypatch, capsys):
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--version"])
    with pytest.raises(SystemExit) as exc:
        cli.parse_arguments()
    assert exc.value.code == 0
    assert capsys.readouterr().out.strip() == utils.get_version()


def test_help_text_reports_version(monkeypatch, capsys):
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--help"])
    with pytest.raises(SystemExit) as exc:
        cli.parse_arguments()
    assert exc.value.code == 0
    assert f"clipgen v{utils.get_version()}" in capsys.readouterr().out


# ---- --licenses flag ----


def test_licenses_flag_prints_the_notice_and_exits(monkeypatch, capsys):
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--licenses"])
    with pytest.raises(SystemExit) as exc:
        cli.parse_arguments()
    assert exc.value.code == 0
    out = capsys.readouterr().out
    assert "THIRD-PARTY SOFTWARE NOTICES AND LICENSES" in out
    # Attribution for the copyleft components is the whole point of the file;
    # a notice that lost its GPL sections would still pass a length check.
    assert "GNU GENERAL PUBLIC LICENSE" in out


def test_licenses_flag_fails_loudly_when_the_notice_is_missing(
    monkeypatch, capsys, tmp_path
):
    """A stripped installation must say so, not print an empty notice."""
    monkeypatch.setattr(utils, "get_bundled_assets_root", lambda: tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--licenses"])
    with pytest.raises(SystemExit) as exc:
        cli.parse_arguments()
    assert exc.value.code == 1
    assert "THIRD-PARTY-LICENSES is missing" in capsys.readouterr().err


def test_licenses_notice_is_only_read_when_the_flag_is_passed(monkeypatch):
    """The custom action exists solely so the ~78 KB read stays lazy.

    Reverting to `action="version"` would silently reintroduce a file read into
    every single clipgen invocation, which no other test would catch.
    """
    calls = 0

    def counting_get_licenses_text():
        nonlocal calls
        calls += 1
        return "stub"

    monkeypatch.setattr(utils, "get_licenses_text", counting_get_licenses_text)

    monkeypatch.setattr("sys.argv", ["clipgen.py", "--no-input"])
    cli.parse_arguments()
    assert calls == 0

    monkeypatch.setattr("sys.argv", ["clipgen.py", "--licenses"])
    with pytest.raises(SystemExit):
        cli.parse_arguments()
    assert calls == 1


def test_settings_rejected_with_no_input(monkeypatch, capsys):
    import os

    import interactive
    import utils

    monkeypatch.setattr("sys.argv", ["clipgen.py", "--settings", "--no-input"])
    monkeypatch.setattr(os, "chdir", lambda _p: None)
    monkeypatch.setattr(utils, "validate_runtime_directories", lambda: None)
    monkeypatch.setattr(
        interactive,
        "set_program_settings",
        lambda: pytest.fail("settings editor must not open under --no-input"),
    )

    with pytest.raises(SystemExit) as exc:
        cli.main()
    assert exc.value.code == 1
    assert "--settings" in capsys.readouterr().out


def test_run_gallery_cli_negative_interval_falls_back_to_default(tmp_path, monkeypatch):
    """A negative --interval must fall back to the default, mirroring the
    interactive gallery guard (a bare `or` would pass the truthy negative)."""
    import config
    import video

    video_file = tmp_path / "clip.mp4"
    video_file.write_bytes(b"x")

    captured = {}

    def fake_captures(_path, *, interval_seconds, output_format, gif_duration_seconds):
        captured["interval"] = interval_seconds
        return []  # return early before viewer build

    monkeypatch.setattr(video, "generate_interval_captures", fake_captures)

    args = Namespace(gallery=str(video_file), interval=-5, gif=False)
    cli._run_gallery_cli(args)
    assert captured["interval"] == config.GALLERY_INTERVAL_SECONDS


# ---- credentials.json resolution ----


def test_credentials_search_path_order(monkeypatch, tmp_path):
    """CWD (beside the app) wins, then gspread's config dir, then clipgen's."""
    import start_settings

    cwd = tmp_path / "app"
    gspread_dir = tmp_path / "gspread"
    clipgen_dir = tmp_path / "clipgen"
    for d in (cwd, gspread_dir, clipgen_dir):
        d.mkdir()

    monkeypatch.chdir(cwd)
    monkeypatch.setattr(cli, "_gspread_config_dir", lambda: gspread_dir)
    monkeypatch.setattr(start_settings, "config_dir", lambda: clipgen_dir)

    assert cli.resolve_credentials_path() is None

    # Lowest priority first, then check each higher one takes over.
    (clipgen_dir / "credentials.json").write_text("{}")
    assert cli.resolve_credentials_path() == clipgen_dir / "credentials.json"

    (gspread_dir / "credentials.json").write_text("{}")
    assert cli.resolve_credentials_path() == gspread_dir / "credentials.json"

    (cwd / "credentials.json").write_text("{}")
    assert cli.resolve_credentials_path() == cwd / "credentials.json"


def test_silent_auth_needs_only_a_cached_token(monkeypatch, tmp_path):
    """A valid cached token is sufficient; credentials.json need not be present.

    Requiring both is what pushed users with a good token back through
    "Connect Google" whenever their credentials file lived elsewhere.
    """
    token = tmp_path / "authorized_user.json"
    token.write_text("{}")
    monkeypatch.setattr(cli, "_gspread_config_dir", lambda: tmp_path)
    monkeypatch.setattr(cli, "resolve_credentials_path", lambda: None)

    called = {}

    def fake_oauth(**kwargs):
        called.update(kwargs)
        return "client"

    monkeypatch.setattr("gspread.oauth", fake_oauth)
    assert cli._try_silent_google_auth() == "client"

    # No token -> no attempt at all, and no slow gspread import.
    token.unlink()
    for name in [n for n in sys.modules if n.split(".")[0] == "gspread"]:
        monkeypatch.delitem(sys.modules, name)
    assert cli._try_silent_google_auth() is None
    assert "gspread" not in sys.modules


def test_gspread_config_dir_matches_gspread():
    import gspread.auth

    assert cli._gspread_config_dir() == gspread.auth.get_config_dir()


# ---- frozen working directory ----


def test_frozen_macos_working_dir_is_beside_the_bundle(monkeypatch):
    """Writing inside .app/Contents/MacOS would break the signature and hide files."""
    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr(
        "sys.executable", "/Applications/clipgen.app/Contents/MacOS/clipgen"
    )
    assert cli.get_runtime_working_dir() == "/Applications"


def test_frozen_plain_binary_uses_its_own_directory(monkeypatch):
    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr("sys.executable", "/opt/tools/clipgen")
    monkeypatch.delattr("sys._MEIPASS", raising=False)
    assert cli.get_runtime_working_dir() == "/opt/tools"


def test_frozen_onefile_temp_meipass_is_ignored(monkeypatch):
    """One-file's _MEIPASS is an unrelated temp dir and must not shift the CWD."""
    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr("sys.executable", "/opt/tools/clipgen")
    monkeypatch.setattr("sys._MEIPASS", "/var/folders/xy/_MEI123456", raising=False)
    assert cli.get_runtime_working_dir() == "/opt/tools"


def test_frozen_onedir_resolves_beside_the_payload_folder(monkeypatch):
    """One-dir puts the exe inside clipgen/ next to lib/.

    "Next to the application" is then the folder *containing* clipgen/, which is
    what the user dragged out of the archive and where they will drop
    credentials.json — not the folder holding lib.
    """
    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr("sys.executable", "/Users/me/Apps/clipgen/clipgen.exe")
    monkeypatch.setattr("sys._MEIPASS", "/Users/me/Apps/clipgen/lib", raising=False)
    assert cli.get_runtime_working_dir() == "/Users/me/Apps"


def test_frozen_onedir_installer_keeps_cwd_in_app_dir(monkeypatch):
    """Inno installs the one-dir layout under .../Programs/clipgen, not a zip."""
    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr(
        "sys.executable",
        "/Users/me/AppData/Local/Programs/clipgen/clipgen.exe",
    )
    monkeypatch.setattr(
        "sys._MEIPASS",
        "/Users/me/AppData/Local/Programs/clipgen/lib",
        raising=False,
    )
    assert cli.get_runtime_working_dir() == ("/Users/me/AppData/Local/Programs/clipgen")


def test_frozen_onedir_uninstaller_marker_keeps_cwd_in_app_dir(monkeypatch, tmp_path):
    app = tmp_path / "clipgen"
    lib = app / "lib"
    lib.mkdir(parents=True)
    (app / "unins000.exe").write_bytes(b"")
    exe = app / "clipgen.exe"
    exe.write_bytes(b"")
    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr("sys.executable", str(exe))
    monkeypatch.setattr("sys._MEIPASS", str(lib), raising=False)
    assert Path(cli.get_runtime_working_dir()) == app.resolve()


def test_frozen_macos_app_wins_over_onedir_branch(monkeypatch):
    """A one-dir .app has its payload in Contents/Frameworks, not beside the exe."""
    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr(
        "sys.executable", "/Applications/clipgen.app/Contents/MacOS/clipgen"
    )
    monkeypatch.setattr(
        "sys._MEIPASS", "/Applications/clipgen.app/Contents/Frameworks", raising=False
    )
    assert cli.get_runtime_working_dir() == "/Applications"


# ---- Finder-launched .app startup (regression: silent exit 1) ----


def test_path_augmentation_only_when_frozen(monkeypatch):
    """A source run already carries the developer's real PATH; leave it alone."""
    import utils

    monkeypatch.delattr("sys.frozen", raising=False)
    monkeypatch.setenv("PATH", "/usr/bin:/bin")
    assert utils.augment_path_for_gui_launch() == []
    assert os.environ["PATH"] == "/usr/bin:/bin"


def test_path_augmentation_appends_existing_dirs_only(monkeypatch, tmp_path):
    """Finder hands a GUI app a PATH without Homebrew, so ffmpeg looks missing.

    Entries are appended rather than prepended: this is about making binaries
    findable, not about overriding a resolution order the user already has.
    """
    import utils

    real = tmp_path / "brew-bin"
    real.mkdir()
    missing = tmp_path / "not-installed"

    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr("sys.platform", "darwin")
    monkeypatch.setattr(utils, "_GUI_PATH_DIRS", (str(real), str(missing)))
    monkeypatch.setenv("PATH", "/usr/bin:/bin")

    assert utils.augment_path_for_gui_launch() == [str(real)]
    assert os.environ["PATH"] == f"/usr/bin:/bin{os.pathsep}{real}"
    # Idempotent: relaunching inside one process must not grow PATH forever.
    assert utils.augment_path_for_gui_launch() == []


def test_path_augmentation_skipped_off_macos(monkeypatch, tmp_path):
    """Windows GUI processes inherit the machine PATH, so there is nothing to fix."""
    import utils

    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr("sys.platform", "win32")
    monkeypatch.setenv("PATH", "C:\\Windows")
    assert utils.augment_path_for_gui_launch() == []


def test_bundled_bin_prepend_only_when_frozen(monkeypatch):
    """Source runs must keep the developer's ffmpeg, not hunt for a bundle."""
    import utils

    monkeypatch.delattr("sys.frozen", raising=False)
    monkeypatch.setenv("PATH", "/usr/bin:/bin")
    assert utils.prepend_bundled_bin_to_path() is None
    assert os.environ["PATH"] == "/usr/bin:/bin"


def test_bundled_bin_prepend_wins_over_package_managers(monkeypatch, tmp_path):
    """The bundle's ffmpeg must beat any system copy: prepended, idempotent,
    and still at the head after the Homebrew append runs."""
    import utils

    bundled = tmp_path / "bin"
    bundled.mkdir()
    brew = tmp_path / "brew-bin"
    brew.mkdir()

    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr("sys._MEIPASS", str(tmp_path), raising=False)
    monkeypatch.setattr("sys.platform", "darwin")
    monkeypatch.setattr(utils, "_GUI_PATH_DIRS", (str(brew),))
    monkeypatch.setenv("PATH", "/usr/bin:/bin")

    assert utils.prepend_bundled_bin_to_path() == str(bundled)
    assert os.environ["PATH"].split(os.pathsep)[0] == str(bundled)
    # Idempotent: a second call must not grow PATH.
    before = os.environ["PATH"]
    assert utils.prepend_bundled_bin_to_path() == str(bundled)
    assert os.environ["PATH"] == before
    # The append helper runs right after in cli.main; bundled stays first.
    assert utils.augment_path_for_gui_launch() == [str(brew)]
    assert os.environ["PATH"].split(os.pathsep)[0] == str(bundled)


def test_bundled_certs_only_when_frozen(monkeypatch):
    """Source runs keep the interpreter's own CA lookup."""
    import utils

    monkeypatch.delattr("sys.frozen", raising=False)
    monkeypatch.delenv("SSL_CERT_FILE", raising=False)
    assert utils.use_bundled_certs() is None
    assert "SSL_CERT_FILE" not in os.environ


def test_bundled_certs_set_certifi_file(monkeypatch):
    """A frozen launch points SSL_CERT_FILE at certifi, so urlopen verifies GitHub."""
    import certifi

    import utils

    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.delenv("SSL_CERT_FILE", raising=False)
    assert utils.use_bundled_certs() == certifi.where()
    assert os.environ["SSL_CERT_FILE"] == certifi.where()


def test_bundled_certs_keep_user_value(monkeypatch, tmp_path):
    """A user's own CA bundle (corporate proxy) must win over certifi."""
    import utils

    own = tmp_path / "corp.pem"
    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setenv("SSL_CERT_FILE", str(own))
    assert utils.use_bundled_certs() is None
    assert os.environ["SSL_CERT_FILE"] == str(own)


def test_bundled_bin_prepend_noop_without_bin_dir(monkeypatch, tmp_path):
    """A bundle without bin/ (e.g. a dev-built one-dir before the fetch step
    existed) must fall back to PATH resolution untouched."""
    import utils

    monkeypatch.setattr("sys.frozen", True, raising=False)
    monkeypatch.setattr("sys._MEIPASS", str(tmp_path), raising=False)
    monkeypatch.setattr("sys.platform", "darwin")
    monkeypatch.setenv("PATH", "/usr/bin:/bin")
    assert utils.prepend_bundled_bin_to_path() is None
    assert os.environ["PATH"] == "/usr/bin:/bin"


def test_fatal_startup_error_is_silent_without_gui(monkeypatch):
    """Console runs keep printing only — no dialog subprocess."""
    import utils

    called = []
    monkeypatch.setattr(utils, "_show_native_alert", lambda *a: called.append(a))
    monkeypatch.setattr(utils, "GUI_LAUNCH", False)
    utils.fatal_startup_error("boom", ["detail"])
    assert called == []


def test_fatal_startup_error_surfaces_natively_in_gui_launch(monkeypatch):
    """The actual regression: a windowed launch must not die with a blank screen.

    ffmpeg missing from a Finder-inherited PATH exited 1 with the guidance
    printed to a stdout nobody could see.
    """
    import utils

    called = []
    monkeypatch.setattr(utils, "_show_native_alert", lambda *a: called.append(a))
    monkeypatch.setattr(utils, "GUI_LAUNCH", True)
    utils.fatal_startup_error(
        "Required video tools are missing from PATH.", ["install ffmpeg"]
    )
    assert len(called) == 1
    assert "install ffmpeg" in called[0][1]


def test_missing_ffmpeg_routes_through_fatal_startup_error(monkeypatch):
    """video.check_ffmpeg_tools_available must use the surfacing path, not error_print."""
    import video

    monkeypatch.setattr(video.shutil, "which", lambda _tool: None)
    seen = []
    monkeypatch.setattr(
        video.utils, "fatal_startup_error", lambda m, d=None: seen.append((m, d))
    )
    assert video.check_ffmpeg_tools_available() is False
    assert len(seen) == 1
    assert "ffmpeg" in seen[0][1][0]


class TestInstallGuidance:
    """The guidance in the fatal alert is the only thing a windowed launch
    shows, so it has to work for a Mac without Homebrew too."""

    def _lines(self, monkeypatch, *, platform, has_brew):
        import utils as u

        monkeypatch.setattr(u.sys, "platform", platform)
        monkeypatch.setattr(
            u.shutil,
            "which",
            lambda tool: "/opt/homebrew/bin/brew" if has_brew else None,
        )
        return u.install_guidance_lines(
            brew_command="brew install ffmpeg",
            linux=["Linux (Debian/Ubuntu): sudo apt install ffmpeg"],
            windows=["Windows (winget): winget install Gyan.FFmpeg"],
            download_url="https://www.ffmpeg.org/download.html",
            verify_commands=["ffmpeg -version"],
        )

    def test_macos_with_brew_leads_with_brew(self, monkeypatch):
        lines = self._lines(monkeypatch, platform="darwin", has_brew=True)
        assert any("brew install ffmpeg" in line for line in lines)
        assert not any("brew.sh" in line for line in lines)

    def test_macos_without_brew_leads_with_the_download(self, monkeypatch):
        """`brew install …` is an instruction a brewless Mac cannot follow."""
        lines = self._lines(monkeypatch, platform="darwin", has_brew=False)
        blob = "\n".join(lines)
        assert "Homebrew is not installed" in blob
        assert "https://www.ffmpeg.org/download.html" in blob
        assert "https://brew.sh" in blob
        # The brew command survives as the second route, not the only one.
        assert "brew install ffmpeg" in blob

    def test_first_line_is_actionable_on_its_own(self, monkeypatch):
        """The browser surfaces (Overview gate, Settings note, summary hint) are
        one-liners that render only ``install_hint[0]``. A first line that is a
        bare header — "macOS: Homebrew is not installed." — leaves those users
        with nothing to act on, which is exactly what it did once."""
        for platform, has_brew in (
            ("darwin", True),
            ("darwin", False),
            ("linux", False),
            ("win32", False),
            ("sunos5", False),
        ):
            first = self._lines(monkeypatch, platform=platform, has_brew=has_brew)[0]
            assert (
                "ffmpeg.org/download.html" in first
                or "install ffmpeg" in first
                or "install Gyan.FFmpeg" in first
            ), f"{platform} brew={has_brew}: {first!r}"
            # A header line ends in a period and carries no command or URL.
            assert not first.endswith("is not installed.")

    def test_download_url_reachable_on_every_platform(self, monkeypatch):
        for platform in ("darwin", "linux", "win32", "sunos5"):
            lines = self._lines(monkeypatch, platform=platform, has_brew=True)
            assert any(
                "https://www.ffmpeg.org/download.html" in line for line in lines
            ), platform

    def test_verify_commands_come_last(self, monkeypatch):
        lines = self._lines(monkeypatch, platform="linux", has_brew=False)
        assert lines[-1] == "  ffmpeg -version"
        assert lines[-2] == "Then verify in a new terminal:"


# ---- Window-first `-s` desktop launches -------------------------------------


def test_desktop_with_spreadsheet_defers_auth_and_selection(monkeypatch, tmp_path):
    """`-s` + --window desktop must launch the window path immediately: no Google auth
    and no worksheet selection on the main thread."""
    import desktop

    captured = _mock_main_side_effects(monkeypatch, tmp_path)

    def fake_launch(**kw):
        captured["launcher"] = "desktop"
        captured.update(kw)

    monkeypatch.setattr(desktop, "launch", fake_launch)
    monkeypatch.setattr(
        cli,
        "authenticate_google",
        lambda: pytest.fail("desktop -s must not authenticate on the main thread"),
    )
    monkeypatch.setattr(
        cli,
        "select_worksheet",
        lambda *_a, **_kw: pytest.fail(
            "desktop -s must not select a worksheet on the main thread"
        ),
    )
    monkeypatch.setattr(
        "sys.argv", ["clipgen.py", "--open", "--window", "desktop", "-s", "mystudy"]
    )

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured["launcher"] == "desktop"
    assert captured["worksheet"] is None
    assert callable(captured["worksheet_factory"])
    assert captured["gspread_client_factory"] is cli._try_silent_google_auth


def test_worksheet_factory_needs_google_signin_without_client():
    factory = cli._make_worksheet_factory(_base_args(spreadsheet="mystudy"))
    worksheet, notice = factory(None)
    assert worksheet is None
    assert "Google sign-in is needed" in notice["message"]
    assert "mystudy" in notice["message"]
    assert notice["source_type"] == "google"


def test_worksheet_factory_turns_select_exit_into_notice(monkeypatch):
    monkeypatch.setattr(
        cli, "select_worksheet", lambda *_a, **_kw: (_ for _ in ()).throw(SystemExit(1))
    )
    factory = cli._make_worksheet_factory(_base_args(spreadsheet="mystudy"))
    worksheet, notice = factory("client")
    assert worksheet is None
    assert "Could not open spreadsheet 'mystudy'" in notice["message"]
    assert notice["source_type"] == "google"


def test_worksheet_factory_passes_through_success(monkeypatch):
    monkeypatch.setattr(cli, "select_worksheet", lambda *_a, **_kw: "the-ws")
    factory = cli._make_worksheet_factory(_base_args(spreadsheet="mystudy"))
    assert factory("client") == ("the-ws", None)


def test_worksheet_factory_excel_needs_no_client(monkeypatch, tmp_path):
    """A local .xlsx opens without any Google client."""
    seen = {}

    def fake_select(client, args, cli_mode):
        seen["client"] = client
        return "excel-ws"

    monkeypatch.setattr(cli, "select_worksheet", fake_select)
    xlsx = tmp_path / "study.xlsx"
    xlsx.write_bytes(b"")
    factory = cli._make_worksheet_factory(_base_args(spreadsheet=str(xlsx)))
    assert factory(None) == ("excel-ws", None)
    assert seen["client"] is None


def _capture_server_start(monkeypatch, tmp_path):
    """main() with every side effect mocked; returns the server-start kwargs."""
    import config
    import desktop
    import server

    captured = _mock_main_side_effects(monkeypatch, tmp_path)
    monkeypatch.setattr(config, "AGENT_ACCESS_FORCED", False)
    monkeypatch.setattr(config, "INPUT_DIR", None)
    monkeypatch.setattr(config, "OUTPUT_DIR", None)
    monkeypatch.setattr(server, "start_combined_server", captured.update)
    monkeypatch.setattr(
        desktop, "launch", lambda **_kw: pytest.fail("--serve must stay headless")
    )
    return captured


def test_serve_alone_is_headless_studio_with_agent_access(monkeypatch, tmp_path):
    import config

    captured = _capture_server_start(monkeypatch, tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--serve", "--port", "9123"])
    monkeypatch.setattr("sys.frozen", True, raising=False)

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured["default_page"] == "studio"
    assert captured["open_browser"] is False
    assert captured["port"] == 9123
    assert captured["worksheet"] is None
    # Nobody is there to pick a sheet: a sheetless serve opens none.
    assert captured["worksheet_factory"] is None
    # On for this run only: the saved setting is not touched.
    assert config.AGENT_ACCESS_FORCED is True
    assert config.AGENT_ACCESS_ENABLED is False


def test_serve_with_spreadsheet_defers_the_open(monkeypatch, tmp_path):
    captured = _capture_server_start(monkeypatch, tmp_path)
    monkeypatch.setattr(
        cli,
        "select_worksheet",
        lambda *_a, **_kw: pytest.fail("--serve must not prompt for a worksheet"),
    )
    monkeypatch.setattr(
        "sys.argv", ["clipgen.py", "--open", "screenspace", "--serve", "-s", "mystudy"]
    )

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured["default_page"] == "screenspace"
    assert captured["open_browser"] is False
    assert captured["port"] is None
    assert callable(captured["worksheet_factory"])


def test_a_browser_launch_keeps_agent_access_off(monkeypatch, tmp_path):
    import config

    captured = _capture_server_start(monkeypatch, tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--open", "composer"])
    monkeypatch.delattr("sys.frozen", raising=False)

    with pytest.raises(SystemExit):
        cli.main()

    assert captured["open_browser"] is True
    assert config.AGENT_ACCESS_FORCED is False


def test_relative_paths_resolve_against_the_callers_cwd(monkeypatch, tmp_path):
    import config

    monkeypatch.setattr(config, "INPUT_DIR", None)
    monkeypatch.setattr(config, "OUTPUT_DIR", None)
    monkeypatch.chdir(tmp_path)
    (tmp_path / "study.xlsx").write_bytes(b"")
    args = _base_args(input="videos", output="out", spreadsheet="study.xlsx")

    cli._apply_config_overrides(args, cli_mode=True)

    here = os.path.realpath(tmp_path)
    assert os.path.realpath(config.INPUT_DIR) == os.path.join(here, "videos")
    assert os.path.realpath(config.OUTPUT_DIR) == os.path.join(here, "out")
    assert os.path.realpath(args.spreadsheet) == os.path.join(here, "study.xlsx")
    # A Google sheet name is no path and stays as typed.
    named = _base_args(spreadsheet="mystudy")
    cli._apply_config_overrides(named, cli_mode=True)
    assert named.spreadsheet == "mystudy"


# ---- --agent / --mcp ----


def test_agent_flags_parse(monkeypatch):
    argv = ["clipgen.py", "--agent", "find_evidence", "{}", "--agent-name", "scout"]
    monkeypatch.setattr("sys.argv", [*argv, "-o", "out"])
    args = cli.parse_arguments()
    assert args.agent == ["find_evidence", "{}"]
    assert (args.agent_name, args.output, args.mcp) == ("scout", "out", False)

    monkeypatch.setattr("sys.argv", ["clipgen.py", "--mcp"])
    args = cli.parse_arguments()
    assert (args.mcp, args.agent, args.agent_name) == (True, None, "cli")


@pytest.fixture
def agent_client_spy(monkeypatch):
    """agent_client with stdout, discovery and both entry points recorded."""
    import agent_client

    seen: dict = {"picked": (None, agent_client.EXIT_NO_SERVER, {"error": "none"})}
    monkeypatch.setattr(agent_client, "claim_stdout", lambda: "OUT")
    monkeypatch.setattr(agent_client, "pick_server", lambda _dir: seen["picked"])
    monkeypatch.setattr(
        agent_client,
        "run_call",
        lambda *call: seen.setdefault("run_call", call) and 3,
    )
    monkeypatch.setattr(
        agent_client,
        "serve_stdio",
        lambda *session: seen.setdefault("serve_stdio", session),
    )
    monkeypatch.setattr(utils, "error_print", lambda *_a, **_k: None)
    return seen


def test_plain_runs_skip_the_agent_client(agent_client_spy, monkeypatch):
    import agent_client

    monkeypatch.setattr(
        agent_client, "claim_stdout", lambda: pytest.fail("stdout must stay put")
    )
    args = _base_args(agent=None, mcp=False)
    cli._dispatch_agent_client(args)
    assert not getattr(args, "serve", False)


def test_agent_call_exits_with_the_clients_code(agent_client_spy):
    args = _base_args(agent=["get_project"], agent_name="scout", output="out")
    with pytest.raises(SystemExit) as exc:
        cli._dispatch_agent_client(args)
    assert exc.value.code == 3
    assert agent_client_spy["run_call"] == (["get_project"], "out", "scout", "OUT")


def test_mcp_attaches_to_a_running_server(agent_client_spy):
    agent_client_spy["picked"] = ({"port": 9002, "token": "tok"}, 0, {})
    args = _base_args(mcp=True, output="out")
    with pytest.raises(SystemExit) as exc:
        cli._dispatch_agent_client(args)
    assert exc.value.code == 0
    assert agent_client_spy["serve_stdio"][:2] == (9002, "tok")
    assert agent_client_spy["serve_stdio"][3] == "OUT"


def test_mcp_without_a_server_goes_on_to_host_one(agent_client_spy):
    args = _base_args(mcp=True, output="out")
    cli._dispatch_agent_client(args)
    assert args.serve is True
    assert args.mcp_stdout == "OUT"
    assert "serve_stdio" not in agent_client_spy


def test_mcp_never_hosts_beside_a_server_without_agent_access(agent_client_spy):
    import agent_client

    problem = {"error": "That server runs without agent access.", "hint": "Restart"}
    agent_client_spy["picked"] = (None, agent_client.EXIT_REFUSED, problem)
    args = _base_args(mcp=True, output="out")
    with pytest.raises(SystemExit) as exc:
        cli._dispatch_agent_client(args)
    assert exc.value.code == agent_client.EXIT_REFUSED
    assert not getattr(args, "serve", False)


def test_hosting_mcp_serves_headless_until_the_pipe_closes(
    agent_client_spy, monkeypatch, tmp_path
):
    import types

    captured = _capture_server_start(monkeypatch, tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--mcp"])
    monkeypatch.delattr("sys.frozen", raising=False)

    with pytest.raises(SystemExit) as exc:
        cli.main()

    assert exc.value.code == 0
    assert captured["default_page"] == "studio"
    assert captured["open_browser"] is False
    captured["until"](types.SimpleNamespace(port=9100, token="minted"))
    assert agent_client_spy["serve_stdio"][:2] == (9100, "minted")
    assert agent_client_spy["serve_stdio"][3] == "OUT"


def test_a_plain_serve_waits_on_the_server_thread(monkeypatch, tmp_path):
    captured = _capture_server_start(monkeypatch, tmp_path)
    monkeypatch.setattr("sys.argv", ["clipgen.py", "--serve"])
    with pytest.raises(SystemExit):
        cli.main()
    assert captured["until"] is None


@pytest.mark.parametrize(
    "name,typed,expected",
    [
        ("TRANSCRIBE_FORMAT", "srt", "srt"),
        ("TITLECARD_IMAGE", "off", "__none__"),
        ("SCREENSPACE_HEATMAP_TOOLS", "flow,change", ["flow", "change"]),
    ],
)
def test_settings_grid_coerces_like_set(monkeypatch, name, typed, expected):
    """The --settings grid shares --set's parser, so lists and pickers keep their shape."""
    import config
    import interactive

    monkeypatch.setattr(config, name, getattr(config, name))
    answers = iter([name, typed])
    monkeypatch.setattr(interactive.utils, "read_user_input", lambda _p: next(answers))
    before = getattr(config, name)
    assert interactive.set_program_settings() is True
    assert getattr(config, name) == expected
    # Pinned like a flag: a saved value cannot replace it this run.
    assert config.CLI_PINNED[name] == before


@pytest.mark.parametrize(
    "name,typed", [("TRANSCRIBE_FORMAT", "false"), ("TITLECARD_IMAGE", "nope.png")]
)
def test_settings_grid_refuses_bad_text(monkeypatch, name, typed):
    import config
    import interactive

    before = getattr(config, name)
    answers = iter([name, typed])
    monkeypatch.setattr(interactive.utils, "read_user_input", lambda _p: next(answers))
    assert interactive.set_program_settings() is False
    assert getattr(config, name) == before
