"""End-to-end CLI runs: the real launcher, a real workbook, real ffmpeg.

Every other CLI test calls into ``cli`` with mocks. These run ``clipgen.py`` as
a subprocess over the workbook and videos the UI harness generates, so the
launcher's ``sys.path`` setup, argument parsing, Excel loading, mode dispatch,
the cut itself and the manifest write are exercised as one chain.

Kept to three runs (about half a second each); a new CLI mode still gets its
smoke test in ``test_cli_modes.py``, not here.
"""

import importlib.util
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path
from types import ModuleType

import pytest

ROOT = Path(__file__).resolve().parent.parent

pytestmark = pytest.mark.skipif(
    shutil.which("ffmpeg") is None, reason="needs real ffmpeg to cut media"
)
requires_ffprobe = pytest.mark.skipif(
    shutil.which("ffprobe") is None, reason="needs ffprobe to check the output"
)

_TIMEOUT = 120
# Row 6 of the fixture sheet: P01 0:01-0:04, P02 0:02-0:05, category Onboarding.
_ROW_6_CLIPS = [
    "[Onboarding] clipgen-ui P01 Could not find the export button.mp4",
    "[Onboarding] clipgen-ui P02 Could not find the export button.mp4",
]


def _ui_fixtures() -> ModuleType:
    """Load ``tests/ui/_ui_fixtures.py`` by path; that directory is never collected."""
    path = Path(__file__).resolve().parent / "ui" / "_ui_fixtures.py"
    spec = importlib.util.spec_from_file_location("_cli_e2e_ui_fixtures", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.fixture(scope="module")
def project(tmp_path_factory) -> Path:
    """Input dir holding the fixture workbook and both participants' videos."""
    fixtures = _ui_fixtures()
    directory = tmp_path_factory.mktemp("cli_e2e_input")
    for participant in fixtures.PARTICIPANTS:
        fixtures._make_testsrc_video(directory / f"{fixtures.STUDY}_{participant}.mp4")
    fixtures._make_workbook(directory / f"{fixtures.STUDY}.xlsx")
    return directory


def _run_cli(tmp_path: Path, input_dir: Path, workbook: Path, *args: str):
    """Run ``clipgen.py`` non-interactively; returns (process, output dir)."""
    home = tmp_path / "home"
    out = tmp_path / "out"
    home.mkdir()
    out.mkdir()
    # Absolute paths: main() chdirs to the repo root before resolving them.
    command = [sys.executable, str(ROOT / "clipgen.py"), "--no-input"]
    command += ["-s", str(workbook), "-i", str(input_dir), "-o", str(out), *args]
    env = {
        **os.environ,
        # Keep the child's config dir out of the real home.
        "HOME": str(home),
        "USERPROFILE": str(home),
        "LOCALAPPDATA": str(home / "Local"),
    }
    process = subprocess.run(
        command,
        cwd=tmp_path,
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=_TIMEOUT,
        check=False,
    )
    return process, out


def _duration(path: Path) -> float:
    command = ["ffprobe", "-v", "error", "-show_entries", "format=duration"]
    command += ["-of", "csv=p=0", str(path)]
    result = subprocess.run(
        command, check=True, capture_output=True, text=True, timeout=_TIMEOUT
    )
    return float(result.stdout.strip())


@requires_ffprobe
def test_line_mode_cuts_each_participant_and_records_the_manifest(project, tmp_path):
    process, out = _run_cli(tmp_path, project, project / "clipgen-ui.xlsx", "-l", "6")

    assert process.returncode == 0, process.stdout + process.stderr
    assert "created 2 videos" in process.stdout
    assert sorted(p.name for p in out.glob("*.mp4")) == _ROW_6_CLIPS
    for name in _ROW_6_CLIPS:
        assert _duration(out / name) == pytest.approx(3.0, abs=0.5), name

    manifest = json.loads((out / "clipgen.json").read_text(encoding="utf-8"))
    recorded = {
        (a["file"], a["participant"], a["start"], a["end"], a["sourceVideo"])
        for a in manifest["clips"]["artifacts"]
    }
    assert recorded == {
        (_ROW_6_CLIPS[0], "P01", 1.0, 4.0, "clipgen-ui_P01.mp4"),
        (_ROW_6_CLIPS[1], "P02", 2.0, 5.0, "clipgen-ui_P02.mp4"),
    }


@requires_ffprobe
def test_reel_mode_joins_the_selected_cells_into_one_video(project, tmp_path):
    process, out = _run_cli(
        tmp_path,
        project,
        project / "clipgen-ui.xlsx",
        "-R",
        "P01.6, P01.8",
        "--set",
        "TITLECARD_IMAGE=none",
    )

    assert process.returncode == 0, process.stdout + process.stderr
    assert "created 1 reel" in process.stdout
    # Only the reel survives: the per-segment parts are temp files.
    assert [p.name for p in out.glob("*.mp4")] == ["clipgen-ui_reel.mp4"]
    assert _duration(out / "clipgen-ui_reel.mp4") == pytest.approx(6.0, abs=0.75)

    manifest = json.loads((out / "clipgen.json").read_text(encoding="utf-8"))
    (reel,) = manifest["clips"]["reels"]
    assert [(c["cellA1"], c["start"], c["end"]) for c in reel["components"]] == [
        ("G6", 1.0, 4.0),
        ("G8", 10.0, 13.0),
    ]


def test_missing_source_videos_fail_the_run_and_write_nothing(project, tmp_path):
    empty = tmp_path / "no-videos"
    empty.mkdir()

    process, out = _run_cli(tmp_path, empty, project / "clipgen-ui.xlsx", "-l", "6")

    assert process.returncode == 1
    assert "Source video file not found: 'clipgen-ui_P01.mp4'" in process.stdout
    assert "Source video file not found: 'clipgen-ui_P02.mp4'" in process.stdout
    assert "Their source videos are missing." in process.stdout
    assert "No videos were created." in process.stdout
    assert "All done" not in process.stdout
    assert list(out.iterdir()) == []
