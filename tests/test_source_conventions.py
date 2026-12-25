"""Deterministic guards for AGENTS.md / CODE-REVIEW.md source rules.

Each rule was prose-only; these scans make it mechanical. Frozen per-file
counts ratchet both ways: growth fails, and a fixed site must be removed
from its baseline so the win is locked in.

One pass: every ``source/*.py`` is read exactly once (test-perf budget).
"""

import ast
import os
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SOURCE = ROOT / "source"

_SOURCES = {path.name: path.read_text(encoding="utf-8") for path in SOURCE.glob("*.py")}

# Version-shaped numbers that are not segments of a dotted quad (IP, port).
_DOC_VERSION = re.compile(r"(?<![\d.])\d+\.\d+\.\d+(?![\d.])")


def _count_hits(pattern: str | re.Pattern[str]) -> dict[str, int]:
    regex = re.compile(pattern) if isinstance(pattern, str) else pattern
    counts = {}
    for name, text in sorted(_SOURCES.items()):
        hits = len(regex.findall(text))
        if hits:
            counts[name] = hits
    return counts


def _assert_frozen(found: dict[str, int], baseline: dict[str, int], rule: str) -> None:
    grew = {n: c for n, c in found.items() if c > baseline.get(n, 0)}
    assert not grew, f"{rule}: new sites in {grew} — use the sanctioned helper instead"
    shrank = {n: c for n, c in baseline.items() if found.get(n, 0) < c}
    assert not shrank, f"{rule}: nice — ratchet the baseline down for {shrank}"


def test_no_hand_rolled_repo_root_paths() -> None:
    """Repo paths go through utils.get_bundled_assets_root(), never Path(__file__)."""
    baseline = {
        "cli.py": 1,  # get_runtime_working_dir: "next to the app", not assets
        "utils.py": 1,  # get_bundled_assets_root itself
    }
    _assert_frozen(_count_hits(r"Path\(__file__\)"), baseline, "Path(__file__)")


def test_source_never_names_ffprobe() -> None:
    """The bundle ships ffmpeg only; video.probe_video_properties reads its log."""
    _assert_frozen(_count_hits(r"(?i)ffprobe"), {}, "ffprobe")


def _count_input_calls() -> dict[str, int]:
    counts = {}
    for name, text in sorted(_SOURCES.items()):
        if "input(" not in text:  # skip the parse; ast is the slow part
            continue
        hits = sum(
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Name)
            and node.func.id == "input"
            for node in ast.walk(ast.parse(text))
        )
        if hits:
            counts[name] = hits
    return counts


def test_prompts_go_through_read_user_input() -> None:
    """Interactive prompts use utils.read_user_input(), which handles keywords."""
    baseline = {
        "interactive.py": 1,  # raw-terminal key echo: reads the rest of a line
        "utils.py": 1,  # read_user_input's own input() call
    }
    _assert_frozen(_count_input_calls(), baseline, "bare input()")


_ORT_IMPORT = re.compile(
    r"^\s*(?:import|from) (onnxruntime|faster_whisper)\b", re.MULTILINE
)


def test_onnxruntime_loads_only_with_telemetry_off() -> None:
    """clipgen is local: config.load_onnxruntime() is the only way to onnxruntime."""
    files = [*SOURCE.glob("*.py"), *(ROOT / "tests").rglob("*.py")]
    files += [*(ROOT / "build").glob("*.py"), ROOT / "clipgen.py"]
    files += (ROOT / "scripts").glob("*.py")
    for path in files:
        text = path.read_text(encoding="utf-8")
        found = set(_ORT_IMPORT.findall(text))
        if "onnxruntime" in found:
            assert path == SOURCE / "config.py", (
                f"{path}: use config.load_onnxruntime()"
            )
        if "faster_whisper" in found and path.parent == SOURCE:
            loader = text.find("config.load_onnxruntime()")
            assert 0 <= loader < text.index("from faster_whisper"), path


# Drives a real session with faster-whisper's own voice model, always installed.
_ORT_SESSION = """
import importlib, os, sys
for name in ("config", "ocr_engine", "speakers", "transcripts"):
    importlib.import_module(name)
    assert os.environ["ORT_DISABLE_TELEMETRY"] == "1", name
    assert "onnxruntime" not in sys.modules, name
os.environ.pop("ORT_DISABLE_TELEMETRY")
import config, transcripts
config.load_onnxruntime()
assert os.environ["ORT_DISABLE_TELEMETRY"] == "1"
transcripts._ensure_av_stub()
from faster_whisper.vad import get_speech_timestamps
import numpy as np
get_speech_timestamps(np.zeros(16000, np.float32))
"""


def test_onnxruntime_leaves_no_telemetry_files(tmp_path: Path) -> None:
    """A real run writes no device ID or event store under the home folder."""
    # CI variables switch telemetry off too, which would hide a failure.
    keep = {"PATH", "SYSTEMROOT", "TEMP", "TMP", "LD_LIBRARY_PATH"}
    env = {k: v for k, v in os.environ.items() if k.upper() in keep}
    homes = ("HOME", "USERPROFILE", "LOCALAPPDATA", "APPDATA", "XDG_CACHE_HOME")
    env |= dict.fromkeys(homes, str(tmp_path))
    subprocess.run(
        [sys.executable, "-c", _ORT_SESSION], cwd=SOURCE, env=env, check=True
    )
    left = [p for p in tmp_path.rglob("*") if re.search("onnxruntime|deviceid", p.name)]
    assert not left


def test_no_type_ignore_suppressions() -> None:
    """Narrow with `assert x is not None` (CODE-REVIEW.md), never suppress ty."""
    baseline = {
        "llm_client.py": 1,  # urllib3 private ._sock, no public spelling
        "server_utils.py": 1,  # untyped nested Flask generator
        "transcripts_server.py": 1,  # untyped nested Flask generator
    }
    _assert_frozen(_count_hits(r"#\s*type:\s*ignore"), baseline, "type: ignore")


def test_no_numeric_route_converters() -> None:
    """Routes take string params + manual int()/float() (CODE-REVIEW.md)."""
    baseline = {
        "composer_server.py": 1,  # audio-track idx; predates the rule
        "screenspace_server.py": 1,  # audio-track idx; predates the rule
        "transcripts_server.py": 1,  # audio-track idx; predates the rule
    }
    _assert_frozen(_count_hits(r"<(?:int|float):"), baseline, "route converter")


def test_evergreen_docs_carry_no_version_numbers() -> None:
    """AGENTS.md / README.md reference build/VERSION, never a literal version."""
    for name in ("AGENTS.md", "README.md"):
        text = (ROOT / name).read_text(encoding="utf-8")
        hits = _DOC_VERSION.findall(text)
        assert not hits, f"{name} hardcodes {hits}; reference build/VERSION instead"


def test_the_scans_see_planted_violations() -> None:
    """Guard the detectors: each must catch its target spelling."""
    planted = ast.walk(ast.parse("x = input('> ')\ny = utils.read_user_input('> ')"))
    calls = [
        n.func.id
        for n in planted
        if isinstance(n, ast.Call) and isinstance(n.func, ast.Name)
    ]
    assert calls == ["input"]
    assert _DOC_VERSION.search("as of 0.16.11 the")
    assert not _DOC_VERSION.search("bind to 127.0.0.1:8089")


_BLUEPRINT_FILES = (
    "server.py",
    "screenspace_server.py",
    "transcripts_server.py",
    "workflows_server.py",
    "composer_server.py",
    "overview.py",
    "remux_server.py",
)


def test_blueprints_use_the_shared_envelope() -> None:
    """Routes answer through server_utils ok/err/pending/refused, never raw jsonify."""
    raw = {
        name: len(re.findall(r"\bjsonify\(", _SOURCES[name]))
        for name in _BLUEPRINT_FILES
    }
    assert raw == dict.fromkeys(_BLUEPRINT_FILES, 0), raw


_REQUEST_THREAD_FILES = (
    "server.py",
    "screenspace_server.py",
    "transcripts_server.py",
    "workflows_server.py",
    "composer_server.py",
    "overview.py",
)


def _unlocked_config_writes(text: str) -> list[int]:
    """Lines that write config.* outside a ``with config.SETTINGS_LOCK`` block."""
    offenders: list[int] = []

    def holds_lock(node: ast.AST) -> bool:
        return isinstance(node, ast.With) and any(
            isinstance(item.context_expr, ast.Attribute)
            and item.context_expr.attr == "SETTINGS_LOCK"
            for item in node.items
        )

    def is_config(node: ast.AST) -> bool:
        return isinstance(node, ast.Name) and node.id == "config"

    def visit(node: ast.AST, guarded: bool) -> None:
        guarded = guarded or holds_lock(node)
        if (
            isinstance(node, ast.Assign)
            and any(
                isinstance(t, ast.Attribute) and is_config(t.value)
                for t in node.targets
            )
            and not guarded
        ):
            offenders.append(node.lineno)
        if (
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Name)
            and node.func.id == "setattr"
            and node.args
            and is_config(node.args[0])
            and not guarded
        ):
            offenders.append(node.lineno)
        for child in ast.iter_child_nodes(node):
            visit(child, guarded)

    visit(ast.parse(text), False)
    return offenders


def test_request_thread_config_writes_hold_the_settings_lock() -> None:
    """Flask threads mutate config.*; every writer serializes on SETTINGS_LOCK."""
    bad = {
        name: _unlocked_config_writes(_SOURCES[name]) for name in _REQUEST_THREAD_FILES
    }
    assert not any(bad.values()), {k: v for k, v in bad.items() if v}


def test_settings_lock_scan_sees_a_planted_write() -> None:
    assert _unlocked_config_writes("config.X = 1\nsetattr(config, 'Y', 2)") == [1, 2]
    assert _unlocked_config_writes("with config.SETTINGS_LOCK:\n    config.X = 1") == []
