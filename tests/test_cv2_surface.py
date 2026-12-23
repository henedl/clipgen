"""The app ships a slim OpenCV; tests run on the full PyPI wheel.

``build-binaries.yml`` compiles only the modules clipgen calls, so a call into
a dropped one would pass here and fail in the app. ``cv2_names.txt`` is
``dir(cv2)`` from that slim build. Run as a script, this file checks the
installed wheel instead; the build venv has no pytest, so never import it here.

    python tests/test_cv2_surface.py          # check the installed slim wheel
    python tests/test_cv2_surface.py --write  # and rewrite cv2_names.txt from it
"""

from __future__ import annotations

import ast
import re
import sys
from pathlib import Path

_ROOT = Path(__file__).resolve().parents[1]
_NAMES = _ROOT / "tests" / "fixtures" / "cv2_names.txt"
# BUILD_LIST in build-binaries.yml, plus the three modules objdetect requires.
_ASKED = {"core", "imgcodecs", "imgproc", "objdetect", "python3", "video"}
_MODULES = _ASKED | {"calib3d", "features2d", "flann"}


def names_in(tree: ast.AST) -> set[str]:
    """Top-level ``cv2`` names read as attributes, imports or ``getattr``."""
    found: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Attribute):
            if isinstance(node.value, ast.Name) and node.value.id == "cv2":
                found.add(node.attr)
        elif isinstance(node, ast.ImportFrom) and node.module == "cv2":
            found.update(alias.name for alias in node.names)
        elif (
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Name)
            and node.func.id == "getattr"
            and len(node.args) >= 2
            and isinstance(node.args[0], ast.Name)
            and node.args[0].id == "cv2"
            and isinstance(node.args[1], ast.Constant)
        ):
            found.add(str(node.args[1].value))
    return found


def used_names() -> set[str]:
    """Every ``cv2`` name ``source/`` reads."""
    found: set[str] = set()
    for path in (_ROOT / "source").glob("*.py"):
        found |= names_in(ast.parse(path.read_text(encoding="utf-8")))
    return found


def check_wheel(write: bool) -> str | None:
    """What is wrong with the installed cv2 as the slim build, or ``None``."""
    import cv2

    info = cv2.getBuildInformation()
    built = re.search(r"To be built:\s+(.*)", info)
    if not built or set(built.group(1).split()) != _MODULES:
        return f"cv2 has modules {built and built.group(1)!r}, not {sorted(_MODULES)}"
    if "FFMPEG" in info:
        return "cv2 has FFmpeg enabled"
    if sys.platform == "win32":
        # Without IPP, Template and Shape scans slow down; its wrappers only add size.
        if cv2.ipp.getIppVersion() == "disabled":
            return "cv2 lacks Intel IPP"
        if not re.search(r"Intel IPP IW:\s+NO", info):
            return "cv2 contains the Intel IPP wrappers"
        # The PNG block below it has its own SIMD line.
        if not re.search(r"JPEG:.*\n.*SIMD.*\n\s+SIMD Support:\s+YES", info):
            return "cv2 has slow JPEG: the build found no NASM"
    missing = sorted(used_names() - set(dir(cv2)))
    if missing:
        return f"cv2 lacks {missing}, which source/ calls"
    licenses = {p.name for p in (Path(cv2.__file__).parent / "licenses").glob("*")}
    wanted = {"libpng-LICENSE", "libjpeg-turbo-LICENSE.md", "zlib-LICENSE"}
    if sys.platform == "win32":
        wanted |= {"ippicv-EULA.rtf", "ippicv-third-party-programs.txt"}
    if not wanted <= licenses:
        return f"cv2 lacks license files {sorted(wanted - licenses)}"
    if write:
        names = sorted(name for name in dir(cv2) if not name.startswith("_"))
        _NAMES.write_text("\n".join(names) + "\n", encoding="utf-8")
    print(f"slim cv2 {cv2.__version__} has every name source/ calls")
    return None


def test_workflow_builds_the_listed_modules() -> None:
    workflow = _ROOT / ".github" / "workflows" / "build-binaries.yml"
    match = re.search(r"-DBUILD_LIST=(\S+)", workflow.read_text(encoding="utf-8"))
    assert match and set(match.group(1).split(",")) == _ASKED


def test_collector_sees_each_form() -> None:
    code = "import cv2\ncv2.resize\ngetattr(cv2, 'dft', None)\nfrom cv2 import blur\n"
    assert names_in(ast.parse(code)) == {"resize", "dft", "blur"}


def test_no_module_alias_hides_a_call() -> None:
    """``import cv2 as cv`` would slip past the collector."""
    for path in (_ROOT / "source").glob("*.py"):
        for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
            if isinstance(node, ast.Import):
                aliased = [a.name for a in node.names if a.name == "cv2" and a.asname]
                assert not aliased, path.name


def test_source_calls_only_shipped_names() -> None:
    shipped = set(_NAMES.read_text(encoding="utf-8").split())
    used = used_names()
    assert {"resize", "CascadeClassifier"} <= used
    missing = sorted(used - shipped)
    assert not missing, (
        f"{missing} not in the app's slim OpenCV. Add the module to BUILD_LIST in "
        "build-binaries.yml and rebuild tests/fixtures/cv2_names.txt, or use "
        "another call (agents/skills/bump-pins/SKILL.md)."
    )


if __name__ == "__main__":
    sys.exit(check_wheel("--write" in sys.argv[1:]))
