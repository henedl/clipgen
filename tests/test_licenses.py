"""Tests for the THIRD-PARTY-LICENSES SUMMARY parser and the notice's drift guards."""

import importlib.util
import re
import tomllib
from importlib import metadata
from pathlib import Path

import pytest

import licenses

_ROOT = Path(__file__).resolve().parent.parent


HEADER = """THIRD-PARTY SOFTWARE NOTICES AND LICENSES

===============================================================================
SUMMARY
===============================================================================

Component                   License
-------------------------   ---------------
"""

FOOTER = """

===============================================================================
MIT LICENSE
===============================================================================

gspread
Copyright (C) 2011-2023 Anton Burnashev
"""


@pytest.fixture
def notice(monkeypatch):
    """Install a fake notice file; the callable takes the table body."""

    def _install(table: str) -> None:
        monkeypatch.setattr(licenses, "_licenses_text", lambda: HEADER + table + FOOTER)

    return _install


def test_returns_empty_when_notice_missing(monkeypatch):
    monkeypatch.setattr(licenses, "_licenses_text", lambda: None)
    assert licenses.load_components() == []


def test_returns_empty_when_there_is_no_summary_table(monkeypatch):
    monkeypatch.setattr(licenses, "_licenses_text", lambda: "no table here\n")
    assert licenses.load_components() == []


def test_parses_plain_rows(notice):
    notice("gspread                     MIT\n")
    assert licenses.load_components() == [
        {
            "component": "gspread",
            "license": "MIT",
            "group": "MIT",
            "nested": False,
        }
    ]


def test_stops_at_the_next_section_rule(notice):
    notice("gspread                     MIT\n")
    # The MIT LICENSE heading and the copyright block after it are not rows.
    assert [row["component"] for row in licenses.load_components()] == ["gspread"]


def test_indented_rows_are_flagged_nested(notice):
    notice(
        "opencv-python-headless      MIT (bindings)\n"
        "  PP-OCR models (bundled)   Apache-2.0\n"
    )
    rows = licenses.load_components()
    assert [row["nested"] for row in rows] == [False, True]
    assert rows[1]["component"] == "PP-OCR models (bundled)"


def test_wrapped_license_cell_is_joined_onto_the_row_above(notice):
    """A dropped continuation would silently truncate the notice."""
    notice(
        "  FFmpeg DLL (in cv2)       LGPL-2.1 (Windows zip only; the macOS\n"
        "                            cv2 is self-built without FFmpeg)\n"
    )
    rows = licenses.load_components()
    assert len(rows) == 1
    assert rows[0]["license"] == (
        "LGPL-2.1 (Windows zip only; the macOS cv2 is self-built without FFmpeg)"
    )
    assert rows[0]["group"] == "LGPL-2.1"


@pytest.mark.parametrize(
    "cell,expected",
    [
        ("MIT", "MIT"),
        ("MIT (macOS only)", "MIT"),
        ("MIT (bindings) + Apache 2.0 (OpenCV)", "MIT"),
        ("MPL-2.0 AND MIT", "MPL-2.0"),
        ("Apache-2.0 OR BSD-3-Clause", "Apache-2.0"),
        ("HPND (MIT-CMU)", "HPND"),
        ("GPL-3.0-or-later", "GPL-3.0-or-later"),
        ("SIL OFL 1.1", "SIL OFL 1.1"),
    ],
)
def test_license_group_reduces_to_the_family(cell, expected):
    assert licenses._license_group(cell) == expected


# ---- Against the file that actually ships ------------------------------


def test_real_notice_parses():
    """Catches a hand-edit that breaks the table's column alignment."""
    rows = licenses.load_components()
    assert len(rows) > 20
    for row in rows:
        assert row["component"], row
        assert row["license"], row
        assert row["group"], row


def test_real_notice_lists_every_bundled_asset_class():
    """Anything absent from the SUMMARY table is invisible in the About tab."""
    components = {row["component"] for row in licenses.load_components()}
    for name, ships in _non_package_rows().items():
        if ships:
            assert name in components, f"{name} missing from the SUMMARY table"


# Licenses whose text requires the copyright notice to travel with the code.
_NOTICE_LICENSES = ("MIT", "BSD-2-Clause", "BSD-3-Clause", "ISC")


def test_notice_packages_carry_their_copyright():
    """Each MIT, BSD or ISC package needs a section with its copyright line."""
    text = (_ROOT / "build" / "THIRD-PARTY-LICENSES").read_text()
    # A section's header is everything before its first Copyright line.
    headers = [
        b.split("Copyright")[0] for b in text.split("\n---\n") if "Copyright" in b
    ]
    closure = {_normalize(name) for name in _lock_closure()}
    for row in licenses.load_components():
        name = row["component"]
        if _normalize(name) not in closure or row["group"] not in _NOTICE_LICENSES:
            continue
        named = re.compile(rf"(^|[\s,]){re.escape(name)}([\s,(]|$)", re.IGNORECASE)
        assert any(named.search(h) for h in headers), f"{name} has no copyright block"


def _real_table_lines() -> list[str]:
    """The raw SUMMARY table lines, header and divider excluded."""
    lines = (_ROOT / "build" / "THIRD-PARTY-LICENSES").read_text().splitlines()
    start = licenses._summary_start(lines)
    body: list[str] = []
    for raw in lines[start:]:
        if licenses._RULE_RE.match(raw.strip()):
            break
        if raw.strip() and not raw.strip().startswith("---"):
            body.append(raw)
    return body


def test_real_notice_drops_no_rows():
    """A row whose columns touch (one space) parses as one field and joins the row above."""
    for raw in _real_table_lines():
        parts = licenses._COLUMN_SPLIT_RE.split(raw.strip())
        if len(parts) == 1:
            assert raw.startswith(" " * 20), f"unparseable table line: {raw!r}"


# Lock entries that never install: platform markers pin them to no real OS.
_NEVER_INSTALLED = {"av", "opencv-python", "qtpy"}
# Locked but kept out of the bundle by the spec's excludes; lock name to module.
_SPEC_EXCLUDED = {"hf-xet": "hf_xet"}


def _normalize(name: str) -> str:
    return re.sub(r"[-_.]+", "-", name).lower()


def _lock_closure() -> dict[str, str]:
    """Runtime dependency closure from uv.lock, name to version, markers ignored."""
    lock = tomllib.loads((_ROOT / "uv.lock").read_text())
    packages = {pkg["name"]: pkg for pkg in lock["package"]}
    closure: dict[str, str] = {}
    stack = [dep["name"] for dep in packages["clipgen"].get("dependencies", [])]
    while stack:
        name = stack.pop()
        if name in closure or name in _NEVER_INSTALLED or name in _SPEC_EXCLUDED:
            continue
        closure[name] = packages[name]["version"]
        stack.extend(dep["name"] for dep in packages[name].get("dependencies", []))
    return closure


def _fetch_binaries():
    spec = importlib.util.spec_from_file_location(
        "fetch_binaries", _ROOT / "build" / "fetch_binaries.py"
    )
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _pinned_ffmpeg_version() -> str:
    """The one FFmpeg release every platform's pinned ffmpeg/ffprobe archive names."""
    versions: set[str] = set()
    for archives in _fetch_binaries().PINS.values():
        for archive in archives:
            targets = {m["target"] for m in archive["members"].values()}
            if targets & {"ffmpeg", "ffprobe", "ffmpeg.exe", "ffprobe.exe"}:
                path = archive["url"].split("://", 1)[1].split("/", 1)[1]
                versions.update(re.findall(r"\d+\.\d+(?:\.\d+)?", path))
    assert len(versions) == 1, f"FFmpeg pins disagree on the release: {versions}"
    return versions.pop()


def test_every_locked_dependency_is_attributed():
    """Any package in the runtime dependency closure needs a SUMMARY row.

    Walks uv.lock from the project's own dependencies, ignoring markers so every
    platform's packages count. Rows that are not packages are checked below.
    """
    closure = _lock_closure()
    attributed = {_normalize(row["component"]) for row in licenses.load_components()}
    missing = sorted(name for name in closure if _normalize(name) not in attributed)
    assert not missing, f"unattributed in THIRD-PARTY-LICENSES SUMMARY: {missing}"


def test_real_notice_groups_follow_file_order():
    rows = licenses.load_components()
    groups: list[str] = []
    for row in rows:
        if not row["nested"] and (not groups or groups[-1] != row["group"]):
            groups.append(row["group"])
    # Each license family appears exactly once: the table is clustered, so the
    # frontend can open a heading on change instead of re-sorting.
    assert len(groups) == len(set(groups)), groups


def test_real_notice_keeps_the_wrapped_cv2_cell_whole():
    rows = licenses.load_components()
    dll = next(r for r in rows if r["component"] == "FFmpeg DLL (in cv2)")
    assert dll["nested"] is True
    assert dll["license"].endswith("without FFmpeg)")


def _non_package_rows() -> dict[str, bool]:
    """Rows that are not uv.lock packages, each mapped to whether it still ships."""
    closure = {_normalize(name) for name in _lock_closure()}
    fetch = _fetch_binaries()
    pinned = {
        m["target"]
        for archives in fetch.PINS.values()
        for archive in archives
        for m in archive["members"].values()
    }
    icons = _ROOT / "assets" / "icons"
    fonts = _ROOT / "assets" / "web" / "fonts"
    return {
        f"FFmpeg {_pinned_ffmpeg_version()} (ffmpeg + ffprobe)": "ffmpeg" in pinned,
        "llama.cpp (llama-server)": "llama-server" in pinned,
        "Python (interpreter)": (_ROOT / "build" / "clipgen.spec").is_file(),
        "Silero VAD": "faster-whisper" in closure,
        "FFmpeg DLL (in cv2)": "opencv-python-headless" in closure,
        "OpenSSL (in cryptography)": "cryptography" in closure,
        "PP-OCR models (bundled)": bool(fetch.OCR_MODEL_PINS),
        "RapidOCR (pipeline in ocr_engine.py)": (
            _ROOT / "source" / "ocr_engine.py"
        ).is_file(),
        "Clipper (offset in ocr_engine.py)": (
            _ROOT / "source" / "ocr_engine.py"
        ).is_file(),
        "WeSpeaker CAM++ (bundled)": bool(fetch.SPEAKER_MODEL_PINS),
        "Heroicons": any(icons.glob("*.svg")),
        "Octicons": any((icons / "octicon").glob("*.svg")),
        "Inter (web font)": any(fonts.glob("inter-*.woff2")),
        "JetBrains Mono (web font)": any(fonts.glob("jetbrains-mono-*.woff2")),
    }


def test_every_row_still_ships():
    """A row for a dropped package, binary, model or asset is stale."""
    closure = {_normalize(name) for name in _lock_closure()}
    others = _non_package_rows()
    for row in licenses.load_components():
        name = row["component"]
        if _normalize(name) in closure:
            continue
        assert name in others, (
            f"{name!r} is neither in uv.lock nor a known bundled item"
        )
        assert others[name], f"{name!r} no longer ships; drop its notice entry"


def test_ffmpeg_row_and_section_match_the_pinned_build():
    """FFmpeg keeps its version: the build decides GPL versus LGPL."""
    version = _pinned_ffmpeg_version()
    text = (_ROOT / "build" / "THIRD-PARTY-LICENSES").read_text()
    names = [row["component"] for row in licenses.load_components()]
    assert f"FFmpeg {version} (ffmpeg + ffprobe)" in names
    # One line per platform in the GPL section.
    assert text.count(f"FFmpeg {version} release") == len(_fetch_binaries().PINS)


def test_license_matches_package_metadata():
    """A row must name a license the package itself declares (PEP 639 expressions only)."""
    rows = {_normalize(row["component"]): row for row in licenses.load_components()}
    for name in _lock_closure():
        row = rows.get(_normalize(name))
        try:
            expression = metadata.metadata(name).get("License-Expression")
        except metadata.PackageNotFoundError:
            continue  # Another platform's package.
        if not row or not expression:
            continue
        declared = set(re.findall(r"[A-Za-z0-9.+-]+", expression)) - {
            "AND",
            "OR",
            "WITH",
        }
        assert row["group"] in declared, (
            f"{name}: notice says {row['license']!r}, package says {expression!r}"
        )


def test_notice_names_no_drifting_versions():
    """Only FFmpeg carries a version; any other one goes stale on the next lock or pin bump."""
    text = (_ROOT / "build" / "THIRD-PARTY-LICENSES").read_text()
    for name, version in _lock_closure().items():
        pattern = rf"(?i)\b{re.escape(name)}\b[^\n]{{0,30}}?(?<![\w.]){re.escape(version)}(?![\w.])"
        assert not re.search(pattern, text), f"{name} {version} named in the notice"
    for archives in _fetch_binaries().PINS.values():
        for archive in archives:
            tag = re.search(r"/download/(b\d+)/", archive["url"])
            if tag:
                assert tag.group(1) not in text, (
                    f"llama.cpp {tag.group(1)} named in the notice"
                )


def test_spec_excluded_packages_stay_excluded():
    """A package skipped above must really stay out of the bundle."""
    spec = (_ROOT / "build" / "clipgen.spec").read_text()
    for module in _SPEC_EXCLUDED.values():
        assert f'"{module}",' in spec, (
            f"{module} no longer excluded; restore its notice"
        )
