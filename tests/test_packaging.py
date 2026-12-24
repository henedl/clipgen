"""Guard the source layout: `source/` holds every module, and `pyproject.toml`
lists them all.

The project is a flat set of top-level modules in ``source/``, imported by bare
name (``import config``). ``source/`` is not a package — no ``__init__.py`` — it
is just put on ``sys.path`` by the ``clipgen.py`` launcher for real runs and by
``tests/conftest.py`` under pytest.

Two drifts, both silent from the source tree:

* A module missing from ``[tool.setuptools] py-modules`` imports fine locally, but
  ``uv pip install .`` ships only the listed ones, so installed and frozen
  environments die with ``ModuleNotFoundError``.
* A new module in the *repo root* also imports fine locally (the root is still
  ``sys.path[1]``) and PyInstaller still bundles it, so nothing fails until an
  install — by which time the flat root has quietly grown back.
"""

import itertools
import os
import re
import subprocess
import sys
import tomllib
from pathlib import Path

import pytest

_ROOT = Path(__file__).resolve().parent.parent
_SOURCE = _ROOT / "source"


def _source_modules() -> set[str]:
    """Top-level importable modules: ``source/*.py`` minus private/dunder files."""
    return {p.stem for p in _SOURCE.glob("*.py") if not p.name.startswith("_")}


def _listed_modules() -> set[str]:
    data = tomllib.loads((_ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    return set(data["tool"]["setuptools"]["py-modules"])


def test_py_modules_covers_every_source_module() -> None:
    missing = _source_modules() - _listed_modules()
    assert not missing, (
        "source/ modules missing from pyproject [tool.setuptools] py-modules "
        f"(install would break `import` of these): {sorted(missing)}"
    )


def test_py_modules_has_no_phantom_entries() -> None:
    phantom = _listed_modules() - _source_modules()
    assert not phantom, (
        "pyproject py-modules lists modules with no matching source/*.py file: "
        f"{sorted(phantom)}"
    )


def test_package_dir_points_at_source() -> None:
    """``py-modules`` names resolve to ``source/<name>.py``, not the repo root."""
    data = tomllib.loads((_ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    assert data["tool"]["setuptools"]["package-dir"] == {"": "source"}


def test_repo_root_holds_only_the_launcher() -> None:
    """No product module may sit beside ``clipgen.py`` again."""
    root_modules = {p.name for p in _ROOT.glob("*.py")}
    assert root_modules == {"clipgen.py"}, (
        "the repo root must hold only the clipgen.py launcher; product modules "
        f"belong in source/. Found: {sorted(root_modules)}"
    )


def test_source_dir_is_not_a_package() -> None:
    """``source/__init__.py`` would break bare-name imports and ty's discovery.

    With an ``__init__.py`` present, ``source/`` becomes a package: ``import
    config`` no longer resolves from it, and ty stops treating it as a module
    root. Both failures are wholesale rather than local, so guard the absence.
    """
    assert not (_SOURCE / "__init__.py").exists()


def _fetch_binaries_module():
    import importlib.util

    spec = importlib.util.spec_from_file_location(
        "fetch_binaries", _ROOT / "build" / "fetch_binaries.py"
    )
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.mark.parametrize(
    ("system", "machine", "tools"),
    [
        ("linux", "x86_64", []),
        ("darwin", "x86_64", []),
        ("darwin", "arm64", ["macos-arm64"]),
        ("win32", "AMD64", ["windows-x64"]),
    ],
)
def test_models_are_fetched_on_every_platform(monkeypatch, system, machine, tools):
    """Source installs on Linux need the OCR and speaker models too."""
    fetch = _fetch_binaries_module()
    fetched, models = [], []
    monkeypatch.setattr(fetch.sys, "platform", system)
    monkeypatch.setattr(fetch.platform, "machine", lambda: machine)
    monkeypatch.setattr(fetch, "fetch_tools", fetched.append)
    monkeypatch.setattr(fetch, "fetch_model_pins", lambda _p, sub: models.append(sub))
    fetch.fetch_vendor()
    assert fetched == tools
    assert models == ["ocr", "speakers"]


def test_vendor_pins_cover_both_platforms_and_are_wellformed() -> None:
    """The desktop bundle ships pinned ffmpeg + llama-server; a
    malformed or partial PINS table only surfaces on the (slow, per-platform)
    release build."""
    pins = _fetch_binaries_module().PINS
    required_targets = {
        "macos-arm64": {"ffmpeg", "llama-server"},
        "windows-x64": {"ffmpeg.exe", "llama-server.exe"},
    }
    assert set(pins) == set(required_targets)
    for plat, archives in pins.items():
        targets = set()
        for archive in archives:
            assert archive["url"].startswith("https://"), archive["url"]
            assert _looks_like_sha256(archive["sha256"]), archive["url"]
            for member in archive["members"].values():
                assert _looks_like_sha256(member["sha256"]), member["target"]
                targets.add(member["target"])
        # Superset: llama-server rides with its dylib/DLL closure, whose file
        # list is the pin's concern, not this test's.
        assert required_targets[plat] <= targets, plat
        assert not any("ffprobe" in target for target in targets), plat
        assert len(targets) == sum(len(a["members"]) for a in archives), (
            f"{plat}: duplicate member targets"
        )


def _looks_like_sha256(value: str) -> bool:
    return len(value) == 64 and all(c in "0123456789abcdef" for c in value)


def test_vendor_pin_member_paths_belong_to_their_archive() -> None:
    """A half-bumped entry (new URL, stale ``llama-b…/`` member paths) only
    fails at extraction on the slow per-platform release build."""
    pins = _fetch_binaries_module().PINS
    for archives in pins.values():
        for archive in archives:
            archive_name = archive["url"].rsplit("/", 1)[1]
            for member in archive["members"]:
                top, sep, _rest = member.partition("/")
                if sep:
                    assert top in archive_name, f"{member} is not from {archive_name}"


def test_vendor_pin_entries_round_trip_through_repin() -> None:
    """``--repin`` rewrites an entry by rendering it; the rendering must match
    the file's (ruff-formatted) layout or every bump produces a noisy diff."""
    module = _fetch_binaries_module()
    text = (_ROOT / "build" / "fetch_binaries.py").read_text(encoding="utf-8")
    entries = [a for archives in module.PINS.values() for a in archives]
    entries += module.OCR_MODEL_PINS + module.SPEAKER_MODEL_PINS
    for entry in entries:
        indent = 8 if "members" in entry else 4
        rendered = "".join(module._render_entry(entry, indent))
        assert rendered in text, f"rendering drifted for {entry['url']}"


def test_member_target_strips_dylib_minor_versions() -> None:
    """``--repin`` matches new archive members to old targets by this rule."""
    target = _fetch_binaries_module()._member_target
    assert target("llama-b13368/libggml.1.3.0.dylib") == "libggml.1.dylib"
    assert target("llama-b13368/llama-server") == "llama-server"
    assert target("ffmpeg-8.1.2-essentials_build/bin/ffmpeg.exe") == "ffmpeg.exe"
    assert target("ggml-cpu-x64.dll") == "ggml-cpu-x64.dll"


def test_ocr_model_pins_match_the_ocr_module() -> None:
    """One detector, one angle model, and a rec model per language family."""
    import screenspace_ocr

    pins = _fetch_binaries_module().OCR_MODEL_PINS
    families = set(screenspace_ocr._OCR_LANG_TO_MODEL.values())
    expected = {"det.onnx", "cls.onnx"} | {f"{m}_rec.onnx" for m in families}
    assert {pin["target"] for pin in pins} == expected
    for pin in pins:
        assert pin["url"].startswith(
            "https://www.modelscope.cn/models/RapidAI/RapidOCR/resolve/"
        ), pin["url"]
        assert re.fullmatch(r"[0-9a-f]{64}", pin["sha256"])


def test_installer_removes_retired_ocr_models() -> None:
    """Inno overlays the old folder, so a model no longer pinned would stay."""
    installer = (_ROOT / "build" / "clipgen.iss").read_text(encoding="utf-8")
    removed = set(re.findall(r"lib\\ocr_models\\(\w+\.onnx)", installer))
    pinned = {pin["target"] for pin in _fetch_binaries_module().OCR_MODEL_PINS}
    assert removed == {"latin_rec.onnx", "japan_rec.onnx"}
    assert not removed & pinned


def _pyproject() -> dict:
    return tomllib.loads((_ROOT / "pyproject.toml").read_text(encoding="utf-8"))


def test_pyinstaller_is_pinned_once() -> None:
    """The ``build`` extra is the only place PyInstaller's version lives."""
    build = _pyproject()["project"]["optional-dependencies"]["build"]
    assert len(build) == 1 and re.fullmatch(r"pyinstaller==[\d.]+", build[0]), build
    for rel in (
        ".github/workflows/build-binaries.yml",
        "README.md",
        "agents/skills/build/SKILL.md",
    ):
        text = (_ROOT / rel).read_text(encoding="utf-8")
        assert "pyinstaller==" not in text, f"{rel} restates the PyInstaller pin"
    workflow = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    assert "uv sync --locked --extra build" in workflow


def test_opencv_pin_agrees_across_pyproject_and_ci() -> None:
    """Both legs build opencv from its sdist: floor, sdist URL, cache key, and
    extracted dir must all name the same version."""
    dep = next(
        d
        for d in _pyproject()["project"]["dependencies"]
        if d.startswith("opencv-python-headless")
    )
    match = re.search(r">=([\d.]+)", dep)
    assert match, dep
    version = match.group(1)
    workflow = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    assert f"opencv_python_headless-{version}.tar.gz" in workflow
    assert f"key: opencv-slim-{version}-" in workflow
    assert f"SRC=opencv_python_headless-{version}\n" in workflow
    other = set(re.findall(r"opencv[_-]python[_-]headless-(\d+(?:\.\d+)*)", workflow))
    assert other == {version}, other


def test_macos_wheel_lookup_uses_the_build_key() -> None:
    """The Linux lookup decides whether macOS builds, so the keys must agree."""
    workflow = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    leg = re.search(r"platform: (macos\S+)\n\s+rev: (v\d+)", workflow)
    template = re.search(r"key: (opencv-slim-\S+-)\$\{\{ matrix\.platform", workflow)
    assert leg and template
    key = f"{template.group(1)}{leg.group(1)}-{leg.group(2)}"
    assert workflow.count(f"key: {key}\n") == 1


def test_workflow_pipes_read_all_their_input() -> None:
    """``grep -q`` and ``head`` stop reading early: under ``pipefail`` the
    writer's SIGPIPE then fails a good build, or hides a forbidden file."""
    early_exit = re.compile(r"(?<!\|)\|\s*(?:head\b|grep\b[^|\n]*\s-(?:\w*q|m))")
    assert early_exit.search("ffmpeg -filters | grep -q drawtext")
    assert early_exit.search("            | grep -E -qx foo; then")
    assert not early_exit.search('ffmpeg || grep -q "$flag" <<<"$out"')
    for workflow in (_ROOT / ".github" / "workflows").glob("*.yml"):
        for line in workflow.read_text(encoding="utf-8").splitlines():
            if not line.lstrip().startswith("#"):
                assert not early_exit.search(line), f"{workflow.name}: {line.strip()}"


def test_opencv_wheel_build_pins_scikit_build() -> None:
    """The sdist requires ``scikit-build>=0.14.0`` with no ceiling, and 1.0
    removed ``cmaker.CMaker``: one upstream release broke every cold build."""
    workflow = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    assert re.search(r'echo "scikit-build==[\d.]+" > (\S+)', workflow)
    assert "--build-constraints opencv-build-constraints.txt" in workflow


def test_lint_tools_are_pinned_once() -> None:
    """The ``lint`` group is the one pin: local ``uv run ruff`` and CI both read
    it from ``uv.lock``, so a workflow that names a version would fork it."""
    project = _pyproject()
    group = project["dependency-groups"]["lint"]
    pins = dict(dep.split("==") for dep in group)
    assert set(pins) == {"ruff", "ty"}, group
    assert "lint" in project["tool"]["uv"]["default-groups"]
    assert project["tool"]["ruff"]["required-version"] == f">={pins['ruff']}"
    for workflow in (_ROOT / ".github" / "workflows").glob("*.yml"):
        text = workflow.read_text(encoding="utf-8")
        assert not re.search(r"\b(ruff|ty)(@|==)\d", text), workflow.name
    checks = (_ROOT / ".github" / "workflows" / "tests.yml").read_text(encoding="utf-8")
    assert "--only-group lint ruff check" in checks
    assert "uv run --no-sync ty check" in checks


def test_checks_workflow_runs_everywhere_from_the_lockfile() -> None:
    """Tests read docs, the changelog and the workflows, so a path filter lets
    those change unchecked; an unlocked install tests versions nobody ships."""
    checks = (_ROOT / ".github" / "workflows" / "tests.yml").read_text(encoding="utf-8")
    assert not re.search(r"(?m)^\s*paths(-ignore)?:", checks)
    assert "uv sync --locked --extra dev" in checks
    assert 'uv pip install ".[dev]"' not in checks


def test_workflow_actions_are_pinned_by_sha() -> None:
    """A moving tag lets its owner swap the code a release job runs. Dependabot
    bumps the SHA and the trailing version comment together."""
    for workflow in (_ROOT / ".github" / "workflows").glob("*.yml"):
        text = workflow.read_text(encoding="utf-8")
        for ref in re.findall(r"(?m)^\s*(?:- )?uses:\s*(.+)$", text):
            if ref.startswith("./"):
                continue
            assert re.fullmatch(r"[\w.-]+/[\w./-]+@[0-9a-f]{40} # v[\d.]+", ref), (
                workflow.name,
                ref,
            )


def test_workflows_default_to_a_read_only_token() -> None:
    """Only the publish path may write; every other job runs repo code or
    third-party actions that have no business holding a write token."""
    workflows = _ROOT / ".github" / "workflows"
    for workflow in workflows.glob("*.yml"):
        text = workflow.read_text(encoding="utf-8")
        assert re.search(r"(?m)^permissions:", text), workflow.name
    for name in ("tests.yml", "pin-health.yml", "pr-title.yml"):
        assert "write" not in (workflows / name).read_text(encoding="utf-8"), name
    build = (workflows / "build-binaries.yml").read_text(encoding="utf-8")
    assert re.search(r"(?m)^permissions:\n  contents: read$", build)
    # The notes call and the publish job, nothing else.
    assert build.count("contents: write") == 2


def test_pin_health_workflow_probes_every_url() -> None:
    """Pinned downloads live on other people's servers; a vanished asset only
    shows up on a release-day cache miss unless something probes weekly."""
    workflow = (_ROOT / ".github" / "workflows" / "pin-health.yml").read_text(
        encoding="utf-8"
    )
    assert "schedule:" in workflow
    assert "workflow_dispatch:" in workflow
    assert "build/fetch_binaries.py --check-urls" in workflow
    assert "uv lock --check" in workflow


def test_spec_guards_and_upx_excludes_the_vendored_tools() -> None:
    """The spec must refuse to build without the fetched binaries (a silent
    skip ships an app that dies on its startup ffmpeg check), and UPX must
    never touch them (it corrupts signed mach-O / packed ffmpeg.exe)."""
    spec_text = (_ROOT / "build" / "clipgen.spec").read_text(encoding="utf-8")
    assert "fetch_binaries.py" in spec_text, "vendor guard missing from spec"
    _upx = 'upx_exclude=["ffmpeg*", "llama*", "libllama*", "libggml*", "ggml*", "libomp*", "mtmd*"]'
    assert spec_text.count(_upx) == 2, (
        "both EXE and COLLECT must exclude the bundled tools from UPX"
    )
    assert "binaries=binaries" in spec_text, (
        "Analysis must collect the vendored binaries list"
    )


def test_spec_excludes_tkinter_on_macos_only() -> None:
    """Windows Browse falls back to tkinter; only macOS may drop it."""
    spec_text = (_ROOT / "build" / "clipgen.spec").read_text(encoding="utf-8")
    darwin_block = 'if sys.platform == "darwin":\n    # native_dialogs uses osascript'
    assert darwin_block in spec_text
    head, _, tail = spec_text.partition(darwin_block)
    assert '"tkinter"' not in head, "tkinter excluded on every platform"
    assert 'excludes += ["tkinter", "_tkinter"]' in tail.split("\n\n", 1)[0]


def test_spec_advertises_macos_14_minimum() -> None:
    """Wheels in the lockfile are macosx_14_0; 11.0 was a false Gatekeeper floor."""
    spec_text = (_ROOT / "build" / "clipgen.spec").read_text(encoding="utf-8")
    assert '"LSMinimumSystemVersion": "14.0"' in spec_text
    assert '"LSMinimumSystemVersion": "11.0"' not in spec_text


def test_ci_verifies_all_vendored_ocr_models() -> None:
    """Post-build smoke must require every vendored OCR and speaker model."""
    yml = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    module = _fetch_binaries_module()
    for pin in module.OCR_MODEL_PINS + module.SPEAKER_MODEL_PINS:
        assert pin["target"] in yml, pin["target"]


def test_speaker_model_pin_matches_speakers_module() -> None:
    """One 16 kHz sherpa-onnx export, named as speakers.py looks it up."""
    import speakers

    pins = _fetch_binaries_module().SPEAKER_MODEL_PINS
    assert len(pins) == 1
    pin = pins[0]
    assert pin["target"] == speakers.MODEL_FILENAME
    # A commit-pinned mirror URL; the GitHub release assets get overwritten.
    assert re.match(
        r"https://huggingface\.co/csukuangfj/speaker-embedding-models/resolve/[0-9a-f]{40}/",
        pin["url"],
    )
    assert pin["url"].endswith("_16k.onnx") or "wespeaker" in pin["url"]
    assert re.fullmatch(r"[0-9a-f]{64}", pin["sha256"])
    spec_text = (_ROOT / "build" / "clipgen.spec").read_text(encoding="utf-8")
    assert '"speaker_models"' in spec_text


def test_spec_never_strips_or_packs_on_windows() -> None:
    """``strip``/``upx`` must stay macOS-only, or Windows ships a dead exe.

    PyInstaller shells out to whatever ``strip`` is on PATH. The GitHub windows
    runner carries a GNU binutils ``strip``, which happily rewrites MSVC-built
    PE DLLs into images the Windows loader rejects — ``python312.dll`` included.
    The build stays green (``strip`` returns 0), every file is present and
    plausibly sized, and the shipped ``clipgen.exe`` dies before any Python runs
    with ``Failed to load Python DLL ... LoadLibrary: Invalid access to memory
    location``. That shipped in every Windows build until the ``_strip`` gate.
    """
    spec_text = (_ROOT / "build" / "clipgen.spec").read_text(encoding="utf-8")
    assert '_strip = sys.platform == "darwin"' in spec_text, (
        "the spec must gate `strip` to macOS; GNU strip corrupts Windows PE DLLs"
    )
    assert spec_text.count("strip=_strip") == 2, (
        "both EXE and COLLECT must take `strip` from the platform gate"
    )
    assert "strip=True" not in spec_text, (
        "`strip=True` is unconditional and breaks the Windows bundle"
    )
    assert spec_text.count("upx=False") == 2, (
        "UPX corrupts the same PE DLLs; keep it off in both EXE and COLLECT"
    )


def test_build_workflow_smoke_launches_both_bundles() -> None:
    """A green PyInstaller build proves nothing about whether the exe launches.

    The bootloader loads ``python312.dll`` before argv is parsed, so ``--help``
    is enough to catch a bundle whose DLLs were corrupted at build time — the
    one failure mode the feature-verification steps all miss.
    """
    workflow = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    assert "dist/clipgen/clipgen.exe --help" in workflow, (
        "the Windows leg must smoke-launch the frozen exe"
    )
    assert "./dist/clipgen.app/Contents/MacOS/clipgen --help" in workflow, (
        "the macOS leg must smoke-launch the frozen binary"
    )


def test_windows_contents_dir_is_lib_everywhere() -> None:
    """COLLECT renames PyInstaller's ``_internal`` to ``lib``. Runtime code is
    name-agnostic (everything derives from ``sys._MEIPASS``), but the workflow's
    Windows verification steps address the folder literally — a stale path there
    fails CI at build time, and stale docs mislead users."""
    spec_text = (_ROOT / "build" / "clipgen.spec").read_text(encoding="utf-8")
    assert 'contents_directory="lib"' in spec_text
    workflow = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    assert "_internal" not in workflow, (
        "the workflow still addresses PyInstaller's default contents dir"
    )
    assert "dist/clipgen/lib/bin/ffmpeg.exe" in workflow


def test_installer_script_is_tracked_and_wired() -> None:
    """``build/*`` is gitignored with an allowlist, so a missing ``!`` entry
    means the .iss exists locally but never commits; and the installer must be
    versioned from CI and land in the release/artifact globs."""
    gitignore = (_ROOT / ".gitignore").read_text(encoding="utf-8")
    assert "!build/clipgen.iss" in gitignore.splitlines()

    iss = (_ROOT / "build" / "clipgen.iss").read_text(encoding="utf-8")
    assert "AppVersion={#AppVer}" in iss, (
        "the version must come from ISCC /DAppVer, never hardcoded in the .iss"
    )
    assert "PrivilegesRequired=lowest" in iss, (
        "the installer is per-user by design; no UAC prompt"
    )

    workflow = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    assert "clipgen.iss" in workflow, "CI must compile the installer"
    assert workflow.count("dist/*-setup.exe") >= 2, (
        "the installer must be in both the attested glob and an upload step"
    )


def test_gitignore_allowlists_the_fetch_script() -> None:
    """``build/*`` is gitignored with a ``!`` allowlist; without its entry the
    fetch script exists locally but never lands in a commit."""
    gitignore = (_ROOT / ".gitignore").read_text(encoding="utf-8")
    assert "!build/fetch_binaries.py" in gitignore.splitlines()


def test_gitignore_allowlists_the_release_notes_script() -> None:
    """Same allowlist trap as the fetch script: without the ``!`` entry the
    renderer exists locally, never lands in a commit, and CI keeps publishing
    releases with the old empty body."""
    gitignore = (_ROOT / ".gitignore").read_text(encoding="utf-8")
    assert "!build/release_notes.py" in gitignore.splitlines()


def test_release_notes_workflow_fetches_full_history() -> None:
    """``build/release_notes.py`` reads the tag range with ``git log``. Under the
    default shallow checkout that returns nothing, so the release publishes with
    an empty What's Changed and no error anywhere."""
    workflow = (_ROOT / ".github" / "workflows" / "release-notes.yml").read_text(
        encoding="utf-8"
    )
    assert "fetch-depth: 0" in workflow


def test_release_notes_workflow_updates_an_existing_release() -> None:
    """A rerun, or a manual backfill of an old tag, must rewrite the body of a
    release that already exists instead of skipping it."""
    workflow = (_ROOT / ".github" / "workflows" / "release-notes.yml").read_text(
        encoding="utf-8"
    )
    assert "gh release edit" in workflow
    assert "skipping (idempotent rerun)" not in workflow


def test_release_is_a_draft_until_its_assets_exist() -> None:
    """The updater caches ``releases/latest`` for hours, so a release published
    before its downloads exist strands every app that checks in that window."""
    workflows = _ROOT / ".github" / "workflows"
    notes = (workflows / "release-notes.yml").read_text(encoding="utf-8")
    build = (workflows / "build-binaries.yml").read_text(encoding="utf-8")
    assert "workflow_call:" in notes
    assert not re.search(r"(?m)^\s*tags:", notes), "the build calls it on a tag"
    assert re.search(r"gh release create .*--draft", notes)
    assert "--draft=false" not in notes
    assert "uses: ./.github/workflows/release-notes.yml" in build
    publish = build[build.index("\n  publish:\n") :]
    assert "needs: [build, notes]" in publish
    assert publish.index("gh release upload") < publish.index("--draft=false")
    assert build.count("--draft=false") == 1
    assert "softprops" not in build


def test_publish_job_checks_the_names_the_updater_asks_for() -> None:
    """``updater.asset_name`` matches release assets by exact name; publishing
    without one leaves that platform with nothing to download."""
    import updater

    build = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    match = re.search(r"for SUFFIX in ([^;]+); do", build)
    assert match, "the publish job must list the asset suffixes"
    assert 'NAME="clipgen-${TAG}-${SUFFIX}"' in build
    names = [updater.asset_name("vX", s) for s in ("mac-app", "win-inno", "win-zip")]
    wanted = {name.removeprefix("clipgen-vX-") for name in names if name}
    assert len(wanted) == 3
    assert set(match.group(1).split()) == wanted


def test_a_published_tag_is_never_rebuilt() -> None:
    """Replacing assets under a shipped version leaves its first downloaders on
    the old build for good: the updater only offers a higher version."""
    build = (_ROOT / ".github" / "workflows" / "build-binaries.yml").read_text(
        encoding="utf-8"
    )
    preflight = build[
        build.index("\n  preflight:\n") : build.index("\n  opencv-wheel:")
    ]
    assert "is already published" in preflight
    assert "needs.preflight.result != 'failure'" in build


def test_ui_suite_stays_opt_in() -> None:
    """ui-check/SKILL.md: browser tests never run in /check or CI.

    Two independent locks per file plus the pytest.ini exclusion; a CI
    workflow naming ``tests/ui`` would pull Playwright into every run.
    """
    pytest_ini = (_ROOT / "tests" / "pytest.ini").read_text(encoding="utf-8")
    assert re.search(r"(?m)^norecursedirs = .*\bui\b", pytest_ini)
    for name in ("test_ui_smoke.py", "test_ui_journeys.py"):
        text = (_ROOT / "tests" / "ui" / name).read_text(encoding="utf-8")
        assert "CLIPGEN_UI_CHECK" in text, name
        assert "pytest.mark.ui" in text, name
    for workflow in (_ROOT / ".github" / "workflows").glob("*.yml"):
        assert "tests/ui" not in workflow.read_text(encoding="utf-8"), workflow.name


def test_no_markers_beyond_ui() -> None:
    """test/SKILL.md: the tests/ui split is the only slow-path marker."""
    pytest_ini = (_ROOT / "tests" / "pytest.ini").read_text(encoding="utf-8")
    markers = re.findall(r"(?m)^    (\w+):", pytest_ini)
    assert markers == ["ui"], markers


def test_xdist_stays_out_of_the_lock() -> None:
    """test/SKILL.md: pytest-xdist is CI/local opt-in, never a dependency."""
    data = tomllib.loads((_ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    declared = list(data["project"].get("dependencies", []))
    for extra in data["project"].get("optional-dependencies", {}).values():
        declared.extend(extra)
    assert not [d for d in declared if "xdist" in d], declared


def test_context_dir_stays_gitignored() -> None:
    """ui-check/SKILL.md: the agent scratch subtree must never be committed."""
    gitignore = (_ROOT / ".gitignore").read_text(encoding="utf-8")
    assert ".context/" in gitignore.splitlines()


def test_license_notice_is_tracked_and_bundled() -> None:
    """The bundle ships GPL/LGPL/MPL software, so the notice must travel with it.

    Three ways it could silently go missing, all covered here: dropping out of
    the ``build/*`` gitignore allowlist, dropping out of the spec's ``datas``
    (which is what ``--licenses`` reads inside a frozen app), or the file simply
    not being there. None of these break a build or a test run on their own.
    """
    gitignore = (_ROOT / ".gitignore").read_text(encoding="utf-8")
    assert "!build/THIRD-PARTY-LICENSES" in gitignore.splitlines()

    spec_text = (_ROOT / "build" / "clipgen.spec").read_text(encoding="utf-8")
    assert 'datas += [("THIRD-PARTY-LICENSES", ".")]' in spec_text, (
        "the notice must be in the spec's datas or `--licenses` finds nothing "
        "in a frozen bundle"
    )

    notice = _ROOT / "build" / "THIRD-PARTY-LICENSES"
    assert notice.is_file()
    text = notice.read_text(encoding="utf-8")
    # The copyleft sections carry actual obligations; a truncated or
    # accidentally-regenerated notice would still look plausible without them.
    for heading in (
        "GPL-3.0-OR-LATER (bundled ffmpeg executable)",
        "MOZILLA PUBLIC LICENSE 2.0",
    ):
        assert heading in text, f"THIRD-PARTY-LICENSES lost its {heading!r} section"
    # Both cv2 builds leave FFmpeg out; either section back means one regressed.
    for gone in (
        "FFmpeg bundled inside opencv-python-headless",
        "FFmpeg DLL (in cv2)",
    ):
        assert gone not in text, f"THIRD-PARTY-LICENSES regrew {gone!r}"


def test_license_notice_sections_are_well_formed() -> None:
    """Every heading sits between exactly one rule above and one below.

    The file grew two malformed rules before anyone looked (a doubled rule, and
    a heading with no opening rule). Nothing reads the file programmatically
    today, but the layout is the only thing making a 1700-line notice navigable.
    """
    rule = "=" * 79
    lines = (
        (_ROOT / "build" / "THIRD-PARTY-LICENSES")
        .read_text(encoding="utf-8")
        .splitlines()
    )
    rules = [i for i, line in enumerate(lines) if line == rule]
    assert rules, "no section rules found"

    doubled = [i for a, i in itertools.pairwise(rules) if i == a + 1]
    assert not doubled, f"consecutive section rules at lines {[i + 1 for i in doubled]}"

    for i in rules:
        # A rule either opens a section (heading + closing rule follow) or
        # closes one (heading + opening rule precede). Anything else is a stray.
        opens = i + 2 < len(lines) and lines[i + 2] == rule
        closes = i >= 2 and lines[i - 2] == rule
        assert opens or closes, f"stray section rule at line {i + 1}"


def test_launcher_bootstraps_from_a_foreign_cwd() -> None:
    """``clipgen.py`` must find ``source/`` without help from the environment.

    Runs with ``PYTHONPATH`` cleared and from a directory that is not the repo,
    which is the shape of every real invocation. ``--help`` exits inside
    ``parse_arguments()``, before ``main`` chdirs or touches any media.
    """
    env = {k: v for k, v in os.environ.items() if k != "PYTHONPATH"}
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    result = subprocess.run(
        [sys.executable, str(_ROOT / "clipgen.py"), "--help"],
        cwd=Path(sys.prefix),
        env=env,
        check=False,
        capture_output=True,
        text=True,
    )
    assert result.returncode == 0, result.stderr or result.stdout
    assert "clipgen" in result.stdout
