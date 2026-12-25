---
name: clipgen-bump-pins
description: Update the pinned ffmpeg / llama.cpp / OCR-model / PyInstaller versions the desktop bundle ships
---

# Bumping pinned binaries

Every third-party binary in the desktop bundle is pinned by URL + SHA256 in
`build/fetch_binaries.py` (`PINS` per platform, `OCR_MODEL_PINS` for the PP-OCR
detection and recognition models, `SPEAKER_MODEL_PINS` for the speaker-embedding model). PyInstaller is pinned once, in the `build` extra of `pyproject.toml`.
Nothing updates these automatically — Dependabot cannot see `fetch_binaries.py` — so a
bump is a deliberate PR. The weekly `pin-health` workflow only tells you when a pinned
URL has vanished.

## When to bump

| Pin | Bump when | Not when |
|---|---|---|
| llama.cpp (`b…` release, both platforms) | a feature or fix needs a newer build, or ~quarterly alongside a release; re-run the router-mode gate validation | upstream cut a new build (it does, several times a day) |
| ffmpeg (macOS: Martin Riedl; Windows: Gyan Doshi, via his GitHub mirror) | an upstream point release (8.1.x → 8.2) or a feature gap | — never pin a moving alias (`release-essentials`, `latest`) |
| PP-OCR models (`OCR_MODEL_PINS`) | a newer PP-OCR generation reads your real crops better, checked as below | upstream published a new export |
| Speaker model (`SPEAKER_MODEL_PINS`) | only if `speakers.py`'s feature contract changes (any 16 kHz wespeaker/3d-speaker sherpa-onnx export fits) | on its own |
| PyInstaller | with the regular dependency refresh, as its own PR | — |
| Redact model (`redact.ASSETS`, an opt-in download, not bundled) | the vendor tags a release worth having | the parity script below disagrees |

One pin per `build(deps):` PR. No `build/VERSION` bump.

## Procedure (ffmpeg / llama.cpp)

1. Pick the new asset URL on the provider. Permanent URLs only: Gyan's GitHub mirror
   `github.com/GyanD/codexffmpeg/releases/download/<ver>/ffmpeg-<ver>-essentials_build.zip`
   (a version tag, never a dated git build; gyan.dev itself prunes old versions and has
   failed a tag build with a 503), Martin Riedl's per-build paths, llama.cpp GitHub
   release assets. llama.cpp needs both platforms' URLs.
2. `uv run build/fetch_binaries.py --repin <url> [<url> ...]` — finds the entry each URL
   replaces (same host, or same repo on GitHub; platform token in the filename), checks the archive against the
   provider's `<url>.sha256` when one is published, re-hashes every member the old entry
   pinned, and rewrites the entry in place. A member missing from the new archive aborts
   with the list — the provider's closure changed, edit by hand. When the llama.cpp dylibs
   change major version (`.0.dylib` → `.1.dylib`), rename the old entry's targets first.
   GitHub publishes no `.sha256` file; compare with the release API's per-asset `digest`.
3. Update the provenance block at the top of `fetch_binaries.py`. For an FFmpeg bump, also
   update the version and build IDs in `build/THIRD-PARTY-LICENSES` (its SUMMARY row and
   GPL section); `tests/test_licenses.py` and the release build check them. Other pins
   carry no version in the notice, but check whether a llama.cpp bump adds a compiled-in
   library (upstream's `licenses/` folder lists them; the archives leave some out).
4. `rm -rf build/vendor && uv run build/fetch_binaries.py` — the real fetch, against the
   rewritten hashes.
5. `uv run --extra dev pytest -c tests/pytest.ini tests/test_packaging.py` — member paths
   must belong to their archive, OCR pins must match `screenspace_ocr`, and the rendered
   entries must round-trip. For llama.cpp, also run
   `uv run tests/smoke_llama_server.py build/vendor/macos-arm64/bin`: it starts the router as
   clipgen does and checks that other websites are refused.
6. Open the PR, then `gh workflow run build-binaries.yml --ref <branch>`. CI greps the
   in-bundle ffmpeg for libx264 / libwebp / libvpx-vp9 / drawtext and runs
   `llama-server --version` and the same smoke on both platforms; Windows can only be verified this way, say so in the PR.
7. Download the artifact and launch it the way a user does (`open dist/clipgen.app`) —
   [build](../build/SKILL.md) explains why `--help` proves nothing.

## Procedure (OCR models)

`source/ocr_engine.py` runs the models itself: a port of RapidOCR 3.9.2's pipeline,
tuned for screen regions (smaller detection input, one line per recognition run), so its
readings differ from RapidOCR's. Compare pins with
[ocr-lab](../ocr-lab/SKILL.md): `demo --label old` before the change, `score` after, same `--folder`.
RapidOCR's `default_models.yaml` (in its GitHub repo, per release tag) lists each ONNX
export's modelscope URL and SHA256; copy the new ones into `OCR_MODEL_PINS` (`--repin`
works once the URL is known). A new model generation can change input size or
normalization, so before merging, run every Text task you have on real media with the
old and the new pins and compare the readings. RapidOCR's `config.yaml` for that tag
shows whether any pipeline default moved; mirror a moved one in `ocr_engine.py`, but keep
`DET_LIMIT_SIDE` and the one-line runs unless new measurements say otherwise.

To move a language to another recognition model, compare the two on synthetic text with
`tests/perf/ocr_languages.py`, now only in git history: restore it, `ocr_lines.tsv` and
the matching `ocr_parity.py` from commit `12904107`. The default model reads every
language but Korean. Known limits: it has no `¡`, `„` or `ẞ`, drops word gaps in
faint text and mixes up some small accents. A retired model file also needs an
`[InstallDelete]` line in `build/clipgen.iss`.

## Procedure (Redact model)

clipgen runs the model on its own numpy evaluator (`source/tflite_numpy.py`), so a new
model is only safe once it matches LiteRT, the vendor's runtime.

1. Point `MODEL_TAG` and each `ASSETS` entry (size + LFS sha256) at the new tag.
2. `uv run build/redact_parity.py --fetch <dir>` downloads the assets and checks their hashes.
3. `uv run --with ai-edge-litert==2.2.0 build/redact_parity.py --model-dir <dir> --write`
   compares the op graph, every window's tags and the final spans against LiteRT. It
   writes `tests/fixtures/redact_reference.json` only if all three agree.
4. Commit the fixture with the pin. Until then `test_reference_fixture_matches_pinned_assets`
   fails, and CI replays the fixture against the real model on every PR.

A new op makes `load_graph` raise. Add it to `tflite_numpy._OPS` with a unit test, then
re-run step 3.

## Procedure (PyInstaller / opencv / ruff / ty)

- PyInstaller: edit the `build` extra in `pyproject.toml`, `uv lock`. Nothing else names
  the version; the test fails if something starts to.
- opencv: the `>=` floor in `pyproject.toml` must equal the sdist URL, cache key, and
  extracted-dir name in `build-binaries.yml` — four places, one test. The wheel build also pins
  `scikit-build` through a constraints file: the sdist takes any version, and 1.0 removed the
  API its `setup.py` calls. Recheck that pin when the opencv version moves.
  - The app ships a slim build on both platforms: `BUILD_LIST` names the modules clipgen calls,
    and only PNG and JPEG are readable. `tests/test_cv2_surface.py` fails when `source/` calls a
    name outside `tests/fixtures/cv2_names.txt`. To add a module, extend `BUILD_LIST` and that
    test's `_ASKED`, raise both legs' `rev` in the wheel job's matrix and the
    `macos-wheel-cache` key, build the wheel locally
    with the workflow's flags, `uv pip install --force-reinstall --no-deps` it, then rewrite the
    fixture with `uv run --no-sync python tests/test_cv2_surface.py --write`. `uv sync
    --reinstall-package opencv-python-headless` puts the PyPI wheel back.
  - The Windows wheel builds on `windows-2022`, because the sdist's `setup.py` asks for the
    Visual Studio 2022 generator and `windows-latest` no longer has it. When that image retires,
    move to an opencv release that knows the newer one.
  - The Windows wheel keeps Intel IPP but drops its wrappers (`-DBUILD_IPP_IW=OFF`), which needs a
    one-line patch to `ipp_hal_imgproc.hpp`. Do not drop IPP itself: on two CI machines
    full-frame Template and Shape scans then took 1.6 to 1.8 times as long, and some matches changed.
  - The Windows build downloads a pinned NASM, since libjpeg-turbo silently builds without SIMD
    when it finds none. To move NASM, change its version and SHA256 in the build step.
  - `check_wheel()` in `tests/test_cv2_surface.py` fails when the IPP or JPEG setting is wrong.
  - The build patches two lines of `setup.py`: it blanks the FFmpeg DLL, which would otherwise
    fail the Windows build, and adds the license files of the compiled libraries as
    `cv2/licenses`. If upstream moves either line, the step stops with an error. Do not bundle
    the wheel's `LICENSE-3RD-PARTY.txt`: it describes the PyPI builds, FFmpeg included.
- onnxruntime: raise the floor in `pyproject.toml`, `uv lock --upgrade-package onnxruntime`. Then:
  - Run `uv run python scripts/ocr_lab.py memory` with the old and the new version on an M4 or
    newer Mac. Only those chips showed growth: 1.24.4 added about 60 MB per read, 1.32.0 none.
  - Compare `speakers.embed` against a session with `ORT_DISABLE_ALL`. The two must match: 1.24.4's
    graph optimizer changed the speaker model's output, and nothing reported it.
  - `config.py` sets `ORT_DISABLE_TELEMETRY`, since the official wheels send usage data to
    Microsoft by default. Check that the new version still reads that variable.
- ruff / ty: edit the `lint` dependency group in `pyproject.toml`, `uv lock`. Local `uv run`
  and CI both read that pin. For ruff, move the `required-version` floor to match.

## Health check

`uv run build/fetch_binaries.py --check-urls` probes every pinned URL. The `pin-health`
workflow runs it Mondays and on dispatch, plus `uv lock --check`.
