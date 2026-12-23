# clipgen-test — Run the test suite

## Command

```
uv run --extra dev pytest -c tests/pytest.ini
```

Run from the project root. The `--extra dev` flag is required: pytest is only in the optional `dev` extra and is not installed by `uv sync` alone.

To filter to specific tests, append the file or test name:
```
uv run --extra dev pytest -c tests/pytest.ini tests/test_utils_timestamps.py
uv run --extra dev pytest -c tests/pytest.ini -k "test_batch"
```

## Key fixtures (conftest.py)

- `make_clip(**overrides)` — builds a minimal clip record dict; pass keyword args to override any field
- `fake_sheet_meta()` — returns a mock sheet metadata object

## Choosing what kind of test to write

Pick one kind and write it in the right place; do not mix kinds in one file.

| Kind | Example | Default `/check`? |
|---|---|---|
| **Ratchet** | `test_frontend_satellite_wiring.py`, `test_packaging.py`, `test_shared_constants.py` | yes, must stay fast |
| **Domain** | `test_utils_timestamps.py` | yes |
| **API** | `test_studio_api.py` route + JSON under mocks | yes |
| **I/O** | real `process_clips` cut of a 2s `testsrc` in `test_pipeline_io.py` | yes, max four, `skipif` no ffmpeg (or no ffprobe where it checks durations) |
| **CLI end-to-end** | `clipgen.py` as a subprocess over the fixture workbook in `test_cli_e2e.py` | yes, max three, same skips |
| **JS behaviour** | a `name: (expression, expected)` row in `test_js_helpers.py`, run through node | yes, `skipif` no node |
| **Journey** | Studio generate → artifact appears | no, `tests/ui/` only |

Teaching copies: domain → `tests/test_utils_timestamps.py`; API → a *small* test in
`tests/test_studio_api.py` (not the whole file); journey → `tests/ui/test_ui_smoke.py`
+ `tests/ui/_ui_states.py`.

Selection rules:

- **Source scans are frozen.** No new `assert "<code>" in src` unless the bug is
  "this symbol vanished" — and then prefer a shrink-only allowlist (`KNOWN_DEAD` in
  `tests/test_js_dead_functions.py` is the pattern). A frontend test pins a **rule**
  or a **shipped bug**, never a spelling.
- The only additive-by-default rule is the existing one below: every new CLI mode,
  flag, or selector gets at least one smoke test.
- Bug was "page booted but the click did nothing" → add a journey in
  `tests/ui/test_ui_journeys.py`, and only if the journey list is still ≤ 6.
- Bug was "ffmpeg produced garbage / succeeded with partial output" → add an I/O
  test in `tests/test_pipeline_io.py`, not another mocked argv assert. Check
  `tests/test_clip_pipeline.py` first; the silent-wrong reel class is already
  locked under mocks there.
- Bug was in a pure JS helper (parsing, math, geometry, key handling) → add a row to
  the matching table in `tests/test_js_helpers.py`. One table is one node spawn, so a
  row is close to free. A helper inside a page IIFE is sliced out by literal anchors;
  `tests/test_js_units.py` stays the place for tests that need stubs or promises.
- Bug was "the CLI ran but wrote the wrong files" → extend a run in
  `tests/test_cli_e2e.py`. Its child process chdirs to the repo root, so pass absolute
  paths and a sandboxed `HOME`, as `_run_cli` does.
- A new or renamed API route needs no test edit for its call sites:
  `tests/test_route_contract.py` resolves every literal `apiGet` / `apiPost` / … path
  against the Flask URL map, per page that loads the script.
- Do not add pytest markers (`unit` / `integration`). The `tests/ui/` directory
  split is the slow-path marker. `tests/test_packaging.py` guards this, the
  ui-suite opt-in locks, and pytest-xdist staying out of `pyproject.toml`.

## CLI test pattern

CLI argument tests use a local `_args(**overrides)` helper that builds a full argparse namespace with defaults, then overrides specific keys. Look for this pattern in `tests/test_cli_args.py` and `tests/test_cli_modes.py` when adding new flag tests.

## Test coverage areas

CLI args, CLI modes, clip pipeline, file/artifact handling, Google/Excel adapters, manifest, selectors, spreadsheet generation, studio API, titlecards, transcripts, timestamp utilities, video commands, viewer data, viewer inlining, Screenspace, shared constants.

Every new CLI mode, flag, or selector needs at least one smoke test.

## Does a covered line have an assertion behind it?

Coverage says a line ran, not that a test would fail if it were wrong.
`tests/perf/mutation_sample.py` flips a few covered lines per module in a throwaway
copy of the repo, runs the suite on each, and lists the edits that passed:

```
uv run --extra dev --with pytest-cov --with pytest-xdist \
    python tests/perf/mutation_sample.py --modules pipeline,video --per-module 10
```

About 10 s per mutant plus one coverage run, so it is opt-in and never part of
`/check`. Read each survivor before writing a test: some edits change nothing
(`missing_ok=True`, a rounding digit), and those need no assertion. A mutant that
hangs the suite is stopped after three clean-run durations, workers included, and
counted as killed.

## Speed

The suite runs on every `/check` and every push, so a slow test is a permanent tax. If a test
you added shows up in `--durations=20`, work through
[test-perf](../test-perf/SKILL.md) — it covers the four patterns that have actually cost this
repo minutes of CI (waits whose release never fires, per-item regex over a whole corpus,
uncached scan helpers, real production poll intervals) and how to fix one without quietly
turning the test into a no-op.

`tests/pytest.ini` sets `faulthandler_timeout = 60`: a test still running after a
minute dumps every thread's stack to stderr, so a hang names its own blocked line. CI
jobs carry `timeout-minutes`, and a weekly scheduled run of `tests.yml` shuffles with a
fresh seed (echoed in the log) to surface order dependence; PR runs keep the fixed seed.

For a faster local inner loop (not a CI change — `pytest-xdist` stays out of `pyproject.toml`):

```
uv run --extra dev --with pytest-xdist pytest -c tests/pytest.ini -n auto
```
