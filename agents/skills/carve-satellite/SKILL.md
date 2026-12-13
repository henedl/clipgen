# clipgen-carve-satellite — Carve a JS hub into hub + satellite

Splitting a large page script (`screenspace.js`, `transcripts.js`, `studio.js`, `workflows.js`) into a hub plus feature satellites has shipped runtime `ReferenceError`s **at least 3×** (`e4f67b2` screenspace tasks/results, `8c7f347` transcripts, plus the historical `_calibrationGen` / multitool-drag-state bugs). Each file is its own IIFE scope, so a function or `var` in one file is **invisible** to a sibling unless it is routed through the `window.Clipgen*` namespace. `node --check` and the linter cannot see a bare cross-file reference. It is valid syntax that throws at runtime, often aborting page init. Follow this procedure; it encodes the audit the fix commits said was missing ("every satellite-defined function vs. bare hub references").

## Procedure

1. **Move the code, then route the state.** Rewrite *every* reference to a later-loading satellite's function through the namespace, including non-call references such as listener arguments (`addEventListener("click", SS.sampleColorFromRegion)`): the wiring guard only sees calls, and a bare reference passed as a callback binds `undefined` silently. For every mutable `var` the moved code shares with code left behind, do **not** leave a bare cross-file read. Route it through `state.` / `SS.state` (the namespace's shared state object) or a guarded accessor (`if (SS.fn) SS.fn()`). This is the bare-*variable* class the automated test cannot catch (`_segTooltipRaf` in `8c7f347`); audit it by hand.

2. **Add a delegator for every cross-file function call.** For each function the hub still calls but that now lives in a satellite, add a same-named guarded delegator in the hub and publish it from the satellite:
   - Hub: `function findTask() { return SS.findTask && SS.findTask.apply(null, arguments); }`
   - Satellite: `SS.findTask = findTask;`
   The reverse direction matters too: a satellite that calls a hub-owned helper must reach it via the namespace, not a bare name (`8c7f347` `_currentParticipantHasTranscript` was never published → the agents satellite threw).

3. **Respect the load-order contract.** A satellite that **destructures** another file's published fn at load time (`var findTask = SS.findTask;`) must load *after* that file. When the owner loads *later*, late-bind at the call site instead (`SS.findTask(...)`), never destructure. Update the `<script>` order in the page HTML to match. The existing orders and why they are what they are:
   - **Screenspace** — `screenspace-model-view.js` loads first after the hub because overlay / calibration / tasks / multitool-params destructure its `_overlayEligibleForActiveTool` / `_previewRegionRef` / `_updateMinAreaReadout`. `screenspace-readout.js` follows it (destructures the model-view region helpers; reaches the run satellite's parameter gatherers late-bound). `screenspace-params.js` loads next (tasks / calibration / multitool-params / overlay-interaction destructure `renderWorkflowParams` / `refTimeChip` / `updateParamResetButtons`), then `screenspace-regions.js` (overlay-interaction destructures `stashRegions`). `screenspace-run.js` loads last and destructures the tasks satellite's `renderTaskList` / `startSSE`. `screenspace-tasks.js` loads before the satellites that destructure its `findTask` / `restoreTaskToWorkflow` / `setInputValue` / `syncValueDisplays`. `screenspace-results.js` loads last, so tasks reaches its `renderResults` / `loadAndShowResults` — and the color satellite's `setTargetColor` — late-bound.
   - **Transcripts** — satellites load after the hub; pills reaches `TS.loadFriction` and search reaches `TS.seekVideo` late-bound because those owners load later; `transcripts-batch.js` loads last and destructures only hub exports.
   - **Studio** — `studio-sidebar.js` loads right after the hub and `studio-reel.js` last; neither is destructured by another satellite. The `ss*Thumb*` lazy-thumbnail cluster stays in the hub on purpose (shared with the hub's own queue cards); intake reaches `ssClearPending` and stash reaches `ssEnqueueThumbCustom` through `STUDIO`.

4. **Watch poll/render gates.** A control gated on poll-driven state must re-render when *any* gate input changes. Read both the immediately-rendered source and the poll-lagged source: `5683a96`'s friction Re-run gate read only `state.participants[].agents.summary` (lags the poll) and stayed stuck until reload; it also had to watch `state.summaryText` (set on render).

5. **Move the CSS with the JS.** The generic `.hidden` utility (and friends) is **per-page CSS**, not shared. JS moved onto another page needs every class it toggles present in that page's stylesheet — this shipped the Overview always-visible-banners bug. `tests/test_overview_frontend_source.py` guards it for that page only.

## Worked examples of state routing

These are the fields that had to stop being bare cross-file `var` reads during past carves; use them as the shape to look for:

- **Screenspace** — `resultsRequestVersion`, `suppressCalibrationRefresh`, `heatmapOverlayRequestVersion` moved onto `state` because the hub and two satellites all touch them.
- **Transcripts** — `state.participantReqVer`, `state.cachedSegmentRows`, `state.frictionTooltipShown` moved onto `state`; `TS.isSummaryPolling()` and `TS.hasTimelineHover()` became published accessors rather than exported variables.
- **Studio** — the stash carve moved the hub's drop-target callbacks (which wrote the satellite-private `_justStashedId`) into the satellite as late-bound `STUDIO.stashDropReel` / `.stashDropArtifacts` handlers, rather than leave a bare cross-file *write*. The boot block's two `initIntakePanel(SS_INTAKE/TR_INTAKE)` calls were folded into a satellite `initIntake()` so the configs never leave the satellite.

## Verify

1. **Syntax** — no longer a manual step: `tests/test_frontend_syntax.py` runs `node --check` over every `assets/web/*.js` as part of `/check`.
2. **Run the static wiring guard.** It fails on any bare cross-file call with no delegator/import:
   `uv run --extra dev pytest -c tests/pytest.ini tests/test_frontend_satellite_wiring.py`
3. Run `/check`.
4. **Run [/ui-check](../ui-check/SKILL.md).** This is the direct automated answer to this skill's whole failure mode: a bare cross-file reference throws a `ReferenceError` on page boot, which the guard in step 2 only approximates with regexes and `node --check` cannot see at all. Load the carved page, confirm it passes, and `Read` its screenshot. Ask the human only about interaction feel and drag behaviour.

## Reference

The per-page satellite inventory (which file owns what) lives in the `assets/web/` row of [agents/ARCHITECTURE.md](../../ARCHITECTURE.md). `tests/test_frontend_satellite_wiring.py` is the automated guard (the JS analogue of `tests/test_packaging.py`); `tests/test_studio_frontend_source.py` / `tests/test_overview_frontend_source.py` / `tests/test_workflows_frontend_source.py` glob `*.js` so source assertions stay valid wherever a function lands.
