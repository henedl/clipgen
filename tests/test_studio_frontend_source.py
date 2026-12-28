"""Static regression checks for Studio frontend sources."""

import json

import pytest

from _frontend_source import NODE, concat_js, node_eval, read, slice_between
from _frontend_source import WEB as _WEB

STUDIO_CSS = _WEB / "studio.css"
STUDIO_HTML = _WEB / "studio.html"


def _studio_js() -> str:
    # Studio is a hub (studio.js) + feature satellites (studio-*.js): read the
    # whole group so assertions stay valid wherever a function lives.
    return concat_js("studio")


def test_studio_selection_requires_valid_timestamp_cells():
    src = _studio_js()
    assert "function isSelectableTimestampCell(td)" in src
    assert 'td.classList.contains("valid-ts")' in src
    assert "if (!isSelectableTimestampCell(td)) continue;" in src
    assert "if (!isSelectableTimestampCell(td)) return;" in src


def test_studio_parse_clip_timestamps_no_zero_fallback():
    src = (_WEB / "utils.js").read_text()
    start = src.index("function parseClipTimestamps")
    end = src.index("\n  }\n", start)
    body = src[start:end]
    assert "segments.push({ startSeconds: 0" not in body
    assert "return parseClipSegmentsForCell" in body


def test_studio_symmetric_generation_job_state():
    """Artifact and reel jobs use independent locks, not one global generating flag."""
    src = _studio_js()
    assert "artifactGenerating: false" in src
    assert "reelGenerating: false" in src
    assert "overlayJobRunning: false" in src
    assert "function isArtifactQueueLocked()" in src
    assert "function isReelQueueLocked()" in src
    assert "function isAnyStudioJobRunning()" in src
    assert "function setArtifactGenerating(active)" in src
    assert "function setReelGenerating(active)" in src
    assert "function updateArtifactActions()" in src
    assert "function updateReelActions()" in src
    assert "setGeneratingLock" not in src
    assert "state.generating" not in src


def test_studio_css_does_not_freeze_drop_targets_during_generation():
    """Wheel scroll on reel/artifact strips must not be blocked by pointer-events: none."""
    css = STUDIO_CSS.read_text(encoding="utf-8")
    assert ".studio-generating .drop-target" not in css
    assert "studio-generating" not in css


def test_artifacts_toolbar_makes_room_for_the_progress_readout():
    """The mid-run readout must not push Generate/Stash/Clear off the toolbar.

    `.bs-toolbar` is a fixed-height flex row with no wrap, and the row only just
    fits at rest — measured 868px of content in an 799px column once the
    "N / M artifacts · elapsed" readout and its spinner appear.
    """
    css = STUDIO_CSS.read_text(encoding="utf-8")
    assert "@container artifacts-toolbar (max-width: 57.5rem)" in css
    assert (
        "#artifactsToolbar:has(#generateProgress:not(.hidden)) #artifactFormat" in css
    )
    assert (
        "#artifactsToolbar:has(#generateProgress:not(.hidden)) #titlecardGroup" in css
    )
    # The rule keys off .hidden, which is what _paintGenerateProgress toggles.
    assert 'el.classList.add("hidden")' in _studio_js()


def test_studio_generate_uses_abort_controllers_for_both_branches():
    """Generate sheet + intake fetches must be cancellable via AbortController
    so the network connections are torn down promptly on cancel."""
    src = _studio_js()
    assert "new AbortController()" in src
    assert "sheetAbort = new AbortController()" in src
    assert "intakeAbort = new AbortController()" in src
    assert "signal: sheetAbort.signal" in src
    assert "signal: intakeAbort.signal" in src


# ---- Task 3: studio streaming, selectors, finishBranch ----


def test_studio_uses_shared_ndjson_reader():
    """Studio streams through the shared utils.js helpers, never a local copy.

    The helpers' behavior runs under node in test_js_units.py."""
    src = _studio_js()
    # The duplicated raw .getReader() blocks should be gone (only the utils.js
    # helper calls it).
    assert "response.body.getReader()" not in src
    # All three streaming endpoints go through the fetch+drain helper.
    assert 'apiPostNDJSON("api/generate", genBody' in src
    assert '"api/generate-intake"' in src
    assert "onLine: handleIntakeLine" in src
    assert "apiPostNDJSON(endpoint, reelBody, { onLine: handleLine })" in src


def test_sheet_branch_catch_marks_failures():
    """A fetch failure on the sheet branch must mark captured sheet cards as
    failed (not leave them visually queued) and tally totalFail."""
    src = _studio_js()
    assert "failBranch(sheetCardEls, err)" in src
    assert "failBranch(intakeCardEls, err)" in src
    start = src.index("function failBranch(cardEls, err)")
    body = src[start : src.index("finishBranch();", start)]
    assert "setCardResult(cardEls[j], false, reason)" in body
    assert "totalFail += cardEls.length;" in body


def test_generate_abort_treated_as_cancel_not_failure():
    """Aborting the generate fetch (Cancel button) must set cancelled and must
    not mark every card failed or increment totalFail in the catch path."""
    src = _studio_js()
    assert "state.generateCancelledByUser = true" in src
    assert "function isGenerateFetchAborted(err)" in src
    assert 'err.name === "AbortError"' in src
    start = src.index("function onGenerate()")
    end = src.index("function onCancelReel()", start)
    body = src[start:end]
    assert "if (isGenerateFetchAborted(err))" in body
    assert "cancelled = true" in body
    # Abort path clears queued cards; real failures still use setCardResult(..., false).
    abort_blocks = body.split("if (isGenerateFetchAborted(err))")
    assert len(abort_blocks) >= 2
    for block in abort_blocks[1:]:
        abort_section = block.split("} else {")[0]
        assert "clearQueuedCards(" in abort_section
        assert "setCardResult" not in abort_section
        assert "totalFail +=" not in abort_section


def test_finish_branch_handles_zero_zero_case():
    """Stream that ends with no successes and no failures (not cancelled)
    should surface an error, not silently report '0 artifacts'."""
    src = _studio_js()
    assert "No artifacts were generated" in src


def test_generate_progress_counts_artifacts_not_cells():
    """The readout beside the Artifacts badge must count the same things it does.

    The badge is queue-card count (one card per timestamp segment) while the
    POST body is deduped cell refs, so a per-line ``++`` made the panel show two
    totals for one Generate — "(58)" next to "51 / 52 cells".
    """
    src = _studio_js()
    # Total is cards, not the deduped ref list, and the intake branch shares the
    # unit so a mixed or intake-only run keeps one honest denominator.
    assert "var sheetArtifactTotal = sheetItems.length;" in src
    assert "updateGenerateProgress(0, sheetArtifactTotal + intakeTotal);" in src
    assert "sheetCellTotal" not in src
    assert "sheetCellsDone" not in src
    # A line covering a multi-segment cell advances by that cell's card count.
    assert "sheetArtifactsDone += cardsPerCell[cellKey] || 1;" in src
    # Guard against the double-advance when a ref draws both a result line and
    # a trailing "No clip found".
    assert "if (!cellCounted[cellKey]) {" in src
    # Every cell-ref map folds case, so a ref spelled unlike its sheet header
    # can't split one cell across two keys (the server folds the same way).
    assert "function generateCellKey(ref)" in src
    assert "var cellKey = generateCellKey(data.cell);" in src
    assert "generateCardIndex[cellKey]" in src
    # Readout noun matches the panel, and works for screenshots/GIFs too.
    assert '_genLastTotal + " cells"' not in src
    assert 'clipgenPluralUnit(_genLastTotal, "artifact", "artifacts")' in src


def test_queue_count_badges_explain_the_cell_relationship():
    """Both badge tooltips are rebuilt per render, from the live queue."""
    src = _studio_js()
    assert "function queueCountTooltip(q, noun, nounPlural)" in src
    assert "queueCountTooltip(q, cfg.countNoun, cfg.countNounPlural)" in src
    assert 'countNoun: "artifact"' in src
    assert 'countNoun: "clip"' in src
    # The stale static wording called artifact cards "Cells".
    assert "Cells queued for generation" not in STUDIO_HTML.read_text(encoding="utf-8")


def test_clear_card_status_selects_card_gen_badge():
    """clearCardStatus must select .card-gen-badge (the class actually set
    by createResultBadge), not the stale .card-result-badge name."""
    src = _studio_js()
    assert ".card-result-badge" not in src
    start = src.index("function clearCardStatus")
    end = src.index("\n  }", start)
    body = src[start:end]
    assert ".card-gen-badge" in body


def test_cancel_cleanup_uses_queue_card_queued_selector():
    """Cancel cleanup must query .queue-card-queued (the actual class set
    by setCardQueued), not the broken compound .queue-card.queued."""
    src = _studio_js()
    assert ".queue-card.queued" not in src
    assert 'querySelectorAll(".queue-card-queued")' in src


def test_load_manifest_state_hydrates_reels_without_artifacts():
    """Reel-only manifests must still populate generatedReels and renderLog."""
    src = _studio_js()
    start = src.index("function loadManifestState(seedQueue)")
    end = src.index("function applyJobStatus(", start)
    body = src[start:end]
    assert "var reels = data.reels || [];" in body
    assert "artifacts.length === 0 && reels.length === 0" in body
    assert "appendUnique(state.generatedReels, reels)" in body
    assert "renderLog();" in body
    assert "if (artifacts.length === 0) return;" not in body


def test_manifest_seeding_skips_dismissed_artifacts():
    """A cell the user removed from the queue must not be re-queued on load."""
    src = _studio_js()
    start = src.index("function loadManifestState(seedQueue)")
    body = src[start : src.index("function applyJobStatus(", start)]
    assert body.index("if (a.dismissed) continue;") < body.index("seen[key] = true;")
    render = src[src.index("function renderQueueImpl(cfg)") :]
    assert "if (cfg === ARTIFACT_QUEUE) syncDismissed();" in render


def test_job_status_poll_includes_intake():
    """Re-attach polling must keep running while intake generation is active, and
    sheet + intake (one Generate action) share a single combined progress state
    rather than two branches that clobber each other's button/elapsed/idle."""
    src = _studio_js()
    assert "var intake = status.intake || {};" in src
    assert "data.intake && data.intake.in_progress" in src
    assert "var genActive = !!gen.in_progress || !!intake.in_progress;" in src


def test_reel_409_treated_as_json_error():
    """409 from /api/reel-direct (reel busy) is a JSON error, not NDJSON —
    the previous status !== 409 exemption was a bug."""
    src = _studio_js()
    assert "response.status !== 409" not in src


def test_add_to_queue_handles_intake_sources():
    """Intake items in the artifact queue must reach the reel via addToQueue(),
    not expandCellToSegments() which requires spreadsheet row/timestamp shape."""
    src = _studio_js()
    start = src.index("function addToQueue(")
    end = src.index("\n  }\n", start)
    body = src[start:end]
    intake_idx = body.index("if (isIntakeSource(info.source))")
    expand_idx = body.index("expandCellToSegments")
    assert intake_idx >= 0
    assert intake_idx < expand_idx
    assert "if (info.row) updateSingleCellClass" in body


def test_intake_drop_targets_route_through_add_to_queue():
    """Intake drag/drop must use addToQueue(), not duplicate push+render blocks."""
    src = _studio_js()
    start = src.index("function queueDropHandler(cfg)")
    end = src.index("\n  function setupDropTarget(", start)
    body = src[start:end]
    assert ".push(info)" not in body
    assert body.count("if (isIntakeSource(info.source))") == 1
    assert body.count("addToQueue(q, info, cfg.render)") == 2
    assert (
        "setupDropTarget(qs(ARTIFACT_QUEUE.listSel), queueDropHandler(ARTIFACT_QUEUE))"
        in body
    )
    assert (
        "setupDropTarget(qs(REEL_QUEUE.listSel), queueDropHandler(REEL_QUEUE))" in body
    )


def test_card_drag_image_loads_thumbnail_eagerly():
    """The offscreen drag-image clone must not keep loading=lazy, or its thumb stays blank."""
    src = _studio_js()
    start = src.index("function setCardDragImage(")
    end = src.index("\n  }\n", start)
    body = src[start:end]
    assert 'removeAttribute("loading")' in body
    assert body.index('removeAttribute("loading")') < body.index(
        "document.body.appendChild(clone)"
    )


def test_queue_drops_copy_on_option():
    """Option at release copies a card between queues instead of moving it."""
    src = _studio_js()
    assert "onDrop(info, hasCopyModifier(ev))" in src
    start = src.index("function queueDropHandler(cfg)")
    end = src.index("\n  function setupDropTarget(", start)
    body = src[start:end]
    assert "takeDragOrigin(info, cfg.other.dragSource, copy)" in body
    assert "if (info.source === cfg.other.dragSource && !copy)" in body
    assert 'dragSource: "artifact"' in src and 'dragSource: "reel"' in src
    assert "ARTIFACT_QUEUE.other = REEL_QUEUE;" in src
    assert "REEL_QUEUE.other = ARTIFACT_QUEUE;" in src


def test_studio_card_scrubber_wiring():
    """Opt-in card scrubber: state flag, attach hook, settings re-read, assets."""
    src = _studio_js()
    assert "cardScrubberEnabled: false" in src
    assert "function attachQueueScrubbers(listEl)" in src
    assert "window.clipgenCardScrubber.attach(thumb" in src
    assert "window.clipgenCardScrubber.detachStale()" in src
    assert "CLIPGEN_CONFIG.cardScrubberSpriteCols" in src
    assert '_findSetting("STUDIO_CARD_SCRUBBER")' in src

    html = STUDIO_HTML.read_text(encoding="utf-8")
    assert '<link rel="stylesheet" href="card-scrubber.css">' in html
    assert '<script src="card-scrubber.js" defer></script>' in html


def test_studio_card_scrubber_gates_on_thumbnail_and_prefetches():
    """Scrubber only wires cards with a real thumbnail frame (invalid-timestamp
    cards 404), and warms sprite sheets in a throttled background queue."""
    src = _studio_js()
    # Gate: activate only when the thumbnail <img> actually loaded a frame.
    assert "function wireCardScrubber(thumb, cols, rows, frameCount)" in src
    assert "img.complete && img.naturalWidth > 0" in src
    assert "if (img.naturalWidth > 0) activate();" in src
    # Eager, throttled prefetch of sprite sheets.
    assert "function enqueueSpritePrefetch(thumb)" in src
    assert "function processSpritePrefetch()" in src
    assert "function loadCardSprite(thumb, done)" in src
    assert "SPRITE_PREFETCH_CONCURRENCY" in src


def test_intake_queued_state_covers_every_panel():
    """refreshIntakeCardStates visited only the Screenspace and Transcript
    panels, so a queued MindNode or Composer card showed no "already queued"
    highlight and clicking it again silently toggled it back out. The rule
    (.intake-queue-card.in-queue) and the class were both already there — only
    the sweep was missing. Driving it off each panel's own config is what keeps
    the next panel from being forgotten the same way."""
    src = _studio_js()
    start = src.index("function intakeCardPanels(")
    body = src[start : src.index("\n  function ", start + 1)]
    for cfg in ("CO_INTAKE", "MN_INTAKE"):
        assert cfg in body, f"{cfg} is missing from the queued-state sweep"
    sweep_start = src.index("function refreshIntakeCardStates(")
    sweep = src[sweep_start : src.index("\n  function ", sweep_start + 1)]
    assert "intakeCardPanels()" in sweep, (
        "the sweep must iterate the panel list, not hardcode two selectors"
    )
    # Scoped per panel: every card also carries the shared .intake-queue-card,
    # so an unscoped query would index one panel's cards against another's list.
    assert "panel.cardsSel" in sweep and "panel.cardSel" in sweep


def test_intake_add_all_batches_queue_render() -> None:
    """Add-all used to call addToArtifacts per cluster, and each call rendered
    the whole queue. 400 intake cards was a ~1s longtask and ~30k listeners."""
    src = _studio_js()
    assert "function intakeAddItems(queue, items, renderFn)" in src
    start = src.index("function initIntakePanel(")
    body = src[start : src.index("\n  function ", start + 1)]
    assert "intakeAddItems(state.artifactQueue, items, renderArtifactQueue)" in body
    assert "intakeAddItems(state.reelQueue, items, renderReelQueue)" in body
    assert "cfg.filtered().forEach" not in body


def test_queue_cards_do_not_bind_per_card_listeners() -> None:
    """Artifact/reel cards used to attach dragstart, remove-click, and hover
    on every card. Delegation lives on bindQueueList; render just stamps idx."""
    src = _studio_js()
    start = src.index("function buildQueueCard(")
    end = src.index("function renderQueue(", start)
    body = src[start:end]
    # The rare Composer-trim badge binds its own listener inside buildTrimBadge.
    assert "addEventListener" not in body
    assert "buildTrimBadge(" in body
    assert "data-queue-idx" in body
    assert "function bindQueueList(cfg)" in src
    impl = src[
        src.index("function renderQueueImpl(") : src.index(
            "function renderArtifactQueue("
        )
    ]
    assert "document.createDocumentFragment" in impl
    bind_start = src.index("function bindQueueList(")
    bind = src[bind_start : src.index("\n  function ", bind_start + 1)]
    assert "queue-card-remove" in bind
    assert "dragstart" in bind


_BOOT_STUBS = """
var noop = function () {}, boot;
var saved = JSON.stringify({project: "a", artifactQueue: [{row: 6}], reelQueue: [{row: 7}, {row: 8}]});
var page = {
  JSON: JSON, QUEUE_STORAGE_KEY: "q", QUEUE_PROJECT: PROJECT, state: {artifactQueue: [], reelQueue: []},
  sessionStorage: {getItem: function () { return saved; }, setItem: function (k, v) { saved = v; }},
  document: {addEventListener: function (type, fn) { if (type === "DOMContentLoaded") boot = fn; }},
  window: {ClipgenStartOverlay: {launchLoad: {then: function (fn) { fn(); }}}},
  createPoller: function (poll) { return {start: poll}; },
};
// Every other name the page uses does nothing, so the sheet never answers.
var scope = new Proxy(page, {
  has: function () { return true; },
  get: function (t, k) { return k === Symbol.unscopables ? undefined : k in t ? t[k] : noop; },
});
"""


@pytest.mark.skipif(NODE is None, reason="node not installed")
@pytest.mark.parametrize(("project", "kept"), [("a", [1, 2]), ("b", [0, 0])])
def test_reload_keeps_saved_queues(project: str, kept: list[int]) -> None:
    """An early redraw must not empty them; another project must not get them."""
    hub = read("studio.js")
    page = "\n".join(
        [
            slice_between(hub, "  function saveQueues()", "  // Artifact-queue cells"),
            slice_between(
                hub, "  function restoreQueues()", "  function populateSheet"
            ),
            "function pollComposerIntake() { saveQueues(); }",
            slice_between(
                hub,
                '  document.addEventListener("DOMContentLoaded"',
                "  // Hub → studio-",
            ),
        ]
    )
    out = node_eval(
        f"with (scope) {{ {page} }}",
        "boot(); console.log(saved);",
        f"var PROJECT = {json.dumps(project)};" + _BOOT_STUBS,
    )
    queues = json.loads(out[0])
    assert [len(queues["artifactQueue"]), len(queues["reelQueue"])] == kept
