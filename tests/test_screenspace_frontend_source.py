"""Static regression checks for Screenspace frontend sources.

Two surfaces whose failure modes are silent. The calibration slider annotation
(the hairline at the pin-derived cutoff plus the pass/fail tint on the value
readout): a renamed class or custom property, or a `background` shorthand
reintroduced on the shared slider rule, makes the mark stop rendering with no
error anywhere. And the workflow param store: params are DOM-only, so the rules
about which ids may be remembered live in the code that reads them.
"""

import re

from _frontend_source import assert_es5, read

CALIBRATION_JS = read("screenspace-calibration.js")
SCREENSPACE_CSS = read("screenspace.css")
SCREENSPACE_JS = read("screenspace.js")
PARAMS_JS = read("screenspace-params.js")
TASKS_JS = read("screenspace-tasks.js")
MODEL_VIEW_JS = read("screenspace-model-view.js")
OVERLAY_JS = read("screenspace-overlay.js")
INTERACTION_JS = read("screenspace-overlay-interaction.js")
SAMPLE_EDITOR_JS = read("screenspace-sample-editor.js")


def _shared_slider_rule() -> str:
    """The declaration block shared by all three Screenspace range variants."""
    start = SCREENSPACE_CSS.index(
        '.param-control input[type="range"],\n.scene-ref-thresh {'
    )
    return SCREENSPACE_CSS[start : SCREENSPACE_CSS.index("}", start)]


def test_shared_slider_rule_uses_background_color_not_shorthand():
    """`background:` would implicitly reset background-image to none, so the
    .cal-mark hairline would only survive on source-order luck."""
    rule = _shared_slider_rule()
    assert re.search(r"^\s*background-color:", rule, re.MULTILINE), (
        "shared slider rule must set background-color"
    )
    assert not re.search(r"^\s*background:", rule, re.MULTILINE), (
        "shared slider rule must not use the `background` shorthand — it resets "
        "background-image and silently kills the .cal-mark hairline"
    )
    assert "background-repeat: no-repeat;" in rule


def test_slider_thumb_size_variable_is_defined_where_the_thumbs_read_it():
    """The thumb pseudo-elements and .cal-mark both read --slider-thumb-size;
    it has to be declared on the originating element to inherit into them."""
    assert "--slider-thumb-size: 12px;" in _shared_slider_rule()
    for pseudo in ("::-webkit-slider-thumb", "::-moz-range-thumb"):
        block_start = SCREENSPACE_CSS.index(
            f'.param-control input[type="range"]{pseudo},'
        )
        block = SCREENSPACE_CSS[block_start : SCREENSPACE_CSS.index("}", block_start)]
        assert block.count("var(--slider-thumb-size") == 2, (
            f"{pseudo} should size both width and height from --slider-thumb-size"
        )


def test_calibration_slider_classes_have_css_rules():
    """CSS toggle completeness: every class the updater adds must be styled."""
    updater_start = CALIBRATION_JS.index("function updateCalibrationSliderMarks(")
    updater = CALIBRATION_JS[
        updater_start : CALIBRATION_JS.index("\n  }", updater_start)
    ]
    toggled = set(re.findall(r"classList\.(?:add|remove)\(([^)]*)\)", updater))
    classes = {c for group in toggled for c in re.findall(r'"([\w-]+)"', group)}
    assert classes == {"cal-mark", "cal-pass", "cal-fail"}, classes
    for name in classes:
        assert f".{name}" in SCREENSPACE_CSS, f".{name} is toggled but never styled"


def test_calibration_custom_properties_round_trip():
    """Custom-property names have no toggle-completeness guard of their own, and
    a rename typo degrades silently — pin the JS↔CSS pairing both ways."""
    written = set(
        re.findall(r'(?:setProperty|removeProperty)\("(--cal-[\w-]+)"', CALIBRATION_JS)
    )
    assert written == {"--cal-mark-frac"}, written
    for name in written:
        assert f"var({name})" in SCREENSPACE_CSS, f"{name} is set in JS but never read"
    read_in_css = set(re.findall(r"var\((--cal-mark-[\w-]+)", SCREENSPACE_CSS))
    # --cal-mark-x is derived inside the rule itself, not written from JS.
    assert read_in_css - {"--cal-mark-x"} == written, read_in_css


def test_calibration_satellite_is_es5():
    assert_es5(CALIBRATION_JS, "screenspace-calibration.js")


def test_multitool_step_ids_are_excluded_from_the_param_store():
    """Step ids are positional (paramSimThresh_mt1), so a remembered value would
    land on a different step after a delete-and-reindex. _paramControls is the
    one gate — snapshot, restore and the reset buttons all go through it."""
    start = PARAMS_JS.index("function _paramControls(")
    body = PARAMS_JS[start : PARAMS_JS.index("\n  }", start)]
    assert "_MT_STEP_ID.test(" in body, (
        "_paramControls must filter multitool step ids out of the param store"
    )
    assert re.search(r"var _MT_STEP_ID = /_mt\\d\+\$/;", PARAMS_JS)


def test_task_restore_does_not_inherit_remembered_param_values():
    """Editing a task must show that task's parameters, so a param it doesn't
    carry reads as absent rather than as whatever was last typed."""
    assert "renderWorkflowParams({ defaults: true });" in TASKS_JS


def test_param_restore_fires_change_as_well_as_input():
    """Listeners that only watch `change` (the numbers operator, which toggles
    the range/target rows) would otherwise leave the UI denying the restored
    value while the scan runs it."""
    start = PARAMS_JS.index("function _restoreParamValues(")
    body = PARAMS_JS[start : PARAMS_JS.index("\n  }", start)]
    for event in ("input", "change"):
        assert f'new Event("{event}", {{ bubbles: true }})' in body, (
            f"_restoreParamValues must dispatch a bubbling {event} event"
        )


def test_param_reset_button_classes_have_css_rules():
    for name in ("param-reset", "param-reset-icon"):
        assert f".{name}" in SCREENSPACE_CSS, f".{name} is built in JS but never styled"


def _tasks_fn(name: str) -> str:
    start = TASKS_JS.index(f"function {name}(")
    return TASKS_JS[start : TASKS_JS.index("\n  }", start)]


def test_task_stream_retires_the_poller_when_it_reconnects():
    """Both transports running at once is invisible — the UI just costs twice
    the requests. onError starts the poller; only onOpen can retire it."""
    body = _tasks_fn("startSSE")
    assert "onUnsupported: startPolling" in body, (
        "startSSE must fall back to polling where EventSource is absent"
    )
    open_handler = body[body.index("onOpen:") : body.index("onUnsupported:")]
    assert "stopPolling()" in open_handler, (
        "a reconnected stream must stop the fallback poller, or a drop-and-recover "
        "leaves SSE and the 3s poller running together"
    )


def test_frame_preload_runs_behind_the_selected_participant():
    """An unbounded preload races the one frame the user is waiting for: every
    request is a server-side extraction against a 3-slot capture pool."""
    boot = SCREENSPACE_JS[SCREENSPACE_JS.index('apiGet("api/participants")') :]
    boot = boot[: boot.index('apiGet("api/regions")')]
    assert boot.index("selectParticipant(pickId") < boot.index(
        "queueFrameZeroPreload("
    ), "the selected participant's own frame request must be issued first"
    assert re.search(r"var PRELOAD_CONCURRENCY = \d+;", SCREENSPACE_JS)


def test_frame_preload_drops_results_for_a_replaced_source_file():
    """A queued preload can now resolve seconds after selectParticipant saw a
    newer mtime and dropped the stale blob; storing it anyway would repaint the
    old frame with no error anywhere."""
    start = SCREENSPACE_JS.index("function _preloadFrameZero(")
    body = SCREENSPACE_JS[start : SCREENSPACE_JS.index("\n  }", start)]
    assert "_videoVersions[item.pid]" in body, (
        "_preloadFrameZero must compare the enqueue-time version before storing"
    )
    assert "_preloadStopped" in body, (
        "a preload that resolves after pagehide must revoke its own blob URL"
    )


def test_shape_model_view_sends_capture_mask():
    assert "ref_mask=" in MODEL_VIEW_JS
    assert "function _encodeMaskContours(" in MODEL_VIEW_JS


def test_shape_axis_labels_relabel_when_unlinked():
    """Unlinked axes relabel the base ladder Width and reveal the Height rows,
    which come from the catalog so their tooltips follow the param, not the label."""
    start = PARAMS_JS.index("function syncAxisRows()")
    body = PARAMS_JS[start : PARAMS_JS.index("\n    }", start)]
    assert '"Smallest width"' in body and '"Smallest size"' in body
    for name in ("scale_y_min", "scale_y_max", "scale_y_steps"):
        assert f'schemaRow(container, "shape", "{name}"' in PARAMS_JS


def test_shape_draw_mode_wiring():
    """Escape must exit draw mode before it starts clearing regions, and the
    draw button is opt-in — the shared capture row must not give it to Template."""
    esc = SCREENSPACE_JS.index("} else if (state.shapeDraw) {")
    assert esc < SCREENSPACE_JS.index(
        "} else if (state.pendingRegion || state.activeRegion) {"
    )
    assert 'renderRefCaptureRow(container, "shape", { draw: true })' in PARAMS_JS
    assert 'renderRefCaptureRow(container, "template");' in PARAMS_JS
    assert "SS.cancelShapeDraw = cancelShapeDraw;" in INTERACTION_JS
    assert "if (state.shapeDraw) cancelShapeDraw();" in INTERACTION_JS


def test_sample_editor_uses_blocking_modal_and_is_es5():
    assert "openBlockingModal(" in SAMPLE_EDITOR_JS
    assert "closeBlockingModal(" in SAMPLE_EDITOR_JS
    assert_es5(SAMPLE_EDITOR_JS, "screenspace-sample-editor.js")


def test_results_tab_count_element_exists():
    """Five writes target #resultCount; without the span they went nowhere."""
    assert 'qs("#resultCount")' in read("screenspace-results.js")
    assert 'id="resultCount"' in read("screenspace.html")


def test_model_view_previews_focused_multitool_step():
    """The server previews plain tools; multitool must send the focused step."""
    body = MODEL_VIEW_JS[MODEL_VIEW_JS.index("function _doRefreshModelView") :]
    assert "_focusStep()" in body
    assert 'sfx = "_mt" + stepIdx' in body
    assert "_collectPreviewParams(tool, sfx)" in body
    assert "(state.multitoolSteps || [])[0]" not in MODEL_VIEW_JS


def test_model_view_overlay_uses_preview_region():
    """The overlay must use the region that produced its preview image."""
    assert "state.overlayImageRegion = overlayRegion;" in MODEL_VIEW_JS
    start = OVERLAY_JS.index("// Model-view overlay")
    body = OVERLAY_JS[start : OVERLAY_JS.index("ctx.globalAlpha = 1.0;", start)]
    assert "state.overlayImageTool === SS._previewToolKey()" in body
    assert "var oRegion = state.overlayImageRegion;" in body


def test_region_edit_refreshes_model_view():
    """A moved or resized region must refetch the preview, not keep old hits."""
    start = INTERACTION_JS.index("function saveRegionUpdate(")
    body = INTERACTION_JS[
        start : INTERACTION_JS.index("function saveRegionShape(", start)
    ]
    assert "refreshModelView({ debounce: true });" in body
    start = MODEL_VIEW_JS.index("function overlayImageStale()")
    stale = MODEL_VIEW_JS[
        start : MODEL_VIEW_JS.index("function _overlayRegionKey()", start)
    ]
    assert "state.overlayImageRegionKey !== _overlayRegionKey()" in stale
    assert "state.overlayImageRegionKey = regionKey;" in MODEL_VIEW_JS


def test_multitool_branch_refreshes_model_view():
    """Multitool must reach the shared refresh tail; an early return left the preview stale."""
    start = PARAMS_JS.index("function _renderWorkflowParamsBuild()")
    body = PARAMS_JS[start : PARAMS_JS.index("function refTimeChip(", start)]
    assert "return;" not in body
    assert 'if (type === "multitool") {\n      SS.renderMultitoolParams' in body
    assert "refreshModelView();" in body
    assert "_updateOverlayUi();" in body


def test_multitool_step_edits_refresh_model_view():
    """Step rows skip addParamRow, so the step list needs its own input listener."""
    js = read("screenspace-multitool-params.js")
    assert 'stepsDiv.addEventListener("input", onStepEdit)' in js
    assert 'stepsDiv.addEventListener("change", onStepEdit)' in js
    assert "SS.setMultitoolFocus(" in js


def test_multitool_focus_classes_have_css_rules():
    for name in (
        ".multitool-step.is-selected",
        ".multitool-step-chevron",
        ".preview-section-focus",
        ".cal-track.is-focus",
    ):
        assert name in SCREENSPACE_CSS, f"{name} is set in JS but never styled"
    assert 'id="modelViewFocus"' in read("screenspace.html")


def test_tool_facts_come_from_the_catalog() -> None:
    """No hand-kept fast-scan or confidence tables; both derive from /api/tools."""
    hub = read("screenspace.js")
    results = read("screenspace-results.js")
    assert "FAST_SCAN_DESCRIPTIONS" not in hub
    assert "CONF_TASK_TYPES" not in results
    assert 'apiGet("api/tools")' in hub
    assert "state.tools[" in hub and "state.tools[" in results


def test_task_restore_loads_the_tasks_participant():
    """Assigning selectedParticipant alone left the frame, pins and notes on the
    old participant, so a notes edit saved to the wrong one."""
    body = _tasks_fn("restoreTaskToWorkflow")
    assert "selectParticipant(task.participant)" in body
    assert "state.runParticipants = [task.participant]" in body
    assert "state.selectedParticipant = task.participant" not in body


MULTITOOL_JS = read("screenspace-multitool-params.js")


def test_multitool_step_edits_are_written_to_state():
    """Step inputs are rebuilt on every params render (any tool switch); values
    kept only in the DOM reset to defaults and Run used them silently."""
    start = MULTITOOL_JS.index("function onStepEdit(")
    body = MULTITOOL_JS[start : MULTITOOL_JS.index("\n    }", start)]
    assert "saveStepValues(idx)" in body
    assert "delete state.multitoolSteps" not in MULTITOOL_JS
    pipette = read("screenspace-overlay-interaction.js")
    assert "SS.saveStepValues(mtIdx)" in pipette


def test_multitool_interval_reaches_the_first_step():
    """scan_multitool reads steps[0]["interval"]; the top-level key alone
    left every chain sampling at the default 1 s."""
    run = read("screenspace-run.js")
    assert "params.steps[0].interval = params.interval;" in run


def test_multitool_step_drop_requires_a_step_drag():
    """Region chips also send text/plain; reading it as a step index spliced
    undefined into the step list and every later render threw."""
    start = MULTITOOL_JS.index('stepsDiv.addEventListener("drop"')
    drop = MULTITOOL_JS[start : MULTITOOL_JS.index("\n    });", start)]
    assert 'getData("text/plain")' not in drop
    assert "var fromIdx = _stepDragIdx;" in drop
    assert "!state.multitoolSteps[fromIdx]" in drop


def test_multitool_ids_all_end_in_the_step_suffix():
    """Every positional id must match _MT_STEP_ID, or the generic restore writes
    the old slot's value into a step that moved (the offset window did)."""
    by_idx = re.findall(r'"(\w+)" \+ idx\b', MULTITOOL_JS)
    assert by_idx, "no idx-suffixed ids found"
    for name in by_idx:
        assert name.endswith("_mt"), f"{name} + idx escapes the _mt<N> store gate"


def test_multitool_numbers_step_offers_no_range_operator():
    """The step has no min/max inputs, and the engine fails an unbounded range,
    so offering it made the chain match nothing."""
    start = MULTITOOL_JS.index("function _mtRenderNumbers(")
    body = MULTITOOL_JS[start : MULTITOOL_JS.index("\n  }", start)]
    assert '["range"' not in body


def test_task_restore_sets_template_reference_before_rendering():
    """The Template row reads referenceTimestamp at render time, and a leftover
    upload beats the reference on Run."""
    body = _tasks_fn("restoreTaskToWorkflow")
    ref = body.index("state.referenceTimestamp = needsUpload")
    assert ref < body.index("renderWorkflowParams({ defaults: true });")
    tail = body[ref:]
    for key in ("uploadedTemplate", "uploadedTemplateImg", "templateOverlayPos"):
        assert f"state.{key} = null;" in tail


def test_task_restore_fills_catalog_rows():
    """Every catalog row restores by its param name, scaled into control units."""
    body = _tasks_fn("restoreTaskToWorkflow")
    assert "restoreCatalogRows(task.type, params);" in body
    assert 'id="workflowIntervalSlot" data-param="interval"' in read("screenspace.html")
    helper = _tasks_fn("restoreCatalogRows")
    assert "SS.panelRows()" in helper
    assert 'row.getAttribute("data-param")' in helper
    assert "SS.paramSpec(tool, name).ui.scale" in helper


def test_multi_part_playback_hands_off_on_ended():
    """Part durations are rounded, so the timeupdate window can never open
    (600.6 s reports 601); `ended` must advance to the next part too."""
    start = SCREENSPACE_JS.index('video.addEventListener("ended"')
    handler = SCREENSPACE_JS[start : SCREENSPACE_JS.index("\n    });", start)]
    assert "playNextPart(parts, i)" in handler
    assert handler.index("playNextPart(") < handler.index("pauseVideo()")


def test_paused_queue_at_load_seeds_state_and_streams():
    """A queue paused before the page loaded showed the Pause icon, and its
    paused tasks never opened the stream, even after Resume."""
    boot = SCREENSPACE_JS[SCREENSPACE_JS.index('apiGet("api/tasks")') :]
    boot = boot[: boot.index(".catch(")]
    assert "state.queuePaused = !!data.paused;" in boot
    assert "state.tasks.some(isTaskActive)" in boot
    pause = _tasks_fn("initPauseButton")
    assert "startSSE()" in pause


def test_numbers_range_never_becomes_a_multitool_step():
    """The step select has no range option, so a range step ran as ">"."""
    start = MULTITOOL_JS.index("function taskToMultitoolStep(")
    body = MULTITOOL_JS[start : MULTITOOL_JS.index("\n  }", start)]
    assert 'params.operator === "range") return null;' in body
    restore = _tasks_fn("restoreTaskToWorkflow")
    assert 's.operator === "range"' in restore


def test_slider_numerals_accept_typed_values():
    """Every slider readout opens the typed-value field, and every programmatic
    write goes through setRangeValue so an off-step value survives a rebuild."""
    utils_js = read("screenspace-utils.js")
    assert_es5(utils_js, "screenspace-utils.js")
    start = PARAMS_JS.index("function addParamRow(")
    add_row = PARAMS_JS[start : PARAMS_JS.index("\n  }", start)]
    # The step-restoring listener must run before the readout listener.
    assert add_row.index("rangeReadoutEdit(control, valSpan)") < add_row.index(
        'control.addEventListener("input"'
    )
    for name, src in (
        ("scene refs", PARAMS_JS),
        ("multitool scene refs", MULTITOOL_JS),
    ):
        assert "rangeReadoutEdit(threshSlider, threshVal)" in src, name
        assert "setRangeValue(threshSlider, ref.threshold)" in src, name
    assert "rangeReadoutEdit(brush, brushVal)" in SAMPLE_EDITOR_JS
    assert (
        'rangeReadoutEdit(wandToleranceInput, qs("#wandToleranceValue"))'
        in INTERACTION_JS
    )
    assert 'rangeReadoutEdit(shapeBrushInput, qs("#shapeBrushValue"))' in INTERACTION_JS
    restore = PARAMS_JS[PARAMS_JS.index("function _restoreParamValues(") :]
    assert "setRangeValue(el, saved)" in restore[: restore.index("\n  }")]
    assert "setRangeValue(inp, value)" in _tasks_fn("setInputValue")
    # Calibration snaps to the declared step, not a typed value's finer one.
    assert 'slider.getAttribute("data-step") || slider.step' in CALIBRATION_JS
    for cls in (".range-readout {", ".range-readout-input,"):
        assert cls in SCREENSPACE_CSS, f"{cls} is set in JS but never styled"


def test_values_nudge_on_scroll():
    """Every slider, readout and number field takes a wheel nudge; keys and wheel share one stepper."""
    utils_js = read("screenspace-utils.js")

    def fn(name):
        start = utils_js.index("function " + name + "(")
        return utils_js[start : utils_js.index("\n}\n", start)]

    assert "clipgenWheelNudge(slider, {" in fn("rangeReadoutEdit")
    assert "targets: [readout]" in fn("rangeReadoutEdit")
    assert "clipgenWheelNudge(inp);" in fn("numberInput")
    assert "clipgenWheelNudge(certaintySlider);" in read("screenspace-results.js")
    assert "clipgenWheelNudge(targetIn);" in MULTITOOL_JS
    assert "clipgenWheelNudge(slider, {" in read("video-controls.js")
    start = SCREENSPACE_JS.index("function ssAdjustControl(")
    assert "stepNumberInput(ctrl, dir);" in SCREENSPACE_JS[start : start + 400]
    for cls in (".range-readout.is-nudging", ".audio-popover-value.is-nudging"):
        assert cls in SCREENSPACE_CSS + read("tokens.css"), cls


READOUT_JS = read("screenspace-readout.js")


def test_readout_satellite_loads_after_the_model_view():
    """It destructures the model-view region helpers at load."""
    html = read("screenspace.html")
    assert html.index("screenspace-model-view.js") < html.index(
        "screenspace-readout.js"
    )
    for name in ("_focusStep", "_normalizedRegionString", "_regionMaskString"):
        assert f"SS.{name} = {name};" in MODEL_VIEW_JS
        assert f"{name} = SS.{name}" in READOUT_JS


def test_readout_classes_have_css_rules():
    for cls in set(re.findall(r'"(mv-[a-z-]+)', READOUT_JS)):
        cls = cls.rstrip("-")
        assert f".{cls}" in SCREENSPACE_CSS, cls


def test_readout_never_prompts_for_missing_parameters():
    """It refreshes unprompted, so its parameter probe must stay silent."""
    assert "{ silent: true, partial: true }" in READOUT_JS
    assert 'clipgenAiOff("ai")' in READOUT_JS


def test_live_marker_is_wired_between_readout_and_calibration():
    """A renamed hook or class would drop the marker with no error."""
    assert "SS.calUpdateLive = updateCalibrationLive;" in CALIBRATION_JS
    assert "if (SS.calUpdateLive) SS.calUpdateLive();" in READOUT_JS
    assert 'el("div", "cal-live")' in CALIBRATION_JS
    assert ".cal-live {" in SCREENSPACE_CSS


def test_pin_tooltips_and_readout_share_one_wording():
    assert "SS.readoutPairs = readoutPairs;" in READOUT_JS
    assert "readoutPairs(tool, sc, scoreScale)" in CALIBRATION_JS


def test_a_panel_click_turns_the_overlay_on_and_picks_its_layer():
    """The checkbox stays; a panel click sets the layer and checks it."""
    html = read("screenspace.html")
    assert 'id="modelViewOverlayToggle"' in html
    assert 'id="modelViewOverlayLayer"' not in html
    start = MODEL_VIEW_JS.index('panelsEl.addEventListener("click"')
    handler = MODEL_VIEW_JS[start : MODEL_VIEW_JS.index("});", start)]
    assert "setOverlayLayer(fig.dataset.layer)" in handler
    assert "toggle.click()" in handler


def test_layer_cycling_does_not_need_a_panel():
    """Some layers have no panel, so the hotkey walks the catalog itself."""
    start = MODEL_VIEW_JS.index("function cycleOverlayLayer()")
    body = MODEL_VIEW_JS[start : MODEL_VIEW_JS.index("\n  }", start)]
    assert "_activeOverlayLayers()" in body and "setOverlayLayer(next.id)" in body


def test_preview_panel_classes_have_css_rules():
    for cls in set(re.findall(r'"(mv-panel[a-z-]*)', MODEL_VIEW_JS)):
        assert f".{cls}" in SCREENSPACE_CSS, cls
    for cls in ("model-view-head", "model-view-verdict", "mv-panels"):
        assert f".{cls} " in SCREENSPACE_CSS or f".{cls}:" in SCREENSPACE_CSS, cls


def test_readout_boxes_layer_is_wired():
    """The box layer is plain DOM over the frame; a rename would hide it silently."""
    html = read("screenspace.html")
    frame = html[html.index('id="frameContainer"') : html.index('id="regionBar"')]
    # After the canvases, so the sibling rule can hide it during playback.
    assert frame.index('id="frameCanvas"') < frame.index('id="readoutBoxes"')
    assert 'qs("#readoutBoxes")' in READOUT_JS
    assert "#frameCanvas.video-active ~ .ro-boxes" in SCREENSPACE_CSS
    for cls in set(re.findall(r'"(ro-[a-z-]+)', READOUT_JS)):
        cls = cls.rstrip("-")
        assert f".{cls}" in SCREENSPACE_CSS, cls


def test_preview_checkboxes_do_not_swallow_hotkeys():
    """A focused checkbox is a typing target for hotkeys.js."""
    html = read("screenspace.html")
    for toggle_id in ("modelViewOverlayToggle", "readoutBoxesToggle"):
        assert f'id="{toggle_id}" type="checkbox" tabindex="-1"' in html
    assert "toggle.blur();" in READOUT_JS
    assert "toggle.blur();" in MODEL_VIEW_JS
