"""Source-level wiring assertions for the settings modal's model rows.

The modal opens from every page, so every request it makes is absolute
(``API_ROOT`` is ``/api``) and must hit a rule registered on the
combined app itself, not on a blueprint. A page-relative path would resolve
under whichever prefix happened to serve the page; a leading slash on a
blueprint-only rule 404s from everywhere. Both mistakes are invisible to the
Python tests, which drive the routes directly.
"""

from __future__ import annotations

import re

import config
import utils
from _frontend_source import WEB, assert_es5, read, strip_comments

_JS = strip_comments(read("settings-modal.js"))


def _fn(start: str, end: str) -> str:
    """Source between two function declarations."""
    return _JS[_JS.index(f"function {start}(") : _JS.index(f"function {end}(")]


def test_model_rows_carry_reveal_and_delete():
    row = _fn("_buildModelRow", "_assignModel")
    # Both are chromeless icon buttons; hover or focus reveals them.
    assert row.count('"settings-llm-model-reveal"') == 2
    assert 'setAttribute("aria-label", "Remove")' in row
    # Reveal comes first: delete is destructive, so it sits furthest out.
    assert row.index("model-icon--reveal") < row.index("model-icon--delete")
    # An Ollama model gets a label instead of a Delete that cannot work.
    assert 'entry.source === "ollama"' in row
    assert row.index('entry.source === "ollama"') < row.index("delBtn")


def test_model_icons_are_css_masks_with_an_accessible_name():
    """Icons come from the shared icon sets, never inline SVG path data."""
    row = _fn("_buildModelRow", "_assignModel")
    assert "<svg" not in row and "<path" not in row
    assert 'showBtn.title = "Show in file browser"' in row
    css = read("settings-modal.css")
    assert 'url("icons/magnifying-glass.svg")' in css
    assert 'url("icons/trash.svg")' in css
    assert 'url("icons/octicon/grabber-16.svg")' in css


def test_model_routes_go_through_the_api_root():
    """No hardcoded prefix and no page-relative path for either model action."""
    assert 'API_ROOT + "/models/llm/reveal"' in _JS
    assert 'API_ROOT + "/models/llm/"' in _JS
    assert 'apiPost("api/models' not in _JS
    assert '"/transcripts/api/models' not in _JS


def test_model_actions_report_their_errors():
    """``apiDelete``/``apiPost`` reject on a non-2xx, so the catch owns the message."""
    row = _fn("_buildModelRow", "_assignModel")
    assert row.count("_setStatus(") == 2
    assert "res.ok" not in row
    # Both act on the file stem; a setting value may be a slash-bearing HF ref.
    assert "{ model: entry.stem }" in row
    assert "encodeURIComponent(entry.stem)" in row


def test_settings_modal_is_es5():
    assert_es5(_JS, "settings-modal.js")


def test_unusable_models_are_marked_with_their_reason():
    """A model the router refused must say so before it wastes another run.

    Marked, never hidden or disabled: a llama.cpp upgrade can fix one, and the
    row still has to be deletable and assignable.
    """
    row = _fn("_buildModelRow", "_assignModel")
    assert "entry.unusable" in row
    assert '"settings-llm-model-reason"' in row
    assert "settings-model-row--unusable" in row
    assert "disabled" not in row.split("delBtn")[0], "the row stays actionable"

    css = read("settings-modal.css")
    assert ".settings-llm-model-reason {" in css
    assert ".settings-model-row--unusable" in css


def test_available_rows_download_in_place():
    """A catalog entry downloads from its row; the Redact row shares the action."""
    row = _fn("_buildModelRow", "_assignModel")
    assert "if (!entry.installed)" in row
    # The size span, not the whole meta line: progress text must spare the fit note.
    assert "_downloadAction(name, meta.firstChild, action, entry.size_mb" in row
    meta = _fn("_modelMeta", "_buildModelsBlock")
    assert meta.index('el("span", "", entry.size_mb') < meta.index("_fitNote(")
    assert 'API_ROOT + "/models/llm/download"' in row
    assert "iconOnly: true" in row

    action = _fn("_downloadedState", "_buildRedactModelBlock")
    assert '"Downloaded"' in action
    assert '"Download"' in action
    assert '"btn btn-small btn-icon"' in action
    assert "model-icon--download" in action
    assert "model-icon--done" in action
    assert '"settings-llm-model-bar-fill"' in action
    assert "_watchDownload(spec, onProgress)" in action

    css = read("settings-modal.css")
    assert 'url("icons/arrow-down-tray.svg")' in css
    assert 'url("icons/check.svg")' in css
    assert ".settings-llm-model-bar-fill {" in css


def test_model_rows_name_and_link_the_model():
    """Friendly name when the catalog has one, source page one click away."""
    row = _fn("_buildModelRow", "_assignModel")
    assert "entry.label || entry.stem" in row
    assert '"settings-llm-model-title"' in row
    assert "settings-llm-model-title--mono" in row
    block = _fn("_modelLinkButton", "_downloadedState")
    # No catalog entry, no link: a stem cannot be reversed into a repo.
    assert "if (!model.model_url) return null;" in block
    # The desktop shell only hands target=_blank anchors to the system browser.
    assert 'link.target = "_blank"' in block
    assert 'link.rel = "noopener noreferrer"' in block
    assert "model-icon--link" in block

    css = read("settings-modal.css")
    assert ".settings-llm-model-title--mono {" in css
    assert 'url("icons/arrow-up-right.svg")' in css


def test_download_routes_go_through_the_api_root():
    assert 'API_ROOT + "/models/llm/download"' in _JS
    assert 'API_ROOT + "/models/llm/download-status?model="' in _JS


def test_download_completion_refreshes_both_blocks():
    """Cache cleared first, so the Models and Redact blocks share one fetch."""
    watch = _fn("_watchDownload", "_modelLinkButton")
    assert "_refreshLlmViews()" in watch
    views = _fn("_refreshLlmViews", "_watchDownload")
    assert views.index("_invalidateModels()") < views.index("_llmBlockRefresh()")
    assert "_redactBlockRefresh()" in views


def test_model_entries_merge_downloads_and_catalog():
    """One list feeds both columns; settings hold HF refs, files hold stems."""
    entries = _fn("_modelEntries", "_findModelEntry")
    # An installed catalog model is offered under its HF ref, not its stem.
    assert "byStem[m.name] ? byStem[m.name].name : m.name" in entries
    # A catalog model already listed as downloaded is not offered twice.
    assert "if (seen[s.stem]) continue;" in entries
    find = _fn("_findModelEntry", "_modelMeta")
    assert "e.value === value || e.stem === value" in find


def test_recommendation_line_reads_server_fit():
    """The Models tab renders the server's verdicts, never its own thresholds."""
    block = _fn("_paintModelReco", "_paintModelSlots")
    assert "llm.recommended" in block
    assert "llm.hardware" in block
    assert '"Use recommended"' in block
    # Caveats stack; a GPU note never replaces a "nothing fits" warning.
    assert "hw.note ||" not in block
    assert "No catalog model fits this machine." in block
    assert "clipgenLlmStatus(llm)" in block
    # Same path as a click or a drop, so the pick debounces and saves alike.
    assert '_assignModel("LLM_SUMMARY_MODEL", pick.name)' in block
    assert "apiPut" not in block
    assert "<svg" not in block

    note = _fn("_fitNote", "_hardwareSummary")
    assert "fit.need_mb" in note and "fit.usable_mb" in note
    assert "settings-model-fit--reco" in note
    assert "settings-model-fit--warn" in note

    css = read("settings-modal.css")
    for rule in (
        ".settings-models-reco-note {",
        ".settings-model-fit--reco {",
        ".settings-model-fit--warn {",
        'url("icons/cpu-chip.svg")',
    ):
        assert rule in css, rule


def test_model_slots_render_as_tiles_not_rows():
    """``model_slot`` settings feed the models block instead of ``_buildRow``."""
    render = _fn("_render", "_makeTabClickHandler")
    assert 'if (it.type === "model_slot") { slots.push(it); continue; }' in render
    assert "if (slots.length) panel.appendChild(_buildModelsBlock(slots));" in render
    tile = _fn("_buildModelSlot", "_paintModelCols")
    # A blank value inherits; the tile says so and offers no clear button.
    assert "own ? title : s.emptyLabel" in tile
    assert "if (own && s.emptyLabel" in tile
    assert '_assignModel(s.name, "")' in tile


def test_model_assignment_saves_and_starts_a_missing_download():
    assign = _fn("_assignModel", "_armModelPick")
    assert "_scheduleSave()" in assign
    assert "apiPut" not in assign
    assert "data-model-download" in assign
    assert assign.index("_scheduleSave()") < assign.index("dl.click()")
    # An AI switch that is off blocks every assignment path at once.
    assert 'if (!s || _aiBlocked("ai") || _isGuest()) return;' in assign


def test_models_assign_by_click_keyboard_and_drag():
    """Three ways in, one ``_assignModel``; WebKit needs a drag payload."""
    wire = _fn("_wireModelPicking", "_loadModelsForSelect")
    assert 'setData("text/plain", _mv.dragValue)' in wire
    assert 'e.dataTransfer.dropEffect = "copy"' in wire
    assert '"dragend", endDrag' in wire
    assert '_assignModel(tile.getAttribute("data-slot"), value)' in wire
    # Escape disarms a pending pick before it may close the modal.
    assert wire.index('e.key === "Escape" && _mv.armed') < wire.index(
        "e.stopPropagation()"
    )
    pick = _fn("_onModelPick", "_wireModelPicking")
    assert "_assignModel(slot, armed.model)" in pick
    assert "_assignModel(armed.slot, value)" in pick
    # A repaint mid-drag would drop the drag source.
    paint = _fn("_paintModels", "_paintModelReco")
    assert "if (_mv.dragValue) { _mv.stale = true; return; }" in paint
    # A background repaint re-arms the pick instead of dropping it.
    assert paint.index("var armed = _mv.armed;") < paint.index("_paintModelCols()")
    assert paint.index("_paintModelCols()") < paint.index("_armModelPick(armed)")
    # Disarming clears the Esc hint, so Escape never closes on a stale one.
    arm = _fn("_armModelPick", "_onModelPick")
    assert 'else if (was) _setStatus("");' in arm


def test_sidebar_lists_every_settings_tab():
    """Each tab in the schema is a sidebar page with a vendored icon.

    Accessibility has no server settings; its rows live in the browser.
    """
    pages = dict(
        re.findall(r'\{ name: "([^"]+)", section: "[^"]+", icon: "([^"]+)" \}', _JS)
    )
    tabs = {s.get("tab", "General") for s in config.STUDIO_SETTINGS.values()}
    assert tabs | {"Accessibility"} == set(pages)
    assert len(pages) <= 10, "the number keys reach ten pages"
    icons = utils.get_bundled_assets_root() / "assets" / "icons"
    for icon in pages.values():
        assert (icons / f"{icon}.svg").is_file(), icon
    dom = _fn("_buildDom", "_setStatus")
    assert 'setAttribute("aria-orientation", "vertical")' in dom
    # Icon-only at narrow widths, so each page button names itself.
    assert "tabBtn.title = name;" in _fn("_render", "_makeTabClickHandler")


# ---- Labels and copy ----

# Title-cased acronyms and UK spellings that slip in when a label is guessed.
_MISCASED = re.compile(
    r"\b(Llm|Vad|Webp|Url|Ai|Mcp|Pii|Gif|Ffmpeg|Cpu|Gpu|Ocr|Mb|Mp4|Hevc|Jpeg|Png)\b"
    r"|\b(?:colour|organisation|greyed)",
    re.IGNORECASE,
)


def _miscased(text: str) -> list[str]:
    """Words matching the pattern that are neither all caps nor all lowercase."""
    found = []
    for m in _MISCASED.finditer(text):
        word = m.group(0)
        uk = m.group(1) is None
        if uk or not (
            word.isupper() or word.islower() or word in ("WebP", "VideoToolbox")
        ):
            found.append(word)
    return found


def test_every_setting_has_a_label():
    """Labels come from config, never from the key name."""
    for name, meta in config.STUDIO_SETTINGS.items():
        label = meta.get("label")
        assert isinstance(label, str) and label.strip(), name
        assert label[0].isupper(), name
        assert "_" not in label, name
    assert "friendlyName" not in _JS
    assert "s.label || s.name" in _fn("_buildRow", "_renderHotkeysEditor")


def test_settings_copy_has_no_miscased_acronyms():
    for name, meta in config.STUDIO_SETTINGS.items():
        texts = [meta["label"], meta.get("group", ""), meta["description"]]
        texts += list((meta.get("option_labels") or {}).values())
        for text in texts:
            assert not _miscased(text), (name, text)


def test_group_names_use_sentence_case():
    groups = {m.get("group", "") for m in config.STUDIO_SETTINGS.values()} - {""}
    for g in groups:
        words = g.split()
        # Proper names (tools) keep their capital; other words stay lowercase.
        for w in words[1:]:
            assert w.islower() or w in ("Screenspace",), g


def test_every_select_option_has_a_label():
    for name, meta in config.STUDIO_SETTINGS.items():
        if meta.get("type") != "select":
            continue
        labels = meta.get("option_labels") or {}
        assert set(labels) == set(meta["options"]), name
    assert "optLabels[s.options[oi]] || s.options[oi]" in _fn(
        "_buildRow", "_renderHotkeysEditor"
    )


def test_advanced_rows_fold_under_one_toggle():
    """Quality knobs and prompts sit behind each page's Advanced toggle."""
    for name, meta in config.STUDIO_SETTINGS.items():
        folded = (
            meta.get("group") == "Transcription quality" or meta.get("type") == "prompt"
        )
        if folded:
            assert meta.get("advanced") is True, name
    render = _fn("_render", "_appendGroups")
    assert "(it.advanced ? advanced : plain).push(it)" in render
    assert "_buildAdvancedBlock(name, advanced)" in render
    block = _fn("_buildAdvancedBlock", "_setAdvancedOpen")
    assert 'setAttribute("role", "button")' in block
    # A closed block still counts its changed rows; focusing a row opens it.
    assert "_paintAdvancedCount(adv)" in _fn("_updateChanged", "_scheduleSave")
    assert "_setAdvancedOpen(adv, true)" in _fn("_focusSetting", "_aiNote")
    # The toggle is a nav row: Enter flips it, Left/Right close and open.
    assert 'row.hasAttribute("data-advanced")' in _fn("_actuateNav", "_editNav")


def test_every_downloadable_model_declares_a_license():
    """Each catalog model names its upstream license and links its official page."""
    import llm_client
    import redact
    import transcripts

    catalog = list(llm_client.SUGGESTED_MODELS) + list(transcripts.WHISPER_MODELS)
    catalog.append({"license": redact.LICENSE_NAME, "license_url": redact.LICENSE_URL})
    for m in catalog:
        assert m.get("license"), m
        assert str(m.get("license_url", "")).startswith("https://"), m
    # No license text lives in JS; the names come from the catalog.
    assert "Apache" not in _JS and "MIT License" not in _JS


def test_license_shows_in_the_download_confirm_not_the_rows():
    """Download asks first with the license; the model rows stay one line tall."""
    action = _fn("_downloadAction", "_buildRedactModelBlock")
    assert "if (!spec.license_url) { startWatching(); return; }" in action
    assert "_licenseLine(spec.license, spec.license_url)" in action
    assert "if (detail) card.appendChild(detail);" in _fn("_confirm", "_closeConfirm")
    assert "_licenseLine" not in _fn("_buildModelRow", "_assignModel")
    # Each download spec passes its catalog license through.
    assert _JS.count("license_url: rd.license_url") == 1
    assert _JS.count("license_url: entry.license_url") == 2
    # The Transcripts install dialog reads the same catalog fields.
    tr = strip_comments(read("transcripts.js"))
    assert "showLicense(opts.license, opts.licenseUrl)" in tr
    assert "showLicense(list[i].license, list[i].license_url)" in tr
    assert "modelUrl" not in tr


# ---- Saves, guests, resets and confirms ----


def test_a_refused_value_does_not_block_later_saves():
    save = _fn("_save", "_markRejected")
    # The server names the key; the modal parks it and sends the rest again.
    assert "err.body.setting" in save
    assert "_rejected[name] = JSON.stringify(payload[name])" in save
    assert "_markRejected(name, msg)" in save
    assert save.index("_markRejected(name, msg)") < save.index("_scheduleSave()")
    # A parked value stays out of the payload until it is edited.
    assert "if (json === _rejected[s.name]) continue;" in save
    # A save that lands, or an edit back to the stored value, clears the mark.
    assert save.count("_clearRejected(") == 2
    assert "_rejected = {};" in _fn("_noteSent", "_save")


def test_refused_row_shows_the_reason():
    mark = _fn("_markRejected", "_clearRejected")
    assert "settings-row--rejected" in mark
    assert '"settings-row-error"' in mark
    css = read("settings-modal.css")
    assert ".settings-row--rejected" in css and ".settings-row-error" in css


def test_guests_get_read_only_host_controls():
    assert 'hasAttribute("data-collab-guest")' in _fn("_isGuest", "_guestLock")
    # The switches and any host-only plain row lock for a guest.
    for start, end in (
        ("_buildAiSwitchRow", "_buildAgentSwitchRow"),
        ("_buildAgentSwitchRow", "_fitNote"),
        ("_buildRow", "_hkStopRecording"),
    ):
        assert "s.hostOnly && _isGuest()" in _fn(start, end), start
    # Model actions touch the host's disk: no button for a guest.
    assert "if (!_isGuest()) line.appendChild(removeBtn)" in _fn(
        "_buildModelUsage", "_buildAiSwitchRow"
    )
    download = _fn("_downloadAction", "_buildRedactModelBlock")
    assert 'if (_isGuest()) dlBtn.classList.add("hidden")' in download
    assert '_aiBlocked("ai") || _isGuest()' in download
    row = _fn("_buildModelRow", "_assignModel")
    assert row.index("if (_isGuest()) return row;") < row.index("_visionAction(")
    assert "if (_isGuest()) return row;" in _fn(
        "_buildRedactModelBlock", "_modelEntries"
    )
    assert "HOST_MODELS_NOTE" in _fn("_buildModelsBlock", "_refreshModelsBlock")
    # The folder and name lists read the same helper.
    assert "var guest = _isGuest();" in _fn("_buildListRow", "_findSetting")
    # Resets and model picks are host-only too.
    assert "if (!_isGuest()) actions.appendChild(resetAll);" in _JS
    assert (
        "if (!_isGuest() || name === BROWSER_PAGE) panel.appendChild(resetTabBtn);"
        in _JS
    )
    assert '_aiBlocked("ai") || _isGuest()) return;' in _fn(
        "_assignModel", "_armModelPick"
    )


def test_browser_rows_never_reach_the_server():
    """Accessibility rows are stored per browser, and both resets clear them."""
    assert "if (s.key) continue;" in _fn("_save", "_markRejected")
    tab_reset = _fn("_resetTab", "_resetAll")
    assert tab_reset.index("_resetBrowserSettings()") < tab_reset.index("_reset(")
    assert "_resetBrowserSettings()" in _fn("_resetAll", "_reloadAfterReset")
    for start, end in (
        ("_load", "_syncRevealBtn"),
        ("_reloadAfterReset", "_clampToSetting"),
    ):
        assert "concat(_readBrowserSettings())" in _fn(start, end), start


def test_reset_says_what_it_kept():
    label = _fn("_resetLabel", "_resetTab")
    assert "data.skipped" in label
    assert '"Nothing to reset; "' in label
    assert "_resetLabel(okLabel, data)" in _fn("_reset", "_resetLabel")


def test_destructive_actions_share_one_confirm():
    assert "window.confirm" not in _JS
    assert "_confirm(" in _fn("_buildModelUsage", "_buildAiSwitchRow")
    assert "_confirm(" in _fn("_buildRedactModelBlock", "_modelEntries")
    assert "_confirm(" in _fn("_buildModelRow", "_assignModel")
    vision = _fn("_visionAction", "_paintModelCols")
    assert "_confirm(" in vision and "is-armed" not in vision
    # Reset all confirms, and Shift+R goes through the same function.
    assert "_confirm(" in _fn("_resetAll", "_reloadAfterReset")
    assert 'id: "settings.resetAll"' in _JS
    assert "handler: function () { _resetAll(); }" in _JS


def test_confirm_owns_escape_and_pauses_the_list():
    assert "!_confirmEl" in _fn("_navActive", "_isModalOpen")
    assert "_closeConfirm();" in _fn("_close", "_load")
    escape = _JS[_JS.index("if (_confirmEl) {") :]
    assert escape.index("_closeConfirm();") < escape.index("_close();")
    # Cancel takes focus, so a stray Enter never deletes.
    assert "cancel.focus();" in _fn("_confirm", "_closeConfirm")
    # Page hotkeys wait while it is open.
    assert "when: _isModalOpen" not in _JS


def test_mark_colors_use_the_in_app_picker():
    """Both mark swatches anchor ClipgenColorPicker to themselves."""
    editor = _fn("_markColorSwatch", "_fetchCards")
    assert editor.count("_markColorSwatch(") == 3
    assert "ClipgenColorPicker.open" in editor
    assert "anchor: swatch" in editor
    assert "color: addColorValue" in editor


def test_no_native_color_inputs():
    """WKWebView anchors the native color popover away from the input."""
    pattern = re.compile(r"""(?<![-\w])type\s*=\s*["']color["']""")
    for path in sorted(WEB.glob("*.js")) + sorted(WEB.glob("*.html")):
        source = path.read_text(encoding="utf-8")
        hits = [m.group(0) for m in pattern.finditer(source)]
        assert not hits, f"{path.name}: use window.ClipgenColorPicker"


def test_enter_adds_a_list_entry():
    # The modal's capture handler must let Enter through to the list row.
    assert 'input.setAttribute("data-list-entry", "")' in _fn(
        "_buildListRow", "_findSetting"
    )
    entry = _JS.index('e.key === "Enter" && t.hasAttribute("data-list-entry")')
    assert entry < _JS.index('e.key === "Enter" && t.tagName !== "TEXTAREA"')


def test_summaries_row_is_real_switches_in_running_order():
    """Each step is a native switch; Redact is a link, never a second switch."""
    step = _fn("_buildSwitchStep", "_renderRunSteps")
    assert 'input.type = "checkbox"' in step
    assert 'setAttribute("role", "switch")' in step
    # The existing Settings switch at chip size, not a second one.
    assert "settings-toggle settings-toggle--sm" in step
    assert ".settings-toggle--sm" in read("settings-modal.css")
    redact = _fn("_buildRedactStep", "_buildSwitchStep")
    assert 'el("button"' in redact and "checkbox" not in redact
    assert '_openSetting("Transcription", "TRANSCRIBE_REDACT")' in redact
    row = _fn("_renderRunSteps", "_stepModelMissing")
    assert 'setAttribute("role", "list")' in row
    # Redact sits before the first switch, matching the order the server runs.
    assert row.index("_buildRedactStep(view)") < row.index("_buildSwitchStep(view")


def test_summaries_row_never_shows_state_by_color_alone():
    paint = _fn("_paintStepChips", "_paintSteps")
    # A blocked or waiting step gets a glyph with a name; Redact a word.
    assert 'c.badge.setAttribute("aria-label", mark.text)' in paint
    assert 'redactOn ? "On" : "Off"' in paint
    # Left/Right walk the row's controls; the first switch is not toggled blind.
    nav = _fn("_actuateNav", "_editNav")
    assert nav.index(".settings-step-stop") < nav.index("input.settings-toggle")
