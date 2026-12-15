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
from _frontend_source import assert_es5, read, strip_comments

_JS = strip_comments(read("settings-modal.js"))


def _fn(start: str, end: str) -> str:
    """Source between two function declarations."""
    return _JS[_JS.index(f"function {start}(") : _JS.index(f"function {end}(")]


def test_model_rows_carry_reveal_and_delete():
    row = _fn("_buildModelRow", "_assignModel")
    # Both are chromeless icon buttons; hover or focus reveals them.
    assert row.count('"settings-llm-model-reveal"') == 2
    assert 'setAttribute("aria-label", "Delete")' in row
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


def test_setting_labels_restore_acronyms():
    """Title-casing LLM_* keys yields "Llm"; the label fix-up restores LLM."""
    row = _JS[_JS.index("function _buildRow") : _JS.index("function _buildRow") + 1500]
    for acronym in ("LLM", "GIF", "URL"):
        assert f'"{acronym}")' in row, acronym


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
    assert 'if (!s || _aiBlocked("ai")) return;' in assign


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
    """Each tab in the schema is a sidebar page with a vendored icon."""
    pages = dict(
        re.findall(r'\{ name: "([^"]+)", section: "[^"]+", icon: "([^"]+)" \}', _JS)
    )
    tabs = {s.get("tab", "General") for s in config.STUDIO_SETTINGS.values()}
    assert tabs == set(pages)
    icons = utils.get_bundled_assets_root() / "assets" / "icons"
    for icon in pages.values():
        assert (icons / f"{icon}.svg").is_file(), icon
    dom = _fn("_buildDom", "_setStatus")
    assert 'setAttribute("aria-orientation", "vertical")' in dom
    # Icon-only at narrow widths, so each page button names itself.
    assert "tabBtn.title = name;" in _fn("_render", "_makeTabClickHandler")
