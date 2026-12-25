"""Every Screenspace setting survives task -> panel -> request, in a real browser.

A setting the page fails to read back looks like a default and raises nothing,
so each test compares whole request bodies. These call the page's own functions,
which is why they sit apart from the click-through journeys.

Same double opt-in as the smoke: ``norecursedirs`` excludes the directory and
the module gate below refuses to run without ``CLIPGEN_UI_CHECK=1``.
"""

import copy
import os
from collections.abc import Iterator
from typing import Any

import pytest

if os.environ.get("CLIPGEN_UI_CHECK") != "1":
    pytest.skip(
        "The UI round trip is opt-in. Run the /ui-check skill, or:\n"
        "  CLIPGEN_UI_CHECK=1 uv run --extra dev --extra ui pytest "
        "-c tests/pytest.ini tests/ui/test_ui_panel_round_trip.py -p no:randomly",
        allow_module_level=True,
    )

import _ui_pages
from _ui_pages import PageLog
from _ui_server import LiveServer

import screenspace
import screenspace_tools

pytestmark = pytest.mark.ui

_LABEL = {"event_label": "low health", "detect_first": True}
_SCENES = [
    {"name": "menu", "timestamp": 2.0, "threshold": 0.8},
    {"name": "game", "timestamp": 5.5, "threshold": 0.65},
]
_COLOR = {
    "target_color": {"h": 12, "s": 140, "v": 77},
    # 20% on the page's tolerance slider.
    "tolerance": {"h": 18, "s": 26, "v": 26},
}
# 1x1 transparent PNG.
_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA"
    "60e6kgAAAABJRU5ErkJggg=="
)

# Saved settings per tool, none at its default.
CASES: list[tuple[str, dict[str, Any]]] = [
    ("color", {**_COLOR, "min_hold": 1.5, "interval": 3, **_LABEL}),
    (
        "color",
        {**_COLOR, "color_mode": "presence", "min_coverage": 0.25, "interval": 3},
    ),
    (
        "change",
        {
            "threshold": 0.07,
            "noise_threshold": 41,
            "min_hold": 2,
            "interval": 1.5,
            **_LABEL,
        },
    ),
    (
        "similarity",
        {
            "reference_timestamp": 4.25,
            "threshold": 0.66,
            "min_hold": 2.5,
            "interval": 1.5,
            **_LABEL,
        },
    ),
    (
        "text",
        {
            "search_string": "Game over",
            "fuzzy_threshold": 0.61,
            "ocr_confidence_threshold": 0.33,
            "ocr_preprocess": True,
            "ocr_normalize": "digits",
            "languages": ["de", "ja"],
            "min_hold": 0.5,
            "interval": 4.5,
            **_LABEL,
        },
    ),
    (
        "numbers",
        {
            "operator": "lte",
            "target_value": -12.5,
            "integers_only": True,
            "ocr_confidence_threshold": 0.41,
            "ocr_preprocess": True,
            "min_hold": 3,
            "interval": 5,
            **_LABEL,
        },
    ),
    (
        "numbers",
        {
            "operator": "range",
            "range_min": 7,
            "range_max": 21.5,
            "integers_only": False,
            "ocr_confidence_threshold": 0.41,
            "ocr_preprocess": False,
            "interval": 5,
        },
    ),
    (
        "template",
        {
            "reference_timestamp": 3.5,
            "reference_region": "toolbar",
            "threshold": 0.71,
            "template_scale": 1.35,
            "min_matches": 2,
            "max_matches": 5,
            "min_hold": 1,
            "interval": 2.5,
            **_LABEL,
        },
    ),
    (
        "shape",
        {
            "reference_timestamp": 3.5,
            "reference_region": "toolbar",
            "threshold": 0.47,
            "scale_min": 0.75,
            "scale_max": 1.55,
            "scale_steps": 6,
            "scale_y_min": 0.8,
            "scale_y_max": 1.45,
            "scale_y_steps": 4,
            "min_matches": 3,
            "max_matches": 8,
            "min_hold": 1,
            "interval": 2.5,
            **_LABEL,
        },
    ),
    (
        "flow",
        {"magnitude_threshold": 7.5, "min_hold": 4, "interval": 2.5, **_LABEL},
    ),
    (
        "scene",
        {"scene_references": _SCENES, "min_hold": 4, "interval": 2.5, **_LABEL},
    ),
    (
        "inactivity",
        {"threshold": 13, "min_duration": 8.5, "interval": 2.5, **_LABEL},
    ),
    (
        "boundary",
        {
            "threshold": 33,
            "min_gap": 6.5,
            "metric": "phash",
            "interval": 2.5,
            "event_label": "cut",
        },
    ),
    (
        "attention",
        {
            "shift_threshold": 0.31,
            "ema_alpha": 0.65,
            "weight_spectral": 0.35,
            "weight_contrast": 0.45,
            "weight_motion": 1.55,
            "weight_face": 0.85,
            "center_bias": 0.15,
            "interval": 2.5,
            "event_label": "look",
        },
    ),
    (
        "timelapse",
        {"speedup_factor": 24, "sample_interval": 2.5, "output_format": "gif"},
    ),
]

# What a scan cannot start without, for the all-defaults task.
_REQUIRED: dict[str, dict[str, Any]] = {
    "similarity": {"reference_timestamp": 1.0},
    "text": {"search_string": "hp"},
    "numbers": {"target_value": 5},
    "template": {"reference_timestamp": 1.0},
    "shape": {"reference_timestamp": 1.0},
    "scene": {"scene_references": _SCENES},
}
# Defaults the page leaves out, plus settings its panels do not offer.
_NOT_SENT = {
    "color_mode",
    "detect_first",
    "max_matches",
    "metric",
    "min_coverage",
    "min_hold",
    "min_matches",
    "sample_interval",
    "scan_mode",
    "start_seconds",
    "template_scale",
}

_REGION = {"region": "toolbar", "region_ref": {"source": "active", "name": "toolbar"}}
_FULL = {"region": "full_frame", "region_ref": {"source": "full_frame"}}
MULTITOOL: dict[str, Any] = {
    "steps": [
        {"type": "color", **_COLOR, **_REGION, "interval": 2.5},
        {
            "type": "color",
            **_COLOR,
            "color_mode": "presence",
            "min_coverage": 0.25,
            **_REGION,
            "logic": "NOT",
        },
        {
            "type": "change",
            "threshold": 0.07,
            "noise_threshold": 41,
            **_FULL,
            "logic": "AND",
            "offset": {"min": -1.5, "max": 4},
        },
        {
            "type": "similarity",
            "reference_timestamp": 4.25,
            "threshold": 0.66,
            **_REGION,
            "logic": "AND",
        },
        {
            "type": "text",
            "search_string": "Game over",
            "fuzzy_threshold": 0.61,
            "ocr_confidence_threshold": 0.33,
            "ocr_preprocess": True,
            "ocr_normalize": "letters",
            **_REGION,
            "logic": "NOT",
        },
        {
            "type": "numbers",
            "operator": "eq",
            "target_value": 0,
            "ocr_confidence_threshold": 0.41,
            "ocr_preprocess": False,
            "integers_only": True,
            **_REGION,
            "logic": "AND",
        },
        {
            "type": "template",
            "reference_timestamp": 3.5,
            "threshold": 0.71,
            "template_scale": 1.35,
            "min_matches": 2,
            "max_matches": 5,
            **_REGION,
            "logic": "AND",
        },
        {
            "type": "flow",
            "magnitude_threshold": 7.5,
            **_REGION,
            "logic": "AND",
        },
        {"type": "scene", "scene_references": _SCENES, **_FULL, "logic": "AND"},
    ],
    "interval": 2.5,
    **_LABEL,
}

_RESTORE = """([type, parameters]) => {
  var SS = window.ClipgenScreenspace;
  SS.restoreTaskToWorkflow({ type: type, parameters: parameters, participant: "P01" });
  return SS.gatherWorkflowParams(type);
}"""


@pytest.fixture(scope="module")
def panel(live_server: LiveServer, browser_context: Any) -> Iterator[Any]:
    """One Screenspace page for the whole module; any page error fails it."""
    log = PageLog()
    page = browser_context.new_page()
    _ui_pages.wire_listeners(page, log)
    _ui_pages.open_and_settle(page, live_server.origin, "screenspace", log)
    yield page
    page.close()
    assert not log.fatal, log


def _defaults(tool: str) -> dict[str, Any]:
    """The request an untouched panel sends, from the schema."""
    schema = screenspace_tools.tool_param_schema(screenspace.TOOLS[tool])
    assert schema is not None
    params = {
        name: spec["default"]
        for name, spec in schema["properties"].items()
        if "default" in spec and name not in _NOT_SENT
    }
    if tool == "color":
        params["target_color"] = {"h": 90, "s": 200, "v": 200}
        params["tolerance"] = {"h": 27, "s": 38, "v": 38}
    elif tool == "numbers":
        # The Numbers panel has no language menu.
        del params["languages"]
        params["operator"] = "gt"
    elif tool == "scene":
        # Scenes carry their own thresholds.
        del params["threshold"]
    return {**params, **_REQUIRED.get(tool, {})}


@pytest.mark.parametrize(
    ("tool", "saved"), CASES, ids=[f"{tool}-{i}" for i, (tool, _) in enumerate(CASES)]
)
def test_saved_settings_come_back(panel: Any, tool: str, saved: dict[str, Any]) -> None:
    assert panel.evaluate(_RESTORE, [tool, saved]) == saved


@pytest.mark.parametrize("tool", sorted({tool for tool, _ in CASES}))
def test_an_untouched_panel_sends_the_defaults(panel: Any, tool: str) -> None:
    sent = panel.evaluate(_RESTORE, [tool, _REQUIRED.get(tool, {})])
    assert sent == _defaults(tool)


def test_every_panel_setting_has_a_case() -> None:
    """A new setting must join CASES, or nothing notices when it is not read."""
    for tool in set(screenspace.TOOLS) - {"multitool"}:
        covered = {key for name, saved in CASES if name == tool for key in saved}
        labelled = set(screenspace_tools.tool_param_ui(screenspace.TOOLS[tool]))
        if tool in ("boundary", "attention"):
            labelled.discard("detect_first")  # their panels leave it out
        assert labelled <= covered, f"{tool}: {sorted(labelled - covered)}"


def test_multitool_steps_come_back(panel: Any) -> None:
    assert panel.evaluate(_RESTORE, ["multitool", MULTITOOL]) == MULTITOOL

    # Editing a step saves all its fields; a tool switch rebuilds them.
    kept = panel.evaluate(
        """() => {
          var SS = window.ClipgenScreenspace;
          SS.state.multitoolSteps.forEach(function (_step, i) { SS.saveStepValues(i); });
          SS.state.activeWorkflow = "change";
          SS.renderWorkflowParams();
          SS.state.activeWorkflow = "multitool";
          SS.renderWorkflowParams();
          return SS.gatherWorkflowParams("multitool");
        }"""
    )
    assert kept == MULTITOOL

    moved = panel.evaluate(
        """() => {
          var SS = window.ClipgenScreenspace;
          var steps = SS.state.multitoolSteps;
          steps.splice(2, 0, steps.splice(6, 1)[0]);
          SS.renderWorkflowParams();
          return SS.gatherWorkflowParams("multitool");
        }"""
    )
    expected = copy.deepcopy(MULTITOOL)
    expected["steps"].insert(2, expected["steps"].pop(6))
    assert moved == expected


@pytest.mark.parametrize("tool", ["template", "shape"])
def test_an_uploaded_image_replaces_the_reference(panel: Any, tool: str) -> None:
    sent = panel.evaluate(
        """([type, png]) => {
          var SS = window.ClipgenScreenspace;
          SS.restoreTaskToWorkflow({ type: type, parameters: {}, participant: "P01" });
          SS.installUploadedRef("icon.png", png);
          return SS.gatherWorkflowParams(type);
        }""",
        [tool, _PNG],
    )
    expected = _defaults(tool)
    del expected["reference_timestamp"]
    expected[f"{tool}_image_data"] = _PNG
    expected[f"{tool}_name"] = "icon.png"
    assert sent == expected


def test_a_refused_setting_is_named_on_the_page(
    panel: Any, live_server: LiveServer
) -> None:
    """The preview and Run both say which setting is wrong; nothing is queued."""
    message = '"Must last (s)" must be at most 30'
    panel.evaluate(_RESTORE, ["change", {}])
    panel.click('.rp-tab[data-tab="preview"]')  # the page remembers the last tab
    queued = "() => window.ClipgenScreenspace.state.tasks.length"
    before = panel.evaluate(queued)
    panel.fill("#paramChangeMinHold", "40")
    preview = panel.locator("#modelViewMeta")
    preview.filter(has_text=message).wait_for(timeout=10_000)
    panel.evaluate("() => window.ClipgenScreenspace.state.runParticipants = ['P01']")
    panel.click("#runBtn")
    panel.get_by_text(f"Error: {message}").wait_for(timeout=10_000)
    assert panel.evaluate(queued) == before
    panel.fill("#paramChangeMinHold", "2")
    panel.wait_for_selector("#modelViewPanels img", timeout=10_000)


def test_color_reads_empty_before_the_tool_list_loads(panel: Any) -> None:
    """The boot preview can ask before the Color panel is built."""
    sent = panel.evaluate(
        """() => {
          var SS = window.ClipgenScreenspace;
          var root = document.querySelector("#workflowParams");
          root.innerHTML = "";
          document.querySelector("#workflowIntervalSlot").innerHTML = "";
          SS.state.toolsLoaded = false;
          var sent = SS.readPanel("color");
          SS.state.toolsLoaded = true;
          SS.renderWorkflowParams();
          return sent;
        }"""
    )
    assert sent == {}
