"""The per-tool parameter schema must describe what the server accepts."""

import copy
import json
import re

import config
import pytest
import screenspace
import screenspace_tools
import utils

DESCRIBED = sorted(n for n, t in screenspace.TOOLS.items() if t.param_schema)

# Smallest valid value for each parameter a tool requires.
REQUIRED_VALUES = {
    "target_color": {"h": 60, "s": 200, "v": 200},
    "reference_timestamp": 1.0,
    "search_string": "Export",
    "operator": "gt",
    "scene_references": [{"name": "menu", "timestamp": 2.0}],
}


def _schema(name: str) -> dict:
    schema = screenspace_tools.tool_param_schema(screenspace.TOOLS[name])
    assert schema is not None
    return schema


def _default_params(name: str) -> dict:
    """Every declared default plus the required values."""
    schema = _schema(name)
    params = {
        key: copy.deepcopy(spec["default"])
        for key, spec in schema["properties"].items()
        if "default" in spec
    }
    for key in schema["required"]:
        params[key] = copy.deepcopy(REQUIRED_VALUES[key])
    return params


def test_multitool_is_the_only_undescribed_tool():
    assert set(screenspace.TOOLS) - set(DESCRIBED) == {"multitool"}
    assert screenspace.tool_catalog()["multitool"]["params"] is None


@pytest.mark.parametrize("name", DESCRIBED)
def test_scan_defaults_are_declared(name):
    tool = screenspace.TOOLS[name]
    declared = set(tool.param_schema) | set(tool.internal_params)
    assert set(tool.scan_defaults) <= declared


@pytest.mark.parametrize("name", DESCRIBED)
def test_settings_resolve(name):
    tool = screenspace.TOOLS[name]
    for spec in tool.param_schema.values():
        for key, value in spec.items():
            if key.endswith("_setting"):
                assert hasattr(config, value), value
    assert hasattr(config, tool.interval_setting)
    for spec in _schema(name)["properties"].values():
        assert not [key for key in spec if key.endswith("_setting")]
        assert spec.get("description")


@pytest.mark.parametrize("name", DESCRIBED)
def test_required_params_are_declared(name):
    schema = _schema(name)
    assert set(schema["required"]) <= set(schema["properties"])
    assert set(schema["required"]) <= set(REQUIRED_VALUES)


def test_defaults_follow_settings(monkeypatch):
    monkeypatch.setattr(config, "SCREENSPACE_CHANGE_RATIO_THRESHOLD", 0.2)
    monkeypatch.setattr(config, "SCREENSPACE_BOUNDARY_INTERVAL", 4.0)
    assert _schema("change")["properties"]["threshold"]["default"] == 0.2
    assert _schema("boundary")["properties"]["interval"]["default"] == 4.0
    assert _schema("text")["properties"]["interval"]["default"] == 2.0


def test_schema_is_a_private_copy():
    _schema("color")["properties"]["tolerance"]["default"]["h"] = 99
    _schema("text")["properties"]["languages"]["items"]["enum"].clear()
    assert _schema("color")["properties"]["tolerance"]["default"]["h"] == 10
    assert _schema("text")["properties"]["languages"]["items"]["enum"]


@pytest.mark.parametrize("name", DESCRIBED)
def test_defaults_pass_and_run_again(name):
    """A saved task's settings pass unchanged when it is sent again."""
    params = _default_params(name)
    sent = copy.deepcopy(params)
    screenspace.check_params(name, params)
    for key, value in params.items():
        assert value == sent[key], key
    saved = json.loads(json.dumps(params))
    screenspace.check_params(name, saved)
    assert saved == params


@pytest.mark.parametrize(
    ("name", "overrides"),
    [
        ("text", {"ocr_confidence_threshold": 1.5}),
        ("numbers", {"languages": ["xx"]}),
        ("color", {"color_mode": "presence", "min_coverage": 1.5}),
        ("template", {"min_matches": 0}),
        ("change", {"min_hold": 99}),
        ("template", {"template_scale": 99}),
        ("shape", {"scale_max": 99}),
        ("shape", {"scale_steps": 99}),
        ("shape", {"scale_min": 2, "scale_max": 1}),
        ("similarity", {"threshold": 1.5}),
        ("flow", {"interval": 0}),
        ("scene", {"scene_references": [{"name": "menu", "timestamp": -1}]}),
    ],
)
def test_out_of_range_is_refused(name, overrides):
    params = {**_default_params(name), **overrides}
    with pytest.raises(ValueError, match="^Step 1: "):
        screenspace.check_params(name, params, "Step 1: ")


@pytest.mark.parametrize("name", DESCRIBED)
def test_required_params_may_be_missing_when_partial(name):
    screenspace.check_params(name, {}, partial=True)
    for key in _schema(name)["required"]:
        with pytest.raises(ValueError, match=f"{key} is required"):
            screenspace.check_params(name, {}, stored_names=True)


@pytest.mark.parametrize(
    ("name", "params", "panel", "stored"),
    [
        (
            "change",
            {"min_hold": 40},
            '"Must last (s)" must be at most 30',
            "min_hold must be at most 30.0",
        ),
        (
            "template",
            {"template_scale": 9},
            '"Template size" must be at most 200',
            "template_scale must be at most 2.0",
        ),
        (
            "color",
            {"color_mode": "presence", "min_coverage": 1.5},
            '"Min area %" must be at most 100',
            "min_coverage must be at most 1",
        ),
        (
            "shape",
            {"scale_min": 2, "scale_max": 1},
            '"Smallest size" must not exceed "Largest size"',
            "scale_min must not exceed scale_max",
        ),
    ],
)
def test_messages_use_the_panel_or_the_stored_name(name, params, panel, stored):
    for stored_names, message in ((False, panel), (True, stored)):
        with pytest.raises(ValueError, match=f"^Step 1: {re.escape(message)}$"):
            screenspace.check_params(
                name, params, "Step 1: ", partial=True, stored_names=stored_names
            )


@pytest.mark.parametrize("name", ["template", "shape"])
def test_uploaded_image_replaces_the_reference_time(name):
    screenspace.check_params(name, {f"{name}_image_data": "png"})


def test_workflow_scan_params_are_declared():
    """Workflows keeps a flat spec; its output must stay inside the schema."""
    import workflows
    import workflows_catalog

    for name in workflows_catalog._DETECTOR_FIELDS:
        built = workflows._detector_scan_params(name, {})
        assert set(built) <= set(_schema(name)["properties"]), name


@pytest.mark.parametrize("name", sorted(screenspace.TOOLS))
def test_param_ui_names_real_params(name):
    """Panel facts key on task params; a stray key would label nothing."""
    tool = screenspace.TOOLS[name]
    ui = screenspace_tools.tool_param_ui(tool)
    known = set(tool.param_schema) | set(tool.shared_params)
    assert not set(ui) - known, f"{name}: param_ui names {sorted(set(ui) - known)}"
    for param, entry in ui.items():
        assert entry.get("label"), f"{name}.{param} has no label"


@pytest.mark.parametrize("name", DESCRIBED)
def test_panel_limits_pass_the_schema(name):
    """Both ends of every slider and number field are values a scan accepts."""
    properties = _schema(name)["properties"]
    for param, ui in screenspace_tools.tool_param_ui(screenspace.TOOLS[name]).items():
        for end in ("min", "max"):
            if end in ui:
                value = ui[end] / ui["scale"] if "scale" in ui else ui[end]
                utils.check_schema(properties[param], value, f"{param} {end}")


@pytest.mark.parametrize("name", DESCRIBED)
def test_catalog_serves_param_ui(name):
    entry = screenspace_tools.tool_catalog()[name]
    assert entry["ui"] == screenspace_tools.tool_param_ui(screenspace.TOOLS[name])
    if "interval" in entry["ui"]:
        assert (
            entry["ui"]["interval"]["default"]
            == entry["params"]["properties"]["interval"]["default"]
        )
