"""The per-tool parameter schema must describe what the server accepts."""

import copy

import agent_tools
import config
import pytest
import screenspace
import screenspace_server
import screenspace_tools
from server_utils import ApiError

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
def test_defaults_pass_coercion(name):
    params = _default_params(name)
    sent = copy.deepcopy(params)
    coerced = screenspace_server._coerce_task_params(name, params)
    for key, value in coerced.items():
        assert value == sent[key], key


@pytest.mark.parametrize(
    ("name", "overrides", "key"),
    [
        ("text", {"ocr_confidence_threshold": 1.5}, None),
        ("numbers", {"languages": ["xx"]}, None),
        ("color", {"color_mode": "presence", "min_coverage": 1.5}, None),
        ("template", {"min_matches": 0}, None),
        ("change", {"min_hold": 99}, "min_hold"),
        ("template", {"template_scale": 99}, "template_scale"),
        ("shape", {"scale_max": 99}, "scale_max"),
        ("shape", {"scale_steps": 99}, "scale_steps"),
    ],
)
def test_declared_bounds_match_coercion(name, overrides, key):
    """Out-of-range values are refused, or clamped to the declared maximum."""
    params = {**_default_params(name), **overrides}
    if key is None:
        with pytest.raises(ApiError):
            screenspace_server._coerce_task_params(name, params)
        return
    coerced = screenspace_server._coerce_task_params(name, params)
    assert coerced[key] == _schema(name)["properties"][key]["maximum"]


def test_workflow_scan_params_are_declared():
    """Workflows keeps a flat spec; its output must stay inside the schema."""
    import workflows
    import workflows_catalog

    for name in workflows_catalog._SS_DETECTOR_SPECS:
        built = workflows._build_ss_scan_params(name, {})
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
                agent_tools.check_args(properties[param], value, f"{param} {end}")


@pytest.mark.parametrize("name", DESCRIBED)
def test_catalog_serves_param_ui(name):
    entry = screenspace_tools.tool_catalog()[name]
    assert entry["ui"] == screenspace_tools.tool_param_ui(screenspace.TOOLS[name])
    if "interval" in entry["ui"]:
        assert (
            entry["ui"]["interval"]["default"]
            == entry["params"]["properties"]["interval"]["default"]
        )
