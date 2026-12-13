"""Smoke tests for the Screenspace Model View preview builder.

Verifies that :func:`screenspace_preview.build_panels` returns a
PNG-encodable BGR array for every supported tool type, given a synthetic
frame and region.
"""

import base64

import cv2
import numpy as np
import pytest

import screenspace_preview
import screenspace_primitives


@pytest.fixture
def synthetic_frame() -> np.ndarray:
    """A 320x240 BGR frame with a varying gradient plus a contrasting patch."""
    frame = np.zeros((240, 320, 3), dtype=np.uint8)
    for y in range(240):
        frame[y, :, 0] = y % 256  # blue gradient
    for x in range(320):
        frame[:, x, 1] = x % 256  # green gradient
    frame[50:110, 80:180] = (20, 200, 220)  # distinct patch
    return frame


@pytest.fixture
def prev_frame() -> np.ndarray:
    """A slightly different frame so change/flow produce non-trivial output."""
    frame = np.zeros((240, 320, 3), dtype=np.uint8)
    for y in range(240):
        frame[y, :, 0] = (y + 5) % 256
    for x in range(320):
        frame[:, x, 1] = (x + 5) % 256
    frame[60:120, 90:190] = (30, 190, 210)
    return frame


@pytest.fixture
def region() -> dict[str, int]:
    return {"x": 60, "y": 40, "w": 120, "h": 80}


ALL_TOOLS = [
    "color",
    "change",
    "similarity",
    "text",
    "numbers",
    "timelapse",
    "template",
    "flow",
    "scene",
    "inactivity",
    "attention",
]


@pytest.mark.parametrize("tool", ALL_TOOLS)
def test_build_panels_returns_encodable_images(
    synthetic_frame: np.ndarray,
    prev_frame: np.ndarray,
    region: dict[str, int],
    tool: str,
) -> None:
    """Every tool yields captioned BGR panels that PNG-encode successfully."""
    params: dict = {}
    if tool == "template":
        params["template_image"] = synthetic_frame[50:110, 80:180].copy()

    panels = screenspace_preview.build_panels(
        synthetic_frame, prev_frame, region, tool, params
    )
    images = [p["image"] for p in panels if "image" in p]
    assert images and all(p["label"] for p in panels)
    for img in images:
        assert img.ndim == 3 and img.shape[2] == 3
        assert img.dtype == np.uint8
        assert img.size > 0

    for entry in screenspace_preview.encode_panels(panels):
        if "image" not in entry:
            continue
        assert entry["image"].startswith("data:image/png;base64,")
        png_bytes = base64.b64decode(entry["image"].split(",", 1)[1])
        # Re-decode round-trip to confirm well-formed PNG.
        decoded = cv2.imdecode(np.frombuffer(png_bytes, np.uint8), cv2.IMREAD_COLOR)
        assert decoded is not None
        assert decoded.shape[:2] == (entry["height"], entry["width"])


@pytest.mark.parametrize("tool", ALL_TOOLS)
def test_panel_layers_exist_in_the_overlay_catalog(
    synthetic_frame: np.ndarray,
    prev_frame: np.ndarray,
    region: dict[str, int],
    tool: str,
) -> None:
    """A clickable panel must name a layer the overlay route can build."""
    params: dict = {}
    if tool == "template":
        params["template_image"] = synthetic_frame[50:110, 80:180].copy()
    panels = screenspace_preview.build_panels(
        synthetic_frame, prev_frame, region, tool, params
    )
    catalog = {lid for lid, _l, _s in screenspace_preview.OVERLAY_LAYERS.get(tool, [])}
    assert {p["layer"] for p in panels if "layer" in p} <= catalog


def test_missing_region_returns_a_note(synthetic_frame: np.ndarray) -> None:
    """Tools that need a region say so instead of drawing."""
    panels = screenspace_preview.build_panels(synthetic_frame, None, None, "change", {})
    assert [set(p) for p in panels] == [{"label", "note"}]


def test_multitool_previews_first_step(
    synthetic_frame: np.ndarray, region: dict[str, int]
) -> None:
    """Multitool forwards to its first step's preview."""
    params = {"steps": [{"type": "scene", "parameters": {}}]}
    panels = screenspace_preview.build_panels(
        synthetic_frame, None, region, "multitool", params
    )
    assert panels[0]["label"].startswith("region")


def test_unknown_tool_returns_a_note(synthetic_frame: np.ndarray) -> None:
    panels = screenspace_preview.build_panels(synthetic_frame, None, None, "bogus", {})
    assert panels[0]["note"] == "Unknown tool: bogus"


# ---- Overlay layers ----


def _all_overlay_pairs() -> list[tuple[str, str, str]]:
    out: list[tuple[str, str, str]] = []
    for tool, layers in screenspace_preview.OVERLAY_LAYERS.items():
        for lid, _label, scope in layers:
            out.append((tool, lid, scope))
    return out


@pytest.mark.parametrize("tool,layer,scope", _all_overlay_pairs())
def test_build_overlay_layer_shape_matches_scope(
    synthetic_frame: np.ndarray,
    prev_frame: np.ndarray,
    region: dict[str, int],
    tool: str,
    layer: str,
    scope: str,
) -> None:
    """Region-scoped layers match the region rect; frame-scoped layers match the frame."""
    params: dict = {}
    if tool == "template":
        # Use a slice that includes the gradient (non-zero std) so the
        # heatmap layer can be computed.
        params["template_image"] = synthetic_frame[10:50, 10:50].copy()
    elif tool == "shape":
        # A drawn outline guarantees enough Canny edges at every ladder scale.
        ref = np.zeros((40, 40, 3), dtype=np.uint8)
        cv2.rectangle(ref, (5, 5), (35, 35), (255, 255, 255), 2)
        params["shape_image"] = ref
    elif tool == "similarity":
        # The SSIM-diff layer needs a region-sized reference crop.
        params["reference_frame"] = prev_frame[
            region["y"] : region["y"] + region["h"],
            region["x"] : region["x"] + region["w"],
        ].copy()

    img = screenspace_preview.build_overlay_layer(
        synthetic_frame, prev_frame, region, tool, layer, params
    )
    assert img is not None, f"overlay layer {tool}/{layer} returned None"
    assert img.dtype == np.uint8
    assert img.ndim == 3 and img.shape[2] == 3

    if scope == "region":
        assert img.shape[:2] == (region["h"], region["w"])
    elif scope == "frame":
        assert img.shape[:2] == synthetic_frame.shape[:2]


def test_attention_preview_without_prev_still_encodes(
    synthetic_frame: np.ndarray,
) -> None:
    """The motion panel degrades to a note when no prev frame exists."""
    panels = screenspace_preview.build_panels(
        synthetic_frame, None, None, "attention", {}
    )
    motion = next(p for p in panels if p["label"] == "motion")
    assert motion["note"] == "no prev frame"
    assert sum("image" in p for p in panels) == 4


def test_clip_region_pixels_dims_outside_shaped_mask(
    synthetic_frame: np.ndarray,
) -> None:
    """Shaped regions dim pixels outside the polygon; rects are untouched."""
    rect = {"x": 60, "y": 40, "w": 120, "h": 80}
    plain = screenspace_preview._clip_region_pixels(synthetic_frame, rect)
    shaped = dict(rect, mask_points=[[[0.0, 0.0], [0.5, 0.0], [0.5, 1.0], [0.0, 1.0]]])
    dimmed = screenspace_preview._clip_region_pixels(synthetic_frame, shaped)
    assert plain is not None and dimmed is not None
    # Inside the left-half polygon: identical. Outside: quartered.
    assert np.array_equal(dimmed[:, :55], plain[:, :55])
    outside_plain = plain[:, 70:]
    outside_dimmed = dimmed[:, 70:]
    assert np.array_equal(outside_dimmed, outside_plain // 4)


def test_overlay_change_mask_layer_suppressed_outside_polygon(
    synthetic_frame: np.ndarray, prev_frame: np.ndarray
) -> None:
    """The change overlay's binary mask is ANDed with the region polygon."""
    rect = {"x": 60, "y": 40, "w": 120, "h": 80}
    shaped = dict(rect, mask_points=[[[0.0, 0.0], [0.5, 0.0], [0.5, 1.0], [0.0, 1.0]]])
    full = screenspace_preview.build_overlay_layer(
        synthetic_frame, prev_frame, rect, "change", "mask", {}
    )
    masked = screenspace_preview.build_overlay_layer(
        synthetic_frame, prev_frame, shaped, "change", "mask", {}
    )
    assert full is not None and masked is not None
    # The gradient shift changes every pixel, so the full-rect mask lights up
    # on the right half while the shaped mask stays black there.
    assert np.count_nonzero(full[:, 70:]) > 0
    assert np.count_nonzero(masked[:, 70:]) == 0


def test_change_abs_diff_overlay_is_colorized(
    synthetic_frame: np.ndarray, prev_frame: np.ndarray, region: dict[str, int]
) -> None:
    """The abs_diff layer is JET-colorized (not a plain grayscale image)."""
    img = screenspace_preview.build_overlay_layer(
        synthetic_frame, prev_frame, region, "change", "abs_diff", {}
    )
    assert img is not None
    b, g, r = cv2.split(img)
    # A grayscale image has identical channels; a colorized one does not.
    assert not (np.array_equal(b, g) and np.array_equal(g, r))


def test_overlay_change_changes_layer_suppressed_outside_polygon(
    synthetic_frame: np.ndarray, prev_frame: np.ndarray
) -> None:
    """The on-frame 'changes' tint is gated to the region polygon.

    Outside-polygon pixels keep the real (untinted) region content — the overlay
    tints changed pixels rather than blacking out unchanged ones, so it doesn't
    darken the live frame that ``renderOverlay`` composites it over.
    """
    rect = {"x": 60, "y": 40, "w": 120, "h": 80}
    shaped = dict(rect, mask_points=[[[0.0, 0.0], [0.5, 0.0], [0.5, 1.0], [0.0, 1.0]]])
    masked = screenspace_preview.build_overlay_layer(
        synthetic_frame, prev_frame, shaped, "change", "changes", {}
    )
    untinted = screenspace_preview._clip_region_pixels(synthetic_frame, shaped)
    assert masked is not None and untinted is not None
    # Right half is outside the left-half polygon: no tint, equals the region.
    assert np.array_equal(masked[:, 70:], untinted[:, 70:])
    # Left half is inside the polygon and contains changed (moved-patch) pixels,
    # which are tinted — so it differs from the untinted region.
    assert not np.array_equal(masked[:, :55], untinted[:, :55])


def test_overlay_ssim_diff_without_reference_is_noop_not_none(
    synthetic_frame: np.ndarray, region: dict[str, int]
) -> None:
    """SSIM diff with no captured reference returns a valid layer (not None/500)."""
    img = screenspace_preview.build_overlay_layer(
        synthetic_frame, None, region, "similarity", "ssim_diff", {}
    )
    assert img is not None
    assert img.shape[:2] == (region["h"], region["w"])


def test_ssim_diff_map_returns_score_and_map(
    synthetic_frame: np.ndarray, prev_frame: np.ndarray, region: dict[str, int]
) -> None:
    """ssim_diff_map returns a scalar score plus a <=256 per-pixel map."""
    a = synthetic_frame[
        region["y"] : region["y"] + region["h"],
        region["x"] : region["x"] + region["w"],
    ]
    b = prev_frame[
        region["y"] : region["y"] + region["h"],
        region["x"] : region["x"] + region["w"],
    ]
    score, smap = screenspace_primitives.ssim_diff_map(a, b)
    assert isinstance(score, float)
    assert smap.ndim == 2
    assert smap.shape[0] <= 256 and smap.shape[1] <= 256


def test_similarity_preview_with_reference_shows_ssim(
    synthetic_frame: np.ndarray, prev_frame: np.ndarray, region: dict[str, int]
) -> None:
    """Similarity adds reference and SSIM-diff panels when a reference exists."""
    ref = prev_frame[
        region["y"] : region["y"] + region["h"],
        region["x"] : region["x"] + region["w"],
    ].copy()
    panels = screenspace_preview.build_panels(
        synthetic_frame, None, region, "similarity", {"reference_frame": ref}
    )
    assert [p.get("layer") for p in panels] == ["gray", None, "ssim_diff"]
    single = screenspace_preview.build_panels(
        synthetic_frame, None, region, "similarity", {}
    )
    assert len(single) == 1


def test_overlay_layer_excluded_tools_have_no_entry() -> None:
    """timelapse and inactivity are intentionally not overlay-eligible."""
    assert "timelapse" not in screenspace_preview.OVERLAY_LAYERS
    assert "inactivity" not in screenspace_preview.OVERLAY_LAYERS


def test_overlay_layer_unknown_returns_none(
    synthetic_frame: np.ndarray, region: dict[str, int]
) -> None:
    img = screenspace_preview.build_overlay_layer(
        synthetic_frame, None, region, "change", "not_a_layer", {}
    )
    assert img is None


def test_overlay_layer_no_region_returns_none(synthetic_frame: np.ndarray) -> None:
    img = screenspace_preview.build_overlay_layer(
        synthetic_frame, None, None, "color", "region", {}
    )
    assert img is None


def test_overlay_change_without_prev_only_yields_gray_blur(
    synthetic_frame: np.ndarray, region: dict[str, int]
) -> None:
    """change/abs_diff, mask and changes need a previous frame; gray_blur does not."""
    gray_blur = screenspace_preview.build_overlay_layer(
        synthetic_frame, None, region, "change", "gray_blur", {}
    )
    assert gray_blur is not None and gray_blur.shape[:2] == (region["h"], region["w"])
    for layer in ("abs_diff", "mask", "changes"):
        assert (
            screenspace_preview.build_overlay_layer(
                synthetic_frame, None, region, "change", layer, {}
            )
            is None
        ), f"{layer} should need a previous frame"


def test_overlay_layer_encodes_at_native_resolution(
    synthetic_frame: np.ndarray, region: dict[str, int]
) -> None:
    """encode_png keeps the overlay's native size."""
    img = screenspace_preview.build_overlay_layer(
        synthetic_frame, None, region, "color", "region", {}
    )
    assert img is not None
    png = screenspace_preview.encode_png(img)
    decoded = cv2.imdecode(np.frombuffer(png, dtype=np.uint8), cv2.IMREAD_COLOR)
    assert decoded is not None
    assert decoded.shape[:2] == (region["h"], region["w"])


def test_template_heatmap_with_mask_matches_scan_prep(
    synthetic_frame: np.ndarray,
) -> None:
    """A masked template heatmap uses the scan's binarized-mask prep helper."""
    template = synthetic_frame[10:50, 10:50].copy()
    # Soft-alpha mask: an opaque center on a semi-transparent border. The scan
    # binarizes this (>=128 -> 255); the preview must do the same so its heatmap
    # reflects the real scan rather than a blurred approximation.
    mask = np.full((40, 40), 100, dtype=np.uint8)
    mask[10:30, 10:30] = 255
    params = {"template_image": template, "template_mask": mask}

    img = screenspace_preview.build_overlay_layer(
        synthetic_frame, None, None, "template", "match_heatmap", params
    )
    assert img is not None
    assert img.dtype == np.uint8
    assert img.ndim == 3 and img.shape[2] == 3
    # Frame-scoped: the heatmap covers the whole frame after border replication.
    assert img.shape[:2] == synthetic_frame.shape[:2]


def test_template_preview_applies_scale_slider(monkeypatch) -> None:
    import config

    # Preview frames are native, so the CV scale must not touch the template.
    monkeypatch.setattr(config, "SCREENSPACE_CV_RESOLUTION_SCALE", 2.0)
    template = np.random.default_rng(0).integers(0, 255, (40, 60, 3), dtype=np.uint8)
    prepared = screenspace_preview._preview_template_prep(
        template, None, {"template_scale": 0.5}
    )
    assert prepared[0].shape[:2] == (20, 30)


def test_composite_template_preview_binarizes_mask(
    synthetic_frame: np.ndarray,
) -> None:
    """The template panels binarize the mask like the real scan.

    ``_prepare_template`` thresholds the alpha mask at 127, so a soft mask and
    its pre-binarized equivalent must yield identical panels. A blurred
    mask (the previous behavior) would let the semi-transparent border leak into
    ``TM_CCOEFF_NORMED`` and diverge between the two.
    """
    template = synthetic_frame[10:50, 10:50].copy()
    soft = np.full((40, 40), 100, dtype=np.uint8)  # semi-transparent border
    soft[10:30, 10:30] = 255  # opaque center
    hard = np.where(soft >= 128, 255, 0).astype(np.uint8)

    soft_panels = screenspace_preview.build_panels(
        synthetic_frame,
        None,
        None,
        "template",
        {"template_image": template, "template_mask": soft},
    )
    hard_panels = screenspace_preview.build_panels(
        synthetic_frame,
        None,
        None,
        "template",
        {"template_image": template, "template_mask": hard},
    )
    assert len(soft_panels) == len(hard_panels) == 3
    for soft_panel, hard_panel in zip(soft_panels, hard_panels, strict=True):
        assert np.array_equal(soft_panel["image"], hard_panel["image"])


def test_overlay_multitool_inherits_first_step(
    synthetic_frame: np.ndarray, region: dict[str, int]
) -> None:
    params = {"steps": [{"type": "scene", "parameters": {}}]}
    img = screenspace_preview.build_overlay_layer(
        synthetic_frame, None, region, "multitool", "edges", params
    )
    assert img is not None
    assert img.shape[:2] == (region["h"], region["w"])


def test_overlay_layer_scope_helper() -> None:
    assert screenspace_preview.overlay_layer_scope("change", "mask") == "region"
    assert (
        screenspace_preview.overlay_layer_scope("template", "match_heatmap") == "frame"
    )
    assert screenspace_preview.overlay_layer_scope("timelapse", "anything") is None
    assert screenspace_preview.overlay_layer_scope("change", "not_a_layer") is None


# ---- Drawing-primitive scaling ----
#
# Region-scope overlay layers are returned at native region resolution and
# the browser scales them down to fit the display rect. So drawing primitives
# (Flow arrows, Canny edges) must scale with the source region's pixel size,
# otherwise they shrink to invisible widths on full-frame views of large
# videos. These tests assert that primitives grow in absolute pixel count
# when the region grows — a proxy for "arrows / edges actually got bigger".


def _arrow_pixel_count(img: np.ndarray) -> int:
    """Count colored arrow pixels.

    Arrows are magnitude-colored (JET), so match any saturated pixel: the
    gray-frame background has R==G==B (zero channel spread), whereas an arrow's
    color has a wide spread between its max and min channel.
    """
    b, g, r = cv2.split(img.astype(np.int16))
    spread = np.maximum(np.maximum(b, g), r) - np.minimum(np.minimum(b, g), r)
    return int((spread > 40).sum())


def test_overlay_flow_arrow_scales_with_region() -> None:
    """Larger flow regions produce visibly larger arrows.

    With the previous hardcoded ``scale=4.0`` and ``thickness=1``, both region
    sizes drew identically-sized arrows; with proportional scaling the larger
    region's arrows are both longer (per grid cell) and thicker.
    """
    rng = np.random.default_rng(42)
    frame_h, frame_w = 900, 700
    base = rng.integers(0, 256, (frame_h, frame_w, 3), dtype=np.uint8)
    prev_full = base
    # Horizontal shift produces a strong, uniform optical-flow signal.
    curr_full = np.roll(base, shift=3, axis=1)

    small_region = {"x": 50, "y": 50, "w": 150, "h": 200}
    large_region = {"x": 50, "y": 50, "w": 600, "h": 800}

    small = screenspace_preview.build_overlay_layer(
        curr_full, prev_full, small_region, "flow", "flow_vectors", {}
    )
    large = screenspace_preview.build_overlay_layer(
        curr_full, prev_full, large_region, "flow", "flow_vectors", {}
    )
    assert small is not None and large is not None
    assert small.shape[:2] == (small_region["h"], small_region["w"])
    assert large.shape[:2] == (large_region["h"], large_region["w"])

    small_arrows = _arrow_pixel_count(small)
    large_arrows = _arrow_pixel_count(large)
    assert small_arrows > 0, "small region produced no arrows"
    assert large_arrows > small_arrows * 4, (
        f"larger region arrows should occupy substantially more pixels "
        f"(small={small_arrows}, large={large_arrows})"
    )


def test_overlay_scene_edges_thicken_with_region() -> None:
    """Larger scene/edges regions produce visibly thicker Canny edges.

    Canny output is 1-px regardless of source size; without proportional
    dilation, edges become hairlines when the browser scales a large region
    down to display size.
    """
    frame_h, frame_w = 900, 700
    frame = np.zeros((frame_h, frame_w, 3), dtype=np.uint8)
    # Horizontal stripe pattern — uniform edge density per unit area.
    for y in range(0, frame_h, 30):
        frame[y : y + 15, :] = 255

    small_region = {"x": 50, "y": 50, "w": 150, "h": 200}
    large_region = {"x": 50, "y": 50, "w": 600, "h": 800}

    small = screenspace_preview.build_overlay_layer(
        frame, None, small_region, "scene", "edges", {}
    )
    large = screenspace_preview.build_overlay_layer(
        frame, None, large_region, "scene", "edges", {}
    )
    assert small is not None and large is not None

    def edge_density(img: np.ndarray) -> float:
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        return float((gray > 0).sum()) / (gray.shape[0] * gray.shape[1])

    small_density = edge_density(small)
    large_density = edge_density(large)
    assert small_density > 0
    assert large_density > small_density * 1.5, (
        f"larger region edges should be substantially denser due to dilation "
        f"(small={small_density:.3f}, large={large_density:.3f})"
    )


def test_boundary_previews_the_phash_grid(
    synthetic_frame: np.ndarray, region: dict[str, int]
) -> None:
    """Boundary is a valid task type; it shows the same bits pHash compares."""
    boundary = screenspace_preview.build_panels(
        synthetic_frame, None, region, "boundary", {}
    )
    inactivity = screenspace_preview.build_panels(
        synthetic_frame, None, region, "inactivity", {}
    )
    assert [p["label"] for p in boundary] == [p["label"] for p in inactivity]
    assert np.array_equal(boundary[1]["image"], inactivity[1]["image"])
