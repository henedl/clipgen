"""Screenspace analysis tools (strategy registry) + per-frame dispatch.

Each tool is a small class wrapping the module-level ``scan_*`` function (kept
standalone so tests can monkeypatch them). Two dispatch points look a tool up in
``TOOLS`` and delegate: :func:`check_frame_for_tool` (single-frame, used by the
multitool chainer and pin calibration) and ``ScreenspaceWorker._dispatch``
(full-video scan).

The one tools->multitool edge (``MultitoolTool.scan`` -> ``scan_multitool``) is a
function-local import, keeping the module graph acyclic.
"""

import copy
import functools
import math
from collections.abc import Callable
from pathlib import Path
from typing import Any, ClassVar

import cv2
import numpy as np

import config
import utils
from screenspace_primitives import (
    _frame_edge_map,
    _mask_corr_outside_window,
    _match_template_prepared,
    _prepare_shape_reference,
    _prepare_template,
    _scale_template,
    _template_corr_window,
    _template_correlation_map,
    _template_is_evaluable,
    average_color_hsv,
    blur_gray,
    color_matches,
    color_present,
    compare_scene_fingerprints,
    compute_frame_diff_gray,
    compute_optical_flow,
    compute_phash,
    compute_scene_fingerprint,
    extract_region,
    filter_matches_by_region_mask,
    hsv_distance,
    match_count_ok,
    mask_points_key,
    match_shape,
    max_cell_diff,
    region_mask_for,
    region_search_window,
    regions_are_similar,
    saliency_kwargs_from_params,
)
from screenspace_ocr import (
    _OCR_LANG_TO_MODEL,
    _VALID_OPERATORS,
    _ocr_input_size,
    _ocr_region_readings,
    _resolve_ocr_model,
    _score_numbers_readings,
    _score_text_readings,
    explain_numbers_readings,
    explain_text_readings,
    ocr_languages,
)
from screenspace_scans import (
    generate_timelapse,
    scan_attention,
    scan_boundaries,
    scan_changes,
    scan_color,
    scan_flow,
    scan_inactivity,
    scan_numbers,
    scan_scene,
    scan_shape,
    scan_similarity,
    scan_template,
    scan_text,
)


def _extract_confidence(tool_type: str, result: dict[str, Any]) -> float:
    """Extract a normalized [0, 1] confidence from a tool-specific result dict."""
    if tool_type == "color":
        return result.get("_confidence", 1.0)
    if tool_type == "change":
        return min(result.get("magnitude", 0.0), 1.0)
    if tool_type == "similarity":
        return result.get("score", 0.0)
    if tool_type == "text":
        return result.get("confidence", 0.0)
    if tool_type == "numbers":
        return result.get("confidence", 1.0)
    if tool_type in {"template", "shape"}:
        return result.get("best_score", 0.0)
    if tool_type == "flow":
        return min(result.get("magnitude", 0.0) / 10.0, 1.0)
    if tool_type == "scene":
        return result.get("score", 0.0)
    if tool_type == "multitool":
        return result.get("min_confidence", 0.0)
    if tool_type == "inactivity":
        if "_confidence" in result:
            return float(result["_confidence"])
        return min(result.get("duration", 0.0) / 30.0, 1.0)
    if tool_type == "boundary":
        if "_confidence" in result:
            return float(result["_confidence"])
        thr = config.SCREENSPACE_BOUNDARY_PHASH_THRESHOLD
        dist = result.get("distance", 0.0)
        if thr <= 0:
            return 1.0
        return max(0.0, min((dist - thr) / float(thr), 1.0))
    if tool_type == "attention":
        # Shift events carry _confidence; backfilled/raw samples fall back to
        # the peak strength.
        return float(result.get("_confidence", result.get("peak_value", 1.0)))
    return 1.0


# ---------------------------------------------------------------------------
# Per-frame memoization (multitool chains)
# ---------------------------------------------------------------------------
#
# scan_multitool passes per-frame cache/prev_cache; None disables memoization.

_MISSING = object()


def _region_key(prefix: str, region: dict[str, Any]) -> tuple[Any, ...]:
    """Cache key scoped to a region's pixel rect (steps may use distinct regions).

    Includes the shaped-region polygon so two steps sharing a bbox but not a
    shape never collide on masked values (mask, fingerprint, OCR readings).
    """
    return (
        prefix,
        region.get("x"),
        region.get("y"),
        region.get("w"),
        region.get("h"),
        mask_points_key(region.get("mask_points")),
    )


# Memo key for a scan-long dict of OCR reads: {ocr key: (gray crop, readings)}.
SCAN_READS = "scan_reads"


def _memo(
    cache: dict[Any, Any] | None, key: tuple[Any, ...], compute: Callable[[], Any]
) -> Any:
    """Return ``cache[key]``, computing and storing it on miss. ``None`` cache = no memo."""
    if cache is None:
        return compute()
    value = cache.get(key, _MISSING)
    if value is _MISSING:
        value = compute()
        cache[key] = value
    return value


def _cached_crop(
    cache: dict[Any, Any] | None, frame: np.ndarray, region: dict[str, int]
) -> np.ndarray:
    """Region crop of *frame*, memoized on *cache* (shared across chain steps)."""
    return _memo(
        cache, _region_key("crop", region), lambda: extract_region(frame, region)
    )


@functools.lru_cache(maxsize=64)
def _mask_raster_cached(
    points_key: tuple[Any, ...], h: int, w: int
) -> np.ndarray | None:
    """Rasterized shaped-region mask, cached across frames (shape + size constant)."""
    return region_mask_for({"mask_points": points_key}, h, w)


def _cached_mask(
    cache: dict[Any, Any] | None, frame: np.ndarray, region: dict[str, Any]
) -> np.ndarray | None:
    """Shaped-region mask at the cached crop's size, cached across frames.

    ``None`` for rect regions, so masked tools can pass the value straight to
    the primitives' optional ``mask`` params. The per-frame memo dict is fresh
    each frame, so the raster lives in :func:`_mask_raster_cached` instead —
    the polygon and crop size never change mid-scan. Callers must not mutate.
    """
    points = region.get("mask_points")
    if not points:
        return None
    crop = _cached_crop(cache, frame, region)
    return _mask_raster_cached(mask_points_key(points), *crop.shape[:2])


def _cached_gray(
    cache: dict[Any, Any] | None, frame: np.ndarray, region: dict[str, int]
) -> np.ndarray:
    """Grayscale of the region crop, memoized on *cache* (reuses the cached crop)."""
    return _memo(
        cache,
        _region_key("gray", region),
        lambda: cv2.cvtColor(_cached_crop(cache, frame, region), cv2.COLOR_BGR2GRAY),
    )


def _cached_blur_gray(
    cache: dict[Any, Any] | None, frame: np.ndarray, region: dict[str, int]
) -> np.ndarray:
    """``blur_gray`` of the region crop, memoized on *cache* (reuses the crop).

    The multitool dispatcher rolls this frame's memo dict forward as the next
    frame's ``prev_cache``, so ChangeTool's previous-side blur+grayscale is a
    dict hit rather than a recompute.
    """
    return _memo(
        cache,
        _region_key("blurgray", region),
        lambda: blur_gray(_cached_crop(cache, frame, region)),
    )


def _cached_phash(
    cache: dict[Any, Any] | None, frame: np.ndarray, region: dict[str, int]
) -> "Any":
    """Perceptual hash of the region crop, memoized on *cache* (reuses the crop)."""
    return _memo(
        cache,
        _region_key("phash", region),
        lambda: compute_phash(_cached_crop(cache, frame, region)),
    )


def _cached_ocr(
    cache: dict[Any, Any] | None,
    frame: np.ndarray,
    region: dict[str, Any],
    *,
    languages: list[str],
    preprocess: bool,
) -> list[Any]:
    """OCR readings for the region crop, memoized on *cache*.

    Keyed by ``(region, languages, preprocess)`` so identical OCR calls dedup.
    Text and Numbers steps on one region deliberately share readings: the
    engine has no per-tool recognition mode, and every tool difference
    (fuzzy match, numeric operators, integers_only) is applied at scoring time.
    A multitool scan also seeds ``cache[SCAN_READS]``: the last crop read per key
    and its readings, reused while the crop stays static.
    """
    langs = tuple(languages)
    key = _region_key("ocr", region) + (langs, preprocess)
    last_reads = cache.get(SCAN_READS) if cache is not None else None

    def _read() -> list[Any]:
        gray = None
        if last_reads is not None:
            gray = _cached_gray(cache, frame, region)
            last = last_reads.get(key)
            if last and max_cell_diff(last[0], gray) < (
                config.SCREENSPACE_STATIC_FRAME_SKIP_THRESHOLD
            ):
                return last[1]
        readings = _ocr_region_readings(
            _cached_crop(cache, frame, region),
            languages=list(langs),
            preprocess=preprocess,
            mask_points=region.get("mask_points"),
        )
        if last_reads is not None:
            # Only a real read moves the baseline, so slow drift still re-reads.
            last_reads[key] = (gray, readings)
        return readings

    return _memo(cache, key, _read)


def _halve_reference(
    img: np.ndarray, mask: np.ndarray | None
) -> tuple[np.ndarray, np.ndarray | None]:
    """Fast-scan halving of a reference image and its optional mask."""
    h, w = img.shape[:2]
    nw, nh = w // 2, h // 2
    if nw <= 0 or nh <= 0:
        return img, mask
    img = cv2.resize(img, (nw, nh), interpolation=cv2.INTER_AREA)
    if mask is not None:
        mask = cv2.resize(mask, (nw, nh), interpolation=cv2.INTER_AREA)
    return img, mask


def check_frame_for_tool(
    frame: np.ndarray,
    prev_frame: np.ndarray | None,
    region: dict[str, int],
    tool_type: str,
    parameters: dict[str, Any],
    cache: dict[Any, Any] | None = None,
    prev_cache: dict[Any, Any] | None = None,
) -> tuple[bool, dict[str, Any] | None]:
    """Evaluate whether a single frame passes a tool's criteria.

    Used by :func:`scan_multitool` for steps 1+ in the chain. Returns
    ``(passed, result_dict)``, the dict carrying tool-specific metadata on a pass
    and ``None`` otherwise.

    **change** and **flow** require *prev_frame* (the frame immediately before
    the candidate timestamp); a ``None`` there skips the check as ``(False, None)``.

    ``cache`` / ``prev_cache`` are optional per-frame memo dicts letting chained
    steps that share a region reuse crop/gray/phash/OCR work; ``None`` (the
    calibration path) disables memoization.

    Degenerate regions (width or height ≤ 0, e.g. a 1-px user draw rounded
    to zero pixels on a small preview) are treated as a non-match here so
    downstream cv2 ops never see empty arrays.  Template and shape are exempt:
    they match against the full frame and ignore ``region``, so an uploaded
    reference with no region (zero-size region_coords) is valid — mirrors
    :func:`score_frame_for_tool`.
    """
    if tool_type not in ("template", "shape") and (
        region.get("w", 0) <= 0 or region.get("h", 0) <= 0
    ):
        return False, None
    tool = TOOLS.get(tool_type)
    if tool is None:
        return False, None
    return tool.check_frame(frame, prev_frame, region, parameters, cache, prev_cache)


def _score_result(
    score_key: str, passed: bool, detail: dict[str, Any] | None
) -> dict[str, Any]:
    """Wrap a ``check_frame``-style ``(passed, detail)`` into a calibration score.

    Reads the threshold-independent scalar at ``detail[score_key]``. Returns a
    ``not_evaluable`` status when the frame could not be scored (missing detail,
    empty/missing score key, or a non-finite scalar from numpy/OpenCV).
    """
    if detail is None or not score_key:
        return {"status": "not_evaluable"}
    raw = detail.get(score_key)
    if raw is None:
        return {"status": "not_evaluable"}
    score = float(raw)
    if not math.isfinite(score):
        return {"status": "not_evaluable"}
    return {"status": "ok", "score": score, "passed": bool(passed), "detail": detail}


def score_frame_for_tool(
    tool_type: str,
    frame: np.ndarray,
    prev_frame: np.ndarray | None,
    region: dict[str, int],
    params: dict[str, Any],
    *,
    ocr_reader: "Callable[[str, dict[str, int], dict[str, Any]], list[Any]] | None" = None,
) -> dict[str, Any]:
    """Score a single frame against one tool's parameters for pin calibration.

    Mirrors :func:`check_frame_for_tool` but returns the threshold-independent
    scalar (``{status, score, passed, detail}``) instead of a boolean. Degenerate
    regions and unknown / non-scorable tools (timelapse, multitool) return
    ``not_evaluable``.

    ``ocr_reader`` (text/numbers only) supplies cached OCR readings keyed per
    pin so fuzzy/confidence changes re-score without re-running OCR; when absent
    the tool runs OCR live through its ``check_frame``.
    """
    # Template and shape ignore region; every other tool crops, and empty crops break cv2.
    if tool_type not in ("template", "shape") and (
        region.get("w", 0) <= 0 or region.get("h", 0) <= 0
    ):
        return {"status": "not_evaluable"}
    tool = TOOLS.get(tool_type)
    if tool is None or not tool.score_key:
        return {"status": "not_evaluable"}
    if ocr_reader is not None and tool_type in ("text", "numbers"):
        if tool_type == "text" and not params.get("search_string", ""):
            return {"status": "not_evaluable"}
        readings = ocr_reader(tool_type, region, params)
        if tool_type == "text":
            passed, detail = _score_text_readings(readings, params)
        else:
            passed, detail = _score_numbers_readings(readings, params)
        return _score_result(tool.score_key, passed, detail)
    passed, detail = tool.check_frame(frame, prev_frame, region, params)
    return _score_result(tool.score_key, passed, detail)


def readout_frame_for_tool(
    tool_type: str,
    frame: np.ndarray,
    prev_frame: np.ndarray | None,
    region: dict[str, int],
    params: dict[str, Any],
    *,
    ocr_reader: "Callable[[str, dict[str, int], dict[str, Any]], list[Any]] | None" = None,
) -> dict[str, Any]:
    """Score one frame and attach the measured ``facts`` behind the score.

    Backs the Preview readout: :func:`score_frame_for_tool`'s result, plus
    whatever the tool's ``explain_frame`` measured (every OCR line, the mean
    color). Kept off the scan path so results and manifests do not grow.
    """
    result = score_frame_for_tool(
        tool_type, frame, prev_frame, region, params, ocr_reader=ocr_reader
    )
    tool = TOOLS.get(tool_type)
    # Template and shape search the whole frame; every other tool needs a crop.
    degenerate = tool_type not in ("template", "shape") and (
        region.get("w", 0) <= 0 or region.get("h", 0) <= 0
    )
    if tool is None or degenerate:
        return result
    facts = tool.explain_frame(frame, region, params, result, ocr_reader)
    return {**result, "facts": facts} if facts else result


def _region_pixel_count(frame: np.ndarray, region: dict[str, Any]) -> int:
    """Pixels a masked tool measures: the polygon's, else the whole rect's."""
    mask = _cached_mask(None, frame, region)
    if mask is not None and np.any(mask):
        return int(np.count_nonzero(mask))
    h, w = extract_region(frame, region).shape[:2]
    return h * w


def _explain_ocr_frame(
    explain: Callable[..., list[dict[str, Any]]],
    tool_type: str,
    frame: np.ndarray,
    region: dict[str, Any],
    params: dict[str, Any],
    ocr_reader: "Callable[..., list[Any]] | None",
) -> dict[str, Any]:
    """Explain every OCR reading in the region, from cached or live readings."""
    preprocess = bool(params.get("ocr_preprocess", False))
    if ocr_reader is not None:
        readings = ocr_reader(tool_type, region, params)
    else:
        readings = _cached_ocr(
            None,
            frame,
            region,
            languages=ocr_languages(params),
            preprocess=preprocess,
        )
    h, w = extract_region(frame, region).shape[:2]
    size = _ocr_input_size(w, h) if preprocess else (w, h)
    rows = explain(readings, params, size)
    # Boxes arrive as fractions of the crop; the frame overlay wants frame fractions.
    fh, fw = frame.shape[:2]
    ox, oy = max(int(region.get("x", 0)), 0), max(int(region.get("y", 0)), 0)
    for row in rows:
        x0, y0, x1, y1 = row["box"]
        row["box"] = [
            round((ox + x0 * w) / fw, 4),
            round((oy + y0 * h) / fh, 4),
            round((ox + x1 * w) / fw, 4),
            round((oy + y1 * h) / fh, 4),
        ]
    return {"readings": rows}


# Near-miss boxes: matches down to this share of the threshold, best few only.
_NEAR_MISS_RATIO = 0.75
_NEAR_MISS_LIMIT = 5


def _match_boxes(
    matches: list[dict[str, Any]], threshold: float, frame: np.ndarray
) -> list[dict[str, Any]]:
    """Match rects as frame fractions; ``hit`` marks scores at or over *threshold*."""
    fh, fw = frame.shape[:2]
    ranked = sorted(matches, key=lambda m: m["score"], reverse=True)
    hits = [m for m in ranked if m["score"] >= threshold]
    near = [m for m in ranked if m["score"] < threshold][:_NEAR_MISS_LIMIT]
    return [
        {
            "box": [
                round(m["x"] / fw, 4),
                round(m["y"] / fh, 4),
                round((m["x"] + m["w"]) / fw, 4),
                round((m["y"] + m["h"]) / fh, 4),
            ],
            "score": round(m["score"], 4),
            "hit": m["score"] >= threshold,
        }
        for m in hits + near
    ]


# JSON-Schema fragments for task parameters; "*_setting" keys name config values.
_SHARED_PARAM_SCHEMA: dict[str, dict[str, Any]] = {
    "interval": {
        "type": "number",
        "exclusiveMinimum": 0,
        "description": "Seconds between sampled frames.",
    },
    "start_seconds": {
        "type": "number",
        "minimum": 0,
        "default": 0,
        "description": "Scan start, in video seconds.",
    },
    "end_seconds": {
        "type": "number",
        "exclusiveMinimum": 0,
        "description": "Scan end, in video seconds; omit for the whole video.",
    },
    "event_label": {
        "type": "string",
        "description": "Label for the events this scan creates.",
    },
    "detect_first": {
        "type": "boolean",
        "default": False,
        "description": "Stop at the first match.",
    },
}
_FAST_SCAN_PARAM: dict[str, Any] = {
    "type": "string",
    "enum": ["normal", "fast"],
    "default": "normal",
    "description": "Fast trades accuracy for speed.",
}
_MIN_HOLD_PARAM: dict[str, Any] = {
    "type": "number",
    "minimum": 0,
    "maximum_setting": "SCREENSPACE_MIN_HOLD_MAX_SECONDS",
    "default": 0,
    "description": "Seconds a match must last before it counts.",
}
_REFERENCE_PARAM: dict[str, Any] = {
    "type": "number",
    "minimum": 0,
    "description": "Video second of the reference frame.",
}
_REFERENCE_REGION_PARAM: dict[str, Any] = {
    "type": "string",
    "description": "Region to cut the reference from; defaults to the scan region.",
}
_MATCH_RANGE_PARAMS: dict[str, dict[str, Any]] = {
    "min_matches": {
        "type": "integer",
        "minimum": 1,
        "default": 1,
        "description": "Fewest matches a frame needs.",
    },
    "max_matches": {
        "type": "integer",
        "minimum": 0,
        "default": 0,
        "description": "Most matches a frame may hold; 0 means no cap.",
    },
}
_OCR_PARAMS: dict[str, dict[str, Any]] = {
    "ocr_confidence_threshold": {
        "type": "number",
        "minimum": 0,
        "maximum": 1,
        "default_setting": "SCREENSPACE_OCR_MIN_CONFIDENCE",
        "description": "Lowest OCR confidence a line needs.",
    },
    "ocr_preprocess": {
        "type": "boolean",
        "default": False,
        "description": "Upscale and sharpen small text before reading.",
    },
    "languages": {
        "type": "array",
        "minItems": 1,
        "items": {"type": "string", "enum": list(_OCR_LANG_TO_MODEL)},
        "default": ["en"],
        "description": "Languages to read; include any Chinese or Japanese on screen.",
    },
    "min_hold": _MIN_HOLD_PARAM,
}


# Panel facts served by /api/tools, in control units (scale: 1.0 → 100).
_SHARED_PARAM_UI: dict[str, dict[str, Any]] = {
    "interval": {"label": "Interval", "min": 0.5, "max": 60, "step": 0.5},
    "event_label": {"label": "Event label"},
    "detect_first": {"label": "Detect first", "default": False, "advanced": True},
}
_MATCH_RANGE_UI: dict[str, dict[str, Any]] = {
    "min_matches": {
        "label": "Min matches",
        "control": "number",
        "max": 99,
        "advanced": True,
    },
    "max_matches": {
        "label": "Max matches",
        "control": "number",
        "max": 99,
        "hint": "per frame (0 = no limit)",
        "advanced": True,
    },
}
_SHAPE_SCALE_UI: dict[str, Any] = {
    "min": 25,
    "max": 400,
    "step": 5,
    "scale": 100,
    "unit": "%",
}
_WEIGHT_UI: dict[str, Any] = {"min": 0, "max": 2, "step": 0.05, "advanced": True}
_MIN_HOLD_UI: dict[str, Any] = {
    "label": "Must last (s)",
    "control": "number",
    "step": 0.5,
    "help": "Ignore matches shorter than this; 0 keeps every match",
}


def _hsv_param(description: str) -> dict[str, Any]:
    """Schema for an OpenCV HSV triple."""
    return {
        "type": "object",
        "description": description,
        "properties": {
            "h": {"type": "number", "minimum": 0, "maximum": 180},
            "s": {"type": "number", "minimum": 0, "maximum": 255},
            "v": {"type": "number", "minimum": 0, "maximum": 255},
        },
        "required": ["h", "s", "v"],
    }


class AnalysisTool:
    """Base class for screenspace analysis tools.

    Subclasses set ``name`` and override ``check_frame`` (for multitool
    chaining) and/or ``scan`` (for the full-video sweep). The dispatch
    layer reads ``fast_scan_region_dim`` / ``supports_fast_scan`` /
    ``fast_scan_extra_opts`` to build the shared ``fast_opts`` payload.
    """

    name: ClassVar[str] = ""
    # Display name; empty means the capitalized ``name``.
    label: ClassVar[str] = ""
    # Fast-scan max region dimension (max_region_dim to the frame extractor); 0 = no downscale.
    fast_scan_region_dim: ClassVar[int] = 0
    # False opts out of fast scan (timelapse has its own sample_interval).
    supports_fast_scan: ClassVar[bool] = True
    # Extra keys merged into ``fast_opts`` (e.g. ``{"template_downscale": True}``).
    fast_scan_extra_opts: ClassVar[dict[str, Any]] = {}
    # Detail key of the threshold-independent calibration scalar; empty means not calibratable.
    score_key: ClassVar[str] = ""
    # scan_<x> name, resolved via globals() per call so test monkeypatches apply. Empty: subclass overrides scan.
    scan_fn_name: ClassVar[str] = ""
    # Tool-specific scan kwargs, forwarded as ``params.get(key, default)``.
    scan_defaults: ClassVar[dict[str, Any]] = {}
    # Sampling interval when ``params`` carries none (the OCR tools use 2.0).
    scan_interval_default: ClassVar[float] = 0
    # Client-facing facts served by /api/tools; the frontend derives pickers from them.
    fast_scan_description: ClassVar[str] = ""
    # The results pane offers a certainty cutoff; not the same as score_key.
    has_confidence: ClassVar[bool] = False
    # (upload body key, image param, mask param) for reference-image tools.
    reference: ClassVar[tuple[str, str, str] | None] = None
    # Param that receives the region cut from the reference frame.
    reference_region_param: ClassVar[str] = ""
    # Temporal-pair tools preview against a prior frame; the setting names the gap.
    needs_prev_frame: ClassVar[bool] = False
    prev_gap_setting: ClassVar[str] = ""
    # Preview query args copied into params as floats.
    preview_float_args: ClassVar[tuple[str, ...]] = ()
    # Preview query args as (arg, param, kind) with kind int | float | bool.
    preview_args: ClassVar[tuple[tuple[str, str, str], ...]] = ()
    # Runs a learned model (OCR); the AI switch blocks it.
    uses_ai: ClassVar[bool] = False
    # JSON-Schema properties for the task parameters; empty means undescribed.
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {}
    # Panel facts per param: label, help, bounds, display, advanced. See _SHARED_PARAM_UI.
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {}
    required_params: ClassVar[tuple[str, ...]] = ()
    # scan_defaults keys the server fills in; clients never send them.
    internal_params: ClassVar[tuple[str, ...]] = ()
    shared_params: ClassVar[tuple[str, ...]] = tuple(_SHARED_PARAM_SCHEMA)
    # Setting behind the sampling interval when scan_interval_default is 0.
    interval_setting: ClassVar[str] = "SCREENSPACE_DEFAULT_INTERVAL"
    # Scan kwarg that takes min_hold as samples: a collapsing buffer or a run gate.
    hold_kwarg: ClassVar[str] = "require_consecutive"

    def check_frame(
        self,
        frame: np.ndarray,
        prev_frame: np.ndarray | None,
        region: dict[str, int],
        params: dict[str, Any],
        cache: dict[Any, Any] | None = None,
        prev_cache: dict[Any, Any] | None = None,
    ) -> tuple[bool, dict[str, Any] | None]:
        """Evaluate a single frame for use in a multitool chain step.

        ``cache`` / ``prev_cache`` are optional per-frame memo dicts (see
        :func:`check_frame_for_tool`); subclasses that crop a region route through
        the ``_cached_*`` helpers so chained steps sharing a region reuse the work.

        Default: tool not supported as a multitool step.
        """
        return False, None

    def explain_frame(
        self,
        frame: np.ndarray,
        region: dict[str, Any],
        params: dict[str, Any],
        score: dict[str, Any],
        ocr_reader: "Callable[..., list[Any]] | None" = None,
    ) -> dict[str, Any]:
        """Measured facts behind one frame's score, for the Preview readout.

        Default: none. *score* is :func:`score_frame_for_tool`'s result, so a
        tool can reuse a scalar it already computed.
        """
        return {}

    def _scan_kwargs(self, params: dict[str, Any]) -> dict[str, Any]:
        """Tool-specific kwargs for the scan function, from ``scan_defaults``.

        Subclasses override to post-process (or-expression defaults, config
        reads, saliency merges). Dict-valued defaults are copied so a callee
        can never mutate the shared ClassVar.
        """
        kwargs: dict[str, Any] = {}
        for key, default in self.scan_defaults.items():
            value = params.get(key, default)
            if value is default and isinstance(default, dict):
                value = dict(default)
            kwargs[key] = value
        if "min_hold" in self.param_schema:
            kwargs[self.hold_kwarg] = self._hold_samples(params)
        return kwargs

    def _hold_samples(self, params: dict[str, Any]) -> int:
        """``min_hold`` seconds as consecutive samples at this task's interval."""
        hold = float(params.get("min_hold") or 0)
        if hold <= 0:
            return 1
        interval = float(
            params.get("interval")
            or self.scan_interval_default
            or getattr(config, self.interval_setting)
        )
        return max(1, math.ceil(hold / interval - 1e-9))

    def skips_static(self, params: dict[str, Any]) -> bool:
        """Whether fast scan may drop unchanged frames before the callback.

        A held run needs every sample, so a ``min_hold`` above one sample keeps them.
        """
        return self._hold_samples(params) <= 1

    def _prepare_scan(
        self, params: dict[str, Any], fast_opts: dict[str, Any] | None
    ) -> dict[str, Any] | None:
        """Pre-dispatch hook: validate *params* (raise ValueError) or adjust *fast_opts*."""
        return fast_opts

    def scan(
        self,
        video_path: str,
        region: dict[str, int],
        params: dict[str, Any],
        *,
        task_id: str,
        scan_mode: str,
        on_progress: Callable[[float], None],
        cancel_flag: Callable[[], bool],
        on_result: Callable[[dict[str, Any]], None] | None,
        fast_opts: dict[str, Any] | None,
    ) -> Any:
        """Run a full-video scan.

        Declarative dispatch: forwards the common tail plus ``_scan_kwargs``
        to the module-global named by ``scan_fn_name``. Tools whose scan
        differs structurally (template's downscale, timelapse's output file,
        multitool's chaining) override this outright.
        """
        fast_opts = self._prepare_scan(params, fast_opts)
        if not self.scan_fn_name:
            raise NotImplementedError
        scan_fn = globals()[self.scan_fn_name]
        return scan_fn(
            video_path,
            region,
            interval_seconds=params.get("interval") or self.scan_interval_default,
            start_seconds=params.get("start_seconds", 0.0),
            end_seconds=params.get("end_seconds"),
            on_progress=on_progress,
            cancel_flag=cancel_flag,
            on_result=on_result,
            fast_opts=fast_opts,
            **self._scan_kwargs(params),
        )


class ColorTool(AnalysisTool):
    name = "color"
    hold_kwarg = "min_run"
    fast_scan_description = "Lower resolution"
    preview_float_args = ("h", "s", "v")
    fast_scan_region_dim = 32
    score_key = "_confidence"
    scan_fn_name = "scan_color"
    scan_defaults: ClassVar[dict[str, Any]] = {
        "target_color": {"h": 0, "s": 0, "v": 0},
        "tolerance": {"h": 10, "s": 50, "v": 50},
        "color_mode": "average",
        "min_coverage": 0.0,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "target_color": _hsv_param("Color to find, in OpenCV HSV."),
        "tolerance": {
            **_hsv_param("Allowed distance from the target, per channel."),
            "default": {"h": 10, "s": 50, "v": 50},
        },
        "color_mode": {
            "type": "string",
            "enum": ["average", "presence"],
            "default": "average",
            "description": "Match the region's average color, or the color anywhere in it.",
        },
        "min_coverage": {
            "type": "number",
            "minimum": 0,
            "maximum": 1,
            "default": 0,
            "description": "Presence mode: smallest matching share of the region.",
        },
        "min_hold": _MIN_HOLD_PARAM,
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "target_color": {
            "label": "Hex color",
            "help": "Target color; pick it from the frame",
        },
        "tolerance": {
            "label": "Tolerance",
            "help": "How far from the target color still counts",
        },
        "color_mode": {"label": "Mode"},
        "min_coverage": {"label": "Min area %", "scale": 100, "default": 0.01},
        "min_hold": _MIN_HOLD_UI,
    }
    required_params = ("target_color",)

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        pixels = _cached_crop(cache, frame, region)
        mask = _cached_mask(cache, frame, region)
        defaults = self.scan_defaults
        target = params.get("target_color", defaults["target_color"])
        tol = params.get("tolerance", defaults["tolerance"])
        if params.get("color_mode") == "presence":
            coverage = params.get("min_coverage", defaults["min_coverage"])
            matched, conf = color_present(pixels, target, tol, coverage, mask=mask)
        else:
            matched, conf = color_matches(pixels, target, tol, mask=mask)
        return matched, {"_confidence": conf}

    def explain_frame(self, frame, region, params, score, ocr_reader=None):
        defaults = self.scan_defaults
        target = params.get("target_color", defaults["target_color"])
        tol = params.get("tolerance", defaults["tolerance"])
        if params.get("color_mode") == "presence":
            total = _region_pixel_count(frame, region)
            coverage = float(score.get("score") or 0.0)
            return {
                "mode": "presence",
                "coverage": coverage,
                "matched_px": round(coverage * total),
                "region_px": total,
                "min_coverage": params.get("min_coverage", defaults["min_coverage"]),
            }
        mean = average_color_hsv(
            extract_region(frame, region), mask=_cached_mask(None, frame, region)
        )
        return {
            "mode": "average",
            "mean": mean,
            "target": target,
            "distance": hsv_distance(mean, target),
            "tolerance": tol,
        }

    def skips_static(self, params):
        # A held color state spans unchanged frames; dropping them zeroes its duration.
        return False

    def _prepare_scan(self, params, fast_opts):
        # Presence needs full resolution: INTER_AREA downscaling erases small color patches.
        if params.get("color_mode", "average") == "presence":
            return None
        return fast_opts


class ChangeTool(AnalysisTool):
    name = "change"
    fast_scan_description = "Lower resolution, skips unchanged frames"
    has_confidence = True
    needs_prev_frame = True
    preview_args = (("noise", "noise_threshold", "int"),)
    fast_scan_region_dim = 128
    score_key = "magnitude"
    scan_fn_name = "scan_changes"
    scan_defaults: ClassVar[dict[str, Any]] = {
        "threshold": 0,
        "noise_threshold": 0,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "threshold": {
            "type": "number",
            "exclusiveMinimum": 0,
            "maximum": 1,
            "default_setting": "SCREENSPACE_CHANGE_RATIO_THRESHOLD",
            "description": "Smallest share of changed pixels that counts.",
        },
        "noise_threshold": {
            "type": "integer",
            "exclusiveMinimum": 0,
            "maximum": 255,
            "default_setting": "SCREENSPACE_NOISE_THRESHOLD",
            "description": "Per-pixel difference ignored as noise.",
        },
        "min_hold": _MIN_HOLD_PARAM,
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "threshold": {
            "label": "Min change",
            "min": 0.01,
            "max": 0.5,
            "step": 0.01,
            "display": "percent",
        },
        "noise_threshold": {
            "label": "Noise floor",
            "min": 1,
            "max": 100,
            "step": 1,
            "advanced": True,
        },
        "min_hold": _MIN_HOLD_UI,
    }

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        if prev_frame is None:
            return False, None
        threshold = params.get("threshold", config.SCREENSPACE_CHANGE_RATIO_THRESHOLD)
        noise_threshold = params.get(
            "noise_threshold", config.SCREENSPACE_NOISE_THRESHOLD
        )
        mag = compute_frame_diff_gray(
            _cached_blur_gray(prev_cache, prev_frame, region),
            _cached_blur_gray(cache, frame, region),
            noise_threshold,
            mask=_cached_mask(cache, frame, region),
        )
        return mag >= threshold, {"magnitude": round(mag, 4)}

    def explain_frame(self, frame, region, params, score, ocr_reader=None):
        if score.get("status") != "ok":
            return {}
        total = _region_pixel_count(frame, region)
        return {"changed_px": round(score["score"] * total), "region_px": total}


class SimilarityTool(AnalysisTool):
    # Scalar SSIM only; a spatial heatmap needs per-frame ssim_diff_map, so gate it behind phash.
    name = "similarity"
    hold_kwarg = "min_run"
    fast_scan_description = "Lower resolution, skips unchanged frames"
    has_confidence = True
    reference_region_param = "reference_frame"
    fast_scan_region_dim = 128
    score_key = "score"
    scan_fn_name = "scan_similarity"
    scan_defaults: ClassVar[dict[str, Any]] = {
        "reference_frame": None,
        "threshold": 0,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "reference_timestamp": _REFERENCE_PARAM,
        "threshold": {
            "type": "number",
            "exclusiveMinimum": 0,
            "maximum": 1,
            "default_setting": "SCREENSPACE_SSIM_THRESHOLD",
            "description": "Lowest similarity score that counts.",
        },
        "min_hold": _MIN_HOLD_PARAM,
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "reference_timestamp": {
            "label": "Reference",
            "help": "Capture the frame later frames must match",
        },
        "threshold": {
            "label": "Strictness",
            "help": "How close a frame must look; lower allows looser matches",
            "min": 0.5,
            "max": 1,
            "step": 0.01,
            "display": "percent",
        },
        "min_hold": _MIN_HOLD_UI,
    }
    required_params = ("reference_timestamp",)
    internal_params = ("reference_frame",)

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        ref = params.get("reference_frame")
        if ref is None:
            return False, None
        pixels = _cached_crop(cache, frame, region)
        threshold = params.get("threshold", config.SCREENSPACE_SSIM_THRESHOLD)
        is_sim, score = regions_are_similar(pixels, ref, threshold)
        return is_sim, {"score": round(score, 4)}

    def _prepare_scan(self, params, fast_opts):
        # `is None`, not falsy: the reference is an ndarray with ambiguous truthiness.
        if params.get("reference_frame") is None:
            raise ValueError("Similarity scan requires a reference_frame parameter")
        return fast_opts


class TextTool(AnalysisTool):
    name = "text"
    uses_ai = True
    fast_scan_description = "Skips unchanged frames"
    has_confidence = True
    preview_args = (("ocr_preprocess", "ocr_preprocess", "bool"),)
    # Fuzzy match quality, a different axis from _extract_confidence's OCR "confidence"; keep them apart.
    score_key = "fuzzy_ratio"
    scan_fn_name = "scan_text"
    scan_interval_default = 2.0
    scan_defaults: ClassVar[dict[str, Any]] = {
        "search_string": "",
        "fuzzy_threshold": 0,
        "ocr_confidence_threshold": None,
        "ocr_preprocess": False,
        "languages": None,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "search_string": {
            "type": "string",
            "minLength": 1,
            "description": "Text to find.",
        },
        "fuzzy_threshold": {
            "type": "number",
            "exclusiveMinimum": 0,
            "maximum": 1,
            "default_setting": "SCREENSPACE_OCR_FUZZY_THRESHOLD",
            "description": "Lowest fuzzy-match score that counts.",
        },
        "ocr_normalize": {
            "type": "string",
            "enum": ["off", "digits", "letters"],
            "default": "off",
            "description": "Fold look-alike glyphs toward digits or letters.",
        },
        **_OCR_PARAMS,
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "search_string": {
            "label": "Search text",
            "help": "Text to find; small misreads are allowed",
        },
        "fuzzy_threshold": {
            "label": "Text match",
            "help": "How closely the text must match; 100% is exact",
            "min": 0.5,
            "max": 1,
            "step": 0.01,
            "display": "percent",
        },
        "ocr_confidence_threshold": {
            "label": "Min confidence",
            "min": 0,
            "max": 1,
            "step": 0.01,
            "display": "percent",
            "advanced": True,
        },
        "languages": {"label": "Language", "advanced": True},
        "ocr_preprocess": {"label": "Enhance text", "advanced": True},
        "ocr_normalize": {"label": "Fix look-alikes", "advanced": True},
        "min_hold": _MIN_HOLD_UI,
    }
    required_params = ("search_string",)

    def _scan_kwargs(self, params):
        kwargs = super()._scan_kwargs(params)
        # or-expression, not a get-default: an explicit "" must coerce to "off".
        kwargs["ocr_normalize"] = params.get("ocr_normalize") or "off"
        return kwargs

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        if not params.get("search_string", ""):
            return False, None
        readings = _cached_ocr(
            cache,
            frame,
            region,
            languages=ocr_languages(params),
            preprocess=params.get("ocr_preprocess", False),
        )
        return _score_text_readings(readings, params)

    def explain_frame(self, frame, region, params, score, ocr_reader=None):
        return _explain_ocr_frame(
            explain_text_readings, "text", frame, region, params, ocr_reader
        )


class NumbersTool(AnalysisTool):
    name = "numbers"
    uses_ai = True
    fast_scan_description = "Skips unchanged frames"
    has_confidence = True
    preview_args = (("ocr_preprocess", "ocr_preprocess", "bool"),)
    score_key = "confidence"
    scan_fn_name = "scan_numbers"
    scan_interval_default = 2.0
    scan_defaults: ClassVar[dict[str, Any]] = {
        "operator": "gt",
        "target_value": 0,
        "range_min": None,
        "range_max": None,
        "ocr_confidence_threshold": None,
        "ocr_preprocess": False,
        "integers_only": False,
        "languages": None,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "operator": {
            "type": "string",
            "enum": list(_VALID_OPERATORS),
            "description": "Comparison applied to each number read.",
        },
        "target_value": {
            "type": "number",
            "default": 0,
            "description": "Value to compare against; unused by range.",
        },
        "range_min": {"type": "number", "description": "Range operator: lower bound."},
        "range_max": {"type": "number", "description": "Range operator: upper bound."},
        "integers_only": {
            "type": "boolean",
            "default": False,
            "description": "Ignore numbers with a decimal part.",
        },
        **_OCR_PARAMS,
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "operator": {"label": "Operator"},
        # Blank until typed: any default would match on an untouched panel.
        "target_value": {"label": "Target value", "default": None},
        "range_min": {"label": "Range", "help": "Lowest and highest accepted values"},
        "integers_only": {"label": "Whole numbers"},
        "ocr_confidence_threshold": {
            "label": "Min confidence",
            "min": 0,
            "max": 1,
            "step": 0.01,
            "display": "percent",
        },
        "ocr_preprocess": {"label": "Enhance text", "advanced": True},
        "min_hold": _MIN_HOLD_UI,
    }
    required_params = ("operator",)

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        readings = _cached_ocr(
            cache,
            frame,
            region,
            languages=params.get("languages") or ["en"],
            preprocess=params.get("ocr_preprocess", False),
        )
        return _score_numbers_readings(readings, params)

    def explain_frame(self, frame, region, params, score, ocr_reader=None):
        return _explain_ocr_frame(
            explain_numbers_readings, "numbers", frame, region, params, ocr_reader
        )


def _match_range(params: dict[str, Any]) -> tuple[int, int]:
    """A task's (min_matches, max_matches); a zero max means no cap."""
    return int(params.get("min_matches") or 1), int(params.get("max_matches") or 0)


class TemplateTool(AnalysisTool):
    name = "template"
    fast_scan_description = "Downscales template 2\u00d7, skips unchanged frames"
    has_confidence = True
    reference = ("template_image_data", "template_image", "template_mask")
    preview_float_args = ("template_scale",)
    fast_scan_extra_opts: ClassVar[dict[str, Any]] = {"template_downscale": True}
    score_key = "best_score"
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "reference_timestamp": _REFERENCE_PARAM,
        "reference_region": _REFERENCE_REGION_PARAM,
        "threshold": {
            "type": "number",
            "exclusiveMinimum": 0,
            "maximum": 1,
            "default_setting": "SCREENSPACE_TEMPLATE_MATCH_THRESHOLD",
            "description": "Lowest correlation score that counts.",
        },
        "template_scale": {
            "type": "number",
            "minimum_setting": "SCREENSPACE_TEMPLATE_SCALE_MIN",
            "maximum_setting": "SCREENSPACE_TEMPLATE_SCALE_MAX",
            "default": 1.0,
            "description": "Resize factor applied to the template.",
        },
        **_MATCH_RANGE_PARAMS,
        "min_hold": _MIN_HOLD_PARAM,
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "reference_timestamp": {
            "label": "Template",
            "help": "Capture or upload the picture to find",
        },
        "threshold": {
            "label": "Strictness",
            "help": "How closely the picture must match",
            "min": 0.5,
            "max": 1,
            "step": 0.01,
            "display": "percent",
        },
        "template_scale": {
            "label": "Template size",
            "help": "Resize the reference before matching",
            "min": 25,
            "max": 200,
            "step": 5,
            "scale": 100,
            "unit": "%",
            "advanced": True,
        },
        **_MATCH_RANGE_UI,
        "min_hold": _MIN_HOLD_UI,
    }
    required_params = ("reference_timestamp",)

    def _find_matches(self, frame, region, params, threshold):
        """``(peak, matches at or over threshold)``; None when unevaluable.

        ``(-1.0, [])`` is a scored miss: the run window admits no match position.
        """
        template_img = params.get("template_image")
        if template_img is None:
            return None
        # Cache the scaled prep on params so multitool reuses it across frames.
        prepared = params.get("_prepared_template")
        if prepared is None:
            # Calibration and multitool hand native frames: no CV scale.
            scaled_img, scaled_mask = _scale_template(
                template_img,
                params.get("template_mask"),
                float(params.get("template_scale", 1.0)),
                cv_scale=1.0,
            )
            prepared = _prepare_template(scaled_img, scaled_mask)
            params["_prepared_template"] = prepared
        # Peak correlation scores even a miss; the run region (zero-size = anywhere) scopes it.
        window = region_search_window(region)
        origin = (0, 0)
        # A template that cannot be correlated at all is unevaluable, whichever path runs.
        if not _template_is_evaluable(frame, prepared):
            return None
        if window is not None and prepared[1] is None:
            packed = _template_corr_window(frame, prepared, window)
            # None here means the window admits no match position: a scored miss.
            if packed is None:
                return -1.0, []
            corr, x_offset, y_offset = packed
            origin = (x_offset, y_offset)
        else:
            corr = _template_correlation_map(frame, prepared)
            if corr is None:
                return None
        if window is not None and prepared[1] is not None:
            tpl_h, tpl_w = prepared[0].shape[:2]
            corr = _mask_corr_outside_window(corr, tpl_w, tpl_h, window)
            if corr is None:
                return -1.0, []
        peak = float(corr.max())
        if peak < threshold:
            return peak, []
        matches = _match_template_prepared(
            frame,
            prepared,
            threshold,
            config.SCREENSPACE_TEMPLATE_NMS_OVERLAP,
            corr,
            origin=origin,
        )
        # The region polygon filters detections; best_score stays the window peak.
        return peak, filter_matches_by_region_mask(matches, region)

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        # Nothing region-scoped to memoize: template searches the whole frame.
        threshold = params.get("threshold", config.SCREENSPACE_TEMPLATE_MATCH_THRESHOLD)
        found = self._find_matches(frame, region, params, threshold)
        if found is None:
            return False, None
        peak, matches = found
        passed = peak >= threshold and match_count_ok(
            len(matches), *_match_range(params)
        )
        return passed, {"best_score": round(peak, 4), "match_count": len(matches)}

    def explain_frame(self, frame, region, params, score, ocr_reader=None):
        threshold = params.get("threshold", config.SCREENSPACE_TEMPLATE_MATCH_THRESHOLD)
        found = self._find_matches(frame, region, params, threshold * _NEAR_MISS_RATIO)
        if found is None:
            return {}
        return {"boxes": _match_boxes(found[1], threshold, frame)}

    def scan(
        self,
        video_path,
        region,
        params,
        *,
        task_id,
        scan_mode,
        on_progress,
        cancel_flag,
        on_result,
        fast_opts,
    ):
        template_img = params.get("template_image")
        if template_img is None:
            raise ValueError("Template scan requires a template_image parameter")
        tmpl_mask = params.get("template_mask")
        # Fast scan halves template + mask; the template_downscale fast_opts flag halves frames.
        if scan_mode == "fast":
            template_img, tmpl_mask = _halve_reference(template_img, tmpl_mask)
        min_matches, max_matches = _match_range(params)
        return scan_template(
            video_path,
            region,
            template_image=template_img,
            threshold=params.get("threshold", 0),
            interval_seconds=params.get("interval", 0),
            template_mask=tmpl_mask,
            template_scale=float(params.get("template_scale", 1.0)),
            min_matches=min_matches,
            max_matches=max_matches,
            min_run=self._hold_samples(params),
            start_seconds=params.get("start_seconds", 0.0),
            end_seconds=params.get("end_seconds"),
            on_progress=on_progress,
            cancel_flag=cancel_flag,
            on_result=on_result,
            fast_opts=fast_opts,
        )


class ShapeTool(AnalysisTool):
    name = "shape"
    fast_scan_description = (
        "Downscales reference 2\u00d7, skips unchanged frames; thin outlines may vanish"
    )
    has_confidence = True
    reference = ("shape_image_data", "shape_image", "shape_mask")
    preview_float_args = (
        "threshold",
        "scale_min",
        "scale_max",
        "scale_steps",
        "scale_y_min",
        "scale_y_max",
        "scale_y_steps",
    )
    fast_scan_extra_opts: ClassVar[dict[str, Any]] = {"template_downscale": True}
    score_key = "best_score"
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "reference_timestamp": _REFERENCE_PARAM,
        "reference_region": _REFERENCE_REGION_PARAM,
        "threshold": {
            "type": "number",
            "exclusiveMinimum": 0,
            "maximum": 1,
            "default_setting": "SCREENSPACE_SHAPE_MATCH_THRESHOLD",
            "description": "Lowest edge-match score that counts.",
        },
        "scale_min": {
            "type": "number",
            "minimum_setting": "SCREENSPACE_SHAPE_SCALE_LIMIT_MIN",
            "maximum_setting": "SCREENSPACE_SHAPE_SCALE_LIMIT_MAX",
            "default_setting": "SCREENSPACE_SHAPE_SCALE_MIN",
            "description": "Smallest scale tried.",
        },
        "scale_max": {
            "type": "number",
            "minimum_setting": "SCREENSPACE_SHAPE_SCALE_LIMIT_MIN",
            "maximum_setting": "SCREENSPACE_SHAPE_SCALE_LIMIT_MAX",
            "default_setting": "SCREENSPACE_SHAPE_SCALE_MAX",
            "description": "Largest scale tried.",
        },
        "scale_steps": {
            "type": "integer",
            "minimum": 1,
            "maximum_setting": "SCREENSPACE_SHAPE_SCALE_STEPS_MAX",
            "default_setting": "SCREENSPACE_SHAPE_SCALE_STEPS",
            "description": "Scales tried between the two ends.",
        },
        "scale_y_min": {
            "type": "number",
            "minimum_setting": "SCREENSPACE_SHAPE_SCALE_LIMIT_MIN",
            "maximum_setting": "SCREENSPACE_SHAPE_SCALE_LIMIT_MAX",
            "description": "Smallest vertical scale; setting it unlinks the axes.",
        },
        "scale_y_max": {
            "type": "number",
            "minimum_setting": "SCREENSPACE_SHAPE_SCALE_LIMIT_MIN",
            "maximum_setting": "SCREENSPACE_SHAPE_SCALE_LIMIT_MAX",
            "description": "Largest vertical scale.",
        },
        "scale_y_steps": {
            "type": "integer",
            "minimum": 1,
            "maximum_setting": "SCREENSPACE_SHAPE_SCALE_STEPS_MAX",
            "description": "Vertical scales tried.",
        },
        **_MATCH_RANGE_PARAMS,
        "min_hold": _MIN_HOLD_PARAM,
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "reference_timestamp": {
            "label": "Shape",
            "help": "Capture, upload or draw the shape; only its outline counts",
        },
        "threshold": {
            "label": "Strictness",
            "help": "How closely the outline must match",
            "min": 0.3,
            "max": 1,
            "step": 0.01,
            "display": "percent",
        },
        "scale_min": {"label": "Smallest size", **_SHAPE_SCALE_UI},
        "scale_max": {"label": "Largest size", **_SHAPE_SCALE_UI},
        "scale_steps": {
            "label": "Size steps",
            "control": "number",
            "advanced": True,
        },
        "scale_y_min": {
            "label": "Smallest height",
            "default": 0.9,
            **_SHAPE_SCALE_UI,
            "advanced": True,
        },
        "scale_y_max": {
            "label": "Largest height",
            "default": 1.1,
            **_SHAPE_SCALE_UI,
            "advanced": True,
        },
        "scale_y_steps": {
            "label": "Height steps",
            "default": 3,
            "control": "number",
            "advanced": True,
        },
        **_MATCH_RANGE_UI,
        "min_hold": _MIN_HOLD_UI,
    }
    required_params = ("reference_timestamp",)

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        # Shape ignores region; the per-scale edge prep is task-constant, so cache it on params.
        shape_img = params.get("shape_image")
        if shape_img is None:
            return False, None
        threshold = params.get("threshold", config.SCREENSPACE_SHAPE_MATCH_THRESHOLD)
        prepared = params.get("_prepared_shape")
        if prepared is None:
            prepared = _prepare_shape_reference(
                shape_img,
                params.get("shape_mask"),
                float(params.get("scale_min", 0.0)),
                float(params.get("scale_max", 0.0)),
                int(params.get("scale_steps", 0)),
                float(params.get("scale_y_min", 0.0)),
                float(params.get("scale_y_max", 0.0)),
                int(params.get("scale_y_steps", 0)),
                cv_scale=1.0,
            )
            params["_prepared_shape"] = prepared
        if not prepared:
            # Degenerate reference: no scale kept enough edge pixels.
            return False, None
        # Cross-scale peak: threshold-independent, available on a miss. The run region scopes search and peak.
        window = region_search_window(region)
        matches, peak = match_shape(
            _frame_edge_map(frame), prepared, threshold, window=window
        )
        if not matches:
            return False, {"best_score": round(peak, 4), "match_count": 0}
        # Shaped region: the polygon refines the window as a detection filter.
        matches = filter_matches_by_region_mask(matches, region)
        passed = match_count_ok(len(matches), *_match_range(params))
        return passed, {"best_score": round(peak, 4), "match_count": len(matches)}

    def explain_frame(self, frame, region, params, score, ocr_reader=None):
        # check_frame ran first and cached the per-scale reference on params.
        prepared = params.get("_prepared_shape")
        if not prepared:
            return {}
        threshold = params.get("threshold", config.SCREENSPACE_SHAPE_MATCH_THRESHOLD)
        matches, _peak = match_shape(
            _frame_edge_map(frame),
            prepared,
            threshold * _NEAR_MISS_RATIO,
            window=region_search_window(region),
        )
        matches = filter_matches_by_region_mask(matches, region)
        return {"boxes": _match_boxes(matches, threshold, frame)}

    def scan(
        self,
        video_path,
        region,
        params,
        *,
        task_id,
        scan_mode,
        on_progress,
        cancel_flag,
        on_result,
        fast_opts,
    ):
        shape_img = params.get("shape_image")
        if shape_img is None:
            raise ValueError("Shape scan requires a shape_image parameter")
        shape_mask = params.get("shape_mask")
        # Fast scan halves reference + mask like TemplateTool; template_downscale halves frames.
        if scan_mode == "fast":
            shape_img, shape_mask = _halve_reference(shape_img, shape_mask)
        min_matches, max_matches = _match_range(params)
        return scan_shape(
            video_path,
            region,
            shape_image=shape_img,
            threshold=params.get("threshold", 0),
            interval_seconds=params.get("interval", 0),
            shape_mask=shape_mask,
            scale_min=float(params.get("scale_min", 0.0)),
            scale_max=float(params.get("scale_max", 0.0)),
            scale_steps=int(params.get("scale_steps", 0)),
            scale_y_min=float(params.get("scale_y_min", 0.0)),
            scale_y_max=float(params.get("scale_y_max", 0.0)),
            scale_y_steps=int(params.get("scale_y_steps", 0)),
            min_matches=min_matches,
            max_matches=max_matches,
            min_run=self._hold_samples(params),
            start_seconds=params.get("start_seconds", 0.0),
            end_seconds=params.get("end_seconds"),
            on_progress=on_progress,
            cancel_flag=cancel_flag,
            on_result=on_result,
            fast_opts=fast_opts,
        )


class FlowTool(AnalysisTool):
    name = "flow"
    label = "Motion"
    fast_scan_description = "Lower resolution, skips unchanged frames"
    has_confidence = True
    needs_prev_frame = True
    preview_args = (("magnitude", "magnitude_threshold", "float"),)
    fast_scan_region_dim = 128
    score_key = "magnitude"
    scan_fn_name = "scan_flow"
    scan_defaults: ClassVar[dict[str, Any]] = {
        "magnitude_threshold": 0,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "magnitude_threshold": {
            "type": "number",
            "exclusiveMinimum": 0,
            "default_setting": "SCREENSPACE_FLOW_MAGNITUDE_THRESHOLD",
            "description": "Smallest mean motion, in pixels, that counts.",
        },
        "min_hold": _MIN_HOLD_PARAM,
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "magnitude_threshold": {
            "label": "Min movement",
            "min": 0.5,
            "max": 20,
            "step": 0.5,
        },
        "min_hold": _MIN_HOLD_UI,
    }

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        if prev_frame is None:
            return False, None
        curr_gray = _cached_gray(cache, frame, region)
        prev_gray_f = _cached_gray(prev_cache, prev_frame, region)
        magnitude_threshold = params.get(
            "magnitude_threshold", config.SCREENSPACE_FLOW_MAGNITUDE_THRESHOLD
        )
        flow_result = compute_optical_flow(
            prev_gray_f, curr_gray, mask=_cached_mask(cache, frame, region)
        )
        return flow_result["magnitude"] >= magnitude_threshold, {
            "magnitude": flow_result["magnitude"],
            "angle": flow_result["angle"],
        }


class SceneTool(AnalysisTool):
    name = "scene"
    hold_kwarg = "min_run"
    fast_scan_description = "Lower resolution, skips unchanged frames"
    has_confidence = True
    fast_scan_region_dim = 64
    score_key = "score"
    scan_fn_name = "scan_scene"
    scan_defaults: ClassVar[dict[str, Any]] = {
        "reference_scenes": None,
        "threshold": 0,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "scene_references": {
            "type": "array",
            "minItems": 1,
            "description": "Named reference frames to classify against.",
            "items": {
                "type": "object",
                "properties": {
                    "name": {"type": "string", "minLength": 1},
                    "timestamp": {"type": "number", "minimum": 0},
                    "threshold": {
                        "type": "number",
                        "exclusiveMinimum": 0,
                        "maximum": 1,
                    },
                },
                "required": ["name", "timestamp"],
            },
        },
        "threshold": {
            "type": "number",
            "exclusiveMinimum": 0,
            "maximum": 1,
            "default_setting": "SCREENSPACE_SCENE_SIMILARITY_THRESHOLD",
            "description": "Lowest similarity score that counts.",
        },
        "min_hold": _MIN_HOLD_PARAM,
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "scene_references": {
            "label": "Add Scene",
            "help": "Name and capture each screen to recognize",
        },
        "min_hold": _MIN_HOLD_UI,
    }
    required_params = ("scene_references",)
    internal_params = ("reference_scenes",)

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        ref_scenes = params.get("reference_scenes")
        if not ref_scenes:
            return False, None
        threshold = params.get(
            "threshold", config.SCREENSPACE_SCENE_SIMILARITY_THRESHOLD
        )
        fp = _memo(
            cache,
            _region_key("fingerprint", region),
            lambda: compute_scene_fingerprint(
                _cached_crop(cache, frame, region),
                mask=_cached_mask(cache, frame, region),
            ),
        )
        # Ref dicts are shared across steps with different regions; fingerprints only compare under one mask.
        mask_key = mask_points_key(region.get("mask_points"))
        best_name = ""
        best_score = 0.0
        best_thresh = threshold
        for ref in ref_scenes:
            # Cache fingerprint on the reference dict to avoid recomputing per frame
            ref_fp = ref.get("_cached_fingerprint")
            if ref_fp is None or ref.get("_cached_fingerprint_mask") != mask_key:
                ref_fp = compute_scene_fingerprint(
                    ref["frame"],
                    mask=region_mask_for(region, *ref["frame"].shape[:2]),
                )
                ref["_cached_fingerprint"] = ref_fp
                ref["_cached_fingerprint_mask"] = mask_key
            score = compare_scene_fingerprints(fp, ref_fp)
            if score > best_score:
                best_score = score
                best_name = ref["name"]
                best_thresh = ref.get("threshold", threshold)
        return best_score >= best_thresh, {
            "scene_name": best_name,
            "score": round(best_score, 4),
        }

    def explain_frame(self, frame, region, params, score, ocr_reader=None):
        # check_frame ran first, so every reference carries its fingerprint.
        refs = [
            ref
            for ref in params.get("reference_scenes") or []
            if ref.get("_cached_fingerprint") is not None
        ]
        if not refs:
            return {}
        fp = compute_scene_fingerprint(
            extract_region(frame, region), mask=_cached_mask(None, frame, region)
        )
        return {
            "scenes": [
                {
                    "name": ref["name"],
                    "score": round(
                        compare_scene_fingerprints(fp, ref["_cached_fingerprint"]), 4
                    ),
                }
                for ref in refs
            ]
        }

    def _prepare_scan(self, params, fast_opts):
        # Falsy on purpose: an empty list is as unusable as None. Contrast Similarity's `is None`.
        if not params.get("reference_scenes"):
            raise ValueError("Scene scan requires reference_scenes parameter")
        return fast_opts


class InactivityTool(AnalysisTool):
    name = "inactivity"
    fast_scan_description = "Lower resolution"
    has_confidence = True
    fast_scan_region_dim = 64
    # Raw phash distance in Sensitivity-slider units; the strip inverts it (lower = more inactive).
    score_key = "distance"
    scan_fn_name = "scan_inactivity"
    scan_defaults: ClassVar[dict[str, Any]] = {
        "threshold": 0,
        "min_duration": 0.0,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "threshold": {
            "type": "integer",
            "exclusiveMinimum": 0,
            "default_setting": "SCREENSPACE_INACTIVITY_PHASH_THRESHOLD",
            "description": "Largest frame-hash distance still read as unchanged.",
        },
        "min_duration": {
            "type": "number",
            "exclusiveMinimum": 0,
            "default_setting": "SCREENSPACE_INACTIVITY_MIN_DURATION",
            "description": "Shortest still span reported, in seconds.",
        },
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "threshold": {
            "label": "Sensitivity",
            "help": "How much change still counts as still; raise for more hits",
            "min": 1,
            "max": 30,
            "step": 1,
        },
        "min_duration": {
            "label": "Min duration (s)",
            "control": "number",
            "min": 0.5,
            "max": 60,
            "step": 0.5,
        },
    }

    def check_frame(
        self, frame, prev_frame, region, params, cache=None, prev_cache=None
    ):
        if prev_frame is None:
            return False, None
        thresh = params.get("threshold", config.SCREENSPACE_INACTIVITY_PHASH_THRESHOLD)
        curr_h = _cached_phash(cache, frame, region)
        prev_h = _cached_phash(prev_cache, prev_frame, region)
        dist = int(curr_h - prev_h)
        if thresh > 0:
            conf = max(0.0, min((thresh - dist) / float(thresh), 1.0))
        else:
            conf = 1.0 if dist <= thresh else 0.0
        return dist <= thresh, {"distance": dist, "_confidence": conf}

    def skips_static(self, params):
        # Unchanged frames are what this tool measures.
        return False


class BoundaryTool(AnalysisTool):
    name = "boundary"
    label = "Screen changes"
    has_confidence = True
    # The scanner runs its own phash per sample; the fast-scan phash-skip would fight it.
    supports_fast_scan = False
    # Scan-only: no check_frame or score_key, so the pinned strip and /api/calibrate skip it.
    scan_fn_name = "scan_boundaries"
    scan_defaults: ClassVar[dict[str, Any]] = {
        "threshold": 0,
        "min_gap": 0.0,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "threshold": {
            "type": "integer",
            "exclusiveMinimum": 0,
            "default_setting": "SCREENSPACE_BOUNDARY_PHASH_THRESHOLD",
            "description": "Smallest frame-hash distance that starts a new scene.",
        },
        "min_gap": {
            "type": "number",
            "exclusiveMinimum": 0,
            "default_setting": "SCREENSPACE_BOUNDARY_MIN_GAP_SECONDS",
            "description": "Seconds to wait before another boundary may fire.",
        },
        "metric": {
            "type": "string",
            "enum": ["phash", "scene", "hybrid"],
            "default_setting": "SCREENSPACE_BOUNDARY_METRIC",
            "description": "What marks a boundary: frame hash, scene fingerprint, or both.",
        },
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "metric": {
            "label": "Metric",
            "help": "Auto is recommended; pHash marks any big jump",
            "advanced": True,
        },
        "threshold": {
            "label": "Min jump",
            "help": "Smallest frame-to-frame change that marks a screen change",
            "min": 1,
            "max": 64,
            "step": 1,
        },
        "min_gap": {
            "label": "Min gap (s)",
            "control": "number",
            "min": 0.5,
            "max": 60,
            "step": 0.5,
            "advanced": True,
        },
    }
    interval_setting = "SCREENSPACE_BOUNDARY_INTERVAL"

    def _scan_kwargs(self, params):
        kwargs = super()._scan_kwargs(params)
        # Policy default lives here; the primitive keeps "phash" for direct callers and tests.
        kwargs["metric"] = params.get("metric") or config.SCREENSPACE_BOUNDARY_METRIC
        return kwargs


class AttentionTool(AnalysisTool):
    name = "attention"
    has_confidence = True
    needs_prev_frame = True
    prev_gap_setting = "SCREENSPACE_ATTENTION_INTERVAL"
    # Saliency overrides so the Model view tunes the scan's math.
    preview_float_args = (
        "weight_spectral",
        "weight_contrast",
        "weight_motion",
        "weight_face",
        "center_bias",
    )
    # Dwell weighting needs every sampled frame; the fast-scan phash-skip would drop the static ones.
    supports_fast_scan = False
    # Scan-only (full-frame, temporal state): no check_frame or score_key, so calibration skips it.
    scan_fn_name = "scan_attention"
    scan_defaults: ClassVar[dict[str, Any]] = {
        "shift_threshold": 0.0,
        "ema_alpha": 0.0,
    }
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "shift_threshold": {
            "type": "number",
            "exclusiveMinimum": 0,
            "maximum": 1,
            "default_setting": "SCREENSPACE_ATTENTION_SHIFT_THRESHOLD",
            "description": "Distance the attention peak must jump, as a frame fraction.",
        },
        "ema_alpha": {
            "type": "number",
            "exclusiveMinimum": 0,
            "maximum": 1,
            "default_setting": "SCREENSPACE_ATTENTION_EMA_ALPHA",
            "description": "Temporal smoothing; 1 means none.",
        },
        "weight_spectral": {
            "type": "number",
            "minimum": 0,
            "default_setting": "SCREENSPACE_ATTENTION_WEIGHT_SPECTRAL",
            "description": "Spectral-residual channel weight.",
        },
        "weight_contrast": {
            "type": "number",
            "minimum": 0,
            "default_setting": "SCREENSPACE_ATTENTION_WEIGHT_CONTRAST",
            "description": "Contrast channel weight.",
        },
        "weight_motion": {
            "type": "number",
            "minimum": 0,
            "default_setting": "SCREENSPACE_ATTENTION_WEIGHT_MOTION",
            "description": "Motion channel weight.",
        },
        "weight_face": {
            "type": "number",
            "minimum": 0,
            "default": 0,
            "description": "Face channel weight; 0 turns the channel off.",
        },
        "center_bias": {
            "type": "number",
            "minimum": 0,
            "maximum": 1,
            "default_setting": "SCREENSPACE_ATTENTION_CENTER_BIAS",
            "description": "Strength of the pull toward the frame center.",
        },
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "shift_threshold": {
            "label": "Min shift",
            "help": "How far focus must jump, as a share of the screen",
            "min": 0.05,
            "max": 0.5,
            "step": 0.01,
            "display": "percent",
        },
        "ema_alpha": {
            "label": "Smoothing",
            "min": 0.1,
            "max": 1,
            "step": 0.05,
            "advanced": True,
        },
        "weight_spectral": {
            "label": "Unusual detail",
            "help": "Weight of odd shapes and busy areas",
            **_WEIGHT_UI,
        },
        "weight_contrast": {
            "label": "Contrast",
            "help": "Weight of elements that stand out from their surroundings",
            **_WEIGHT_UI,
        },
        "weight_motion": {
            "label": "Motion",
            "help": "Weight of areas that changed since the last sample",
            **_WEIGHT_UI,
        },
        "weight_face": {"label": "Faces", **_WEIGHT_UI},
        "center_bias": {
            "label": "Center bias",
            "min": 0,
            "max": 1,
            "step": 0.05,
            "advanced": True,
        },
    }
    interval_setting = "SCREENSPACE_ATTENTION_INTERVAL"

    def _scan_kwargs(self, params):
        kwargs = super()._scan_kwargs(params)
        # Channel weights, center bias, face toggle; absent keys use SCREENSPACE_ATTENTION_* defaults.
        kwargs.update(saliency_kwargs_from_params(params))
        return kwargs


class TimelapseTool(AnalysisTool):
    name = "timelapse"
    # Own sample_interval and a media-file output; fast scan and Viewer detector entries don't apply.
    supports_fast_scan = False
    param_schema: ClassVar[dict[str, dict[str, Any]]] = {
        "speedup_factor": {
            "type": "number",
            # Below 1 slows the video down, and 0.001 writes a file 1000× longer.
            "minimum": 1,
            "default": 10.0,
            "description": "How many times faster than real time.",
        },
        "sample_interval": {
            "type": "number",
            "minimum": 0,
            "default": 0,
            "description": "Seconds between kept frames; 0 keeps every frame.",
        },
        "output_format": {
            "type": "string",
            "enum": ["mp4", "gif"],
            "default": "mp4",
            "description": "Output file type.",
        },
    }
    param_ui: ClassVar[dict[str, dict[str, Any]]] = {
        "speedup_factor": {
            "label": "Speed",
            "control": "number",
            "min": 2,
            "max": 100,
            "step": 1,
        },
        "sample_interval": {
            "label": "Sample every",
            "control": "number",
            "max": 60,
            "step": 0.5,
            "hint": "seconds (0 = every frame)",
            "advanced": True,
        },
        "output_format": {"label": "Format"},
    }
    shared_params = ("start_seconds", "end_seconds")

    def scan(
        self,
        video_path,
        region,
        params,
        *,
        task_id,
        scan_mode,
        on_progress,
        cancel_flag,
        on_result,
        fast_opts,
    ):
        output_path = params.get("output_path", "")
        if not output_path:
            ext = "gif" if params.get("output_format") == "gif" else "mp4"
            output_path = str(
                Path(utils.get_effective_output_dir()) / f"timelapse_{task_id}.{ext}"
            )
        return generate_timelapse(
            # Multi-part participants arrive as the full part list.
            params.get("video_paths") or video_path,
            region,
            speedup_factor=params.get("speedup_factor", 10.0),
            output_path=output_path,
            output_format=params.get("output_format", "mp4"),
            start_seconds=params.get("start_seconds", 0.0),
            end_seconds=params.get("end_seconds"),
            sample_interval=params.get("sample_interval", 0.0),
            on_progress=on_progress,
            cancel_flag=cancel_flag,
        )


class MultitoolTool(AnalysisTool):
    name = "multitool"
    fast_scan_description = "Skips unchanged frames, widens interval"
    has_confidence = True

    def skips_static(self, params):
        # Each step judges with its own params; one needing still frames keeps them.
        return all(
            TOOLS[s["type"]].skips_static(s)
            for s in params.get("steps", [])
            if s.get("type") in TOOLS
        )

    def scan(
        self,
        video_path,
        region,
        params,
        *,
        task_id,
        scan_mode,
        on_progress,
        cancel_flag,
        on_result,
        fast_opts,
    ):
        # Local import breaks the tools<->multitool cycle; runs at task time, not import time.
        from screenspace_multitool import scan_multitool

        steps = [dict(s) for s in params.get("steps", [])]
        if len(steps) < 2:
            raise ValueError("Multitool requires at least 2 steps")
        # Fast scan: multiply the interval used by scan_multitool
        # (reads from steps[0]["interval"] with fallback to default).
        if scan_mode == "fast":
            mt_interval = (
                steps[0].get("interval") or config.SCREENSPACE_DEFAULT_INTERVAL
            )
            steps[0]["interval"] = (
                mt_interval * config.SCREENSPACE_FAST_SCAN_INTERVAL_MULTIPLIER
            )
        return scan_multitool(
            video_path,
            region,
            steps=steps,
            start_seconds=params.get("start_seconds", 0.0),
            end_seconds=params.get("end_seconds"),
            on_progress=on_progress,
            cancel_flag=cancel_flag,
            on_result=on_result,
            fast_opts=fast_opts,
        )


TOOLS: dict[str, AnalysisTool] = {
    t.name: t
    for t in (
        ColorTool(),
        ChangeTool(),
        SimilarityTool(),
        TextTool(),
        NumbersTool(),
        TemplateTool(),
        ShapeTool(),
        FlowTool(),
        SceneTool(),
        InactivityTool(),
        BoundaryTool(),
        AttentionTool(),
        TimelapseTool(),
        MultitoolTool(),
    )
}


def tool_param_schema(tool: AnalysisTool) -> dict[str, Any] | None:
    """JSON Schema for a tool's task parameters; None when undescribed.

    Settings are read per call, so a changed default shows at once.
    """
    if not tool.param_schema:
        return None
    properties: dict[str, dict[str, Any]] = {}
    for name, spec in tool.param_schema.items():
        resolved: dict[str, Any] = {}
        for key, value in spec.items():
            if key.endswith("_setting"):
                resolved[key.removesuffix("_setting")] = getattr(config, value)
            else:
                resolved[key] = copy.deepcopy(value)
        properties[name] = resolved
    for name in tool.shared_params:
        properties[name] = dict(_SHARED_PARAM_SCHEMA[name])
    if "interval" in properties:
        properties["interval"]["default"] = tool.scan_interval_default or getattr(
            config, tool.interval_setting
        )
    if tool.supports_fast_scan:
        properties["scan_mode"] = dict(_FAST_SCAN_PARAM)
    return {
        "type": "object",
        "properties": properties,
        "required": list(tool.required_params),
        "additionalProperties": False,
    }


def _check_pairs(
    params: dict[str, Any], context: str, named: Callable[[str], str]
) -> None:
    """Refuse settings that are valid alone but not together."""
    cap = params.get("max_matches")
    if cap and params.get("min_matches", 1) > cap:
        raise ValueError(
            f"{context}{named('min_matches')} must not exceed {named('max_matches')}"
        )
    for low, high in (("scale_min", "scale_max"), ("scale_y_min", "scale_y_max")):
        if low in params and high in params and params[low] > params[high]:
            raise ValueError(f"{context}{named(low)} must not exceed {named(high)}")
    if "languages" in params:
        try:
            _resolve_ocr_model(params["languages"])
        except ValueError as exc:
            raise ValueError(f"{context}{exc}") from exc


def check_params(
    tool_type: str,
    params: dict[str, Any],
    context: str = "",
    partial: bool = False,
    stored_names: bool = False,
) -> None:
    """Check *params* against the tool's schema and drop unset ones, in place.

    Raises ``ValueError``, its message starting with *context*. Undeclared keys
    pass. *partial* lets required settings be missing or blank. Messages use the
    panel's labels and units; *stored_names* keeps the task's own.
    """
    tool = TOOLS[tool_type]
    schema = tool_param_schema(tool)
    assert schema is not None  # multitool has none; its steps are checked instead
    ui = {} if stored_names else tool_param_ui(tool)

    def named(name: str) -> str:
        return f'"{ui[name]["label"]}"' if name in ui else name

    # An uploaded image replaces the reference frame.
    uploaded = tool.reference is not None and params.get(tool.reference[0])
    for name, spec in schema["properties"].items():
        value = params.get(name)
        if value is None or (partial and value == ""):
            params.pop(name, None)
            optional = partial or (uploaded and name == "reference_timestamp")
            if name in schema["required"] and not optional:
                raise ValueError(f"{context}{named(name)} is required")
        else:
            scale = ui.get(name, {}).get("scale", 1)
            show = str if stored_names else lambda n, by=scale: f"{n * by:g}"
            utils.check_schema(spec, value, f"{context}{named(name)}", show)
    _check_pairs(params, context, named)
    # Values that change nothing stay out of the saved task.
    if params.get("color_mode") != "presence":
        params.pop("color_mode", None)
        params.pop("min_coverage", None)
    for name in ("min_hold", "min_coverage"):
        if not params.get(name):
            params.pop(name, None)


def tool_param_ui(tool: AnalysisTool) -> dict[str, dict[str, Any]]:
    """Panel facts per param, shared params included; help falls back to the schema."""
    ui = copy.deepcopy(tool.param_ui)
    for name in tool.shared_params:
        if name in _SHARED_PARAM_UI:
            entry = {**_SHARED_PARAM_UI[name], **ui.get(name, {})}
            entry.setdefault("help", _SHARED_PARAM_SCHEMA[name]["description"])
            ui[name] = entry
    if "interval" in ui:
        ui["interval"]["default"] = tool.scan_interval_default or getattr(
            config, tool.interval_setting
        )
    return ui


def tool_label(tool_type: str) -> str:
    """Display name for a tool type; unknown types are capitalized."""
    label = getattr(TOOLS.get(tool_type), "label", "")
    return label or tool_type.capitalize()


def tool_catalog() -> dict[str, dict[str, Any]]:
    """Per-tool client facts for /api/tools; the frontend derives its pickers from it."""
    return {
        name: {
            "label": tool_label(name),
            "supports_fast_scan": tool.supports_fast_scan,
            "fast_scan_description": tool.fast_scan_description,
            "has_confidence": tool.has_confidence,
            "score_key": tool.score_key,
            "ai": tool.uses_ai,
            "params": tool_param_schema(tool),
            "ui": tool_param_ui(tool),
        }
        for name, tool in TOOLS.items()
    }


def task_uses_ai(tool_type: str, params: dict[str, Any]) -> bool:
    """True when a task, or any multitool step, runs an AI-gated tool."""
    if tool_type == "multitool":
        steps = params.get("steps") or []
        return any(
            isinstance(s, dict) and task_uses_ai(str(s.get("type", "")), s)
            for s in steps
        )
    tool = TOOLS.get(tool_type)
    return bool(tool and tool.uses_ai)


# Keeps the by-name scan_<x> imports referenced; a typo'd scan_fn_name fails at import, not mid-scan.
_DISPATCHABLE_SCAN_FNS = {
    scan_attention,
    scan_boundaries,
    scan_changes,
    scan_color,
    scan_flow,
    scan_inactivity,
    scan_numbers,
    scan_scene,
    scan_similarity,
    scan_text,
}
for _tool in TOOLS.values():
    if (
        _tool.scan_fn_name
        and globals()[_tool.scan_fn_name] not in _DISPATCHABLE_SCAN_FNS
    ):
        raise AssertionError(
            f"{_tool.name}: unknown scan_fn_name {_tool.scan_fn_name!r}"
        )
