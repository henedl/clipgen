"""Screenspace OCR + numeric helpers."""

import difflib
import math
import os
import re
import threading
import time
from collections.abc import Generator
from contextlib import contextmanager
from pathlib import Path
from typing import Any

import cv2
import numpy as np

import config
import ocr_engine
import profiling
from utils import ai_blocked, ai_off_message, get_bundled_assets_root
from screenspace_primitives import extract_region, point_in_mask_points


# ---------------------------------------------------------------------------
# Shared engines
# ---------------------------------------------------------------------------
#
# One engine per model: onnxruntime sessions take several reads at once.

_ocr_engines: dict[str, Any] = {}
_ocr_build_lock = threading.Lock()  # each engine is built once

# Every read in the process shares this room, so memory and threads stay bounded.
_ocr_turn = threading.Lock()  # one waiter at a time: small reads can't pass a large one
_ocr_room = threading.Condition()
_ocr_active = {"reads": 0, "pixels": 0}

# Language → recognition model; both are vendored by build/fetch_binaries.py.
# UI dropdown mirrors these keys.
_OCR_MODEL_DEFAULT = "default"
_OCR_LANG_TO_MODEL: dict[str, str] = {
    "en": _OCR_MODEL_DEFAULT,
    "zh": _OCR_MODEL_DEFAULT,
    "es": _OCR_MODEL_DEFAULT,
    "fr": _OCR_MODEL_DEFAULT,
    "de": _OCR_MODEL_DEFAULT,
    "ja": _OCR_MODEL_DEFAULT,
    "ko": "korean",
}


def _resolve_ocr_model(languages: list[str] | None) -> str:
    """Map a UI language list onto one recognition-model family."""
    langs = list(languages or ["en"])
    unknown = [lang for lang in langs if lang not in _OCR_LANG_TO_MODEL]
    if unknown:
        raise ValueError(f"Unsupported OCR language(s): {unknown}")
    # Both models read English.
    models = {_OCR_LANG_TO_MODEL[lang] for lang in langs if lang != "en"}
    if len(models) > 1:
        raise ValueError("Korean can only be combined with English.")
    return models.pop() if models else _OCR_MODEL_DEFAULT


def _vendored_model(name: str) -> Path:
    """Locate a vendored PP-OCR model file (``det`` or ``<family>_rec``).

    Frozen bundles carry them under ``<_MEIPASS>/ocr_models/``; source
    checkouts get them from ``build/fetch_binaries.py`` in ``build/vendor/ocr/``.
    """
    root = get_bundled_assets_root()
    for base in (root / "ocr_models", root / "build" / "vendor" / "ocr"):
        onnx = base / f"{name}.onnx"
        if onnx.is_file():
            return onnx
    raise FileNotFoundError("OCR models missing. Run build/fetch_binaries.py.")


def _build_ocr_reader(model: str) -> ocr_engine.Engine:
    """Construct one OCR engine (the sole engine-construction site)."""
    return ocr_engine.Engine(
        _vendored_model("det"),
        _vendored_model(f"{model}_rec"),
        threads=_ocr_threads(),
        # Near zero, so ocr_confidence_threshold stays the single gate.
        min_score=0.05,
    )


def _ocr_threads() -> int:
    """onnxruntime threads per engine: half the cores.

    The count moves scores in the fifth decimal, so changing it changes results.
    """
    return max(1, (os.cpu_count() or 4) // 2)


def _max_ocr_reads() -> int:
    """Reads the whole process runs at once; each adds its own thread to the engine's."""
    if config.SCREENSPACE_OCR_READS > 0:
        return config.SCREENSPACE_OCR_READS
    return max(1, min(8, (os.cpu_count() or 4) - _ocr_threads() + 1))


def parallel_ocr_reads(w: int, h: int, preprocess: bool = False) -> int:
    """How many crops of this size one scan reads at once."""
    if preprocess:
        w, h = _ocr_input_size(w, h)
    # A zero-size region reaches the scan, which skips it with a warning.
    pixels = ocr_engine.detect_pixels(max(1, h), max(1, w))
    fits = config.SCREENSPACE_OCR_MAX_PIXELS // pixels
    return max(1, min(_max_ocr_reads(), fits))


@contextmanager
def _ocr_slot(pixels: int) -> Generator[None]:
    """Wait for room to detect text in *pixels*, then hold it for one read.

    A read too large for the limit runs alone.
    """
    active = _ocr_active

    def _fits() -> bool:
        return active["reads"] == 0 or (
            active["reads"] < _max_ocr_reads()
            and active["pixels"] + pixels <= config.SCREENSPACE_OCR_MAX_PIXELS
        )

    with _ocr_turn, _ocr_room:
        _ocr_room.wait_for(_fits)
        active["reads"] += 1
        active["pixels"] += pixels
    try:
        yield
    finally:
        with _ocr_room:
            active["reads"] -= 1
            active["pixels"] -= pixels
            _ocr_room.notify()


def _shared_ocr_engine(model: str) -> Any:
    """The process's one engine for *model*, built on first use."""
    with _ocr_build_lock:
        if model not in _ocr_engines:
            with profiling.span("ocr.reader_build"):
                _ocr_engines[model] = _build_ocr_reader(model)
        return _ocr_engines[model]


def _ocr_readtext(languages: list[str], image: np.ndarray) -> list[Any]:
    """Read *image* on the shared engine: ``[(corners, text, conf)]`` in pixels."""
    # Every OCR read passes here, so a loaded engine obeys the switch too.
    if ai_blocked():
        raise RuntimeError(ai_off_message())
    engine = _shared_ocr_engine(_resolve_ocr_model(languages))
    h, w = image.shape[:2]
    # Time blocked here is parallel reading the limits refuse.
    _t0 = time.perf_counter() if config.PROFILING else 0.0
    with _ocr_slot(ocr_engine.detect_pixels(h, w)):
        if _t0:
            profiling.add("ocr.slot_wait", time.perf_counter() - _t0)
        return engine(image)


def _ocr_input_size(w: int, h: int) -> tuple[int, int]:
    """Size of the enhanced crop OCR reads; short crops upscale."""
    min_height = config.SCREENSPACE_OCR_MIN_HEIGHT
    if h <= 0 or h >= min_height:
        return w, h
    return max(1, round(w * min_height / float(h))), min_height


def _preprocess_for_ocr(pixels: np.ndarray) -> np.ndarray:
    """Enhance a region crop for OCR: upscale small crops and boost local contrast.

    Compressed HUDs render text below the OCR engine's comfortable size and contrast,
    so short crops are cubic-upscaled (aspect preserved) and CLAHE-equalized.
    Opt-in per task: it costs a few ms/frame and can ring on already-clean text.
    Returns 3-channel BGR so the downstream call is identical to the raw-crop path.
    """
    h, w = pixels.shape[:2]
    if h == 0 or w == 0:
        return pixels
    size = _ocr_input_size(w, h)
    if size != (w, h):
        pixels = cv2.resize(pixels, size, interpolation=cv2.INTER_CUBIC)
    gray = cv2.cvtColor(pixels, cv2.COLOR_BGR2GRAY) if pixels.ndim == 3 else pixels
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    enhanced = clahe.apply(gray)
    return cv2.cvtColor(enhanced, cv2.COLOR_GRAY2BGR)


# Opt-in glyph confusion folding before the fuzzy compare; pairs tuned on
# EasyOCR, re-tune for PP-OCR.
_OCR_FOLD_TO_DIGITS = str.maketrans(
    {"o": "0", "l": "1", "i": "1", "|": "1", "s": "5", "b": "8"}
)
_OCR_FOLD_TO_LETTERS = str.maketrans({"0": "o", "1": "l", "5": "s", "8": "b"})


def _normalize_ocr_text(s: str, mode: str) -> str:
    """Lowercase, then fold easily-confused glyphs toward ``mode``'s canonical form.

    ``mode`` is ``"digits"`` (fold letters→digits), ``"letters"`` (fold
    digits→letters), or ``"off"`` (lowercase only — also the fallback for any
    unrecognized value).
    """
    s = s.lower()
    if mode == "digits":
        return s.translate(_OCR_FOLD_TO_DIGITS)
    if mode == "letters":
        return s.translate(_OCR_FOLD_TO_LETTERS)
    return s


# The default model can't read these, so a search must not expect them.
_OCR_UNREAD_MARKS = str.maketrans("", "", "¡„")


def _normalize_search(search: str, mode: str) -> str:
    """Normalize a search string like a reading, without marks OCR never returns."""
    return _normalize_ocr_text(search.translate(_OCR_UNREAD_MARKS) or search, mode)


def _effective_ocr_confidence_threshold(value: Any = None) -> float:
    """Return OCR confidence cutoff, using config default only when omitted."""
    if value is None:
        return config.SCREENSPACE_OCR_MIN_CONFIDENCE
    try:
        threshold = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError("ocr_confidence_threshold must be a number") from exc
    if not math.isfinite(threshold):
        raise ValueError("ocr_confidence_threshold must be a finite number")
    if threshold < 0 or threshold > 1:
        raise ValueError("ocr_confidence_threshold must be between 0 and 1")
    return threshold


_NUMBERS_RE = re.compile(r"-?\d+(?:\.\d+)?")
_VALID_OPERATORS = ("eq", "gt", "lt", "gte", "lte", "range")


def _number_matches(
    value: float,
    operator: str,
    target_value: float = 0,
    range_min: float | None = None,
    range_max: float | None = None,
) -> bool:
    """Check if *value* satisfies the given numeric comparison."""
    if operator == "eq":
        return value == target_value
    if operator == "gt":
        return value > target_value
    if operator == "lt":
        return value < target_value
    if operator == "gte":
        return value >= target_value
    if operator == "lte":
        return value <= target_value
    if operator == "range":
        return (
            range_min is not None
            and range_max is not None
            and range_min <= value <= range_max
        )
    return False


_CJK_RE = re.compile("[\u3005-\u3007\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff]")


def ocr_languages(params: dict[str, Any]) -> list[str]:
    """The task's languages, plus Chinese when its search text needs it."""
    langs = params.get("languages") or ["en"]
    if "ko" not in langs and _CJK_RE.search(params.get("search_string") or ""):
        return [*langs, "zh"]
    return langs


def _is_icon_reading(text: str) -> bool:
    """Whether *text* holds Chinese or Japanese and no other letter or digit."""
    rest = _CJK_RE.sub("", text)
    return rest != text and not any(c.isalnum() for c in rest)


def _ocr_region_readings(
    region_pixels: np.ndarray,
    *,
    languages: list[str] | None = None,
    preprocess: bool = False,
    mask_points: list[Any] | None = None,
) -> list[Any]:
    """Run OCR over a region crop and return raw ``(bbox, text, conf)`` tuples.

    Pure transport — no fuzzy/threshold logic — so the same readings can be
    re-scored under different settings (the calibration OCR cache relies on this).

    For shaped regions, *mask_points* (bbox-relative contours) drops readings whose
    bbox center falls outside every contour. OCR still sees the full rect, since
    masking glyph pixels would corrupt recognition. Centers normalize by the
    *post-preprocess* shape so the test survives the OCR upscale.

    Scans of Western languages drop Chinese-only readings, mostly misread icons.
    """
    langs = languages or ["en"]
    pixels = _preprocess_for_ocr(region_pixels) if preprocess else region_pixels
    readings = _ocr_readtext(langs, pixels)
    if mask_points:
        img_h, img_w = pixels.shape[:2]
        if img_h > 0 and img_w > 0:
            readings = [
                r
                for r in readings
                if point_in_mask_points(
                    sum(float(p[0]) for p in r[0]) / (len(r[0]) * img_w),
                    sum(float(p[1]) for p in r[0]) / (len(r[0]) * img_h),
                    mask_points,
                )
            ]
    if {"en", "es", "fr", "de"}.issuperset(langs):
        readings = [r for r in readings if not _is_icon_reading(r[1])]
    return readings


def _fuzzy_match_ratio(needle: str, haystack: str) -> float:
    """Best fuzzy ratio of *needle* against *haystack* or any span of it.

    PP-OCR's detector returns whole lines as single readings (a WoW chat line,
    a full sentence), where EasyOCR segmented into word-group boxes. Scoring
    the search string against the entire reading punishes exactly the case the
    tool exists for — a short target inside a longer line scores ~0.6 even on
    a perfect read — so a reading longer than the search is scored by its
    best same-length window instead ("does this text appear", not "is this
    text the whole reading"). The plain two-string ratio still applies when
    the search is at least as long as the reading.
    """
    if not needle or len(needle) >= len(haystack):
        return difflib.SequenceMatcher(None, needle, haystack).ratio()
    if needle in haystack:
        return 1.0
    # SequenceMatcher caches seq2, so the constant needle goes there.
    matcher = difflib.SequenceMatcher(None, "", needle)
    best = 0.0
    for i in range(len(haystack) - len(needle) + 1):
        matcher.set_seq1(haystack[i : i + len(needle)])
        ratio = matcher.ratio()
        best = max(best, ratio)
    return best


def _score_text_readings(
    readings: list[Any], params: dict[str, Any]
) -> tuple[bool, dict[str, Any]]:
    """Score text OCR readings: best fuzzy ratio among readings clearing min conf.

    ``fuzzy_ratio`` is the calibration scalar; ``text_found``/``confidence`` carry
    the best-matching reading for the strip tooltip. ``passed`` is the fuzzy
    match at the current threshold. Matching is substring-aware — see
    :func:`_fuzzy_match_ratio`.
    """
    search_string = params.get("search_string", "")
    fuzzy_threshold = params.get(
        "fuzzy_threshold", config.SCREENSPACE_OCR_FUZZY_THRESHOLD
    )
    ocr_min_conf = _effective_ocr_confidence_threshold(
        params.get("ocr_confidence_threshold")
    )
    ocr_normalize = params.get("ocr_normalize") or "off"
    search_cmp = _normalize_search(search_string, ocr_normalize)
    best_ratio = 0.0
    best_text = ""
    best_conf = 0.0
    for _, text, conf in readings:
        if conf < ocr_min_conf:
            continue
        ocr_cmp = _normalize_ocr_text(text, ocr_normalize)
        ratio = _fuzzy_match_ratio(search_cmp, ocr_cmp)
        if ratio > best_ratio:
            best_ratio = ratio
            best_text = text
            best_conf = conf
    return best_ratio >= fuzzy_threshold, {
        "fuzzy_ratio": round(best_ratio, 4),
        "text_found": best_text,
        "confidence": round(best_conf, 4),
    }


def _score_numbers_readings(
    readings: list[Any], params: dict[str, Any]
) -> tuple[bool, dict[str, Any]]:
    """Score numbers OCR readings by the best condition-matching OCR confidence.

    ``confidence`` is the calibration scalar for the OCR-confidence slider: it
    reflects the best reading that satisfies operator / target_value / range,
    not an unrelated high-confidence number. ``passed`` then applies the current
    confidence threshold to that matching reading.

    ``integers_only`` rejects any extracted value carrying a decimal part or a
    sign, so "3.5" or "-12" can never satisfy a whole-number HUD condition.
    (Post-filtering replaces the old English-only EasyOCR recognition allowlist;
    it now applies to every language.)
    """
    operator = params.get("operator", "gt")
    target_value = params.get("target_value", 0)
    range_min = params.get("range_min")
    range_max = params.get("range_max")
    integers_only = bool(params.get("integers_only", False))
    ocr_min_conf = _effective_ocr_confidence_threshold(
        params.get("ocr_confidence_threshold")
    )
    matched_number: float | None = None
    matched_conf = 0.0
    for _, text, conf in readings:
        cleaned = text.replace(",", "")
        for match in _NUMBERS_RE.findall(cleaned):
            if integers_only and not match.isdigit():
                continue  # decimal or signed reading — not a whole-number value
            num = float(match)
            if _number_matches(num, operator, target_value, range_min, range_max) and (
                matched_number is None or conf > matched_conf
            ):
                matched_number = num
                matched_conf = conf
    detail: dict[str, Any] = {"confidence": round(matched_conf, 4)}
    if matched_number is not None:
        detail["number_found"] = matched_number
    return matched_number is not None and matched_conf >= ocr_min_conf, detail


def _reading_box(points: Any, size: tuple[int, int]) -> list[float]:
    """A reading's bbox as ``[x0, y0, x1, y1]`` fractions of the OCR input."""
    w, h = size
    if not points or w <= 0 or h <= 0:
        return [0.0, 0.0, 1.0, 1.0]
    xs = [min(max(float(pt[0]) / w, 0.0), 1.0) for pt in points]
    ys = [min(max(float(pt[1]) / h, 0.0), 1.0) for pt in points]
    return [round(v, 4) for v in (min(xs), min(ys), max(xs), max(ys))]


def explain_text_readings(
    readings: list[Any], params: dict[str, Any], size: tuple[int, int]
) -> list[dict[str, Any]]:
    """Every OCR line with its fuzzy ratio and the gate that decided it.

    Mirrors :func:`_score_text_readings`: ``state`` is ``confidence`` (under the
    OCR cutoff, never compared), ``match`` / ``fuzzy`` (ratio against the
    threshold) or ``unsearched`` (no search string yet). ``best`` marks the
    line the scorer reports.
    """
    search_string = params.get("search_string", "")
    fuzzy_threshold = params.get(
        "fuzzy_threshold", config.SCREENSPACE_OCR_FUZZY_THRESHOLD
    )
    ocr_min_conf = _effective_ocr_confidence_threshold(
        params.get("ocr_confidence_threshold")
    )
    ocr_normalize = params.get("ocr_normalize") or "off"
    search_cmp = _normalize_search(search_string, ocr_normalize)
    rows: list[dict[str, Any]] = []
    best: dict[str, Any] | None = None
    for points, text, conf in readings:
        row: dict[str, Any] = {
            "text": text,
            "confidence": round(conf, 4),
            "ratio": None,
            "best": False,
            "box": _reading_box(points, size),
        }
        if not search_string:
            row["state"] = "unsearched"
        else:
            ratio = _fuzzy_match_ratio(
                search_cmp, _normalize_ocr_text(text, ocr_normalize)
            )
            row["ratio"] = round(ratio, 4)
            if conf < ocr_min_conf:
                row["state"] = "confidence"
            else:
                row["state"] = "match" if ratio >= fuzzy_threshold else "fuzzy"
                if ratio > (best["ratio"] if best else 0.0):
                    best = row
        rows.append(row)
    if best is not None:
        best["best"] = True
    return rows


def explain_numbers_readings(
    readings: list[Any], params: dict[str, Any], size: tuple[int, int]
) -> list[dict[str, Any]]:
    """Every number OCR parsed, and why it did or did not count.

    Mirrors :func:`_score_numbers_readings`: ``state`` is ``counts``,
    ``confidence`` (satisfies the condition, under the OCR cutoff), ``operator``,
    ``integer`` (dropped by ``integers_only``) or ``none`` (a line with no
    number). ``best`` marks the number the scorer reports.
    """
    operator = params.get("operator", "gt")
    target_value = params.get("target_value", 0)
    range_min = params.get("range_min")
    range_max = params.get("range_max")
    integers_only = bool(params.get("integers_only", False))
    ocr_min_conf = _effective_ocr_confidence_threshold(
        params.get("ocr_confidence_threshold")
    )
    rows: list[dict[str, Any]] = []
    best: dict[str, Any] | None = None
    best_conf = 0.0
    for points, text, conf in readings:
        base = {
            "text": text,
            "confidence": round(conf, 4),
            "best": False,
            "box": _reading_box(points, size),
        }
        matches = _NUMBERS_RE.findall(text.replace(",", ""))
        if not matches:
            rows.append({**base, "value": None, "state": "none"})
        for match in matches:
            row = {**base, "value": float(match)}
            if integers_only and not match.isdigit():
                row["state"] = "integer"
            elif not _number_matches(
                float(match), operator, target_value, range_min, range_max
            ):
                row["state"] = "operator"
            else:
                row["state"] = "counts" if conf >= ocr_min_conf else "confidence"
                if best is None or conf > best_conf:
                    best, best_conf = row, conf
            rows.append(row)
    if best is not None:
        best["best"] = True
    return rows


def run_calibration_ocr(
    frame: np.ndarray,
    region: dict[str, Any],
    params: dict[str, Any],
) -> list[Any]:
    """Run OCR for one calibration frame/region (text or numbers tool).

    Public entry point for the server's per-pin OCR cache: returns the raw
    ``(bbox, text, conf)`` readings so they can be memoized and re-scored under
    changed fuzzy/confidence settings without re-running OCR. Text and numbers
    pins share readings — ``integers_only`` and the numeric operators are
    applied at scoring time, not here.
    """
    pixels = extract_region(frame, region)
    return _ocr_region_readings(
        pixels,
        languages=ocr_languages(params),
        preprocess=params.get("ocr_preprocess", False),
        mask_points=region.get("mask_points"),
    )
