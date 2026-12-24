"""Screenspace scan workflows (one per analysis tool).

Each scan sweeps a video via the frame-extraction drivers and applies one
analysis primitive (color, change, similarity, text, numbers, timelapse,
template, shape, flow, scene, inactivity, boundary, attention). Scans never
call each other.
"""

import os
import subprocess
from collections import deque
from collections.abc import Callable
from concurrent.futures import Future, ThreadPoolExecutor, wait
from typing import Any

import cv2
import numpy as np

import config
import profiling
import utils
import video
from screenspace_primitives import (
    PHash,
    ScanCallback,
    _ConsecutiveBuffer,
    _RunGate,
    _cv_scale,
    _frame_diff_layers,
    _frame_is_static,
    _is_static_skip,
    blur_gray,
    _frame_edge_map,
    _match_template_prepared,
    _merge_timestamp_spans,
    _prepare_shape_reference,
    _prepare_template,
    _scale_template,
    match_count_ok,
    match_shape,
    max_cell_diff,
    region_search_window,
    color_matches,
    color_present,
    compare_scene_fingerprints,
    compute_optical_flow,
    compute_phash,
    compute_saliency_map,
    compute_scene_fingerprint,
    face_detection_available,
    filter_matches_by_region_mask,
    fit_within,
    flow_downscale,
    region_masker,
    saliency_grid_from_map,
    saliency_peak,
    sparse_grid_cells,
    structural_similarity,
)
from screenspace_ocr import (
    _VALID_OPERATORS,
    _effective_ocr_confidence_threshold,
    _ocr_region_readings,
    _score_numbers_readings,
    _score_text_readings,
    parallel_ocr_reads,
    require_models,
)
from screenspace_frames import (
    _probe_video_meta,
    _merge_interval,
    _resolve_scan_window,
    build_timelapse_command,
    scan_video_frames,
    scan_video_full_frames,
)


def _progress_fn(
    on_progress: Callable[[float], None] | None,
    start_seconds: float,
    total_range: float,
) -> Callable[[float], None]:
    """Per-frame progress reporter; a no-op without a callback or range."""
    if on_progress is None or total_range <= 0:
        return lambda _ts: None
    return lambda ts: on_progress((ts - start_seconds) / total_range)


def _box_match_callback(
    match_fn: Callable[[np.ndarray, np.ndarray, int, Any], list[dict[str, Any]]],
    region: dict[str, int],
    fast_opts: dict[str, Any] | None,
    results: list[dict[str, Any]],
    report: Callable[[float], None],
    cancel_flag: Callable[[], bool] | None,
    on_result: Callable[[dict[str, Any]], None] | None,
    min_matches: int = 1,
    max_matches: int = 0,
    min_run: int = 1,
) -> ScanCallback:
    """Template/shape frame callback; *match_fn(frame, gray, scale_back, window)* finds boxes.

    A frame whose match count falls outside *min_matches*..*max_matches* is no hit.
    Hits count only in runs of *min_run* consecutive samples.
    """
    downscale = bool(fast_opts and fast_opts.get("template_downscale"))
    # Match boxes must undo both the ffmpeg cv_scale and the fast-scan 2x downscale.
    cv_scale = _cv_scale()
    # Static-frame carry: re-emit the last row re-stamped. Skipping would flicker a persistent match.
    prev_skip_gray: list[np.ndarray | None] = [None]
    last_rd: list[dict[str, Any] | None] = [None]
    gate = _RunGate(min_run)

    def _emit(rd: dict[str, Any]) -> None:
        for row in gate.push(rd):
            results.append(row)
            if on_result:
                on_result(
                    {
                        "timestamp": row["timestamp"],
                        "best_score": row["best_score"],
                        "match_count": row["match_count"],
                    }
                )
            # Detect-first raises the stop flag on the first hit; drop the rest of the run.
            if cancel_flag and cancel_flag():
                break

    def _cb(ts: float, frame: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False
        curr_gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        prev = prev_skip_gray[0]
        # Per-cell gate: a small icon appearing on a still screen must not count as static.
        if (
            prev is not None
            and max_cell_diff(prev, curr_gray)
            < config.SCREENSPACE_STATIC_FRAME_SKIP_THRESHOLD
        ):
            # Near-duplicate frame: carry the row; keep prev_skip_gray so drift recomputes.
            if last_rd[0] is not None:
                _emit({**last_rd[0], "timestamp": ts})
            report(ts)
            return None
        prev_skip_gray[0] = curr_gray
        work_frame = frame
        scale_back = 1
        if downscale:
            fh, fw = work_frame.shape[:2]
            nw, nh = fw // 2, fh // 2
            if nw > 0 and nh > 0:
                work_frame = cv2.resize(
                    work_frame, (nw, nh), interpolation=cv2.INTER_AREA
                )
                scale_back = 2
        # Only matches centered inside the run region count (zero-size means anywhere).
        window = region_search_window(region, cv_scale / scale_back)
        matches = match_fn(work_frame, curr_gray, scale_back, window)
        if matches:
            # Undo fast-scan downscale, then cv_scale: coords land in original frame pixels.
            inv = scale_back / cv_scale
            if abs(inv - 1.0) > 1e-6:
                for m in matches:
                    m["x"] = round(m["x"] * inv)
                    m["y"] = round(m["y"] * inv)
                    m["w"] = round(m["w"] * inv)
                    m["h"] = round(m["h"] * inv)
            # The region polygon (not the reference mask) drops outside matches before last_rd caches them.
            matches = filter_matches_by_region_mask(matches, region)
        if match_count_ok(len(matches), min_matches, max_matches):
            best = max(m["score"] for m in matches)
            rd = {
                "timestamp": ts,
                "matches": matches,
                "best_score": round(best, 4),
                "match_count": len(matches),
            }
            last_rd[0] = rd
            _emit(rd)
        else:
            # No hit this frame: a later static frame has nothing to carry.
            last_rd[0] = None
            gate.miss()
        report(ts)
        return None

    return _cb


def scan_color(
    video_path: str,
    region: dict[str, int],
    target_color: dict[str, float],
    tolerance: dict[str, float],
    interval_seconds: float = 0.0,
    *,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    color_mode: str = "average",
    min_coverage: float = 0.0,
    min_run: int = 1,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan video for frames where the region matches a target color.

    With ``color_mode="average"`` (default) a frame matches when the region's
    *average* color is within tolerance. With ``color_mode="presence"`` a frame
    matches when the target color appears anywhere in the region (per-pixel),
    covering at least ``min_coverage`` of it. Matches count only in runs of
    ``min_run`` consecutive samples.

    Returns list of ``{start, end, duration}`` spans (consecutive matches
    merged).
    """
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_DEFAULT_INTERVAL

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    vid_fps, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    matches: list[float] = []
    mask_for = region_masker(region)
    gate = _RunGate(min_run)

    def _cb(ts: float, pixels: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False
        mask = mask_for(pixels)
        if color_mode == "presence":
            matched, conf = color_present(
                pixels, target_color, tolerance, min_coverage, mask=mask
            )
        else:
            matched, conf = color_matches(pixels, target_color, tolerance, mask=mask)
        if matched:
            for row in gate.push({"timestamp": ts, "_confidence": conf}):
                matches.append(row["timestamp"])
                if on_result:
                    on_result(row)
                # Detect-first raises the stop flag on the first hit.
                if cancel_flag and cancel_flag():
                    break
        else:
            gate.miss()
        report(ts)
        return None

    scan_video_frames(
        video_path,
        region,
        interval_seconds,
        _cb,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=fast_opts,
        profile_kind="color",
    )

    if on_progress:
        on_progress(1.0)
    return _merge_timestamp_spans(matches, _merge_interval(interval_seconds, vid_fps))


def scan_changes(
    video_path: str,
    region: dict[str, int],
    threshold: float = 0.0,
    interval_seconds: float = 0.0,
    *,
    noise_threshold: int = 0,
    require_consecutive: int = 1,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan video for change points in a region.

    Returns list of ``{timestamp, magnitude}`` dicts.
    """
    if threshold <= 0:
        threshold = config.SCREENSPACE_CHANGE_RATIO_THRESHOLD
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_DEFAULT_INTERVAL
    if noise_threshold <= 0:
        noise_threshold = config.SCREENSPACE_NOISE_THRESHOLD

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    results: list[dict[str, Any]] = []
    # Reuse frame N's blur+gray as frame N+1's previous side.
    prev_gray: list[np.ndarray | None] = [None]
    buf = _ConsecutiveBuffer(require_consecutive)
    # change_grid only feeds the Change heatmap; skip it when heatmaps are off.
    build_grid = "change" in config.SCREENSPACE_HEATMAP_TOOLS
    grid = config.SCREENSPACE_CHANGE_HEATMAP_GRID
    min_frac = config.SCREENSPACE_CHANGE_HEATMAP_MIN_FRAC

    mask_for = region_masker(region)

    def _cb(ts: float, pixels: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False
        gray = blur_gray(pixels)
        if prev_gray[0] is not None:
            _, mask = _frame_diff_layers(prev_gray[0], gray, noise_threshold)
            region_mask = mask_for(pixels)
            if region_mask is not None:
                # Shaped region: count changes inside the polygon only, relative to its area.
                mask = cv2.bitwise_and(mask, region_mask)
                denom = float(np.count_nonzero(region_mask))
            else:
                denom = float(mask.size)
            mag = float(np.count_nonzero(mask)) / denom if denom else 0.0
            if mag >= threshold:
                rd: dict[str, Any] = {"timestamp": ts, "magnitude": round(mag, 4)}
                if build_grid:
                    # Per-cell changed fractions (like flow_grid) so the Change heatmap shows where.
                    cells = (
                        cv2.resize(
                            mask, (grid, grid), interpolation=cv2.INTER_AREA
                        ).astype(np.float32)
                        / 255.0
                    )
                    rd["change_grid"] = sparse_grid_cells(cells, min_frac)
                emitted = buf.push(ts, rd)
                if emitted is not None:
                    results.append(emitted)
                    if on_result:
                        on_result(emitted)
            else:
                buf.reset()
        prev_gray[0] = gray
        report(ts)
        return None

    scan_video_frames(
        video_path,
        region,
        interval_seconds,
        _cb,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=fast_opts,
        profile_kind="change",
    )

    if on_progress:
        on_progress(1.0)
    return results


def scan_similarity(
    video_path: str,
    region: dict[str, int],
    reference_frame: np.ndarray,
    threshold: float = 0.0,
    interval_seconds: float = 0.0,
    *,
    min_run: int = 1,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Find frames where region is similar to a reference.

    Matches count only in runs of *min_run* consecutive samples; a run needs
    every frame scored, so static frames are skipped only when *min_run* is 1.
    Returns list of ``{timestamp, score}`` dicts, sorted by score descending.
    """
    if threshold <= 0:
        threshold = config.SCREENSPACE_SSIM_THRESHOLD
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_DEFAULT_INTERVAL

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    results: list[dict[str, Any]] = []
    ref_phash = compute_phash(reference_frame)
    phash_threshold = config.SCREENSPACE_PHASH_THRESHOLD

    # Pre-resize and preprocess reference frame once
    ref_resized = fit_within(reference_frame, 256)
    cmp_h, cmp_w = ref_resized.shape[:2]
    ref_gray = blur_gray(ref_resized)

    prev_skip_gray: list[np.ndarray | None] = [None]
    gate = _RunGate(min_run)

    def _cb(ts: float, pixels: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False
        # Static-frame skip
        gray = cv2.cvtColor(pixels, cv2.COLOR_BGR2GRAY)
        if gate.size == 1 and _frame_is_static(prev_skip_gray[0], gray):
            report(ts)
            return None
        prev_skip_gray[0] = gray

        score = -1.0
        frame_phash = compute_phash(pixels, gray=gray)
        if ref_phash - frame_phash <= phash_threshold:
            # Always resize candidate to match reference dimensions for SSIM
            ph, pw = pixels.shape[:2]
            if pw != cmp_w or ph != cmp_h:
                cand = cv2.resize(pixels, (cmp_w, cmp_h), interpolation=cv2.INTER_AREA)
            else:
                cand = pixels
            cand_gray = blur_gray(cand)
            score, _ = structural_similarity(ref_gray, cand_gray)
        if score >= threshold:
            for rd in gate.push({"timestamp": ts, "score": round(score, 4)}):
                results.append(rd)
                if on_result:
                    on_result(rd)
                # Detect-first raises the stop flag on the first hit.
                if cancel_flag and cancel_flag():
                    break
        else:
            gate.miss()
        report(ts)
        return None

    scan_video_frames(
        video_path,
        region,
        interval_seconds,
        _cb,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=fast_opts,
        profile_kind="similarity",
    )

    if on_progress:
        on_progress(1.0)
    results.sort(key=lambda r: r["score"], reverse=True)
    return results


def _run_ocr_scan(
    video_path: str,
    region: dict[str, Any],
    interval_seconds: float,
    *,
    scorer: Callable[[list[Any], dict[str, Any]], tuple[bool, dict[str, Any]]],
    params: dict[str, Any],
    profile_kind: str,
    ocr_preprocess: bool,
    require_consecutive: int,
    languages: list[str] | None,
    start_seconds: float,
    end_seconds: float | None,
    on_progress: Callable[[float], None] | None,
    cancel_flag: Callable[[], bool] | None,
    on_result: Callable[[dict[str, Any]], None] | None,
    fast_opts: dict[str, Any] | None,
) -> list[dict[str, Any]]:
    """OCR every sampled frame of *region* and keep the ones *scorer* passes.

    Shared body of :func:`scan_text` and :func:`scan_numbers`. Several frames are
    read at once, but scored, buffered and reported strictly in frame order on
    this thread, so the results match reading one at a time. Frames read past a
    stop are dropped.
    """
    if languages is None:
        languages = ["en"]

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    results: list[dict[str, Any]] = []
    prev_gray: list[np.ndarray | None] = [None]
    buf = _ConsecutiveBuffer(require_consecutive)
    mask_points = region.get("mask_points")

    reads = parallel_ocr_reads(region["w"], region["h"], ocr_preprocess)
    # Frames in order; None marks one skipped as static.
    pending: deque[tuple[float, Future[list[Any]] | None]] = deque()
    failure: list[BaseException] = []

    def _stop() -> bool:
        for _, reading in pending:
            if reading is not None:
                reading.cancel()
        pending.clear()
        return False

    def _settle(keep: int) -> bool:
        """Settle frames in order, waiting until *keep* reads remain; False on a stop."""
        while pending:
            ts, reading = pending[0]
            if reading is not None and not reading.done():
                if sum(r is not None for _, r in pending) <= keep:
                    return True
                wait([reading])
            if cancel_flag and cancel_flag():
                return _stop()
            pending.popleft()
            if reading is None:
                # Unchanged since the last read, so a match on screen still is.
                emitted = buf.carry(ts)
            elif (error := reading.exception()) is not None:
                failure.append(error)
                return _stop()
            else:
                emitted = None
                passed, detail = scorer(reading.result(), params)
                if passed:
                    emitted = buf.push(ts, {"timestamp": ts, **detail})
                else:
                    buf.reset()
            if emitted is not None:
                results.append(emitted)
                if on_result:
                    on_result(emitted)
            report(ts)
        return True

    def _cb(ts: float, pixels: np.ndarray) -> bool:
        if cancel_flag and cancel_flag():
            return _stop()
        if _is_static_skip(pixels, prev_gray):
            pending.append((ts, None))
        else:
            reading = pool.submit(
                read,
                pixels,
                languages=languages,
                preprocess=ocr_preprocess,
                mask_points=mask_points,
            )
            pending.append((ts, reading))
        # Spare frames queue behind the running reads, so a slow one stalls nobody.
        return _settle(2 * (reads - 1))

    read = profiling.bind(_ocr_region_readings)
    with ThreadPoolExecutor(reads, thread_name_prefix="ocr-read") as pool:
        try:
            scan_video_frames(
                video_path,
                region,
                interval_seconds,
                _cb,
                start_seconds=start_seconds,
                end_seconds=end_seconds,
                duration=vid_duration,
                fast_opts=fast_opts,
                profile_kind=profile_kind,
            )
            _settle(0)
        finally:
            _stop()
    if failure:
        raise failure[0]

    if on_progress:
        on_progress(1.0)
    return results


def scan_text(
    video_path: str,
    region: dict[str, Any],
    search_string: str,
    interval_seconds: float = 2.0,
    *,
    fuzzy_threshold: float = 0.0,
    ocr_confidence_threshold: float | None = None,
    ocr_preprocess: bool = False,
    ocr_normalize: str = "off",
    require_consecutive: int = 1,
    languages: list[str] | None = None,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan for text appearances in a region with the PP-OCR engine.

    Raises ``FileNotFoundError`` up front when the vendored models are missing.
    """
    if fuzzy_threshold <= 0:
        fuzzy_threshold = config.SCREENSPACE_OCR_FUZZY_THRESHOLD
    ocr_confidence_threshold = _effective_ocr_confidence_threshold(
        ocr_confidence_threshold
    )
    require_models(languages)
    text_params: dict[str, Any] = {
        "search_string": search_string,
        "fuzzy_threshold": fuzzy_threshold,
        "ocr_confidence_threshold": ocr_confidence_threshold,
        "ocr_normalize": ocr_normalize,
    }
    return _run_ocr_scan(
        video_path,
        region,
        interval_seconds,
        scorer=_score_text_readings,
        params=text_params,
        profile_kind="text",
        ocr_preprocess=ocr_preprocess,
        require_consecutive=require_consecutive,
        languages=languages,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        on_progress=on_progress,
        cancel_flag=cancel_flag,
        on_result=on_result,
        fast_opts=fast_opts,
    )


def scan_numbers(
    video_path: str,
    region: dict[str, Any],
    operator: str,
    target_value: float = 0,
    interval_seconds: float = 2.0,
    *,
    range_min: float | None = None,
    range_max: float | None = None,
    ocr_confidence_threshold: float | None = None,
    ocr_preprocess: bool = False,
    integers_only: bool = False,
    require_consecutive: int = 1,
    languages: list[str] | None = None,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan for numeric values in a region and apply a comparison.

    Uses the PP-OCR engine to read text, parses numbers from it, and returns
    timestamps where the detected number satisfies the comparison.
    """
    if operator not in _VALID_OPERATORS:
        raise ValueError(
            f"Unknown operator '{operator}'. Must be one of: {', '.join(_VALID_OPERATORS)}"
        )

    ocr_confidence_threshold = _effective_ocr_confidence_threshold(
        ocr_confidence_threshold
    )
    require_models(languages)
    numbers_params: dict[str, Any] = {
        "operator": operator,
        "target_value": target_value,
        "range_min": range_min,
        "range_max": range_max,
        "ocr_confidence_threshold": ocr_confidence_threshold,
        # Post-filter in _score_numbers_readings (the engine has no
        # recognition allowlist): decimals and signed values are rejected.
        "integers_only": integers_only,
    }
    return _run_ocr_scan(
        video_path,
        region,
        interval_seconds,
        scorer=_score_numbers_readings,
        params=numbers_params,
        profile_kind="numbers",
        ocr_preprocess=ocr_preprocess,
        require_consecutive=require_consecutive,
        languages=languages,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        on_progress=on_progress,
        cancel_flag=cancel_flag,
        on_result=on_result,
        fast_opts=fast_opts,
    )


def generate_timelapse(
    video_path: str | list[str],
    region: dict[str, int],
    speedup_factor: float,
    output_path: str,
    output_format: str = "mp4",
    *,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    sample_interval: float = 0.0,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    concat: bool = False,
) -> str | None:
    """Generate a cropped timelapse via ffmpeg.

    A list of *video_path* parts encodes one timelapse over the stitched
    timeline (*concat* marks the concat-demuxer list this recurses with).

    *sample_interval* controls frame sampling (seconds between captured
    frames).  0 means every frame is used.

    Reports encoding progress through *on_progress* by parsing ffmpeg's
    ``-progress`` output.  Checks *cancel_flag* periodically to allow
    early termination.

    Returns the output file path on success and ``None`` when *cancel_flag*
    stopped it. Raises ``RuntimeError`` when ffmpeg could not be started or
    exited non-zero — the two states need different endings (a cancelled task
    is not a failed one), and both callers turn the exception into a failed
    node/task with the message attached.
    """
    # One part needs no concat list; probing that list would fail.
    if not isinstance(video_path, str) and len(video_path) == 1:
        video_path = video_path[0]
    if not isinstance(video_path, str):
        timeline = video.timeline_or_none(video_path)
        if end_seconds is None and timeline is not None:
            end_seconds = timeline[-1][1] + timeline[-1][2]
        with video._concat_list_file(video_path) as list_path:
            return generate_timelapse(
                list_path,
                region,
                speedup_factor,
                output_path,
                output_format,
                start_seconds=start_seconds,
                end_seconds=end_seconds,
                sample_interval=sample_interval,
                on_progress=on_progress,
                cancel_flag=cancel_flag,
                concat=True,
            )

    # gif output has no H.264 encoder to choose, so it never probes for one.
    encoder = video.resolve_video_encoder() if output_format != "gif" else "libx264"

    def build(enc: str) -> list[str]:
        return build_timelapse_command(
            video_path,
            region,
            speedup_factor,
            output_path,
            output_format,
            start_seconds=start_seconds,
            end_seconds=end_seconds,
            sample_interval=sample_interval,
            encoder=enc,
            concat=concat,
        )

    # Estimate output duration for progress calculation.
    input_duration = 0.0
    if end_seconds is not None and end_seconds > start_seconds:
        input_duration = end_seconds - start_seconds
    else:
        _, vid_dur = _probe_video_meta(video_path)
        if vid_dur > 0:
            input_duration = max(vid_dur - start_seconds, 0.0)

    expected_out_us = (
        (input_duration / speedup_factor * 1_000_000) if input_duration > 0 else 0
    )

    def encode(enc: str) -> int | None:
        """Run one encode attempt; returns ffmpeg's rc, or None if cancelled.

        A failure to *spawn* raises rather than returning None: the caller reads
        None as "the user cancelled", and a missing ffmpeg reported as a cancel
        is how a broken install used to show up as a completed timelapse task
        with no output file.
        """
        # Use Popen with -progress to get real-time encoding updates
        cmd = build(enc) + ["-progress", "pipe:1"]
        try:
            # stderr DEVNULL: an unread PIPE would fill its buffer and deadlock ffmpeg.
            proc = subprocess.Popen(
                cmd, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL
            )
            assert proc.stdout is not None  # guaranteed by stdout=PIPE
        except FileNotFoundError as exc:
            raise RuntimeError(
                "ffmpeg is not installed or not found in PATH — cannot encode a timelapse."
            ) from exc
        except OSError as exc:
            raise RuntimeError(f"Could not start ffmpeg: {exc}") from exc

        if on_progress:
            on_progress(0.0)

        try:
            for line in proc.stdout:
                text = line.decode("utf-8", errors="replace").strip()
                if (
                    text.startswith("out_time_us=")
                    and expected_out_us > 0
                    and on_progress
                ):
                    try:
                        us = int(text.split("=", 1)[1])
                        on_progress(min(us / expected_out_us, 0.99))
                    except (ValueError, ZeroDivisionError):
                        pass
                if cancel_flag and cancel_flag():
                    utils.terminate_subprocess(proc)
                    return None
        finally:
            if proc.stdout:
                proc.stdout.close()
            proc.wait()
        return proc.returncode

    returncode = encode(encoder)
    if returncode is not None and returncode != 0 and encoder != "libx264":
        # One-shot hardware fallback like video.run_ffmpeg_encode; progress parsing needs its own Popen loop.
        video.note_hw_encode_failure(encoder)
        returncode = encode("libx264")

    # None is a cancel: return before on_progress(1.0).
    if returncode is None:
        return None

    if returncode != 0:
        # Raise before on_progress(1.0); None here would read as a cancel (see docstring).
        raise RuntimeError(f"ffmpeg exited with code {returncode} encoding timelapse")

    if on_progress:
        on_progress(1.0)
    return output_path


def scan_template(
    video_path: str,
    region: dict[str, int],
    template_image: np.ndarray,
    threshold: float = 0.0,
    interval_seconds: float = 0.0,
    *,
    template_mask: np.ndarray | None = None,
    template_scale: float = 1.0,
    min_matches: int = 1,
    max_matches: int = 0,
    min_run: int = 1,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan video for frames containing the template image.

    *template_scale* resizes the uploaded template before matching
    (e.g. ``0.5`` for a template captured at 2x the in-video scale).  An
    optional *template_mask* restricts matching to non-transparent regions
    of an uploaded PNG. A real *region* rect scopes the search to matches
    centered inside it — pick Full frame to search anywhere. A frame is a hit
    only when its match count sits in *min_matches*..*max_matches* (a zero
    max means no cap), and only inside a run of *min_run* hit samples.

    Returns list of ``{timestamp, matches, best_score, match_count}`` dicts.
    """
    if threshold <= 0:
        threshold = config.SCREENSPACE_TEMPLATE_MATCH_THRESHOLD
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_DEFAULT_INTERVAL

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    results: list[dict[str, Any]] = []

    scaled_template, scaled_mask = _scale_template(
        template_image, template_mask, template_scale
    )

    # Task-constant template prep, hoisted out of the callback. Degenerate templates never match.
    _prepared = _prepare_template(scaled_template, scaled_mask)
    if _prepared[2]:  # degenerate template
        if on_progress:
            on_progress(1.0)
        return results

    _nms_overlap = config.SCREENSPACE_TEMPLATE_NMS_OVERLAP
    _cb = _box_match_callback(
        lambda work_frame, _gray, _scale_back, window: _match_template_prepared(
            work_frame, _prepared, threshold, _nms_overlap, window=window
        ),
        region,
        fast_opts,
        results,
        report,
        cancel_flag,
        on_result,
        min_matches,
        max_matches,
        min_run,
    )

    scan_video_full_frames(
        video_path,
        interval_seconds,
        _cb,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=fast_opts,
        profile_kind="template",
    )

    if on_progress:
        on_progress(1.0)
    return results


def scan_shape(
    video_path: str,
    region: dict[str, int],
    shape_image: np.ndarray,
    threshold: float = 0.0,
    interval_seconds: float = 0.0,
    *,
    shape_mask: np.ndarray | None = None,
    scale_min: float = 0.0,
    scale_max: float = 0.0,
    scale_steps: int = 0,
    scale_y_min: float = 0.0,
    scale_y_max: float = 0.0,
    scale_y_steps: int = 0,
    min_matches: int = 1,
    max_matches: int = 0,
    min_run: int = 1,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan video for frames containing the reference shape's outline.

    Edge-based matching swept across a geometric scale ladder
    (*scale_min*..*scale_max*, *scale_steps* rungs): color/theme changes and
    size drift survive where template matching misses. An optional
    *shape_mask* restricts the reference to non-transparent PNG regions.
    *scale_y_min*/*scale_y_max* unlink the axes into an independent vertical
    ladder (see :func:`_prepare_shape_reference`). A real *region* rect scopes
    the search to matches centered inside it — pick Full frame to search
    anywhere (template's always-full-frame semantics). *min_matches* and
    *max_matches* bound the per-frame match count and *min_run* the run length,
    as in :func:`scan_template`.

    Returns list of ``{timestamp, matches, best_score, match_count}`` dicts.
    """
    if threshold <= 0:
        threshold = config.SCREENSPACE_SHAPE_MATCH_THRESHOLD
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_DEFAULT_INTERVAL

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    results: list[dict[str, Any]] = []

    # Task-constant reference prep, hoisted out of the callback. A degenerate reference never matches.
    _prepared = _prepare_shape_reference(
        shape_image,
        shape_mask,
        scale_min,
        scale_max,
        scale_steps,
        scale_y_min,
        scale_y_max,
        scale_y_steps,
    )
    if not _prepared:
        if on_progress:
            on_progress(1.0)
        return results

    _nms_overlap = config.SCREENSPACE_TEMPLATE_NMS_OVERLAP
    outer_workers = max(1, config.SCREENSPACE_PARALLEL_WORKERS)
    cpu_capacity = max(1, (os.cpu_count() or 1) // outer_workers)
    rung_workers = min(4, cpu_capacity, len(_prepared))
    executor = (
        ThreadPoolExecutor(max_workers=rung_workers) if rung_workers > 1 else None
    )

    def _match(
        work_frame: np.ndarray,
        curr_gray: np.ndarray,
        scale_back: int,
        window: tuple[float, float, float, float] | None,
    ) -> list[dict[str, Any]]:
        # The static check already converted the full frame; reuse it unless downscaled.
        edges = _frame_edge_map(work_frame, curr_gray if scale_back == 1 else None)
        return match_shape(edges, _prepared, threshold, _nms_overlap, window, executor)[
            0
        ]

    _cb = _box_match_callback(
        _match,
        region,
        fast_opts,
        results,
        report,
        cancel_flag,
        on_result,
        min_matches,
        max_matches,
        min_run,
    )

    try:
        scan_video_full_frames(
            video_path,
            interval_seconds,
            _cb,
            start_seconds=start_seconds,
            end_seconds=end_seconds,
            duration=vid_duration,
            fast_opts=fast_opts,
            profile_kind="shape",
        )
    finally:
        if executor is not None:
            executor.shutdown()

    if on_progress:
        on_progress(1.0)
    return results


def scan_flow(
    video_path: str,
    region: dict[str, int],
    magnitude_threshold: float = 0.0,
    interval_seconds: float = 0.0,
    *,
    require_consecutive: int = 1,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan video for motion in a region using dense optical flow.

    Returns list of ``{timestamp, magnitude, angle}`` dicts where
    magnitude exceeds *magnitude_threshold*.
    """
    if magnitude_threshold <= 0:
        magnitude_threshold = config.SCREENSPACE_FLOW_MAGNITUDE_THRESHOLD
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_DEFAULT_INTERVAL

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    results: list[dict[str, Any]] = []
    prev_gray: list[np.ndarray | None] = [None]
    # prev_gray's <=256px flow downscale, carried so each frame resizes once. None when uncomputed.
    prev_small: list[np.ndarray | None] = [None]
    buf = _ConsecutiveBuffer(require_consecutive)
    mask_for = region_masker(region)

    def _cb(ts: float, pixels: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False
        curr_gray = cv2.cvtColor(pixels, cv2.COLOR_BGR2GRAY)
        # Static frame: ~zero flow would reset the run anyway. Short-circuit; still advance prev_gray.
        if _frame_is_static(prev_gray[0], curr_gray):
            buf.reset()
            prev_gray[0] = curr_gray
            prev_small[0] = None
            report(ts)
            return None
        small_curr: np.ndarray | None = None
        if prev_gray[0] is not None:
            small_prev = prev_small[0]
            if small_prev is None:
                small_prev, _ = flow_downscale(prev_gray[0])
            small_curr, small_mask = flow_downscale(curr_gray, mask_for(pixels))
            # grid_min_magnitude defers the grid to frames that pass the threshold below.
            flow_result = compute_optical_flow(
                small_prev,
                small_curr,
                return_grid=True,
                mask=small_mask,
                grid_min_magnitude=magnitude_threshold,
            )
            if flow_result["magnitude"] >= magnitude_threshold:
                rd: dict[str, Any] = {
                    "timestamp": ts,
                    "magnitude": flow_result["magnitude"],
                    "angle": flow_result["angle"],
                    "flow_grid": flow_result.get("flow_grid", []),
                }
                emitted = buf.push(ts, rd)
                if emitted is not None:
                    results.append(emitted)
                    if on_result:
                        # Keep incremental updates lightweight (no grid)
                        on_result(
                            {
                                "timestamp": emitted["timestamp"],
                                "magnitude": emitted["magnitude"],
                                "angle": emitted["angle"],
                            }
                        )
            else:
                buf.reset()
        prev_gray[0] = curr_gray
        prev_small[0] = small_curr
        report(ts)
        return None

    scan_video_frames(
        video_path,
        region,
        interval_seconds,
        _cb,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=fast_opts,
        profile_kind="flow",
    )

    if on_progress:
        on_progress(1.0)
    return results


def scan_scene(
    video_path: str,
    region: dict[str, int],
    reference_scenes: list[dict[str, Any]],
    threshold: float = 0.0,
    interval_seconds: float = 0.0,
    *,
    min_run: int = 1,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Classify frames by similarity to reference scene fingerprints.

    *reference_scenes* is a list of ``{name: str, frame: np.ndarray}``
    dicts, optionally with a per-scene ``threshold`` float.  Each
    frame's region is fingerprinted and compared against all references;
    the best match above its threshold is reported. A match counts only in a
    run of *min_run* consecutive samples of the same scene.

    Returns list of ``{timestamp, scene_name, score}`` dicts.
    """
    default_threshold = (
        threshold if threshold > 0 else config.SCREENSPACE_SCENE_SIMILARITY_THRESHOLD
    )
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_DEFAULT_INTERVAL

    # Shaped regions must mask both sides; each reference rasterizes the mask at its own size.
    mask_for = region_masker(region)
    ref_fps: list[tuple[str, dict[str, Any], float]] = []
    for ref in reference_scenes:
        fp = compute_scene_fingerprint(ref["frame"], mask=mask_for(ref["frame"]))
        ref_thresh = float(ref.get("threshold", default_threshold))
        ref_fps.append((ref["name"], fp, ref_thresh))

    if not ref_fps:
        return []

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    results: list[dict[str, Any]] = []
    prev_skip_gray: list[np.ndarray | None] = [None]
    gate = _RunGate(min_run)
    run_scene: list[str] = [""]

    def _cb(ts: float, pixels: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False

        # Static-frame skip; a run needs every frame scored.
        curr_gray = cv2.cvtColor(pixels, cv2.COLOR_BGR2GRAY)
        if gate.size == 1 and _frame_is_static(prev_skip_gray[0], curr_gray):
            report(ts)
            return None
        prev_skip_gray[0] = curr_gray

        fp = compute_scene_fingerprint(pixels, mask=mask_for(pixels))
        best_name = ""
        best_score = 0.0
        best_thresh = default_threshold
        for ref_name, ref_fp, ref_thresh in ref_fps:
            score = compare_scene_fingerprints(fp, ref_fp)
            if score > best_score:
                best_score = score
                best_name = ref_name
                best_thresh = ref_thresh

        if best_score >= best_thresh:
            # A different scene starts a new run.
            if best_name != run_scene[0]:
                gate.miss()
                run_scene[0] = best_name
            row = {
                "timestamp": ts,
                "scene_name": best_name,
                "score": round(best_score, 4),
            }
            for rd in gate.push(row):
                results.append(rd)
                if on_result:
                    on_result(rd)
                # Detect-first raises the stop flag on the first hit.
                if cancel_flag and cancel_flag():
                    break
        else:
            gate.miss()
            run_scene[0] = ""
        report(ts)
        return None

    scan_video_frames(
        video_path,
        region,
        interval_seconds,
        _cb,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=fast_opts,
        profile_kind="scene",
    )

    if on_progress:
        on_progress(1.0)
    return results


def scan_inactivity(
    video_path: str,
    region: dict[str, int],
    threshold: int = 0,
    min_duration: float = 0.0,
    interval_seconds: float = 0.0,
    *,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan video for inactivity spans (near-duplicate consecutive frames).

    Uses perceptual hashing to compare consecutive frames.  When frames
    remain similar (Hamming distance <= *threshold*) for at least
    *min_duration* seconds, a span result is emitted.

    Returns list of ``{start, end, duration, avg_distance}`` dicts.
    """
    if threshold <= 0:
        threshold = config.SCREENSPACE_INACTIVITY_PHASH_THRESHOLD
    if min_duration <= 0:
        min_duration = config.SCREENSPACE_INACTIVITY_MIN_DURATION
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_DEFAULT_INTERVAL

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    results: list[dict[str, Any]] = []
    prev_hash: list[PHash | None] = [None]
    prev_skip_gray: list[np.ndarray | None] = [None]
    span_start: list[float | None] = [None]
    span_distances: list[list[int]] = [[]]
    last_ts: list[float] = [start_seconds]

    def _extend_span(ts: float, dist: int) -> None:
        # Frame is similar — extend or start span.
        if span_start[0] is None:
            # Clamp so an early match can't start the span before the scan start.
            span_start[0] = max(start_seconds, ts - interval_seconds)
        span_distances[0].append(dist)

    def _flush_span(span_end: float) -> None:
        if span_start[0] is not None:
            dur = span_end - span_start[0]
            if dur >= min_duration:
                dists = span_distances[0]
                avg_dist = sum(dists) / len(dists) if dists else 0.0
                rd = {
                    "start": round(span_start[0], 2),
                    "end": round(span_end, 2),
                    "duration": round(dur, 2),
                    "avg_distance": round(avg_dist, 2),
                }
                results.append(rd)
                if on_result:
                    on_result(rd)
        span_start[0] = None
        span_distances[0] = []

    def _cb(ts: float, pixels: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False

        last_ts[0] = ts

        # Static frame: phash distance is ~0. Extend the span at 0; keep baselines for drift.
        curr_gray = cv2.cvtColor(pixels, cv2.COLOR_BGR2GRAY)
        if _frame_is_static(prev_skip_gray[0], curr_gray):
            _extend_span(ts, 0)
            report(ts)
            return None
        prev_skip_gray[0] = curr_gray

        curr_hash = compute_phash(pixels, gray=curr_gray)

        if prev_hash[0] is not None:
            dist = int(curr_hash - prev_hash[0])
            if dist <= threshold:
                _extend_span(ts, dist)
            else:
                # Frame changed — flush any active span
                _flush_span(ts - interval_seconds)
        prev_hash[0] = curr_hash

        report(ts)
        return None

    scan_video_frames(
        video_path,
        region,
        interval_seconds,
        _cb,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=fast_opts,
        profile_kind="inactivity",
    )

    # Flush final span if video ended during an inactive period
    _flush_span(last_ts[0])

    if on_progress:
        on_progress(1.0)
    return results


def _boundary_rep_pixels(pixels: np.ndarray) -> np.ndarray:
    """Downscale a settled frame to a small period representative (max 64 px).

    Retaining the frame (≈12 KB) rather than its HSV histogram (≈1 MB) keeps the
    per-period memory tiny; the post-run pass recomputes fingerprints on demand.
    """
    h, w = pixels.shape[:2]
    longest = max(h, w)
    if longest > 64:
        scale = 64.0 / longest
        return cv2.resize(
            pixels,
            (max(1, int(w * scale)), max(1, int(h * scale))),
            interpolation=cv2.INTER_AREA,
        )
    return pixels.copy()


def _scene_label(index: int) -> str:
    """Human-readable scene label for a period's cluster index (0 → 'Scene A')."""
    return f"Scene {utils.index_to_letter(index)}"


def _boundaries_from_periods(
    periods: list[dict[str, Any]], end_seconds: float
) -> list[dict[str, Any]]:
    """Turn a consolidated period list into boundary result dicts.

    ``periods[0]`` is the initial period (video start, no entering boundary); a
    boundary exists at the start of every period after it. Each result carries
    the span it opens as ``period_start``/``period_end`` and the label of the
    scene it enters as ``scene_label`` (set by the labeler; falls back to a
    sequential label by position when absent).
    """
    results: list[dict[str, Any]] = []
    for k in range(1, len(periods)):
        p = periods[k]
        period_end = (
            periods[k + 1]["start_ts"]
            if k + 1 < len(periods)
            else round(end_seconds, 2)
        )
        results.append(
            {
                "timestamp": p["start_ts"],
                "distance": p["entry_dist"],
                "_confidence": round(p["entry_conf"], 4),
                "period_start": p["start_ts"],
                "period_end": period_end,
                "scene_label": p.get("scene_label") or _scene_label(k),
            }
        )
    return results


def _greedy_cluster(
    fps: list[dict[str, Any]], threshold: float
) -> tuple[list[int], list[dict[str, Any]]]:
    """First-fit cluster fingerprints; return per-item cluster ids and representatives."""
    ids: list[int] = []
    reps: list[dict[str, Any]] = []
    for fp in fps:
        for ci, rep in enumerate(reps):
            if 1.0 - compare_scene_fingerprints(fp, rep) < threshold:
                ids.append(ci)
                break
        else:
            ids.append(len(reps))
            reps.append(fp)
    return ids, reps


def _consolidate_boundary_periods(
    periods: list[dict[str, Any]],
    *,
    end_seconds: float,
    merge_threshold: float,
    short_period_seconds: float,
    relative_prune_enabled: bool,
    relative_prune_factor: float,
    type_threshold: float = 1.0,
    min_boundaries_for_prune: int = 4,
) -> list[dict[str, Any]]:
    """Post-run sanity pass over the scene/hybrid period list.

    Principle: *merge periods that aren't really different, and dissolve
    transient interruptions.* A forward-only scan can't know that the scene a
    few seconds ahead is identical to the one before a boundary; this global
    pass can. Each period carries a settled-frame ``pixels`` representative;
    fingerprints are computed lazily here and cached on the period dict.

    Steps: (1) a fixed-point merge loop — drop a boundary when the two periods
    it separates are the same scene (rule B), or dissolve a *short* transient
    period bracketed by identical scenes (rule A); (2) a session-relative prune
    that drops boundaries far weaker than the median (gated).
    """
    periods = [dict(p) for p in periods]
    if len(periods) <= 1:
        return _boundaries_from_periods(periods, end_seconds)

    def _fp(p: dict[str, Any]) -> dict[str, Any]:
        fp = p.get("_fp")
        if fp is None:
            fp = compute_scene_fingerprint(p["pixels"])
            p["_fp"] = fp
        return fp

    def _scene_dist(a: dict[str, Any], b: dict[str, Any]) -> float:
        return 1.0 - compare_scene_fingerprints(_fp(a), _fp(b))

    def _run_merge_passes(plist: list[dict[str, Any]]) -> list[dict[str, Any]]:
        changed = True
        while changed and len(plist) > 1:
            changed = False
            # Rule B: adjacent-merge — same scene on both sides → spurious boundary.
            i = 1
            while i < len(plist):
                if _scene_dist(plist[i - 1], plist[i]) < merge_threshold:
                    del plist[i]  # boundary i removed; period i absorbed into i-1
                    changed = True
                else:
                    i += 1
            # Rule A: round-trip — a short transient bracketed by the same scene.
            i = 1
            while i < len(plist) - 1:
                duration = plist[i + 1]["start_ts"] - plist[i]["start_ts"]
                if (
                    duration < short_period_seconds
                    and _scene_dist(plist[i - 1], plist[i + 1]) < merge_threshold
                ):
                    del plist[i + 1]  # drop both boundaries bracketing the transient
                    del plist[i]
                    changed = True
                else:
                    i += 1
        return plist

    periods = _run_merge_passes(periods)

    # Session-relative prune: drop boundaries far below the median strength.
    if relative_prune_enabled and (len(periods) - 1) >= min_boundaries_for_prune:
        dists = sorted(float(p["entry_dist"]) for p in periods[1:])
        n = len(dists)
        median = dists[n // 2] if n % 2 else (dists[n // 2 - 1] + dists[n // 2]) / 2.0
        cutoff = relative_prune_factor * median
        periods = [periods[0]] + [
            p for p in periods[1:] if float(p["entry_dist"]) >= cutoff
        ]
        # Pruning can leave same-scene neighbors adjacent; merge again to collapse them.
        periods = _run_merge_passes(periods)

    # Scene labels (A1, B1): tight clustering picks the number, loose clustering the letter.
    scene_ids, scene_reps = _greedy_cluster([_fp(p) for p in periods], merge_threshold)
    type_of_scene, _ = _greedy_cluster(scene_reps, type_threshold)

    # Number the distinct scenes within each type, in first-appearance order.
    type_scenes: dict[int, list[int]] = {}
    for sid in range(len(scene_reps)):
        type_scenes.setdefault(type_of_scene[sid], []).append(sid)

    # Label: Scene <type letter><scene number within type>.
    for p, sid in zip(periods, scene_ids, strict=True):
        tid = type_of_scene[sid]
        scene_num = type_scenes[tid].index(sid) + 1
        p["scene_label"] = f"Scene {utils.index_to_letter(tid)}{scene_num}"

    return _boundaries_from_periods(periods, end_seconds)


def _scan_boundaries_phash(
    video_path: str,
    *,
    interval_seconds: float,
    start_seconds: float,
    end_seconds: float,
    vid_duration: float,
    boundary_opts: dict[str, Any],
    report: Callable[[float], None],
    threshold: int,
    min_gap: float,
    cancel_flag: Callable[[], bool] | None,
    on_result: Callable[[dict[str, Any]], None] | None,
) -> list[dict[str, Any]]:
    """Consecutive-frame phash spikes, streamed live via *on_result*."""
    results: list[dict[str, Any]] = []
    prev_hash: list[PHash | None] = [None]
    last_boundary_ts: list[float | None] = [None]
    eps = config.SCREENSPACE_BOUNDARY_CONFIDENCE_EPSILON
    prev_skip_gray: list[np.ndarray | None] = [None]

    def _cb_phash(ts: float, pixels: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False
        # Static frame: phash distance ~0 can't be a boundary. Skip compute_phash; keep prev_hash as baseline.
        curr_gray = cv2.cvtColor(pixels, cv2.COLOR_BGR2GRAY)
        if _frame_is_static(prev_skip_gray[0], curr_gray):
            report(ts)
            return None
        prev_skip_gray[0] = curr_gray
        curr_hash = compute_phash(pixels, gray=curr_gray)
        if prev_hash[0] is not None:
            dist = int(curr_hash - prev_hash[0])
            within_gap = (
                last_boundary_ts[0] is not None and ts - last_boundary_ts[0] < min_gap
            )
            if dist >= threshold and not within_gap:
                conf = 1.0 if threshold <= 0 else (dist - threshold) / float(threshold)
                conf = max(eps, min(conf, 1.0))
                rd = {
                    "timestamp": round(ts, 2),
                    "distance": dist,
                    "_confidence": round(conf, 4),
                    # phash has nothing to cluster; labels run sequentially per boundary.
                    "scene_label": _scene_label(len(results) + 1),
                }
                results.append(rd)
                if on_result:
                    on_result(rd)
                last_boundary_ts[0] = ts
        prev_hash[0] = curr_hash
        report(ts)
        return None

    scan_video_full_frames(
        video_path,
        interval_seconds,
        _cb_phash,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=boundary_opts,
        profile_kind="boundary",
    )
    return results


def _scan_boundaries_scene(
    video_path: str,
    *,
    interval_seconds: float,
    start_seconds: float,
    end_seconds: float,
    vid_duration: float,
    boundary_opts: dict[str, Any],
    report: Callable[[float], None],
    threshold: int,
    min_gap: float,
    cancel_flag: Callable[[], bool] | None,
    on_result: Callable[[dict[str, Any]], None] | None,
    is_hybrid: bool,
) -> list[dict[str, Any]]:
    """Period-reference scene model plus the consolidation pass; emits final boundaries."""
    prev_hash: list[PHash | None] = [None]
    last_boundary_ts: list[float | None] = [None]
    eps = config.SCREENSPACE_BOUNDARY_CONFIDENCE_EPSILON
    scene_threshold = config.SCREENSPACE_BOUNDARY_SCENE_THRESHOLD
    confirm_window = max(1, config.SCREENSPACE_BOUNDARY_CONFIRM_WINDOW)
    ref_fp: list[dict[str, Any] | None] = [None]
    periods: list[dict[str, Any]] = []
    # Pending run of consecutive samples above threshold vs the period reference.
    pending: dict[str, Any] = {"count": 0, "start_ts": 0.0, "phash_seen": False}

    def _reset_pending() -> None:
        pending["count"] = 0
        pending["start_ts"] = 0.0
        pending["phash_seen"] = False

    def _cb_scene(ts: float, pixels: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False

        fp = compute_scene_fingerprint(pixels)
        phash_spike = False
        if is_hybrid:
            curr_hash = compute_phash(pixels)
            if prev_hash[0] is not None:
                phash_spike = int(curr_hash - prev_hash[0]) >= threshold
            prev_hash[0] = curr_hash

        ref = ref_fp[0]
        if ref is None:
            # First sample seeds the initial period (video start, no boundary).
            ref_fp[0] = fp
            periods.append(
                {
                    "start_ts": round(start_seconds, 2),
                    "pixels": _boundary_rep_pixels(pixels),
                    "entry_dist": 0,
                    "entry_conf": 0.0,
                }
            )
        else:
            dist_raw = 1.0 - compare_scene_fingerprints(fp, ref)
            if dist_raw >= scene_threshold:
                if pending["count"] == 0:
                    pending["start_ts"] = ts
                    pending["phash_seen"] = False
                pending["count"] += 1
                if phash_spike:
                    pending["phash_seen"] = True
                if pending["count"] >= confirm_window:
                    # Advance the reference on every sustained shift; a suppressed event must not freeze ref_fp.
                    within_gap = (
                        last_boundary_ts[0] is not None
                        and pending["start_ts"] - last_boundary_ts[0] < min_gap
                    )
                    hybrid_ok = (not is_hybrid) or pending["phash_seen"]
                    if not within_gap and hybrid_ok:
                        conf = (
                            1.0
                            if scene_threshold <= 0
                            else (dist_raw - scene_threshold) / scene_threshold
                        )
                        conf = max(eps, min(conf, 1.0))
                        periods.append(
                            {
                                "start_ts": round(pending["start_ts"], 2),
                                "pixels": _boundary_rep_pixels(pixels),
                                "entry_dist": round(dist_raw * 100),
                                "entry_conf": conf,
                            }
                        )
                        last_boundary_ts[0] = pending["start_ts"]
                    ref_fp[0] = fp  # settled reference = the confirming frame
                    _reset_pending()
            else:
                _reset_pending()

        report(ts)
        return None

    scan_video_full_frames(
        video_path,
        interval_seconds,
        _cb_scene,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=boundary_opts,
        profile_kind="boundary",
    )

    final = _consolidate_boundary_periods(
        periods,
        end_seconds=end_seconds,
        merge_threshold=config.SCREENSPACE_BOUNDARY_MERGE_THRESHOLD,
        short_period_seconds=config.SCREENSPACE_BOUNDARY_SHORT_PERIOD_SECONDS,
        relative_prune_enabled=config.SCREENSPACE_BOUNDARY_RELATIVE_PRUNE_ENABLED,
        relative_prune_factor=config.SCREENSPACE_BOUNDARY_RELATIVE_PRUNE_FACTOR,
        type_threshold=config.SCREENSPACE_BOUNDARY_TYPE_THRESHOLD,
    )
    if on_result:
        for rd in final:
            on_result(rd)
    return final


def scan_boundaries(
    video_path: str,
    region: dict[str, int] | None = None,
    threshold: int = 0,
    min_gap: float = 0.0,
    interval_seconds: float = 0.0,
    *,
    metric: str = "phash",
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan the full frame for scene boundaries.

    Three metrics (``metric``):

    - ``"phash"``: fires when the perceptual-hash Hamming distance to the
      *previous* sampled frame is ≥ *threshold*, debounced by *min_gap* seconds.
      Streams each boundary live via *on_result*.
    - ``"scene"``: measures each sample's content fingerprint against the
      *current period's* reference rather than the previous frame, firing only
      when the distance crosses ``SCREENSPACE_BOUNDARY_SCENE_THRESHOLD`` and
      *holds* for ``SCREENSPACE_BOUNDARY_CONFIRM_WINDOW`` samples. Motion-robust.
    - ``"hybrid"``: a confirmed scene shift also corroborated by a phash spike —
      catches hard cuts while rejecting motion (spikes that don't sustain) and
      slow fades (drift with no spike).

    ``scene``/``hybrid`` consolidate afterwards
    (:func:`_consolidate_boundary_periods`) and emit ``on_result`` only for the
    *final* boundaries, so the progress bar advances live but ticks all appear at
    completion. This param defaults to ``"phash"``; the tool layer applies the
    policy default (``config.SCREENSPACE_BOUNDARY_METRIC``).

    Region is ignored (full-frame only) and exists for signature parity. Returns
    ``{timestamp, distance, _confidence}`` dicts, scene/hybrid also carrying
    ``period_start``/``period_end``.
    """
    if threshold <= 0:
        threshold = config.SCREENSPACE_BOUNDARY_PHASH_THRESHOLD
    if min_gap <= 0:
        min_gap = config.SCREENSPACE_BOUNDARY_MIN_GAP_SECONDS
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_BOUNDARY_INTERVAL
    metric = (metric or "phash").strip().lower()
    if metric not in ("phash", "scene", "hybrid"):
        metric = "phash"
    use_scene = metric in ("scene", "hybrid")

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    # Downscale at the pipe without phash_skip: this scanner samples every interval itself.
    boundary_opts = dict(fast_opts or {})
    boundary_opts.setdefault(
        "max_region_dim",
        config.SCREENSPACE_BOUNDARY_SCENE_HASH_DIM
        if use_scene
        else config.SCREENSPACE_BOUNDARY_HASH_DIM,
    )
    boundary_opts.pop("phash_skip", None)

    scanner = _scan_boundaries_scene if use_scene else _scan_boundaries_phash
    extra = {"is_hybrid": metric == "hybrid"} if use_scene else {}
    results = scanner(
        video_path,
        interval_seconds=interval_seconds,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        vid_duration=vid_duration,
        boundary_opts=boundary_opts,
        report=report,
        threshold=threshold,
        min_gap=min_gap,
        cancel_flag=cancel_flag,
        on_result=on_result,
        **extra,
    )
    if on_progress:
        on_progress(1.0)
    return results


def scan_attention(
    video_path: str,
    region: dict[str, int] | None = None,
    shift_threshold: float = 0.0,
    interval_seconds: float = 0.0,
    *,
    ema_alpha: float = 0.0,
    weights: dict[str, float] | None = None,
    center_bias: float | None = None,
    include_face: bool | None = None,
    start_seconds: float = 0.0,
    end_seconds: float | None = None,
    on_progress: Callable[[float], None] | None = None,
    cancel_flag: Callable[[], bool] | None = None,
    on_result: Callable[[dict[str, Any]], None] | None = None,
    fast_opts: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Scan the full frame for predicted visual attention (saliency).

    Every sampled frame lands in the *returned* list carrying a
    ``saliency_grid`` — that list feeds heatmap generation, where each frame
    contributes one unit of dwell. ``on_result`` streams only *confirmed
    attention shifts* (the EMA-smoothed saliency peak jumped at least
    *shift_threshold* in normalized distance and persisted for
    ``SCREENSPACE_ATTENTION_SHIFT_CONFIRM`` samples); the worker derives
    events from that stream, so the timeline shows shifts, not every sample.

    No phash-skip and no static-frame short-circuit, on purpose: a static
    screen stared at for 30 s must accumulate 30 s of heat (dwell weighting),
    and the EMA + shift-confirm counters assume uniform sampling.

    Region is ignored (full-frame only); the parameter exists for signature
    parity. Returns ``{timestamp, saliency_grid, peak_x, peak_y, peak_value}``
    dicts; shift frames additionally carry ``shift``, ``shift_distance``,
    ``_confidence``, and ``from_x/from_y/to_x/to_y``.
    """
    if shift_threshold <= 0:
        shift_threshold = config.SCREENSPACE_ATTENTION_SHIFT_THRESHOLD
    if interval_seconds <= 0:
        interval_seconds = config.SCREENSPACE_ATTENTION_INTERVAL
    if ema_alpha <= 0:
        ema_alpha = config.SCREENSPACE_ATTENTION_EMA_ALPHA
    ema_alpha = min(1.0, ema_alpha)
    shift_confirm = max(1, config.SCREENSPACE_ATTENTION_SHIFT_CONFIRM)

    wants_face = (
        include_face
        if include_face is not None
        else config.SCREENSPACE_ATTENTION_FACE_CHANNEL
    )
    if wants_face and not face_detection_available():
        utils.warning_print("No face cascade in this OpenCV; scanning without faces.")

    window = _resolve_scan_window(video_path, start_seconds, end_seconds)
    if window is None:
        return []
    _, vid_duration, end_seconds, total_range = window
    report = _progress_fn(on_progress, start_seconds, total_range)

    # Downsize at the pipe without dropping frames (docstring says why); saliency runs at WORKING_DIM.
    attention_opts = dict(fast_opts or {})
    attention_opts.setdefault(
        "max_region_dim", config.SCREENSPACE_ATTENTION_WORKING_DIM
    )
    attention_opts.pop("phash_skip", None)

    results: list[dict[str, Any]] = []
    prev_gray: list[np.ndarray | None] = [None]
    smoothed: list[np.ndarray | None] = [None]
    # Shift state: last emitted focus plus a candidate that must persist shift_confirm samples.
    last_emitted: list[tuple[float, float] | None] = [None]
    pending: list[dict[str, Any] | None] = [None]

    def _dist(a: tuple[float, float], b: tuple[float, float]) -> float:
        return float(np.hypot(a[0] - b[0], a[1] - b[1]))

    def _cb(ts: float, pixels: np.ndarray) -> bool | None:
        if cancel_flag and cancel_flag():
            return False
        combined, curr_gray = compute_saliency_map(
            pixels,
            prev_gray[0],
            weights=weights,
            center_bias=center_bias,
            include_face=include_face,
        )
        prev_gray[0] = curr_gray
        prev_smoothed = smoothed[0]
        if prev_smoothed is not None and prev_smoothed.shape == combined.shape:
            combined = ema_alpha * combined + (1.0 - ema_alpha) * prev_smoothed
        smoothed[0] = combined

        peak_x, peak_y, peak_value = saliency_peak(combined)
        rd: dict[str, Any] = {
            "timestamp": round(ts, 2),
            "saliency_grid": saliency_grid_from_map(
                combined,
                config.SCREENSPACE_ATTENTION_GRID,
                config.SCREENSPACE_ATTENTION_GRID_MIN_MAG,
            ),
            "peak_x": peak_x,
            "peak_y": peak_y,
            "peak_value": peak_value,
        }
        results.append(rd)

        peak = (peak_x, peak_y)
        prev_focus = last_emitted[0]
        if prev_focus is None:
            last_emitted[0] = peak  # seed on the first sample; never an event
        elif _dist(peak, prev_focus) < shift_threshold:
            pending[0] = None
        else:
            cand = pending[0]
            anchor: tuple[float, float] = cand["anchor"] if cand else peak
            if cand is None or _dist(peak, anchor) > 0.5 * shift_threshold:
                # New or wandered-off target: restart confirmation, keeping its result to stamp on emit.
                new_cand: dict[str, Any] = {
                    "count": 1,
                    "anchor": peak,
                    "peak_value": peak_value,
                    "result": rd,
                }
                cand = new_cand
                anchor = peak
                pending[0] = cand
            else:
                cand["count"] += 1
            if int(cand["count"]) >= shift_confirm:
                shift_distance = _dist(anchor, prev_focus)
                confidence = float(cand["peak_value"]) * min(
                    1.0, shift_distance / (2.0 * shift_threshold)
                )
                confidence = round(max(0.05, min(1.0, confidence)), 4)
                shift_rd: dict[str, Any] = cand["result"]
                shift_rd.update(
                    {
                        "shift": True,
                        "shift_distance": round(shift_distance, 4),
                        "_confidence": confidence,
                        "from_x": prev_focus[0],
                        "from_y": prev_focus[1],
                        "to_x": anchor[0],
                        "to_y": anchor[1],
                    }
                )
                if on_result:
                    stream_rd = dict(shift_rd)
                    stream_rd.pop("saliency_grid", None)
                    on_result(stream_rd)
                last_emitted[0] = anchor
                pending[0] = None

        report(ts)
        return None

    scan_video_full_frames(
        video_path,
        interval_seconds,
        _cb,
        start_seconds=start_seconds,
        end_seconds=end_seconds,
        duration=vid_duration,
        fast_opts=attention_opts,
        profile_kind="attention",
    )
    if on_progress:
        on_progress(1.0)
    return results
