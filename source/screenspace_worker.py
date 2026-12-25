"""Screenspace background worker.

A daemon-thread task queue running analysis tasks sequentially, with
pause/resume/cancel, multi-video timeline mapping, heatmap rendering, and event
generation.
"""

import copy
import queue
import threading
import time
from collections.abc import Callable
from concurrent.futures import Future, ThreadPoolExecutor
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import config
import profiling
import redact
import utils
import video
from screenspace_tools import TOOLS, TimelapseTool
from screenspace_heatmap import (
    GridLayers,
    build_grid_layers,
    grid_layer_count,
    generate_attention_heatmap,
    generate_change_heatmap,
    generate_flow_heatmap,
    generate_heatmap_gif,
    generate_rolling_heatmap_gif,
    generate_template_heatmap,
    sprite_grid,
)
from screenspace_manifest import (
    TASK_STATUS_CANCELLED,
    TASK_STATUS_COMPLETED,
    TASK_STATUS_FAILED,
    TASK_STATUS_PAUSED,
    TASK_STATUS_QUEUED,
    TASK_STATUS_RUNNING,
    _offset_result_times,
    generate_events_from_results,
)
from screenspace_multitool import _multitool_has_offset
from screenspace_frames import _probe_video_meta

# Shutdown marker put on the task queue.
_SENTINEL = object()

# Heatmap-only per-frame grids; stripped from reads and dropped after heatmaps write.
_SERVER_ONLY_GRID_KEYS = ("change_grid", "saliency_grid")

# Task flags that stop a scan; _first_hit is detect-first's own, apart from a cancel.
_STOP_KEYS = ("_cancelled", "_paused_flag", "_first_hit")

# Keys the frontend turns into image URLs; each must name a file on disk.
_HEATMAP_FILE_KEYS = ("heatmap", "heatmap_gif", "heatmap_rolling_gif")


def _published_name(path: str | None) -> str | None:
    """Return *path*'s basename, but only if it is a non-empty file on disk.

    A generator that claims success for a file that never landed turns into a
    404 in the browser with nothing logged anywhere — the whole heatmap strip
    reads as dead links. Verify before publishing so a broken write shows up as
    a missing section (and a warning) instead.
    """
    if not path:
        return None
    p = Path(path)
    try:
        if p.is_file() and p.stat().st_size > 0:
            return p.name
    except OSError:
        pass
    utils.warning_print(f"Heatmap artifact reported success but is not on disk: {path}")
    return None


def _heatmap_gif_attachments(info: dict[str, Any] | None, key: str) -> dict[str, Any]:
    """Turn a :func:`_save_animation` descriptor into task attachment keys.

    The ``*_sprite`` value is pure geometry — frame count and cell shape, both
    intrinsic to the GIF — that lets the frontend size the thumb and map hover
    position to a frame before any image arrives. The sheet itself is rendered
    on demand from the GIF, so nothing extra lands in the user's output folder.
    """
    if not info:
        return {}
    name = _published_name(info.get("path"))
    if not name:
        return {}
    # A single-frame GIF is a still; no descriptor means plain playback.
    if info["frames"] < 2:
        return {key: name}
    cols, rows = sprite_grid(info["frames"])
    return {
        key: name,
        f"{key}_sprite": {
            "cols": cols,
            "rows": rows,
            "frames": info["frames"],
            "w": info["w"],
            "h": info["h"],
        },
    }


def _drop_missing_heatmaps(task: dict[str, Any], out_dir: Path) -> None:
    """Strip heatmap keys from *task* whose files are absent from *out_dir*."""
    for key in _HEATMAP_FILE_KEYS:
        name = task.get(key)
        if isinstance(name, str) and name and not (out_dir / name).is_file():
            task.pop(key, None)
            task.pop(f"{key}_sprite", None)


def _strip_server_grids(seq: list[Any]) -> list[Any]:
    """Result rows without the server-only grid keys."""
    return [
        {k: v for k, v in r.items() if k not in _SERVER_ONLY_GRID_KEYS}
        if isinstance(r, dict)
        else r
        for r in seq
    ]


def _fire(callback: Callable[[], None] | None, label: str) -> None:
    """Call an optional worker callback; warn instead of raising on failure."""
    if not callback:
        return
    try:
        callback()
    except Exception as exc:
        utils.warning_print(f"{label} callback failed: {exc}")


def _frame_size(video_paths: list[str]) -> tuple[int, int]:
    """First video's frame size, 1920x1080 when unprobeable."""
    props = video.probe_video_properties(video_paths[0])
    if not props:
        return 1920, 1080
    return props.get("width", 1920), props.get("height", 1080)


def _copy_task_for_read(
    task: dict[str, Any], include_results: bool = True
) -> dict[str, Any]:
    """Deep-copy a task for external reads, omitting server-only grid payloads.

    ``change_grid``/``saliency_grid`` are large per-frame data consumed once by
    heatmap generation and never sent to the client (unlike ``flow_grid``, which
    the flow overlay needs). Excluding them before the deep copy keeps
    progress-driven SSE reads (~every 0.5s on long Change/Attention scans) from
    repeatedly duplicating per-frame grids that are immediately discarded by the
    API layer.

    ``include_results=False`` drops the ever-growing ``result``/``_raw_results``
    lists entirely (reporting ``result_count`` instead), so status ticks stop
    deep-copying the whole detection list every 0.5s; clients pull new results
    via :meth:`ScreenspaceWorker.get_task_result_tail`.
    """
    slim = dict(task)
    if include_results:
        for key in ("result", "_raw_results"):
            seq = task.get(key)
            if isinstance(seq, list) and seq:
                slim[key] = _strip_server_grids(seq)
    else:
        res = task.get("result")
        # Old frontend count: list → len, truthy non-list → 1, else 0.
        slim["result_count"] = len(res) if isinstance(res, list) else (1 if res else 0)
        slim.pop("result", None)
        slim.pop("_raw_results", None)
    return copy.deepcopy(slim)


def _floor_interval(params: dict[str, Any], video_path: str) -> dict[str, Any]:
    """*params* with ``interval`` raised to one frame of *video_path*.

    Shorter asks add no samples, but would stretch settings counted in samples.
    """
    interval = params.get("interval") or 0
    if interval <= 0:
        return params
    fps, _duration = _probe_video_meta(video_path)
    if fps <= 0 or interval * fps >= 1:
        return params
    return {**params, "interval": 1.0 / fps}


def dispatch_tool_scan(
    tool: Any,
    video_paths: list[str],
    region_coords: dict[str, int],
    params: dict[str, Any],
    *,
    task_id: str,
    scan_mode: str,
    on_progress: Callable[[float], None],
    cancel_flag: Callable[[], bool],
    on_result: Callable[[dict[str, Any]], None] | None,
    fast_opts: dict[str, Any] | None,
) -> Any:
    """Run one tool's ``scan`` over a participant's source video(s).

    For a single-video participant, scans ``video_paths[0]`` directly. For a
    multi-video participant (a session split across files), maps the task's
    GLOBAL ``[start, end]`` window (``params['start_seconds']`` /
    ``['end_seconds']``) onto the concatenated timeline, scans each spanned
    sub-video at its local offsets, and shifts emitted result times back onto the
    global timeline (tagging each with its ``_source_video``). ``params`` is
    expected pre-resolved (fast-scan interval scaling already applied).

    Shared by :meth:`ScreenspaceWorker._dispatch` and the Workflows ``ss_scan``
    node so both get identical single/multi-video behavior.
    """
    if not video_paths:
        return []
    timeline = video.timeline_or_none(video_paths)
    if timeline is None or isinstance(tool, TimelapseTool):
        # Timelapse encodes one file over every part; per-part runs would overwrite it.
        params = _floor_interval(params, video_paths[0])
        return tool.scan(
            video_paths[0],
            region_coords,
            {**params, "video_paths": video_paths} if timeline else params,
            task_id=task_id,
            scan_mode=scan_mode,
            on_progress=on_progress,
            cancel_flag=cancel_flag,
            on_result=on_result,
            fast_opts=fast_opts,
        )

    # Multi-video: split the GLOBAL range across sub-videos; results shift back
    # to global time.
    total = timeline[-1][1] + timeline[-1][2]
    global_start = params.get("start_seconds", 0.0) or 0.0
    global_end = params.get("end_seconds")
    if global_end is None:
        global_end = total
    pieces = utils.map_global_range_to_segments(timeline, global_start, global_end)
    if not pieces:
        return []
    piece_durations = [le - ls for _index, ls, le in pieces]
    span = sum(piece_durations) or 1.0
    accumulated = 0.0
    all_results: list[dict[str, Any]] = []
    for (index, local_start, local_end), piece_dur in zip(
        pieces, piece_durations, strict=True
    ):
        if cancel_flag():
            break
        cumulative = timeline[index][2]
        source_name = Path(timeline[index][0]).name
        frac_start = accumulated / span
        frac_end = (accumulated + piece_dur) / span

        def piece_progress(
            p: float, _a: float = frac_start, _b: float = frac_end
        ) -> None:
            on_progress(_a + p * (_b - _a))

        def piece_on_result(
            rd: dict[str, Any],
            _cum: int = cumulative,
            _src: str = source_name,
        ) -> None:
            if on_result is not None:
                shifted = dict(rd)
                _offset_result_times(shifted, _cum)
                shifted["_source_video"] = _src
                on_result(shifted)

        piece_params = {
            **params,
            "start_seconds": local_start,
            "end_seconds": local_end,
        }
        piece_results = tool.scan(
            timeline[index][0],
            region_coords,
            _floor_interval(piece_params, timeline[index][0]),
            task_id=task_id,
            scan_mode=scan_mode,
            on_progress=piece_progress,
            cancel_flag=cancel_flag,
            on_result=piece_on_result,
            fast_opts=fast_opts,
        )
        for rd in piece_results or []:
            _offset_result_times(rd, cumulative)
            rd["_source_video"] = source_name
            all_results.append(rd)
        accumulated += piece_dur
    on_progress(1.0)
    return all_results


class ScreenspaceWorker:
    """Background thread that processes analysis tasks sequentially."""

    def __init__(self) -> None:
        self._queue: queue.PriorityQueue[Any] = queue.PriorityQueue()
        self._tasks: dict[str, dict[str, Any]] = {}
        self._lock = threading.Lock()
        self._thread: threading.Thread | None = None
        self._running = False
        self._paused = threading.Event()
        self.on_task_complete: Callable[[], None] | None = None
        self.on_progress_update: Callable[[], None] | None = None

    def start(self) -> None:
        """Start the worker thread."""
        self._running = True
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()

    def restore_tasks(self, tasks: list[dict[str, Any]]) -> None:
        """Load historical tasks into the worker (completed/failed/cancelled).

        Tasks the manifest froze mid-flight (``running``/``queued``/``paused``
        — a previous session crashed or was quit during a scan) are demoted to
        ``failed``: no thread will ever continue them after a restart, and
        restoring them verbatim left the task list (and the Overview
        "analysis is still running" banner) claiming a scan was in progress
        forever.

        Heatmap filenames are re-checked against the output directory and
        dropped when the file is gone: the manifest records basenames, so an
        output directory that was cleared or moved between sessions otherwise
        restores a strip of permanently broken images with nothing to explain it.
        """
        in_flight = (TASK_STATUS_RUNNING, TASK_STATUS_QUEUED, TASK_STATUS_PAUSED)
        out_dir = Path(utils.get_effective_output_dir())
        with self._lock:
            for t in tasks:
                if not t.get("id"):
                    continue
                restored = copy.deepcopy(t)
                _drop_missing_heatmaps(restored, out_dir)
                old_status = restored.get("status")
                if old_status in in_flight:
                    restored["status"] = TASK_STATUS_FAILED
                    restored["error"] = (
                        f"Interrupted — clipgen exited while this scan was "
                        f"{old_status}. Re-run the task to get results."
                    )
                self._tasks[restored["id"]] = restored

    def stop(self, join_timeout: float = 15) -> None:
        """Signal the worker thread to stop.

        *join_timeout* bounds the wait for the thread: shutdown can afford the
        full default, while an output-folder move passes a short one — the thread is a
        daemon and, once ``_running`` is False and the callbacks are detached,
        it can only finish its current (cancelled) task and exit.
        """
        self._running = False
        self._queue.put((0, "", _SENTINEL))
        if self._thread is not None:
            self._thread.join(timeout=join_timeout)

    def cancel_all(self) -> None:
        """Cancel every queued, paused, or running task (used when the worker is retired)."""
        with self._lock:
            for task in self._tasks.values():
                if task["status"] in (TASK_STATUS_QUEUED, TASK_STATUS_PAUSED):
                    task["status"] = TASK_STATUS_CANCELLED
                elif task["status"] == TASK_STATUS_RUNNING:
                    task["_cancelled"] = True

    def enqueue(self, task: dict[str, Any]) -> str:
        """Add a task to the queue. Returns the task ID."""
        task_id = task["id"]
        with self._lock:
            self._tasks[task_id] = task
        profiling.op_open(
            "screenspace_task",
            op_id=task_id,
            meta={
                "type": task.get("type", ""),
                "participant": task.get("participant", ""),
            },
        )
        self._requeue(task)
        return task_id

    def _requeue(self, task: dict[str, Any]) -> None:
        """Put *task* on the queue at its priority."""
        self._queue.put((task.get("priority", 100), task["created_at"], task["id"]))

    def cancel(self, task_id: str) -> bool:
        """Cancel a queued, running, or paused task. Returns True if cancelled."""
        with self._lock:
            task = self._tasks.get(task_id)
            if task is None:
                return False
            if task["status"] in (TASK_STATUS_QUEUED, TASK_STATUS_PAUSED):
                task["status"] = TASK_STATUS_CANCELLED
                return True
            if task["status"] == TASK_STATUS_RUNNING:
                task["_cancelled"] = True
                return True
        return False

    def get_task(self, task_id: str) -> dict[str, Any] | None:
        """Return a task dict by ID (thread-safe copy)."""
        with self._lock:
            task = self._tasks.get(task_id)
            if task is None:
                return None
            return _copy_task_for_read(task)

    def get_all_tasks(self, include_results: bool = True) -> list[dict[str, Any]]:
        """Return all tasks (thread-safe copies).

        Tasks flagged ``_remove_on_finish`` (dismissed while running) are hidden:
        they are gone as far as the UI and manifest are concerned, even though
        they linger in ``_tasks`` until their worker thread notices the cancel.

        ``include_results=False`` returns slim status copies (no ``result``/
        ``_raw_results``, just ``result_count``) for the ≈0.5s SSE/poll ticks.
        """
        with self._lock:
            return [
                _copy_task_for_read(t, include_results=include_results)
                for t in self._tasks.values()
                if not t.get("_remove_on_finish")
            ]

    def get_task_result_tail(
        self, task_id: str, since: int = 0
    ) -> tuple[Any, int] | None:
        """Thread-safe copy of a task's result tail from index ``since``.

        Results are appended in scan order during a run (see ``_on_result``), so a
        count cursor yields exactly the new detections and keeps the live-results
        fetch flat. Strips server-only grid payloads like :func:`_copy_task_for_read`.
        Returns ``(tail, total)``, or ``None`` if the task is unknown.
        """
        with self._lock:
            task = self._tasks.get(task_id)
            if task is None:
                return None
            res = task.get("result") or []
            # A timelapse result is one path string; slicing it yields characters.
            if not isinstance(res, list):
                return res, 1
            total = len(res)
            start = max(since, 0)
            tail = res[start:] if start < total else []
            return copy.deepcopy(_strip_server_grids(tail)), total

    def scrub_tasks(self, sub: Callable[[str], str]) -> int:
        """Apply a permanent redaction to every task; returns the change count."""
        with self._lock:
            return redact.scrub_in_place(self._tasks, sub)

    def reorder(self, task_ids: list[str]) -> bool:
        """Reorder queued tasks by the given ID sequence.

        Assigns new priorities so that earlier IDs in the list have
        lower (higher-priority) values.  Drains and re-inserts queue
        items so the PriorityQueue heap reflects the new ordering.
        """
        with self._lock:
            for i, tid in enumerate(task_ids):
                task = self._tasks.get(tid)
                if task and task["status"] == TASK_STATUS_QUEUED:
                    task["priority"] = i + 1

            # Drain the queue and re-insert with updated priorities
            pending_items: list[Any] = []
            while not self._queue.empty():
                try:
                    pending_items.append(self._queue.get_nowait())
                except queue.Empty:
                    break
            for priority, created_at, tid in pending_items:
                task = self._tasks.get(tid) if isinstance(tid, str) else None
                new_priority = task["priority"] if task else priority
                self._queue.put((new_priority, created_at, tid))
        return True

    @property
    def is_alive(self) -> bool:
        """Return whether the worker thread is alive."""
        return self._thread is not None and self._thread.is_alive()

    @property
    def is_paused(self) -> bool:
        """Return whether the queue is paused."""
        return self._paused.is_set()

    def pause(self) -> None:
        """Pause the queue. Stops the running task so it yields partial results."""
        self._paused.set()
        with self._lock:
            for task in self._tasks.values():
                if task["status"] == TASK_STATUS_RUNNING:
                    task["_paused_flag"] = True

    def resume(self) -> None:
        """Resume the queue. Re-enqueues paused tasks from where they left off."""
        self._paused.clear()
        to_resume: list[dict[str, Any]] = []
        with self._lock:
            for task in self._tasks.values():
                if task["status"] == TASK_STATUS_PAUSED:
                    to_resume.append(task)

        for task in to_resume:
            progress = task.get("progress", 0.0)
            params = task.get("parameters", {})

            # Offset joins and timelapse output need every frame; restart from scratch.
            if task.get("type") == "timelapse" or (
                task.get("type") == "multitool"
                and _multitool_has_offset(params.get("steps", []))
            ):
                with self._lock:
                    # A Cancel that raced this Resume wins.
                    if task["status"] != TASK_STATUS_PAUSED:
                        continue
                    task.pop("_partial_results", None)
                    task.pop("_partial_raw", None)
                    task.pop("_progress_offset", None)
                    task.pop("_progress_scale", None)
                    task.pop("_paused_flag", None)
                    task.pop("_first_hit", None)
                    task.pop("_resume_at", None)
                    task["result"] = []
                    task["progress"] = 0.0
                    task["status"] = TASK_STATUS_QUEUED
                self._requeue(task)
                continue

            # A second resume continues from the first resume point.
            start = task.get("_resume_at", params.get("start_seconds", 0.0))
            end = params.get("end_seconds")
            if end is None:
                # Resume math is on the GLOBAL timeline; multi-video end is the
                # total across all parts.
                timeline = video.timeline_or_none(task["video_paths"])
                if timeline is not None:
                    end = timeline[-1][1] + timeline[-1][2]
                else:
                    _, end = _probe_video_meta(task["video_paths"][0])
            # ``progress`` is global; convert to segment-local or a 2nd resume
            # skips frames.
            prev_offset = task.get("_progress_offset", 0.0)
            prev_scale = task.get("_progress_scale", 1.0)
            local = max(0.0, min(1.0, (progress - prev_offset) / prev_scale))
            resume_at = start + local * (end - start)

            with self._lock:
                # A Cancel that raced the probe above wins.
                if task["status"] != TASK_STATUS_PAUSED:
                    continue
                # The in-flight frame emitted past the progress mark; the rescan repeats it.
                task["_partial_results"] = [
                    r
                    for r in task.get("result") or []
                    if r.get("timestamp", -1.0) < resume_at
                ]
                # Raw per-frame stream, not Color's merged spans, feeds the events.
                task["_partial_raw"] = [
                    r
                    for r in task.get("_raw_results", task.get("result")) or []
                    if r.get("timestamp", -1.0) < resume_at
                ]
                task["_progress_offset"] = progress
                task["_progress_scale"] = max(1.0 - progress, 0.001)
                task.pop("_paused_flag", None)
                task.pop("_first_hit", None)
                # Transient: the saved start_seconds must survive a resume.
                task["_resume_at"] = resume_at
                task["status"] = TASK_STATUS_QUEUED

            self._requeue(task)

    def remove_task(self, task_id: str) -> bool:
        """Cancel (if active) and fully remove a task."""
        with self._lock:
            task = self._tasks.get(task_id)
            if task is None:
                return False
            if task["status"] == TASK_STATUS_RUNNING:
                # cancel_flag finds the task by id; keep it in ``_tasks`` until
                # ``_execute_task`` pops it.
                task["_cancelled"] = True
                task["_remove_on_finish"] = True
                return True
            self._tasks.pop(task_id, None)
            return True

    def drain_new_events(self) -> list[dict[str, Any]]:
        """Collect and clear ``_generated_events`` from all tasks. Thread-safe."""
        events: list[dict[str, Any]] = []
        with self._lock:
            for t in self._tasks.values():
                events.extend(t.pop("_generated_events", []))
        return events

    def _write_heatmap_gifs(
        self,
        task_id: str,
        results: list[dict[str, Any]],
        width: int,
        height: int,
        heatmap_type: str,
        *,
        rolling: bool,
        layers: GridLayers | None = None,
    ) -> dict[str, Any]:
        """Write the cumulative (and optionally rolling-window) heatmap GIFs.

        Returns the generated GIF filenames keyed by attachment name, each
        paired with a ``*_sprite`` geometry descriptor the frontend uses to
        hover-scrub the animation (a GIF gives the browser no way to seek).
        """
        out_dir = Path(utils.get_effective_output_dir())
        attachments: dict[str, Any] = {}
        gif_path = str(out_dir / f"heatmap_{task_id}.gif")
        with profiling.span("heatmap.gifs"):
            if rolling:
                # Cumulative and rolling share no state and OpenCV releases the
                # GIL; overlap them.
                roll_path = str(out_dir / f"heatmap_rolling_{task_id}.gif")
                with ThreadPoolExecutor(max_workers=2) as pool:
                    gif_f = pool.submit(
                        generate_heatmap_gif,
                        results,
                        width,
                        height,
                        gif_path,
                        heatmap_type=heatmap_type,
                        layers=layers,
                    )
                    roll_f = pool.submit(
                        generate_rolling_heatmap_gif,
                        results,
                        width,
                        height,
                        roll_path,
                        heatmap_type=heatmap_type,
                        window_frames=config.SCREENSPACE_HEATMAP_ROLLING_WINDOW,
                        layers=layers,
                    )
                    gif = gif_f.result()
                    roll = roll_f.result()
                attachments.update(_heatmap_gif_attachments(gif, "heatmap_gif"))
                attachments.update(
                    _heatmap_gif_attachments(roll, "heatmap_rolling_gif")
                )
            else:
                gif = generate_heatmap_gif(
                    results,
                    width,
                    height,
                    gif_path,
                    heatmap_type=heatmap_type,
                    layers=layers,
                )
                attachments.update(_heatmap_gif_attachments(gif, "heatmap_gif"))
        return attachments

    def _generate_heatmap(
        self,
        task_type: str,
        task_id: str,
        video_paths: list[str],
        region_coords: dict[str, Any],
        results: list[dict[str, Any]],
    ) -> dict[str, Any]:
        """Generate heatmap artifacts for template, flow, change, or attention tasks.

        Pure compute + file I/O — takes primitives instead of the task dict and
        returns the generated filenames keyed by attachment name, so it can run
        *outside* the worker lock (it touches no shared task state). Honors the
        ``SCREENSPACE_HEATMAP_TOOLS`` setting: a tool missing from it returns ``{}``.
        """
        if task_type not in config.SCREENSPACE_HEATMAP_TOOLS:
            return {}
        attachments: dict[str, Any] = {}
        heatmap_path = str(
            Path(utils.get_effective_output_dir()) / f"heatmap_{task_id}.png"
        )
        # Draw grid buckets once and share the layers with the PNG and both GIFs.
        with profiling.span("heatmap.grid_layers"):
            layers = build_grid_layers(results, task_type, grid_layer_count(results))
        if task_type in ("template", "shape"):
            # Shape rows share template's {matches, best_score} contract, so the
            # box-accumulation heatmap applies unchanged.
            w, h = _frame_size(video_paths)
            png = generate_template_heatmap(results, w, h, heatmap_path)
            rolling, gif_layers = True, None
        elif task_type == "attention":
            # Full-frame tool: region_coords is zero, so size to the video frame.
            w, h = _frame_size(video_paths)
            png = generate_attention_heatmap(results, w, h, heatmap_path, layers=layers)
            rolling, gif_layers = True, layers
        else:  # flow or change
            w = region_coords.get("w", 256)
            h = region_coords.get("h", 256)
            generate = (
                generate_flow_heatmap
                if task_type == "flow"
                else generate_change_heatmap
            )
            png = generate(results, w, h, heatmap_path, layers=layers)
            rolling, gif_layers = task_type == "change", layers
        hp = _published_name(png)
        if hp:
            attachments["heatmap"] = hp
        attachments.update(
            self._write_heatmap_gifs(
                task_id, results, w, h, task_type, rolling=rolling, layers=gif_layers
            )
        )
        return attachments

    def _run(self) -> None:
        """Worker loop with concurrent task execution via ThreadPoolExecutor."""
        max_workers = config.SCREENSPACE_PARALLEL_WORKERS
        with ThreadPoolExecutor(max_workers=max_workers) as pool:
            active: dict[str, Future[None]] = {}

            while self._running:
                try:
                    # 1. Collect completed futures
                    done_ids = [tid for tid, f in active.items() if f.done()]
                    for tid in done_ids:
                        future = active.pop(tid)
                        try:
                            future.result()
                        except Exception as exc:
                            utils.warning_print(f"Worker task {tid} raised: {exc}")
                        _fire(self.on_task_complete, "on_task_complete")
                        _fire(self.on_progress_update, "on_progress_update")

                    # 2. If paused, wait
                    if self._paused.is_set():
                        time.sleep(0.25)
                        continue

                    # 3. Submit new tasks if capacity available
                    if len(active) >= max_workers:
                        time.sleep(0.1)
                        continue

                    try:
                        item = self._queue.get(timeout=0.25)
                    except queue.Empty:
                        continue

                    _priority, _created_at, task_id = item
                    if task_id is _SENTINEL:
                        # Wait for active tasks to finish
                        for drain_tid, f in active.items():
                            try:
                                f.result(timeout=10)
                            except Exception as exc:
                                utils.debug_print(
                                    f"Task {drain_tid} raised during shutdown: {exc}"
                                )
                        _fire(self.on_task_complete, "Shutdown on_task_complete")
                        break

                    if self._paused.is_set():
                        self._queue.put(item)
                        time.sleep(0.25)
                        continue

                    with self._lock:
                        task = self._tasks.get(task_id)
                        if task is None or task["status"] != TASK_STATUS_QUEUED:
                            continue
                        task["status"] = TASK_STATUS_RUNNING

                    future = pool.submit(self._execute_task, task)
                    active[task_id] = future

                except Exception as exc:
                    utils.warning_print(f"Worker loop error: {exc}")

    def _execute_task(self, task: dict[str, Any]) -> None:
        """Run the task as one operation record; the body owns the status."""
        task_id = task["id"]
        with profiling.op_run(task_id, kind="screenspace_task"):
            self._execute_task_body(task)
            with self._lock:
                status = str(task.get("status", ""))
                result = task.get("result")
            profiling.op_outcome(task_id, status)
            profiling.op_work(task_id, len(result) if isinstance(result, list) else 0)
        # Resume can land while the scan unwinds; it skipped this task.
        if status == TASK_STATUS_PAUSED and not self._paused.is_set():
            self.resume()

    def _execute_task_body(self, task: dict[str, Any]) -> None:
        """Dispatch task to the appropriate workflow function."""
        task_id = task["id"]

        # Seed incremental results (includes partial results on resume)
        with self._lock:
            t = self._tasks.get(task_id)
            if t:
                t["result"] = list(t.get("_partial_results", []))
                t["_raw_results"] = list(t.get("_partial_raw", []))

        # Per-task throttle for SSE notifications (avoids cross-task race)
        last_notify: list[float] = [0.0]

        def _throttled_notify() -> None:
            now = time.monotonic()
            if now - last_notify[0] >= 0.5:
                last_notify[0] = now
                if self.on_progress_update:
                    self.on_progress_update()

        def _on_progress(progress: float) -> None:
            # Lock-wait timing settles whether SSE-snapshot reads under the same
            # lock actually stall per-frame progress writes.
            _t0 = time.perf_counter() if config.PROFILING else 0.0
            with self._lock:
                if _t0:
                    profiling.add(
                        "worker.progress_lock_wait", time.perf_counter() - _t0
                    )
                t = self._tasks.get(task_id)
                if t and not t.get("_paused_flag"):
                    offset = t.get("_progress_offset", 0.0)
                    scale = t.get("_progress_scale", 1.0)
                    t["progress"] = min(offset + progress * scale, 1.0)
            _throttled_notify()

        def _cancel_flag() -> bool:
            with self._lock:
                t = self._tasks.get(task_id) or {}
                return any(t.get(key) for key in _STOP_KEYS)

        def _on_result(result_dict: dict[str, Any]) -> None:
            with self._lock:
                t = self._tasks.get(task_id)
                if t:
                    if isinstance(t.get("result"), list):
                        t["result"].append(result_dict)
                    if isinstance(t.get("_raw_results"), list):
                        t["_raw_results"].append(result_dict)
                    if t.get("parameters", {}).get("detect_first"):
                        t["_first_hit"] = True
            _throttled_notify()

        try:
            result = self._dispatch(task, _on_progress, _cancel_flag, _on_result)

            def _visible_results(seq: Any) -> Any:
                # Attention exposes confirmed shifts only; the per-sample stream
                # only weights heatmap dwell.
                if task.get("type") == "attention" and isinstance(seq, list):
                    return [r for r in seq if isinstance(r, dict) and r.get("shift")]
                return seq

            # Inputs for deferred (lock-free) heatmap generation, captured under
            # the lock and consumed after it's released.
            heatmap_inputs: tuple[str, list[str], dict[str, Any]] | None = None
            with self._lock:
                t = self._tasks.get(task_id)
                if t:
                    if t.get("_paused_flag"):
                        t["status"] = TASK_STATUS_PAUSED
                        # ``result`` holds this invocation only; prepend the pre-pause
                        # carry-over. Heatmap under-accumulation accepted
                        # (plans/archive/ATTENTION-PLAN.md).
                        partial = t.get("_partial_results")
                        if partial and isinstance(result, list):
                            result = partial + result
                        t["result"] = _visible_results(result)
                    elif t.get("_cancelled"):
                        t["status"] = TASK_STATUS_CANCELLED
                    else:
                        # Normal completion or detect_first early stop
                        partial = t.pop("_partial_results", None)
                        t.pop("_partial_raw", None)
                        if partial and isinstance(result, list):
                            result = partial + result
                        t["status"] = TASK_STATUS_COMPLETED
                        t["result"] = _visible_results(result)
                        t["progress"] = 1.0
                        t.pop("_progress_offset", None)
                        t.pop("_progress_scale", None)
                        t.pop("_resume_at", None)
                        raw = t.pop("_raw_results", [])
                        t["_generated_events"] = generate_events_from_results(t, raw)
                        if isinstance(result, list) and result:
                            # Defer heavy heatmap I/O outside the lock so reads
                            # and cancels stay responsive.
                            heatmap_inputs = (
                                t.get("type", ""),
                                list(t.get("video_paths", [])),
                                dict(t.get("region_coords", {})),
                            )
                    t["completed_at"] = datetime.now(UTC).isoformat()

            # Heatmaps run lock-free (scan is done); strip and attach reacquire
            # it for readers.
            if heatmap_inputs is not None and isinstance(result, list) and result:
                task_type, video_paths, region_coords = heatmap_inputs
                # Own try/except: a failed decorative artifact must not demote a
                # completed scan to `failed`.
                try:
                    attachments = self._generate_heatmap(
                        task_type, task_id, video_paths, region_coords, result
                    )
                except Exception as exc:
                    utils.warning_print(
                        f"Heatmap generation failed for task {task_id}: {exc}"
                    )
                    attachments = {}
                # Drop heatmap-only grids from results. Hold the lock: readers
                # iterate these dicts under it.
                with self._lock:
                    for r in result:
                        if isinstance(r, dict):
                            for key in _SERVER_ONLY_GRID_KEYS:
                                r.pop(key, None)
                    t = self._tasks.get(task_id)
                    if t is not None:
                        t.update(attachments)
                # Completed was already pushed; emit again so clients render the
                # attached heatmap.
                if attachments and self.on_progress_update:
                    self.on_progress_update()
        except Exception as exc:
            with self._lock:
                t = self._tasks.get(task_id)
                if t:
                    t["status"] = TASK_STATUS_FAILED
                    t["error"] = str(exc)
                    t["completed_at"] = datetime.now(UTC).isoformat()
        finally:
            # A task dismissed while running stayed for its cancel; drop it now.
            with self._lock:
                t = self._tasks.get(task_id)
                if t is not None and t.get("_remove_on_finish"):
                    self._tasks.pop(task_id, None)

    def _dispatch(
        self,
        task: dict[str, Any],
        on_progress: Callable[[float], None],
        cancel_flag: Callable[[], bool],
        on_result: Callable[[dict[str, Any]], None] | None = None,
    ) -> Any:
        """Route task to the correct tool via the ``TOOLS`` registry.

        Builds the shared fast-scan ``fast_opts`` payload here so individual
        tool classes only need to declare ``fast_scan_region_dim`` /
        ``supports_fast_scan`` / ``fast_scan_extra_opts`` as class attributes
        (plus ``skips_static`` for tools that need unchanged frames), then delegates the single/multi-video scan to :func:`dispatch_tool_scan`.
        """
        task_type = task["type"]
        tool = TOOLS.get(task_type)
        if tool is None:
            raise ValueError(f"Unknown task type: {task_type}")

        if task_type in config.SCREENSPACE_MASK_FALLBACK_TOOLS and task.get(
            "region_coords", {}
        ).get("mask_points"):
            utils.warning_print(
                f"{task_type}: shaped region — analyzing its bounding rect "
                "(this tool cannot honor a polygon mask)"
            )

        # Shallow copy: fast-scan interval scaling must not persist for pause/resume.
        params = dict(task.get("parameters", {}))
        if "_resume_at" in task:
            params["start_seconds"] = task["_resume_at"]
        scan_mode = params.get("scan_mode", "normal")
        fast_opts: dict[str, Any] | None = None
        if scan_mode == "fast" and tool.supports_fast_scan:
            multiplier = config.SCREENSPACE_FAST_SCAN_INTERVAL_MULTIPLIER
            if params.get("interval", 0) > 0:
                params["interval"] = params["interval"] * multiplier
            fast_opts = {
                "phash_skip": tool.skips_static(params),
                "max_region_dim": tool.fast_scan_region_dim,
                **tool.fast_scan_extra_opts,
            }

        return dispatch_tool_scan(
            tool,
            task["video_paths"],
            task["region_coords"],
            params,
            task_id=task["id"],
            scan_mode=scan_mode,
            on_progress=on_progress,
            cancel_flag=cancel_flag,
            on_result=on_result,
            fast_opts=fast_opts,
        )
