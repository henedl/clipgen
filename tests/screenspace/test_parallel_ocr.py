"""Text and Numbers scans read several frames at once but settle them in order."""

import threading
import time
from typing import Any

import numpy as np
import pytest

import config
import screenspace
import screenspace_frames
import screenspace_ocr
import screenspace_scans

_REGION = {"x": 0, "y": 0, "w": 60, "h": 40}
_BOX = [(0, 0), (10, 0), (10, 10), (0, 10)]


class _LevelEngine:
    """Reads a frame's grey level as its text; later frames finish first."""

    def __init__(self, fail_on=None):
        self.fail_on = fail_on
        self.lock = threading.Lock()
        self.active = self.peak = self.reads = 0

    def __call__(self, pixels):
        level = int(pixels[0, 0, 0])
        with self.lock:
            self.active += 1
            self.reads += 1
            self.peak = max(self.peak, self.active)
            slow = self.reads % 3 == 1
        time.sleep(0.004 if slow else 0.0005)
        with self.lock:
            self.active -= 1
        if level == self.fail_on:
            raise ValueError(f"cannot read {level}")
        return [(_BOX, str(level), 0.5 + level / 600)]


@pytest.fixture
def engine(monkeypatch):
    fake = _LevelEngine()
    screenspace_ocr._ocr_engines.clear()
    monkeypatch.setattr(screenspace_ocr, "_build_ocr_reader", lambda _m: fake)
    monkeypatch.setattr(screenspace_scans, "require_models", lambda *_a: None)
    monkeypatch.setattr(screenspace_frames, "_probe_video_meta", lambda _p: (30.0, 1e3))
    yield fake
    screenspace_ocr._ocr_engines.clear()
    assert screenspace_ocr._ocr_active == {"reads": 0, "pixels": 0}
    assert not [t for t in threading.enumerate() if t.name.startswith("ocr-read")]


def _feed(monkeypatch, levels, step=1.0):
    """Play one flat grey frame per level."""

    def scan(_path, region, _interval, callback, *, start_seconds=0.0, **_kw):
        for i, level in enumerate(levels):
            if i * step < start_seconds:
                continue
            frame = np.full((region["h"], region["w"], 3), level, np.uint8)
            if callback(i * step, frame) is False:
                return

    monkeypatch.setattr(screenspace_scans, "scan_video_frames", scan)


def _scan(monkeypatch, reads, **kwargs: Any):
    """One Numbers scan; everything a caller can see of it."""
    monkeypatch.setattr(config, "SCREENSPACE_OCR_READS", reads)
    streamed, progress = [], []
    kwargs.setdefault("on_result", streamed.append)
    results = screenspace.scan_numbers(
        "/v.mp4", _REGION, "gte", 100, on_progress=progress.append, **kwargs
    )
    return results, streamed, progress


# Static runs, drift, hits, misses and single-frame flickers.
_LEVELS = [
    int(v)
    for v in np.random.default_rng(4).choice([20, 21, 90, 100, 101, 140, 200, 230], 160)
] + [150] * 12


@pytest.mark.parametrize("hold", [1, 2, 3])
@pytest.mark.parametrize("step", [1.0, 0.1])
def test_parallel_reads_match_one_at_a_time(monkeypatch, engine, hold, step):
    _feed(monkeypatch, _LEVELS, step)
    one = _scan(monkeypatch, 1, require_consecutive=hold)
    assert engine.peak == 1
    many = _scan(monkeypatch, 8, require_consecutive=hold)
    assert engine.peak > 1
    assert many == one
    assert len(one[0]) > 5 and one[0] == one[1]
    assert one[2] == sorted(one[2])


def test_text_scan_matches_with_mask_and_preprocess(monkeypatch, engine):
    _feed(monkeypatch, _LEVELS)
    region = {**_REGION, "mask_points": [[[0, 0], [1, 0], [1, 1], [0, 1]]]}
    runs = []
    for reads in (1, 8):
        monkeypatch.setattr(config, "SCREENSPACE_OCR_READS", reads)
        runs.append(screenspace.scan_text("/v.mp4", region, "2", ocr_preprocess=True))
    assert runs[0] == runs[1] != []


def test_static_frames_are_not_read(monkeypatch, engine):
    _feed(monkeypatch, [100] * 30 + [200] * 30)
    results, _, progress = _scan(monkeypatch, 8, require_consecutive=2)
    assert engine.reads == 2
    assert len(results) == 2 and len(progress) == 61


@pytest.mark.parametrize("reads", [1, 8])
def test_first_hit_stops_the_scan(monkeypatch, engine, reads):
    """Every later frame hits too; none may show."""
    _feed(monkeypatch, [10, 20, 30, 100, 110, 120, 130, 140, 150, 160])
    streamed = []
    results, _, progress = _scan(
        monkeypatch,
        reads,
        on_result=streamed.append,
        cancel_flag=lambda: bool(streamed),
    )
    assert [r["timestamp"] for r in results] == [3.0]
    assert streamed == results
    assert progress == [0.0, 0.001, 0.002, 0.003, 1.0]


@pytest.mark.parametrize("reads", [1, 8])
def test_cancel_leaves_no_trace_of_later_frames(monkeypatch, engine, reads):
    levels = list(range(100, 250, 5))
    _feed(monkeypatch, levels)
    streamed = []
    results, _, _ = _scan(
        monkeypatch,
        reads,
        on_result=streamed.append,
        cancel_flag=lambda: len(streamed) >= 7,
    )
    assert [r["number_found"] for r in results] == levels[:7]
    assert streamed == results
    assert engine.reads < len(levels)


@pytest.mark.parametrize("bad", [0, 9, 19])
@pytest.mark.parametrize("reads", [1, 8])
def test_a_failed_read_keeps_the_events_before_it(monkeypatch, engine, reads, bad):
    levels = list(range(100, 200, 5))
    engine.fail_on = levels[bad]
    _feed(monkeypatch, levels)
    streamed = []
    with pytest.raises(ValueError, match=f"cannot read {levels[bad]}"):
        _scan(monkeypatch, reads, on_result=streamed.append)
    assert [r["number_found"] for r in streamed] == levels[:bad]


def test_pause_and_resume_match_an_unbroken_scan(monkeypatch, engine):
    levels = [int(v) for v in np.random.default_rng(1).permutation(range(60, 250, 3))]
    _feed(monkeypatch, levels)
    monkeypatch.setattr(config, "SCREENSPACE_OCR_READS", 8)

    def run(pause_after=None):
        worker = screenspace.ScreenspaceWorker()
        task = screenspace.create_task(
            "numbers",
            "P01",
            "s_P01.mp4",
            ["/v.mp4"],
            "r",
            _REGION,
            parameters={"operator": "gte", "target_value": 100, "end_seconds": 64.0},
        )
        seen = [0]

        def notify():
            seen[0] += 1
            if pause_after is not None and seen[0] == 1:
                worker.pause()

        worker._tasks[task["id"]] = task
        task["status"] = "running"
        # The 0.5 s notify throttle fires at once on a fresh task.
        worker.on_progress_update = notify
        worker._execute_task_body(task)
        if pause_after is not None:
            assert task["status"] == "paused"
            assert len(task["result"]) < 40
            worker.on_progress_update = None
            worker.resume()
            assert task["status"] == "queued"
            worker._execute_task_body(task)
        assert task["status"] == "completed"
        return task["result"]

    whole = run()
    assert len(whole) > 40
    assert run(pause_after=1) == whole


def test_two_scans_share_one_engine_and_its_limit(monkeypatch):
    fake, built = _LevelEngine(), []

    def build(model):
        built.append(model)
        time.sleep(0.02)
        return fake

    screenspace_ocr._ocr_engines.clear()
    monkeypatch.setattr(screenspace_ocr, "_build_ocr_reader", build)
    monkeypatch.setattr(config, "SCREENSPACE_OCR_READS", 3)
    frame = np.full((40, 60, 3), 100, np.uint8)

    def read():
        for _ in range(10):
            screenspace_ocr._ocr_readtext(["en"], frame)

    threads = [threading.Thread(target=read) for _ in range(8)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    screenspace_ocr._ocr_engines.clear()
    assert built == ["default"]
    assert fake.reads == 80 and fake.peak == 3


def test_small_reads_cannot_starve_a_large_one(monkeypatch):
    monkeypatch.setattr(config, "SCREENSPACE_OCR_READS", 4)
    monkeypatch.setattr(config, "SCREENSPACE_OCR_MAX_PIXELS", 100)
    stop, passed = threading.Event(), threading.Event()
    peak = []

    def small():
        while not stop.is_set():
            with screenspace_ocr._ocr_slot(30):
                peak.append(screenspace_ocr._ocr_active["pixels"])
                time.sleep(0.001)

    def large():
        time.sleep(0.02)
        # Over the limit on its own, so it waits for an empty room.
        with screenspace_ocr._ocr_slot(150):
            assert screenspace_ocr._ocr_active["reads"] == 1
            passed.set()

    threads = [threading.Thread(target=small) for _ in range(4)]
    threads.append(threading.Thread(target=large))
    for t in threads:
        t.start()
    ok = passed.wait(timeout=10)
    stop.set()
    for t in threads:
        t.join()
    assert ok and max(peak) <= 100


@pytest.mark.parametrize(
    ("cores", "threads", "small", "large"),
    [(1, 1, 1, 1), (2, 1, 2, 2), (4, 2, 3, 2), (8, 4, 5, 2), (12, 6, 7, 2)],
)
def test_reads_follow_cores_and_region_size(monkeypatch, cores, threads, small, large):
    monkeypatch.setattr(screenspace_ocr.os, "cpu_count", lambda: cores)
    assert screenspace_ocr._ocr_threads() == threads
    assert screenspace_ocr.parallel_ocr_reads(260, 60) == small
    assert screenspace_ocr.parallel_ocr_reads(1920, 1080) == large
    assert screenspace_ocr.parallel_ocr_reads(3840, 2160) == large


def test_a_zero_size_region_finds_nothing(engine):
    """The real frame scan warns and skips it."""
    region = {"x": 0, "y": 0, "w": 0, "h": 0}
    assert screenspace.scan_text("/v.mp4", region, "x") == []
    assert engine.reads == 0
