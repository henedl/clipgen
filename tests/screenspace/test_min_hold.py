"""``min_hold``: a match counts only once it has lasted that many seconds."""

import numpy as np
import pytest

import config
import screenspace_frames
import screenspace_scans
import screenspace_server
import screenspace_tools
from screenspace_primitives import _RunGate

REGION = {"x": 0, "y": 0, "w": 40, "h": 40}


def _feed(monkeypatch, frames):
    """Patch frame extraction to hand *frames* (ts, image) to the scan callback."""

    def fake_scan(_video, _region, _interval, callback, **_kw):
        for ts, frame in frames:
            if callback(ts, frame) is False:
                break

    monkeypatch.setattr(screenspace_scans, "scan_video_frames", fake_scan)
    monkeypatch.setattr(
        screenspace_frames, "_probe_video_meta", lambda _p: (30.0, 60.0)
    )


def _solid(bgr):
    return np.full((40, 40, 3), bgr, dtype=np.uint8)


def _noise(seed):
    return np.random.default_rng(seed).integers(0, 256, (40, 40, 3), dtype=np.uint8)


class TestRunGate:
    def test_size_one_passes_everything(self):
        gate = _RunGate(1)
        assert gate.push("a") == ["a"]
        gate.miss()
        assert gate.push("b") == ["b"]

    def test_holds_until_run_is_long_enough(self):
        gate = _RunGate(3)
        assert gate.push(1) == []
        assert gate.push(2) == []
        assert gate.push(3) == [1, 2, 3]
        assert gate.push(4) == [4]

    def test_miss_drops_a_short_run(self):
        gate = _RunGate(2)
        assert gate.push(1) == []
        gate.miss()
        assert gate.push(2) == []
        assert gate.push(3) == [2, 3]


class TestScanHolds:
    def test_color_drops_short_runs(self, monkeypatch):
        red, blue = _solid((0, 0, 255)), _solid((255, 0, 0))
        pattern = [red, blue, red, red, red, blue]
        _feed(monkeypatch, [(float(i), f) for i, f in enumerate(pattern)])
        streamed = []
        spans = screenspace_scans.scan_color(
            "/fake.mp4",
            REGION,
            target_color={"h": 0, "s": 255, "v": 255},
            tolerance={"h": 10, "s": 50, "v": 50},
            interval_seconds=1.0,
            min_run=3,
            on_result=streamed.append,
        )
        assert [r["timestamp"] for r in streamed] == [2.0, 3.0, 4.0]
        assert spans == [{"start": 2.0, "end": 4.0, "duration": 2.0}]

    def test_similarity_needs_a_run_and_scores_static_frames(self, monkeypatch):
        ref = _noise(1)
        other = _noise(2)
        # One stray match, then three identical (static) matching frames.
        frames = [(0.0, ref), (1.0, other), (2.0, ref), (3.0, ref), (4.0, ref)]
        _feed(monkeypatch, frames)
        results = screenspace_scans.scan_similarity(
            "/fake.mp4", REGION, ref, threshold=0.9, interval_seconds=1.0, min_run=2
        )
        assert sorted(r["timestamp"] for r in results) == [2.0, 3.0, 4.0]

    def test_scene_run_restarts_when_the_scene_changes(self, monkeypatch):
        menu, game = _noise(3), _noise(4)
        refs = [{"name": "menu", "frame": menu}, {"name": "game", "frame": game}]
        frames = [(0.0, menu), (1.0, game), (2.0, game), (3.0, menu)]
        _feed(monkeypatch, frames)
        results = screenspace_scans.scan_scene(
            "/fake.mp4", REGION, refs, threshold=0.9, interval_seconds=1.0, min_run=2
        )
        assert [(r["timestamp"], r["scene_name"]) for r in results] == [
            (1.0, "game"),
            (2.0, "game"),
        ]

    def test_box_matches_need_a_run(self):
        hits = {0.0: True, 1.0: False, 2.0: True, 3.0: True}
        results, streamed = [], []

        def match_fn(_frame, _gray, _scale_back, _window):
            return [{"x": 1, "y": 1, "w": 4, "h": 4, "score": 0.9}] if hit[0] else []

        hit = [False]
        cb = screenspace_scans._box_match_callback(
            match_fn,
            {"x": 0, "y": 0, "w": 0, "h": 0},
            None,
            results,
            lambda _ts: None,
            None,
            streamed.append,
            min_run=2,
        )
        for i, (ts, is_hit) in enumerate(hits.items()):
            hit[0] = is_hit
            cb(ts, _noise(10 + i))
        assert [r["timestamp"] for r in results] == [2.0, 3.0]
        assert [r["timestamp"] for r in streamed] == [2.0, 3.0]


class TestDetectFirstWithHold:
    """Detect-first stops at one hit even when a held run releases several."""

    def test_color_stops_at_the_run_start(self, monkeypatch):
        red = _solid((0, 0, 255))
        _feed(monkeypatch, [(float(i), red) for i in range(5)])
        streamed = []
        screenspace_scans.scan_color(
            "/fake.mp4",
            REGION,
            target_color={"h": 0, "s": 255, "v": 255},
            tolerance={"h": 10, "s": 50, "v": 50},
            interval_seconds=1.0,
            min_run=3,
            on_result=streamed.append,
            cancel_flag=lambda: bool(streamed),
        )
        assert [r["timestamp"] for r in streamed] == [0.0]

    def test_similarity_and_scene_stop_at_one(self, monkeypatch):
        ref = _noise(1)
        _feed(monkeypatch, [(float(i), ref) for i in range(5)])
        streamed = []
        screenspace_scans.scan_similarity(
            "/fake.mp4",
            REGION,
            ref,
            threshold=0.9,
            interval_seconds=1.0,
            min_run=3,
            on_result=streamed.append,
            cancel_flag=lambda: bool(streamed),
        )
        assert len(streamed) == 1
        streamed.clear()
        screenspace_scans.scan_scene(
            "/fake.mp4",
            REGION,
            [{"name": "menu", "frame": ref}],
            threshold=0.9,
            interval_seconds=1.0,
            min_run=3,
            on_result=streamed.append,
            cancel_flag=lambda: bool(streamed),
        )
        assert len(streamed) == 1

    def test_box_matches_stop_at_one(self):
        results, streamed = [], []
        cb = screenspace_scans._box_match_callback(
            lambda *_a: [{"x": 1, "y": 1, "w": 4, "h": 4, "score": 0.9}],
            {"x": 0, "y": 0, "w": 0, "h": 0},
            None,
            results,
            lambda _ts: None,
            lambda: bool(streamed),
            streamed.append,
            min_run=3,
        )
        for i in range(3):
            cb(float(i), _noise(20 + i))
        assert [r["timestamp"] for r in results] == [0.0]


class TestToolLayer:
    @pytest.mark.parametrize(
        ("tool", "params", "samples"),
        [
            ("change", {}, 1),
            ("change", {"min_hold": 0.5}, 1),
            ("change", {"min_hold": 2}, 2),
            ("change", {"min_hold": 2, "interval": 0.5}, 4),
            # OCR tools sample every 2 s by default.
            ("text", {"min_hold": 3}, 2),
            ("template", {"min_hold": 3, "interval": 3}, 1),
        ],
    )
    def test_hold_seconds_become_samples(self, tool, params, samples):
        assert screenspace_tools.TOOLS[tool]._hold_samples(params) == samples

    @pytest.mark.parametrize(
        ("tool", "kwarg"),
        [
            ("change", "require_consecutive"),
            ("flow", "require_consecutive"),
            ("text", "require_consecutive"),
            ("numbers", "require_consecutive"),
            ("color", "min_run"),
            ("similarity", "min_run"),
            ("scene", "min_run"),
        ],
    )
    def test_scan_kwargs_carry_the_hold(self, tool, kwarg):
        kwargs = screenspace_tools.TOOLS[tool]._scan_kwargs(
            {"min_hold": 3, "interval": 1}
        )
        assert kwargs[kwarg] == 3

    def test_server_clamps_and_drops_zero(self):
        params = screenspace_server._coerce_task_params("change", {"min_hold": 999})
        assert params["min_hold"] == config.SCREENSPACE_MIN_HOLD_MAX_SECONDS
        params = screenspace_server._coerce_task_params(
            "color", {"target_color": {"h": 0, "s": 255, "v": 255}, "min_hold": 0}
        )
        assert "min_hold" not in params
