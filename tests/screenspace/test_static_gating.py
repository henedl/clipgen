"""Static-frame gating parity + savings for the expensive scans.

Each scan that gained a cheap gray-diff pre-gate (flow, inactivity, boundaries
phash path, template) is exercised two ways on the same frozen-then-changing
frame sequence:

* **gate on** — the real code path.
* **gate off** — ``_frame_is_static`` monkeypatched to always return False,
  reproducing the pre-gate behaviour.

The gate must be *result-equivalent* (same spans/events/rows) while invoking the
expensive per-frame op (Farneback / phash / matchTemplate) strictly fewer times.
"""

import cv2
import numpy as np
import pytest

import screenspace
import screenspace_frames
import screenspace_multitool
import screenspace_primitives
import screenspace_scans
import screenspace_tools
from _ss_helpers import _make_icon, _make_icon_frame

_REGION = {"x": 0, "y": 0, "w": 60, "h": 60}


def _disable_gate(monkeypatch):
    monkeypatch.setattr(screenspace_scans, "_frame_is_static", lambda prev, curr: False)
    monkeypatch.setattr(screenspace_scans, "max_cell_diff", lambda a, b: float("inf"))


def test_mean_gray_diff_equals_numpy_mean_absdiff():
    """mean_gray_diff is the fused form of float(np.mean(cv2.absdiff(a, b))).

    Both accumulate the exact integer L1 sum in double, so equality is exact —
    this is the guard that lets every static-frame gate use the allocation-free
    cv2.norm form without any behavioral drift.
    """
    rng = np.random.default_rng(3)
    for shape in ((50, 50), (37, 61), (1, 1), (240, 135)):
        a = rng.integers(0, 256, shape, dtype=np.uint8)
        b = rng.integers(0, 256, shape, dtype=np.uint8)
        assert screenspace.mean_gray_diff(a, b) == float(np.mean(cv2.absdiff(a, b)))
    zero = np.zeros((16, 16), dtype=np.uint8)
    assert screenspace.mean_gray_diff(zero, zero) == 0.0


def _feed_region(monkeypatch, sequence):
    """Patch the region-frame scan driver to replay ``[(ts, frame), ...]``."""

    def fake_scan(video_path, region, interval, callback, **kwargs):
        for ts, frame in sequence:
            if callback(ts, frame.copy()) is False:
                break

    monkeypatch.setattr(screenspace_scans, "scan_video_frames", fake_scan)
    monkeypatch.setattr(screenspace_frames, "_probe_video_meta", lambda p: (30.0, 10.0))


def _feed_full(monkeypatch, sequence):
    """Patch the full-frame scan driver to replay ``[(ts, frame), ...]``."""

    def fake_scan(video_path, interval, callback, **kwargs):
        for ts, frame in sequence:
            if callback(ts, frame.copy()) is False:
                break

    monkeypatch.setattr(screenspace_scans, "scan_video_full_frames", fake_scan)
    monkeypatch.setattr(screenspace_frames, "_probe_video_meta", lambda p: (30.0, 10.0))


class TestFlowStaticGate:
    def _run(self, monkeypatch, gate_on):
        # g0/g1 differ maximally: g0->g1 is real motion, repeats are static.
        g0 = np.zeros((60, 60, 3), dtype=np.uint8)
        g1 = np.full((60, 60, 3), 255, dtype=np.uint8)
        seq = [(0.0, g0), (1.0, g0), (2.0, g1), (3.0, g1)]

        calls = [0]

        def counting_flow(
            prev, curr, return_grid=False, mask=None, grid_min_magnitude=None
        ):
            calls[0] += 1
            return {
                "magnitude": float(np.mean(cv2.absdiff(prev, curr))),
                "angle": 0.0,
                "flow_grid": [],
            }

        _feed_region(monkeypatch, seq)
        monkeypatch.setattr(screenspace_scans, "compute_optical_flow", counting_flow)
        if not gate_on:
            _disable_gate(monkeypatch)

        results = screenspace.scan_flow(
            "/fake.mp4", _REGION, magnitude_threshold=5.0, interval_seconds=1.0
        )
        return results, calls[0]

    def test_parity_and_fewer_farneback_calls(self, monkeypatch):
        on_results, on_calls = self._run(monkeypatch, gate_on=True)
        off_results, off_calls = self._run(monkeypatch, gate_on=False)

        assert on_results == off_results
        assert len(on_results) == 1  # single motion event at the g0->g1 transition
        assert on_results[0]["timestamp"] == 2.0
        assert on_calls < off_calls
        assert on_calls == 1 and off_calls == 3


class TestInactivityStaticGate:
    def _run(self, monkeypatch, gate_on):
        frame = np.full((60, 60, 3), 128, dtype=np.uint8)
        seq = [(float(i), frame) for i in range(5)]

        calls = [0]
        real_phash = screenspace_primitives.compute_phash

        def counting_phash(px, gray=None):
            calls[0] += 1
            # The scan's static-gate gray is handed straight to compute_phash;
            # a caller that stopped passing it would silently reconvert.
            assert gray is not None
            return real_phash(px, gray=gray)

        _feed_region(monkeypatch, seq)
        monkeypatch.setattr(screenspace_scans, "compute_phash", counting_phash)
        if not gate_on:
            _disable_gate(monkeypatch)

        results = screenspace.scan_inactivity(
            "/fake.mp4", _REGION, threshold=15, min_duration=2.0, interval_seconds=1.0
        )
        return results, calls[0]

    def test_parity_and_fewer_phash_calls(self, monkeypatch):
        on_results, on_calls = self._run(monkeypatch, gate_on=True)
        off_results, off_calls = self._run(monkeypatch, gate_on=False)

        assert on_results == off_results
        assert len(on_results) == 1
        assert on_results[0]["start"] == 0.0 and on_results[0]["end"] == 4.0
        assert on_results[0]["avg_distance"] == 0.0
        assert on_calls < off_calls
        assert on_calls == 1 and off_calls == 5  # gate skips phash on 4 frozen frames


class TestBoundariesStaticGate:
    def _run(self, monkeypatch, gate_on):
        a = np.random.RandomState(1).randint(0, 256, (60, 60, 3)).astype(np.uint8)
        b = np.random.RandomState(2).randint(0, 256, (60, 60, 3)).astype(np.uint8)
        seq = [(0.0, a), (1.0, a.copy()), (2.0, b)]

        calls = [0]
        real_phash = screenspace_primitives.compute_phash

        def counting_phash(px, gray=None):
            calls[0] += 1
            # The scan's static-gate gray is handed straight to compute_phash;
            # a caller that stopped passing it would silently reconvert.
            assert gray is not None
            return real_phash(px, gray=gray)

        _feed_full(monkeypatch, seq)
        monkeypatch.setattr(screenspace_scans, "compute_phash", counting_phash)
        if not gate_on:
            _disable_gate(monkeypatch)

        results = screenspace.scan_boundaries(
            "/fake.mp4",
            _REGION,
            threshold=10,
            min_gap=0.1,
            interval_seconds=1.0,
            metric="phash",
        )
        return results, calls[0]

    def test_parity_and_fewer_phash_calls(self, monkeypatch):
        on_results, on_calls = self._run(monkeypatch, gate_on=True)
        off_results, off_calls = self._run(monkeypatch, gate_on=False)

        assert on_results == off_results
        assert len(on_results) == 1  # one boundary at the a->b cut
        assert on_results[0]["timestamp"] == 2.0
        assert on_calls < off_calls
        assert on_calls == 2 and off_calls == 3  # gate skips phash on the frozen frame


class TestTemplateStaticGate:
    def _run(self, monkeypatch, gate_on):
        matched = _make_icon_frame(400, 200, [(100, 50, 40)])
        blank = np.full((200, 400, 3), 200, dtype=np.uint8)
        seq = [
            (0.0, matched),
            (1.0, matched.copy()),
            (2.0, matched.copy()),
            (3.0, blank),
        ]
        template = _make_icon(40)

        calls = [0]
        real_match = screenspace_primitives._match_template_prepared

        def counting_match(*args, **kwargs):
            calls[0] += 1
            return real_match(*args, **kwargs)

        _feed_full(monkeypatch, seq)
        monkeypatch.setattr(
            screenspace_scans, "_match_template_prepared", counting_match
        )
        if not gate_on:
            _disable_gate(monkeypatch)

        results = screenspace.scan_template(
            "/fake.mp4",
            {"x": 0, "y": 0, "w": 400, "h": 200},
            template,
            threshold=0.70,
        )
        return results, calls[0]

    def test_carry_preserves_rows_and_fewer_match_calls(self, monkeypatch):
        on_results, on_calls = self._run(monkeypatch, gate_on=True)
        off_results, off_calls = self._run(monkeypatch, gate_on=False)

        # Carried rows must be identical to freshly-matched rows, so the
        # per-frame detection never flickers across a frozen run.
        assert on_results == off_results
        assert [r["timestamp"] for r in on_results] == [0.0, 1.0, 2.0]
        assert all(r["match_count"] == 1 for r in on_results)
        assert on_calls < off_calls
        assert on_calls == 2 and off_calls == 4  # 2 frozen frames carried, not matched

    def test_small_icon_on_still_screen_is_matched(self, monkeypatch):
        # A 40px icon moves a 1280x720 frame's mean diff well under the threshold.
        blank = np.full((720, 1280, 3), 200, dtype=np.uint8)
        icon = _make_icon_frame(1280, 720, [(600, 300, 40)])
        seq = [
            (0.0, blank),
            (1.0, blank.copy()),
            (2.0, icon),
            (3.0, icon.copy()),
            (4.0, blank.copy()),
            (5.0, blank.copy()),
        ]
        _feed_full(monkeypatch, seq)
        results = screenspace.scan_template(
            "/fake.mp4",
            {"x": 0, "y": 0, "w": 1280, "h": 720},
            _make_icon(40),
            threshold=0.70,
        )
        assert [r["timestamp"] for r in results] == [2.0, 3.0]


def test_static_skip_sees_short_text_in_wide_region():
    region = np.full((100, 600, 3), 255, dtype=np.uint8)
    labelled = region.copy()
    labelled[40:55, 20:50] = 0  # a short dark word, under 1% of the region
    prev_gray: list[np.ndarray | None] = [None]
    buf = screenspace_primitives._ConsecutiveBuffer(2)

    def skip(pixels):
        return screenspace_primitives._is_static_skip(
            0.0, pixels, prev_gray, buf, [], None, lambda ts: None
        )

    assert skip(region) is False
    assert skip(region.copy()) is True
    assert skip(labelled) is False


@pytest.mark.parametrize("offset", [None, {"min": 0, "max": 0}])
def test_multitool_ocr_reads_static_crops_once(monkeypatch, offset):
    """Grey levels 10, 10, 11, 12, 90: static, static, drift past 2, change."""
    reads = []

    def fake_readings(pixels, **kwargs):
        level = int(pixels[0, 0, 0])
        reads.append(level)
        return [([[0, 0], [9, 0], [9, 9], [0, 9]], str(level), 0.99)]

    monkeypatch.setattr(screenspace_tools, "_ocr_region_readings", fake_readings)
    monkeypatch.setattr(screenspace_frames, "_probe_video_meta", lambda p: (30.0, 10.0))

    def fake_scan(video_path, interval, callback, **kwargs):
        for ts, level in enumerate((10, 10, 11, 12, 90)):
            callback(float(ts), np.full((60, 60, 3), level, np.uint8))

    monkeypatch.setattr(screenspace_multitool, "scan_video_full_frames", fake_scan)
    number = {"type": "numbers", "operator": "gt", "target_value": 0}
    second = {"type": "text", "search_string": "1", "fuzzy_threshold": 0.01}
    if offset:
        second["offset"] = offset
    screenspace.scan_multitool("/fake.mp4", _REGION, steps=[number, second])
    assert reads == [10, 12, 90]


def _direct_cell_diff(a, b, cell=16):
    h, w = a.shape
    size = (max(1, w // cell), max(1, h // cell))
    return float(
        cv2.resize(cv2.absdiff(a, b), size, interpolation=cv2.INTER_AREA).max()
    )


@pytest.mark.parametrize("w, h", [(320, 160), (320, 150), (263, 61), (9, 40)])
def test_max_cell_diff_matches_direct_resize(w, h):
    """Small details and near-threshold drift read as the direct resize reads them."""
    base = np.full((h, w), 90, dtype=np.uint8)
    changes = []
    for area in (
        np.s_[h // 2, :],
        np.s_[:, w // 2],
        np.s_[-1, :],
        np.s_[:, -1],
        np.s_[5:13, 3:9],
    ):
        for step in (10, 24, 40, 160):
            frame = base.copy()
            frame[area] += step
            changes.append(frame)
    rng = np.random.default_rng(11)
    changes += [
        base + rng.poisson(m, (h, w)).astype(np.uint8) for m in (0.8, 1.4, 1.6, 3)
    ]
    for frame in changes:
        assert screenspace.max_cell_diff(base, frame) == _direct_cell_diff(base, frame)
