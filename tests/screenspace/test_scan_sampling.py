"""Scan sampling: one frame per interval slot, at any frame rate."""

import math
import shutil
import subprocess
from fractions import Fraction
from itertools import pairwise

import pytest

import screenspace
import screenspace_worker

pytestmark = pytest.mark.skipif(
    shutil.which("ffmpeg") is None, reason="ffmpeg required"
)

RATES = ["24", "25", "30000/1001", "30", "50", "60000/1001", "60"]
# Frame N is flat gray, luma 20 + 2 * (N % 100).
NUMBERED = "geq=lum='20+2*mod(N,100)':cb=128:cr=128"
VFR = "select='not(eq(mod(n,7),3))*not(eq(mod(n,11),5))'"


def _clip(path, rate, seconds, *, vf=NUMBERED, args=()):
    source = f"color=size=32x32:rate={rate}:duration={seconds},{vf}"
    subprocess.run(
        ["ffmpeg", "-y", "-loglevel", "error", "-f", "lavfi", "-i", source]
        + ["-fps_mode", "vfr", "-c:v", "libx264", "-preset", "ultrafast", "-qp", "0"]
        + ["-pix_fmt", "yuv420p", *args, str(path)],
        check=True,
    )
    return str(path)


def _samples(path, interval, **kwargs):
    """``(timestamp, frame number modulo 100)`` per sample."""
    frames = screenspace._ffmpeg_pipe_frames(
        path, interval, frame_width=32, frame_height=32, **kwargs
    )
    return [
        (ts, round((float(frame.mean()) * 219 / 255 - 4) / 2)) for ts, frame in frames
    ]


def _first_per_slot(frames, rate, interval, start=0.0, end=math.inf):
    """Frame numbers that open each slot, from the clip's true frame times."""
    kept, last = [], None
    for n in frames:
        t = float(n / Fraction(rate)) - start
        if t < -1e-6 or t + start >= end - 1e-6:
            continue
        slot = math.floor((t + 0.001) / interval)
        if slot != last:
            kept.append(n)
        last = slot
    return kept


def _assert_samples(samples, expected, rate):
    assert [n for _ts, n in samples] == [n % 100 for n in expected]
    for (ts, _n), n in zip(samples, expected, strict=True):
        assert ts == pytest.approx(float(n / Fraction(rate)), abs=0.0011)


@pytest.mark.parametrize(("interval", "count"), [(0.1, 60), (0.2, 30)])
def test_thirty_fps_keeps_every_sample(tmp_path, interval, count):
    assert len(_samples(_clip(tmp_path / "a.mp4", 30, 6), interval)) == count


@pytest.mark.parametrize("rate", RATES)
def test_one_sample_per_slot(tmp_path, rate):
    seconds = 6
    path = _clip(tmp_path / "a.mp4", rate, seconds)
    total = math.ceil(seconds * Fraction(rate))
    frame = float(1 / Fraction(rate))
    for interval in (frame, 0.05, 0.1, 0.2, 0.25, 0.5, 1.0, 2.5):
        samples = _samples(path, interval)
        _assert_samples(samples, _first_per_slot(range(total), rate, interval), rate)
        last = float((total - 1) / Fraction(rate))
        assert len(samples) == int((last + 0.001) / interval) + 1
        for slot, (ts, _n) in enumerate(samples):
            assert -0.001 <= ts - slot * interval < frame + 1e-5


@pytest.mark.parametrize(
    ("rate", "intervals"),
    [("24", (0.5, 1)), ("25", (1,)), ("30", (0.5, 1)), ("50", (0.5, 1))]
    + [("60", (0.5, 1))],
)
def test_half_and_whole_seconds_unchanged(tmp_path, rate, intervals):
    path = _clip(tmp_path / "a.mp4", rate, 8)
    every = [ts for ts, _n in _samples(path, 0.001)]
    for interval in intervals:
        # The old rule: at least one interval after the previous sample.
        old = [every[0]]
        for ts in every:
            if ts - old[-1] >= interval:
                old.append(ts)
        assert [ts for ts, _n in _samples(path, interval)] == old


@pytest.mark.parametrize("name", ["a.mp4", "a.mkv"])
@pytest.mark.parametrize("offset", [0, 7.013])
def test_variable_rate_containers_and_partial_scans(tmp_path, name, offset):
    args = ["-output_ts_offset", str(offset)] if offset else []
    path = _clip(tmp_path / name, 30, 6, vf=f"{NUMBERED},{VFR}", args=args)
    frames = [n for n in range(180) if n % 7 != 3 and n % 11 != 5]
    for interval in (0.1, 0.2, 0.5, 1.0):
        _assert_samples(
            _samples(path, interval), _first_per_slot(frames, 30, interval), 30
        )
        window = {"start_seconds": 1.55, "end_seconds": 4.25}
        _assert_samples(
            _samples(path, interval, **window),
            _first_per_slot(frames, 30, interval, 1.55, 4.25),
            30,
        )


def test_skipped_decode_misses_no_slot(tmp_path):
    args = ["-preset", "medium", "-bf", "3", "-g", "12"]
    path = _clip(tmp_path / "a.mp4", 30, 6, args=args)
    for interval in (0.5, 1.0, 1.3):
        times = [ts for ts, _n in _samples(path, interval, skip_non_reference=True)]
        assert [int((ts + 0.001) / interval) for ts in times] == list(
            range(math.ceil(6 / interval))
        )
    # Keyframes every 0.4 s: the caller shortens the interval by that gap.
    for interval in (0.4, 0.6, 0.8, 1.0, 1.2):
        times = [
            ts for ts, _n in _samples(path, interval - 0.4, skip_non_keyframes=True)
        ]
        gaps = [b - a for a, b in pairwise(times)]
        assert gaps and max(gaps) <= interval + 1e-5


def _scan_white(path, interval, hold):
    progress: list[float] = []
    spans = screenspace_worker.dispatch_tool_scan(
        screenspace.TOOLS["color"],
        [path],
        {"x": 0, "y": 0, "w": 32, "h": 32},
        {
            "interval": interval,
            "min_hold": hold,
            "target_color": {"h": 0, "s": 0, "v": 255},
            "tolerance": {"h": 180, "s": 20, "v": 20},
        },
        task_id="ss_1",
        scan_mode="normal",
        on_progress=progress.append,
        cancel_flag=lambda: False,
        on_result=None,
        fast_opts=None,
    )
    assert progress == sorted(progress)
    assert progress[-1] == 1.0
    assert all(0 <= p <= 1 for p in progress)
    return [(s["start"], s["end"]) for s in spans]


@pytest.mark.parametrize("interval", [0.01, 0.04, 0.05, 0.1, 0.2])
def test_must_last_counts_real_time(tmp_path, interval):
    # White from 1 s to 2 s and from 3 s to 3.3 s.
    white = "gte(T,1)*lt(T,2)+gte(T,3)*lt(T,3.3)"
    path = _clip(
        tmp_path / "a.mp4", 30, 4, vf=f"geq=lum='16+219*({white})':cb=128:cr=128"
    )
    spans = _scan_white(path, interval, 0.6)
    assert len(spans) == 1
    assert spans[0][0] == pytest.approx(1.0, abs=0.04)
    assert 2.0 - interval - 0.04 <= spans[0][1] < 2.0
    assert len(_scan_white(path, interval, 0)) == 2


def test_multitool_offset_run_stays_one_event(tmp_path):
    path = _clip(tmp_path / "a.mp4", 30, 2, vf="format=yuv420p")
    step = {
        "type": "color",
        "region_coords": {"x": 0, "y": 0, "w": 32, "h": 32},
        "target_color": {"h": 0, "s": 0, "v": 0},
        "tolerance": {"h": 180, "s": 255, "v": 255},
    }
    for interval in (0.01, 0.04, 0.1):
        steps = [{**step, "interval": interval}]
        steps.append({**step, "offset": {"min": 0.0, "max": 0.2}})
        events = screenspace.scan_multitool(path, step["region_coords"], steps=steps)
        assert len(events) == 1
