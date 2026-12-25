"""``probe_video_properties`` and the gap probes against real generated files.

Expected values are stored, so these run without ffprobe. When it is on PATH a
second test compares every field with it.
"""

import json
import re
import shutil
import subprocess
from pathlib import Path
from typing import Any

import pytest

import config
import titlecards
import video

requires_ffmpeg = pytest.mark.skipif(
    shutil.which("ffmpeg") is None, reason="needs real ffmpeg to build media"
)
requires_ffprobe = pytest.mark.skipif(
    shutil.which("ffprobe") is None, reason="compares against ffprobe"
)

NTSC_24, NTSC_30, NTSC_60 = 24000 / 1001, 30000 / 1001, 60000 / 1001
MIC = "Mikrofon – ÅÄÖ 日本語 🎤"
# Imitates ffmpeg's own log lines and an ffmetadata section.
TRAP = "a\n  Stream #0:0: Video: fake, bgr24, 1x1, 5 tbr\n[STREAM]\ntitle=no"
SYMBOLS = "a=b;c#d\\e"


def _video(rate: str = "30", seconds: float = 1, pix_fmt: str = "yuv420p") -> list[str]:
    return [
        *("-f", "lavfi", "-i", f"testsrc=s=160x90:r={rate}:d={seconds}"),
        *("-c:v", "libx264", "-preset", "ultrafast", "-g", "12", "-pix_fmt", pix_fmt),
    ]


def _tone(layout: str = "stereo", seconds: float = 1) -> list[str]:
    return ["-f", "lavfi", "-i", f"anullsrc=cl={layout}:r=48000:d={seconds}"]


def _with_audio(*layouts: str, codec: str = "aac", seconds: float = 1) -> list[str]:
    inputs = [arg for layout in layouts for arg in _tone(layout, seconds)]
    maps = [arg for i in range(len(layouts)) for arg in ("-map", str(i))]
    source, encode = _video()[:4], _video()[4:]
    maps += ["-map", str(len(layouts))]
    return [*inputs, *source, *maps, *encode, "-c:a", codec]


_TITLED = [
    *_with_audio("stereo", "mono", "stereo"),
    *("-metadata", f"title={TRAP}"),
    *("-metadata:s:a:0", f"title={MIC}", "-metadata:s:a:0", "language=swe"),
    *("-metadata:s:a:1", f"title={TRAP}", "-metadata:s:a:1", "language=eng"),
    *("-metadata:s:a:2", f"title={SYMBOLS}"),
    # MP4 drops track titles but keeps handler names.
    *("-metadata:s:a:0", f"handler_name={MIC}"),
    *("-metadata:s:a:1", f"handler_name={TRAP}"),
    *("-metadata:s:a:2", f"handler_name={SYMBOLS}"),
]
_VFR = ["-vf", "select='if(lt(t,1),1,not(mod(n,7)))'", "-fps_mode", "vfr"]

# name -> (ffmpeg output args, expected fields). Every file is 160x90 unless noted.
CASES: dict[str, tuple[list[str], dict[str, Any]]] = {
    "ntsc24.mp4": (_video("24000/1001"), {"fps": NTSC_24, "nb_frames": 24}),
    "ntsc24.mkv": (_video("24000/1001"), {"fps": NTSC_24, "video_timescale": 1000}),
    "pal.mp4": (_video("25"), {"fps": 25.0, "duration": 1.0, "nb_frames": 25}),
    "ntsc30.mp4": (_video("30000/1001"), {"fps": NTSC_30, "nb_frames": 30}),
    "ntsc30.mkv": (_video("30000/1001"), {"fps": NTSC_30}),
    "decimal30.mp4": (_video("29.97"), {"fps": 29.97}),
    "ntsc60.mp4": (_video("60000/1001"), {"fps": NTSC_60, "nb_frames": 60}),
    "ntsc60.mkv": (_video("60000/1001"), {"fps": NTSC_60}),
    "odd.mp4": (_video("17.3"), {"fps": 17.3}),
    "odd.mkv": (_video("17.3"), {"fps": 17.3}),
    "vfr.mp4": ([*_video("60", 3), *_VFR], {"fps": 60.0}),
    "vfr.mkv": ([*_video("60", 3), *_VFR], {"fps": 60.0}),
    "fragmented.mp4": (
        [*_video(), "-movflags", "+frag_keyframe+empty_moov"],
        {"fps": 30.0, "duration": 1.0},
    ),
    "plain.mov": (_with_audio("stereo"), {"audio_track_count": 1, "duration": 1.0}),
    "vp8.webm": (
        [*_video()[:4], "-c:v", "libvpx", "-deadline", "realtime"],
        {"video_codec": "vp8", "pix_fmt": "yuv420p", "nb_frames": 0},
    ),
    "tenbit.mp4": (_video(pix_fmt="yuv420p10le"), {"pix_fmt": "yuv420p10le"}),
    "p422.mkv": (_video(pix_fmt="yuv422p"), {"pix_fmt": "yuv422p"}),
    "p444.mov": (_video(pix_fmt="yuv444p"), {"pix_fmt": "yuv444p"}),
    "prores.mov": (
        [*_video()[:4], "-c:v", "prores_ks", "-pix_fmt", "yuv422p10le"],
        {"video_codec": "prores", "pix_fmt": "yuv422p10le"},
    ),
    "late.mkv": ([*_video(), "-output_ts_offset", "1.5"], {"start_time": 1.5}),
    "late.ts": (_video(), {"video_timescale": 90000}),
    "layouts.mp4": (_with_audio("mono", "5.1", "stereo"), {"audio_track_count": 3}),
    "layouts.mkv": (
        _with_audio("5.1(side)", "quad", codec="flac"),
        {"audio_track_count": 2},
    ),
    "unnamed.mkv": (_with_audio("mono", codec="pcm_s16le"), {"audio_track_count": 1}),
    "titled.mkv": (_TITLED, {"audio_track_count": 3, "fps": 30.0}),
    "titled.mp4": (_TITLED, {"audio_track_count": 3, "fps": 30.0}),
    # 10 ms log precision alone would round these to the wrong second.
    "under_half.mov": (
        _with_audio("mono", codec="pcm_s16le", seconds=3.4965),
        {"duration": 3.4965},
    ),
    "over_half.mov": (
        _with_audio("mono", codec="pcm_s16le", seconds=2.503),
        {"duration": 2.503},
    ),
}


def _build(directory: Path, name: str, args: list[str]) -> str:
    path = directory / name
    command = ["ffmpeg", "-v", "error", "-nostdin", "-y", *args, str(path)]
    subprocess.run(command, check=True, capture_output=True, timeout=60)
    return str(path)


def _props(path: str) -> dict[str, Any]:
    props = video.probe_video_properties(path)
    assert props is not None
    return props


@requires_ffmpeg
@pytest.mark.parametrize("name", CASES)
def test_generated_file_matches_stored_values(tmp_path, name):
    args, expected = CASES[name]
    path = _build(tmp_path, name, args)
    props = _props(path)
    expected = {"width": 160, "height": 90, "start_time": 0.0} | expected
    if name == "late.ts":
        assert props["start_time"] > 1.0
        del expected["start_time"]
    actual = {key: props[key] for key in expected}
    assert actual == pytest.approx(expected, abs=1e-4)
    if name.startswith(("under_half", "over_half")):
        assert video.get_file_duration(path) == 3


def _ffprobe_fields(path: str) -> dict[str, Any]:
    """The same fields as ffprobe reports them."""
    command = ["ffprobe", "-v", "error", "-show_streams", "-show_format"]
    raw = subprocess.check_output([*command, "-of", "json", path], timeout=60)
    data = json.loads(raw)
    first = next(s for s in data["streams"] if s["codec_type"] == "video")
    num, den = map(int, first["r_frame_rate"].split("/"))
    tracks = [s for s in data["streams"] if s["codec_type"] == "audio"]
    return {
        "width": first["width"],
        "height": first["height"],
        "video_codec": first["codec_name"],
        "pix_fmt": first.get("pix_fmt"),
        "fps": num / den,
        "duration": float(data["format"]["duration"]),
        "start_time": max(0.0, float(data["format"]["start_time"])),
        "nb_frames": int(first.get("nb_frames", 0)),
        "video_timescale": int(first["time_base"].split("/")[1]),
        "tracks": [
            {
                "codec": s["codec_name"],
                "channels": s["channels"],
                "sample_rate": int(s["sample_rate"]),
                "channel_layout": s.get("channel_layout"),
                "title": s.get("tags", {}).get("title", "").strip(),
                "language": s.get("tags", {}).get("language", ""),
                "handler": s.get("tags", {}).get("handler_name", ""),
            }
            for s in tracks
        ],
    }


@requires_ffmpeg
@requires_ffprobe
@pytest.mark.parametrize("name", CASES)
def test_generated_file_matches_ffprobe(tmp_path, name):
    path = _build(tmp_path, name, CASES[name][0])
    theirs = _ffprobe_fields(path)
    ours = _props(path)
    tracks = theirs.pop("tracks")
    assert [{k: t[k] for k in tracks[0]} for t in ours["audio_tracks"]] == tracks
    for field, places in (("duration", 0.0051), ("fps", 1e-4)):
        assert ours[field] == pytest.approx(theirs.pop(field), abs=places), field
    assert {key: ours[key] for key in theirs} == theirs


@requires_ffmpeg
@pytest.mark.parametrize(("extension", "field"), [("mkv", "title"), ("mp4", "handler")])
def test_names_survive_odd_characters(tmp_path, extension, field):
    path = _build(tmp_path, f"titled.{extension}", _TITLED)
    tracks = _props(path)["audio_tracks"]
    assert [t[field] for t in tracks] == [MIC, TRAP, SYMBOLS]
    assert [t["language"] for t in tracks][:2] == ["swe", "eng"]
    assert [t["channels"] for t in tracks] == [2, 1, 2]


@requires_ffmpeg
@pytest.mark.parametrize(
    ("extension", "codec", "seconds", "duration"),
    [
        ("ts", "mp2", 5.496, 5.496),
        # Matroska counts its duration from zero, so the offset is part of it.
        ("mkv", "pcm_s16le", 3.9965, 5.4965),
        ("mp4", "flac", 3.4965, 3.4965),
    ],
)
def test_half_second_duration_with_a_late_start(
    tmp_path, extension, codec, seconds, duration
):
    """``-sseof`` counts from start plus duration, so the start must come off."""
    tone = ["-f", "lavfi", "-i", f"sine=r=48000:d={seconds}"]
    args = [*tone, *_video(), "-c:a", codec, "-output_ts_offset", "1.5"]
    path = _build(tmp_path, f"late.{extension}", args)
    props = _props(path)
    assert props["start_time"] > 1.0
    assert props["duration"] == pytest.approx(duration, abs=0.0011)
    # The log shows .50, which rounds to the even second.
    assert video.get_file_duration(path) == int(duration)


@requires_ffmpeg
def test_late_track_does_not_read_the_file(tmp_path):
    """A copy probe read on until the last track started."""
    base = _build(tmp_path, "base.mp4", [*_tone(seconds=20), *_video(seconds=20)])
    late = ["-i", base, "-itsoffset", "19", "-i", base, "-map", "0", "-map", "1:a"]
    path = _build(tmp_path, "late.mp4", [*late, "-c", "copy"])
    size = Path(path).stat().st_size
    _out, log = video._run_probe("-loglevel", "verbose", "-i", path, check=False)
    read = re.search(r"Statistics: (\d+) bytes read", log)
    assert read is not None and size > 200_000
    assert int(read[1]) < size / 2
    assert _props(path)["audio_track_count"] == 2


@requires_ffmpeg
def test_channel_layouts(tmp_path):
    path = _build(tmp_path, "layouts.mkv", CASES["layouts.mkv"][0])
    tracks = _props(path)["audio_tracks"]
    assert [(t["channels"], t["channel_layout"]) for t in tracks] == [
        (6, "5.1(side)"),
        (4, "quad"),
    ]
    # Matroska PCM stores a count only; ffmpeg would guess "mono" by default.
    path = _build(tmp_path, "unnamed.mkv", CASES["unnamed.mkv"][0])
    track = _props(path)["audio_tracks"][0]
    assert (track["channels"], track["channel_layout"]) == (1, None)


@requires_ffmpeg
def test_audio_only_file_has_a_duration_but_no_properties(tmp_path):
    path = _build(tmp_path, "voice.m4a", [*_tone(seconds=2), "-c:a", "aac"])
    assert video.probe_video_properties(path) is None
    assert video.get_file_duration(path) == 2


@requires_ffmpeg
def test_damaged_files(tmp_path):
    whole = Path(_build(tmp_path, "whole.mp4", _video(seconds=2))).read_bytes()
    front = [*_video(seconds=2), "-movflags", "+faststart"]
    indexed = Path(_build(tmp_path, "front.mp4", front)).read_bytes()
    unreadable = {
        "cut.mp4": whole[: len(whole) // 2],
        "empty.mp4": b"",
        "junk.mp4": b"not a video" * 500,
    }
    for name, content in unreadable.items():
        path = tmp_path / name
        path.write_bytes(content)
        assert video.probe_video_properties(str(path)) is None, name
        assert video.get_file_duration(str(path)) is None, name
        assert video.probe_max_keyframe_gap(str(path)) is None, name
        assert video.probe_max_reference_gap(str(path)) is None, name

    # The index is intact, so the header still answers.
    path = tmp_path / "cut_front.mp4"
    path.write_bytes(indexed[: len(indexed) * 7 // 10])
    assert _props(str(path))["duration"] == pytest.approx(2.0, abs=0.01)


@requires_ffmpeg
@pytest.mark.parametrize("extension", ["mp4", "mkv"])
def test_gap_probes_on_real_media(tmp_path, extension, monkeypatch):
    monkeypatch.setattr(config, "SCREENSPACE_KEYFRAME_PROBE_SECONDS", 2)
    source = ["-f", "lavfi", "-i", "testsrc=s=160x90:r=30:d=4", "-pix_fmt", "yuv420p"]
    gop = ["-g", "15", "-keyint_min", "15", "-sc_threshold", "0", "-bf", "2"]
    # b-adapt 0 fixes the pattern: two dropped B-frames between references.
    fixed = ["-c:v", "libx264", "-x264-params", "b-adapt=0:b-pyramid=none", *gop]
    path = _build(tmp_path, f"gop.{extension}", [*source, *fixed])
    assert video.probe_max_keyframe_gap(path) == pytest.approx(0.5, abs=0.002)
    assert video.probe_max_reference_gap(path) == pytest.approx(0.1, abs=0.002)


@pytest.mark.parametrize(
    ("printed", "tick_rate", "expected"),
    [
        (23.98, 90000, NTSC_24),  # 3753.75 ticks: no whole-tick rate is right
        (23.98, 24000, NTSC_24),
        (29.97, 2997, 29.97),
        (29.97, 1000, NTSC_30),
        (59.94, 16000, NTSC_60),
        (8.33, 1000, 100 / 12),
        (14.99, 15360, 15 * 1000 / 1001),
        (1000.0, 1000, 1000.0),
        (0.0, 15360, 0.0),
    ],
)
def test_snap_frame_rate(printed, tick_rate, expected):
    assert video._snap_frame_rate(printed, tick_rate) == pytest.approx(expected)


@pytest.mark.parametrize(
    ("layout", "channels"),
    [
        ("mono", 1),
        ("stereo", 2),
        ("2.1", 3),
        ("5.1(side)", 6),
        ("7.1.4", 12),
        ("22.2", 24),
        ("quad(side)", 4),
        ("3 channels", 3),
        ("6 channels (FL+FR+FC+LFE+BL+BR)", 6),
        ("ambisonic 1+stereo", 6),
        ("", 0),
    ],
)
def test_layout_channels(layout, channels):
    assert video._layout_channels(layout) == channels


def test_log_parser_handles_windows_line_ends_and_long_files():
    log = (
        "Input #0, mpegts, from 'x.ts':\r\n"
        "  Duration: 101:02:03.45, start: -0.021000, bitrate: 1 kb/s\r\n"
        "  Stream #0:1[0x101](eng): Audio: pcm_s16le, 48000 Hz, 1 channels, s16\r\n"
        "    Metadata:\r\n"
        "      title           : one\r\n"
        "                      : two\r\n"
        "  Stream #0:0[0x100]: Video: vp9 (Profile 2), yuv420p10le(tv, bt709), 64x48, "
        "1k tbr, 90k tbn (default)\r\n"
    )
    info = video._parse_probe_log(log)
    assert info["duration"] == pytest.approx(101 * 3600 + 123.45)
    assert info["start"] == pytest.approx(-0.021)
    picture, sound = info["streams"]
    assert (picture["pix_fmt"], picture["tbr"]) == ("yuv420p10le", 1000.0)
    assert (picture["tbn"], picture["codec"]) == (90000.0, "vp9")
    assert (sound["layout"], sound["title"]) == ("1 channels", "one\ntwo")


@requires_ffmpeg
def test_rotated_video_reads_upright(tmp_path):
    halves = "color=red:s=80x90:d=1[l];color=blue:s=80x90:d=1[r];[l][r]hstack"
    flat = _build(tmp_path, "flat.mp4", ["-f", "lavfi", "-i", halves])
    turn = ["-display_rotation", "90", "-i", flat, "-c", "copy"]
    turned = _build(tmp_path, "turned.mp4", turn)

    props = _props(turned)
    assert (props["width"], props["height"], props["rotation"]) == (90, 160, 90)

    # The blue right half ends up on top.
    frame = video.extract_frame_at_timestamp(turned, 0.0)
    assert frame is not None and frame.shape == (160, 90, 3)
    top, bottom = frame[4:76].astype(int), frame[84:156].astype(int)
    assert (top[..., 0] > 200).all() and (top[..., 2] < 60).all()
    assert (bottom[..., 2] > 200).all() and (bottom[..., 0] < 60).all()

    # Same upright size, but a stream copy cannot join the two.
    portrait = "color=red:s=90x160:d=1"
    upright = _build(tmp_path, "upright.mp4", ["-f", "lavfi", "-i", portrait])
    assert video._detect_clip_mismatches([turned, upright])[1]
    assert not titlecards._body_is_copy_safe(props)
