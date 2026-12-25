import threading
from typing import Any
from unittest.mock import Mock

import pytest

import config
import pipeline
import spreadsheet
import viewer


def _prepared_clip(raw_clip, times):
    prepared = dict(raw_clip)
    prepared["times"] = list(times)
    return prepared


def test_process_clips_counts_generated_segments_for_all_formats(
    monkeypatch, make_clip
):
    raw_clip = make_clip()
    times = [("00:10", "00:20"), ("00:30", "00:40")]
    monkeypatch.setattr(
        pipeline.files, "prepare_clip", lambda clip: _prepared_clip(clip, times)
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)

    call_counter = {"n": 0}

    def unique_name(_template, file_format=None):
        call_counter["n"] += 1
        return f"out_{call_counter['n']}{file_format or '.mp4'}"

    monkeypatch.setattr(pipeline.files, "get_unique_filename", unique_name)

    run_ffmpeg = Mock(return_value=True)
    extract_screenshot = Mock(return_value=True)
    extract_gif = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", run_ffmpeg)
    monkeypatch.setattr(pipeline.video, "extract_screenshot", extract_screenshot)
    monkeypatch.setattr(pipeline.video, "extract_gif", extract_gif)

    assert pipeline.process_clips([raw_clip], output_format="clip")[0] == 2
    assert pipeline.process_clips([raw_clip], output_format="screen")[0] == 2
    assert pipeline.process_clips([raw_clip], output_format="gif")[0] == 2

    assert run_ffmpeg.call_count == 2
    assert extract_screenshot.call_count == 2
    assert extract_gif.call_count == 2


def _padding_test_setup(monkeypatch, make_clip, times):
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files, "prepare_clip", lambda clip: _prepared_clip(clip, times)
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)
    monkeypatch.setattr(
        pipeline.files,
        "get_unique_filename",
        lambda _t, file_format=None: f"out{file_format or '.mp4'}",
    )
    # Large EOF so pad_post never clamps in these assertions.
    monkeypatch.setattr(pipeline.video, "get_file_duration", lambda _p: 10_000)
    run_ffmpeg = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", run_ffmpeg)
    return raw_clip, run_ffmpeg


@pytest.mark.parametrize("transcribed", [False, True])
def test_a_missing_whisper_model_stops_clips_before_the_cut(
    monkeypatch, make_clip, transcribed
):
    """The server never downloads unasked; a stored transcript needs no model."""
    transcripts = pipeline.transcripts
    raw_clip, run_ffmpeg = _padding_test_setup(
        monkeypatch, make_clip, [("00:10", "00:20")]
    )
    entry = {"segments": [], "language": "en", "model": "base"}
    stored = {raw_clip["participant"]: entry} if transcribed else {}
    monkeypatch.setattr(
        transcripts,
        "load_transcripts_manifest",
        lambda: {"source_transcripts": stored, "corrections": []},
    )
    monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", "md")
    monkeypatch.setattr(config, "TRANSCRIBE_MODEL", "base")
    monkeypatch.setattr(transcripts, "_workers_running", 1)
    monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda _n=None: False)
    monkeypatch.setattr(transcripts, "write_transcript", lambda *_a: False)
    transcribe = Mock(return_value=None)
    monkeypatch.setattr(transcripts, "transcribe_video", transcribe)

    if transcribed:
        assert pipeline.process_clips([raw_clip])[0] == 1
    else:
        with pytest.raises(transcripts.WhisperModelError, match="Transcripts page"):
            pipeline.process_clips([raw_clip])
        run_ffmpeg.assert_not_called()
    transcribe.assert_not_called()


def test_process_clips_pads_and_clamps_cut_timestamps(monkeypatch, make_clip):
    raw_clip, run_ffmpeg = _padding_test_setup(
        monkeypatch,
        make_clip,
        [("00:10", "01:10")],  # 60s span
    )
    # pad start 3s earlier, end 2s later → (7, 72); max_duration 10 caps end to 17.
    pipeline.process_clips(
        [raw_clip], output_format="clip", pad_pre=3.0, pad_post=2.0, max_duration=10.0
    )
    _, kwargs = run_ffmpeg.call_args
    assert kwargs["start_pos"] == "0:00:07"
    assert kwargs["end_pos"] == "0:00:17"


def test_padding_records_the_cut_times(monkeypatch, make_clip):
    raw_clip, run_ffmpeg = _padding_test_setup(monkeypatch, make_clip, [])
    monkeypatch.setattr(pipeline.files, "prepare_clip", lambda clip: clip)
    monkeypatch.setattr(pipeline.video, "concatenate_clips", lambda *_a, **_k: True)
    raw_clip["times"] = [("00:10", "00:20")]
    pads: dict[str, Any] = {"pad_pre": 3.0, "pad_post": 2.0}

    _, artifacts = pipeline.process_clips([raw_clip], **pads)
    _, reels = pipeline.process_reel([raw_clip], output_file="reel.mp4", **pads)

    for record in (artifacts[0], reels[0]["components"][0]):
        assert (record["start"], record["end"]) == (7, 22)
        assert (record["localStart"], record["localEnd"]) == (7, 22)
    # Nodes share records, so padding must not build up on the input.
    assert raw_clip["times"] == [("00:10", "00:20")]
    assert run_ffmpeg.call_args.kwargs["start_pos"] == "0:00:07"


def test_process_clips_no_padding_leaves_timestamps_untouched(monkeypatch, make_clip):
    raw_clip, run_ffmpeg = _padding_test_setup(
        monkeypatch, make_clip, [("00:10", "00:20")]
    )
    pipeline.process_clips([raw_clip], output_format="clip")
    _, kwargs = run_ffmpeg.call_args
    # Default (no-op) path keeps the times, formatted as H:MM:SS.
    assert kwargs["start_pos"] == "0:00:10"
    assert kwargs["end_pos"] == "0:00:20"


def test_process_clips_gif_fractional_max_duration_floors_to_one(
    monkeypatch, make_clip
):
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)
    monkeypatch.setattr(
        pipeline.files,
        "get_unique_filename",
        lambda _t, file_format=None: f"out{file_format or '.gif'}",
    )
    extract_gif = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "extract_gif", extract_gif)
    # A sub-1s cap must floor the gif to 1s, never truncate to a 0s (invalid) gif.
    pipeline.process_clips([raw_clip], output_format="gif", max_duration=0.5)
    _, kwargs = extract_gif.call_args
    assert kwargs["duration_seconds"] == 1


def test_prepare_clip_converts_clock_timestamps_to_relative(monkeypatch, make_clip):
    # Arrange a clip with a baseline and clock-style timestamps.
    raw_clip = make_clip(row=3, col=2)
    raw_clip["timestamp_baseline"] = "09:12:00"

    def fake_parse_cell_annotations(value):
        # Return cleaned value and empty annotations.
        return value, {}, set()

    monkeypatch.setattr(
        pipeline.utils, "parse_cell_annotations", fake_parse_cell_annotations
    )
    monkeypatch.setattr(
        pipeline.utils, "has_non_ignored_timestamp_content", lambda _v: True
    )

    # 09:15:00-09:16:30 should become 3:00-4:30 relative to 09:12:00 baseline.
    raw_cell_value = "09:15:00-09:16:30"
    raw_clip["cell"].value = raw_cell_value

    prepared = pipeline.files.prepare_clip(raw_clip)
    assert prepared["times"] == [("0:03:00", "0:04:30")]


@pytest.mark.parametrize(
    ("cell", "baseline", "expected"),
    [
        ("09:13", "09:12", [("0:01:00", "0:02:00")]),
        ("09:13:30", "09:12:00", [("0:01:30", "0:02:30")]),
        (
            "09:13, 09:20-09:21",
            "09:12",
            [("0:01:00", "0:02:00"), ("0:08:00", "0:09:00")],
        ),
        # A single time whose default duration crosses midnight.
        ("23:59:30", "22:00", [("1:59:30", "2:00:30")]),
        # A single time after midnight, recording started the evening before.
        ("01:30", "22:00", [("3:30:00", "3:31:00")]),
    ],
)
def test_prepare_clip_gives_a_single_clock_time_the_default_duration(
    make_clip, cell, baseline, expected
):
    raw_clip = make_clip(row=3, col=2, value=cell)
    raw_clip["timestamp_baseline"] = baseline

    assert pipeline.files.prepare_clip(raw_clip)["times"] == expected


def test_process_clips_skips_when_source_video_missing(monkeypatch, make_clip):
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: False)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)
    run_ffmpeg = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", run_ffmpeg)

    warnings: list[str] = []
    monkeypatch.setattr(
        pipeline.utils, "warning_print", lambda msg, *_a, **_k: warnings.append(msg)
    )

    assert pipeline.process_clips([raw_clip], output_format="clip")[0] == 0
    run_ffmpeg.assert_not_called()
    # Timestamps were found; the message must not claim otherwise.
    assert warnings == ["No clips to process. Their source videos are missing."]


def test_process_reel_concatenates_and_cleans_temp_parts(monkeypatch, make_clip):
    raw_clips = [make_clip(row=3, col=2), make_clip(row=4, col=2)]
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)

    generated_parts = []

    def unique_name(_template, file_format=None):
        next_name = f"_reel_part_{len(generated_parts) + 1}{file_format or '.mp4'}"
        generated_parts.append(next_name)
        return next_name

    monkeypatch.setattr(pipeline.files, "get_unique_filename", unique_name)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_kwargs: True)

    def path_is_file(self):
        return str(self).endswith(".mp4")

    monkeypatch.setattr(pipeline.Path, "is_file", path_is_file)

    concat = Mock(return_value=True)
    unlink = Mock()
    monkeypatch.setattr(pipeline.video, "concatenate_clips", concat)
    monkeypatch.setattr(pipeline.Path, "unlink", unlink)

    result, reel_records = pipeline.process_reel(raw_clips, output_file="reel.mp4")
    assert result == 1
    concat.assert_called_once()
    concat_args = concat.call_args.args[0]
    # process_reel generates segments via a ThreadPoolExecutor, so the order in
    # which unique_name() appends to generated_parts is nondeterministic. Compare
    # as a set: the parts-in-segment-order contract is covered by the cellRow
    # assertions on reel["components"] below.
    assert sorted(concat_args) == sorted(generated_parts)
    assert unlink.call_count == len(generated_parts)

    assert len(reel_records) == 1
    reel = reel_records[0]
    assert reel["id"].startswith("reel_")
    assert reel["file"] == "reel.mp4"
    assert len(reel["components"]) == 2
    assert reel["components"][0]["cellRow"] == 3
    assert reel["components"][1]["cellRow"] == 4


def test_process_reel_returns_zero_when_no_segments_generated(monkeypatch, make_clip):
    raw_clips = [make_clip(row=3, col=2)]
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(
        pipeline.files,
        "get_unique_filename",
        lambda *_args, **_kwargs: "_reel_part_1.mp4",
    )
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_kwargs: False)
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    concat = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "concatenate_clips", concat)

    result, _artifacts = pipeline.process_reel(raw_clips, output_file="reel.mp4")
    assert result == 0
    concat.assert_not_called()


def test_process_clips_parallel_generates_all(monkeypatch, make_clip):
    """Multiple clips processed in parallel should all generate successfully."""
    clips = [make_clip(row=i, col=2) for i in range(3, 7)]
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 4)

    call_counter = {"n": 0}

    def unique_name(_template, file_format=None):
        call_counter["n"] += 1
        return f"out_{call_counter['n']}{file_format or '.mp4'}"

    monkeypatch.setattr(pipeline.files, "get_unique_filename", unique_name)
    run_ffmpeg = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", run_ffmpeg)

    count, _artifacts = pipeline.process_clips(clips, output_format="clip")
    assert count == 4
    assert run_ffmpeg.call_count == 4


def test_process_clips_accepts_pre_parsed_synthetic_clip(monkeypatch):
    """Synthetic clips (e.g. --ss-clips) skip prepare_clip's cell parse and
    produce artifacts with deterministic ids derived from the negative cell row."""
    from types import SimpleNamespace

    from utils import ClipRecord

    cell = SimpleNamespace(value="", row=-1, col=1)
    clip: ClipRecord = {
        "cell": cell,
        "study": "mystudy",
        "participant": "P01",
        "category": "screenspace-change",
        "desc": "change region1",
        "severity": "",
        "times": [("0:00:10", "0:00:20")],
        "source_filename": "mystudy_P01.mp4",
    }
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)
    monkeypatch.setattr(
        pipeline.files,
        "get_unique_filename",
        lambda _template, file_format=None: f"out{file_format or '.mp4'}",
    )
    run_ffmpeg = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", run_ffmpeg)

    count, artifacts = pipeline.process_clips([clip], output_format="clip")
    assert count == 1
    assert len(artifacts) == 1
    a = artifacts[0]
    # Negative-row + col 1 produces stable id namespace; collision-proof vs.
    # spreadsheet artifacts (which always have positive row/col).
    assert a["id"] == "a-1c1s0"
    assert a["cellRow"] == -1
    assert a["cellCol"] == 1
    # safe_cell_a1 returns "" for negative rows.
    assert a["cellA1"] == ""
    assert run_ffmpeg.call_count == 1


def test_resolve_clip_workers(monkeypatch):
    """Auto-detect returns min(4, cpu_count); explicit values pass through."""
    import pipeline

    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 0)
    monkeypatch.setattr(pipeline.os, "cpu_count", lambda: 8)
    assert pipeline._resolve_clip_workers() == 4

    monkeypatch.setattr(pipeline.os, "cpu_count", lambda: 2)
    assert pipeline._resolve_clip_workers() == 2

    monkeypatch.setattr(pipeline.os, "cpu_count", lambda: None)
    assert pipeline._resolve_clip_workers() == 1

    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 6)
    assert pipeline._resolve_clip_workers() == 6

    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)
    assert pipeline._resolve_clip_workers() == 1


def test_run_clip_pipeline_cancel_flag(monkeypatch):
    """cancel_flag should stop processing remaining clips."""
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)

    processed = []

    def per_clip_fn(clip, missing_videos):
        processed.append(clip["id"])
        return clip["id"]

    clips = [{"id": i, "desc": "", "participant": ""} for i in range(5)]

    # Cancel after the first clip is processed
    call_count = {"n": 0}

    def cancel_after_first():
        call_count["n"] += 1
        return call_count["n"] > 1

    results, _ = pipeline._run_clip_pipeline(
        clips,
        intro_message="",
        task_label="test",
        per_clip_fn=per_clip_fn,
        cancel_flag=cancel_after_first,
    )
    # Should have processed only the first clip before cancel was detected
    assert len(results) == 1
    assert processed == [0]


def _stop_mid_run(monkeypatch, tmp_path):
    """Two workers, real files: clip "one" ends first, the others after a Stop."""
    from _concurrency import WAIT

    input_dir = tmp_path / "in"
    output_dir = tmp_path / "out"
    input_dir.mkdir()
    output_dir.mkdir()
    (input_dir / "study_P01.mp4").write_bytes(b"video")
    monkeypatch.setattr(config, "INPUT_DIR", str(input_dir), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(output_dir), raising=False)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 2)
    monkeypatch.setattr(config, "TITLECARD_IMAGE", config.CARD_IMAGE_NONE)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    stop, second_started = threading.Event(), threading.Event()
    started: list[str] = []

    def run_ffmpeg(*, output_file, **_kwargs):
        started.append(output_file)
        pipeline.Path(output_file).write_bytes(b"cut")
        if " one." in output_file:
            assert second_started.wait(WAIT), "no second clip started"
        else:
            second_started.set()
            assert stop.wait(WAIT), "the Stop never came"
        return True

    monkeypatch.setattr(pipeline.video, "run_ffmpeg", run_ffmpeg)
    return output_dir, stop, started


def test_stopped_process_clips_returns_every_file_it_cut(
    monkeypatch, tmp_path, make_clip
):
    """Clips that end after the Stop are returned, so callers can delete them."""
    output_dir, stop, _started = _stop_mid_run(monkeypatch, tmp_path)
    clips = [
        make_clip(row=3 + i, desc=desc)
        for i, desc in enumerate(["one", "two", "three", "four", "five"])
    ]
    cut_one = pipeline._process_single_clip_segments

    def stop_after_first(clip, *args, **kwargs):
        result = cut_one(clip, *args, **kwargs)
        if clip["desc"] == "one":
            stop.set()
        return result

    monkeypatch.setattr(pipeline, "_process_single_clip_segments", stop_after_first)
    count, artifacts = pipeline.process_clips(clips, cancel_flag=stop.is_set)

    files_on_disk = sorted(p.name for p in output_dir.iterdir())
    assert sorted(a["file"] for a in artifacts) == files_on_disk
    assert count == len(files_on_disk) < len(clips)


def test_stopped_reel_deletes_every_part(monkeypatch, tmp_path, make_clip):
    """Parts that end after the Stop are deleted too, and waiting clips never start."""
    output_dir, stop, started = _stop_mid_run(monkeypatch, tmp_path)
    concat = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "concatenate_clips", concat)
    clips = [
        make_clip(row=3 + i, desc=desc)
        for i, desc in enumerate(["one", "two", "three", "four", "five"])
    ]

    def stop_after_first(event):
        if event["phase"] == "clip_done":
            stop.set()

    result = pipeline.process_reel(
        clips, cancel_flag=stop.is_set, progress_cb=stop_after_first
    )
    assert result == (0, [])
    assert list(output_dir.iterdir()) == []
    assert 2 <= len(started) <= 3
    concat.assert_not_called()


def test_process_clips_forwards_cancel_flag_to_segments(monkeypatch, make_clip):
    """process_clips should forward cancel_flag into _process_single_clip_segments."""
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)

    captured = {}

    def fake_segments(*args, **kwargs):
        captured["cancel_flag"] = kwargs.get("cancel_flag")
        return (1, [], True)

    monkeypatch.setattr(pipeline, "_process_single_clip_segments", fake_segments)

    sentinel = lambda: False
    pipeline.process_clips([raw_clip], output_format="clip", cancel_flag=sentinel)
    assert captured["cancel_flag"] is sentinel


def test_process_clips_sequential_short_circuits_on_cancel(monkeypatch, make_clip):
    """Sequential branch should stop calling _process_single_clip_segments after cancel."""
    clips = [make_clip(row=i, col=2) for i in range(3, 6)]
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)

    cancelled = {"flag": False}

    def seg_side_effect(*_args, **_kwargs):
        # Trip cancel after the first segment finishes; no further calls expected.
        cancelled["flag"] = True
        return (1, [], True)

    seg_mock = Mock(side_effect=seg_side_effect)
    monkeypatch.setattr(pipeline, "_process_single_clip_segments", seg_mock)

    pipeline.process_clips(
        clips, output_format="clip", cancel_flag=lambda: cancelled["flag"]
    )
    assert seg_mock.call_count == 1


def test_process_single_clip_segments_forwards_cancel_to_video(monkeypatch, make_clip):
    """_process_single_clip_segments should pass cancel_flag to each video helper."""
    raw_clip = _prepared_clip(make_clip(), [("00:10", "00:20")])

    monkeypatch.setattr(
        pipeline.files, "get_unique_filename", lambda *_a, **_k: "out.mp4"
    )

    captured = {}

    def fake_run_ffmpeg(**kwargs):
        captured["clip"] = kwargs.get("cancel_flag")
        return True

    def fake_screenshot(**kwargs):
        captured["screen"] = kwargs.get("cancel_flag")
        return True

    def fake_gif(**kwargs):
        captured["gif"] = kwargs.get("cancel_flag")
        return True

    monkeypatch.setattr(pipeline.video, "run_ffmpeg", fake_run_ffmpeg)
    monkeypatch.setattr(pipeline.video, "extract_screenshot", fake_screenshot)
    monkeypatch.setattr(pipeline.video, "extract_gif", fake_gif)
    monkeypatch.setattr(config, "TITLECARD_IMAGE", config.CARD_IMAGE_NONE)

    sentinel = lambda: False
    pipeline._process_single_clip_segments(
        raw_clip, "src.mp4", output_format="clip", cancel_flag=sentinel
    )
    pipeline._process_single_clip_segments(
        raw_clip, "src.mp4", output_format="screen", cancel_flag=sentinel
    )
    pipeline._process_single_clip_segments(
        raw_clip, "src.mp4", output_format="gif", cancel_flag=sentinel
    )

    assert captured["clip"] is sentinel
    assert captured["screen"] is sentinel
    assert captured["gif"] is sentinel


def test_process_single_clip_segments_unlinks_partial_on_cancel(
    monkeypatch, make_clip, tmp_path
):
    """When ffmpeg returns False due to cancel, the partial output should be removed."""
    raw_clip = _prepared_clip(make_clip(), [("00:10", "00:20"), ("00:30", "00:40")])

    out_path = tmp_path / "out.mp4"
    monkeypatch.setattr(
        pipeline.files,
        "get_unique_filename",
        lambda *_a, **_k: str(out_path),
    )

    # Simulate ffmpeg writing a partial file then returning False because cancel fired.
    cancel_state = {"set": False}

    def fake_run_ffmpeg(**_kwargs):
        out_path.write_bytes(b"partial")
        cancel_state["set"] = True
        return False

    monkeypatch.setattr(pipeline.video, "run_ffmpeg", fake_run_ffmpeg)
    monkeypatch.setattr(config, "TITLECARD_IMAGE", config.CARD_IMAGE_NONE)

    generated, paths, _ = pipeline._process_single_clip_segments(
        raw_clip,
        "src.mp4",
        output_format="clip",
        cancel_flag=lambda: cancel_state["set"],
    )

    assert generated == 0
    assert paths == []
    assert not out_path.exists()


def test_large_input_videos_cached(tmp_path, monkeypatch):
    """_large_input_videos should glob/stat the input dir once per mtime."""
    pipeline._fuzzy_input_videos_cache.clear()
    monkeypatch.setattr(config, "MIN_SOURCE_VIDEO_SIZE_MB", 1)
    (tmp_path / "study_P01.mp4").write_bytes(b"x" * 2_000_000)
    first = pipeline._large_input_videos(tmp_path)
    second = pipeline._large_input_videos(tmp_path)
    assert first == second
    assert len(first) == 1
    assert first[0][1].name == "study_P01.mp4"


def _fuzzy_setup(monkeypatch, tmp_path, candidates, answer="y"):
    """Missing ``study_P01.mp4`` with *candidates* on offer; returns the prompts."""
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path), raising=False)
    monkeypatch.setattr(pipeline, "_large_input_videos", lambda _d: candidates)
    monkeypatch.setattr(pipeline.utils, "NO_INPUT_MODE", False)
    monkeypatch.setattr(pipeline.utils, "info_print", lambda *_a, **_k: None)
    monkeypatch.setattr(pipeline.utils, "error_print", lambda *_a, **_k: None)
    prompts: list[str] = []
    monkeypatch.setattr(
        pipeline.utils, "read_user_input", lambda p: prompts.append(p) or answer
    )
    return prompts


def test_resolve_one_source_offers_the_larger_file_on_a_tie(monkeypatch, tmp_path):
    small = tmp_path / "study_P01b.mp4"
    large = tmp_path / "study_P01a.mp4"
    _fuzzy_setup(monkeypatch, tmp_path, [(10, small), (20, large)])

    resolved = pipeline._resolve_one_source("study_P01.mp4", set(), "", {})

    assert resolved == str(large)


def test_resolve_one_source_judges_only_the_closest_candidate(monkeypatch, tmp_path):
    close = tmp_path / "study_P1.mp4"
    far = tmp_path / "zzzzzzzzzzzz.mp4"
    prompts = _fuzzy_setup(monkeypatch, tmp_path, [(10, far), (10, close)])
    cache: dict[str, str | None] = {}

    resolved = pipeline._resolve_one_source("study_P01.mp4", set(), "", cache)

    assert resolved == str(close)
    assert len(prompts) == 1
    assert cache == {str(tmp_path / "study_P01.mp4"): str(close)}


def test_resolve_one_source_remembers_a_rejected_match(monkeypatch, tmp_path):
    close = tmp_path / "study_P1.mp4"
    prompts = _fuzzy_setup(monkeypatch, tmp_path, [(10, close)], answer="n")
    cache: dict[str, str | None] = {}
    missing: set[str] = set()

    assert pipeline._resolve_one_source("study_P01.mp4", missing, "", cache) is None
    assert pipeline._resolve_one_source("study_P01.mp4", missing, "", cache) is None

    assert len(prompts) == 1
    assert missing == {str(tmp_path / "study_P01.mp4")}


def test_resolve_one_source_never_prompts_without_input(monkeypatch, tmp_path):
    close = tmp_path / "study_P1.mp4"
    prompts = _fuzzy_setup(monkeypatch, tmp_path, [(10, close)])
    monkeypatch.setattr(pipeline.utils, "NO_INPUT_MODE", True)

    assert pipeline._resolve_one_source("study_P01.mp4", set(), "", {}) is None
    assert prompts == []


def _two_part_reel(monkeypatch, tmp_path):
    """A two-component reel whose cuts record the thread they ran on."""
    input_dir = tmp_path / "in"
    output_dir = tmp_path / "out"
    input_dir.mkdir()
    output_dir.mkdir()
    (input_dir / "study_P01.mp4").write_bytes(b"\x00")
    monkeypatch.setattr(config, "INPUT_DIR", str(input_dir), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(output_dir), raising=False)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 4)
    monkeypatch.setattr(pipeline.video, "concatenate_clips", lambda *_a, **_k: True)
    threads: list[int] = []
    monkeypatch.setattr(
        pipeline.video,
        "run_ffmpeg",
        lambda **_k: threads.append(threading.get_ident()) or True,
    )
    reel = {
        "file": "reel.mp4",
        "components": [
            {"sourceVideo": "study_P01.mp4", "start": 0, "end": 10},
            {"sourceVideo": "study_P01.mp4", "start": 20, "end": 30},
        ],
    }
    return reel, threads


def test_regenerate_reel_cuts_inline_by_default(monkeypatch, tmp_path):
    """Callers that fan out across reels rely on each reel staying on its thread."""
    reel, threads = _two_part_reel(monkeypatch, tmp_path)

    assert pipeline._regenerate_reel(reel, set()) is True
    assert threads == [threading.get_ident()] * 2


def test_regenerate_reel_parallel_cuts_run_on_pool_threads(monkeypatch, tmp_path):
    reel, threads = _two_part_reel(monkeypatch, tmp_path)

    assert pipeline._regenerate_reel(reel, set(), parallel=True) is True
    assert len(threads) == 2
    assert threading.get_ident() not in threads


def test_regenerate_reel_reapplies_title_cards(monkeypatch, tmp_path):
    reel, _threads = _two_part_reel(monkeypatch, tmp_path)
    source = "study_P01.mp4"
    reel["components"] = [
        {"sourceVideo": source, "start": 0, "end": 10, "description": "one"},
        {
            "description": "split",
            "parts": [
                {"sourceVideo": source, "localStart": 50, "localEnd": 60},
                {"sourceVideo": source, "localStart": 0, "localEnd": 5},
            ],
        },
        {"sourceVideo": source, "start": 20, "end": 30, "carded": False},
    ]
    wraps: list[tuple[str, int]] = []

    def fake_wrap(clip, _path, **kwargs):
        wraps.append((clip["desc"], kwargs["titlecard_duration_seconds"]))
        return (True, True)

    monkeypatch.setattr(pipeline.titlecards, "wrap_clip_with_cards", fake_wrap)

    assert pipeline._regenerate_reel(reel, set()) is True
    assert wraps == []

    reel.update({"titlecards": True, "titlecardDuration": 4})
    assert pipeline._regenerate_reel(reel, set()) is True
    # One wrap around the joined clip, none between its parts.
    assert wraps == [("one", 4), ("split", 4)]


def test_process_clips_forwards_titlecard_options_to_wrap(monkeypatch, make_clip):
    """Per-request titlecard settings reach wrap_clip_with_cards without config overrides."""
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)
    monkeypatch.setattr(config, "TITLECARD_IMAGE", config.CARD_IMAGE_NONE)
    monkeypatch.setattr(
        pipeline.files, "get_unique_filename", lambda *_a, **_k: "out.mp4"
    )
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_k: True)
    monkeypatch.setattr(
        pipeline.video,
        "probe_video_properties",
        lambda *_a, **_k: {"width": 1280, "height": 720},
    )

    captured = {}

    def fake_wrap(_clip, _out_name, **kwargs):
        captured.update(kwargs)
        return (True, True)

    monkeypatch.setattr(pipeline.titlecards, "wrap_clip_with_cards", fake_wrap)

    pipeline.process_clips(
        [raw_clip],
        output_format="clip",
        titlecards_enabled=True,
        titlecard_duration_seconds=6,
    )

    assert captured["titlecards_enabled"] is True
    assert captured["titlecard_duration_seconds"] == 6


def test_process_clips_compresses_after_titlecard_wrap(monkeypatch, make_clip):
    """The size cap is enforced on the final clip AFTER the wrap, not before it.

    Regression for the compress-before-wrap bug: compression used to run inside
    run_ffmpeg (before the CRF wrap discarded it), wasting passes and letting the
    output exceed the cap.
    """
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)
    monkeypatch.setattr(config, "MAX_FILESIZE_MB", 50)
    monkeypatch.setattr(
        pipeline.files, "get_unique_filename", lambda *_a, **_k: "out.mp4"
    )
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_k: True)

    order: list[str] = []

    def fake_wrap(_clip, _out_name, **_kwargs):
        order.append("wrap")
        return (True, True)

    def fake_enforce(_path, **_kwargs):
        order.append("enforce")

    monkeypatch.setattr(pipeline.titlecards, "wrap_clip_with_cards", fake_wrap)
    monkeypatch.setattr(pipeline.video, "enforce_filesize_limit", fake_enforce)

    pipeline.process_clips([raw_clip], output_format="clip", titlecards_enabled=True)

    assert order == ["wrap", "enforce"]


def test_reel_part_cut_is_not_size_capped(monkeypatch, make_clip):
    """Reel parts (enforce_size=False) skip compression; the cap applies to the reel-less final clip only."""
    monkeypatch.setattr(config, "MAX_FILESIZE_MB", 50)
    monkeypatch.setattr(
        pipeline.files, "get_unique_filename", lambda *_a, **_k: "out.mp4"
    )
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_k: True)
    monkeypatch.setattr(config, "TITLECARD_IMAGE", config.CARD_IMAGE_NONE)

    enforce = Mock()
    monkeypatch.setattr(pipeline.video, "enforce_filesize_limit", enforce)

    prepared = _prepared_clip(make_clip(), [("00:10", "00:20")])

    # enforce_size=False (reel-part path) → no compression.
    pipeline._process_single_clip_segments(
        prepared, "src.mp4", collect_paths=True, enforce_size=False
    )
    assert enforce.call_count == 0

    # enforce_size defaults True (final clip) → compression runs once.
    pipeline._process_single_clip_segments(prepared, "src.mp4", collect_paths=True)
    assert enforce.call_count == 1


def test_build_reel_transcript_uses_request_titlecard_duration(monkeypatch):
    """Reel transcript offsets honor per-request titlecard duration."""
    components = [
        {
            "participant": "P01",
            "start": 0.0,
            "end": 10.0,
            "cellRow": 1,
            "cellCol": 2,
        }
    ]
    monkeypatch.setattr(
        pipeline.transcripts,
        "load_transcripts_manifest",
        lambda: {
            "source_transcripts": {
                "P01": {
                    "segments": [{"start": 1.0, "end": 2.0, "text": "hi"}],
                    "language": "en",
                    "source_file": "t.json",
                    "model": "tiny",
                }
            },
            "corrections": [],
        },
    )
    monkeypatch.setattr(
        pipeline.transcripts,
        "apply_corrections",
        lambda segments, _corrections: segments,
    )
    monkeypatch.setattr(
        pipeline.transcripts,
        "filter_segments",
        lambda full, start, end, offset_to_zero=True: {
            "segments": [{"start": 1.0, "end": 2.0, "text": "hi"}]
        },
    )

    merged = pipeline._build_reel_transcript(
        components,
        titlecards_enabled=True,
        titlecard_duration_seconds=7,
    )

    assert merged[0]["start"] == 8.0
    assert merged[0]["end"] == 9.0


def _mock_two_component_transcript(monkeypatch):
    """Two participants, one segment each at local 1.0–2.0; passthrough filters."""
    monkeypatch.setattr(
        pipeline.transcripts,
        "load_transcripts_manifest",
        lambda: {
            "source_transcripts": {
                "P01": {"segments": [{"start": 1.0, "end": 2.0, "text": "a"}]},
                "P02": {"segments": [{"start": 1.0, "end": 2.0, "text": "b"}]},
            },
            "corrections": [],
        },
    )
    monkeypatch.setattr(
        pipeline.transcripts,
        "apply_corrections",
        lambda segments, _corrections: segments,
    )
    monkeypatch.setattr(
        pipeline.transcripts,
        "filter_segments",
        lambda full, start, end, offset_to_zero=True: {
            "segments": [{"start": 1.0, "end": 2.0, "text": "seg"}]
        },
    )


def test_build_reel_transcript_advances_offset_by_endcard(monkeypatch):
    """The second component starts after clip + titlecard + endcard of the first."""
    _mock_two_component_transcript(monkeypatch)
    # Endcard renders (skip=False) → cumulative offset includes its duration.
    monkeypatch.setattr(
        pipeline.titlecards,
        "resolve_card_background",
        lambda kind: (None, True, False, "black"),
    )
    components = [
        {"participant": "P01", "start": 0.0, "end": 10.0},
        {"participant": "P02", "start": 0.0, "end": 8.0},
    ]

    merged = pipeline._build_reel_transcript(
        components, titlecards_enabled=True, titlecard_duration_seconds=7
    )

    # comp1 segment: 1.0 + offset(0) + titlecard(7)
    assert merged[0]["start"] == 8.0
    # offset after comp1 = clip(10) + titlecard(7) + endcard(7) = 24
    # comp2 segment: 1.0 + offset(24) + titlecard(7) = 32
    assert merged[1]["start"] == 32.0
    assert merged[1]["end"] == 33.0


def test_build_reel_transcript_skips_endcard_when_none(monkeypatch):
    """A 'none' endcard adds no outro duration to the cumulative offset."""
    _mock_two_component_transcript(monkeypatch)
    # Endcard skipped (skip=True) → cumulative offset omits its duration.
    monkeypatch.setattr(
        pipeline.titlecards,
        "resolve_card_background",
        lambda kind: (None, False, True, "black"),
    )
    components = [
        {"participant": "P01", "start": 0.0, "end": 10.0},
        {"participant": "P02", "start": 0.0, "end": 8.0},
    ]

    merged = pipeline._build_reel_transcript(
        components, titlecards_enabled=True, titlecard_duration_seconds=7
    )

    # offset after comp1 = clip(10) + titlecard(7) + endcard(0) = 17
    # comp2 segment: 1.0 + offset(17) + titlecard(7) = 25
    assert merged[1]["start"] == 25.0
    assert merged[1]["end"] == 26.0


def test_process_reel_clears_endcard_cache():
    """process_reel purges the shared per-process endcard temp cache on exit.

    Covers the CLI, interactive, and Studio /api/reel paths, which all route
    through process_reel; previously only process_clips and /api/reel-direct
    cleared it, so sheet/CLI reels leaked cached endcards.
    """
    pipeline.titlecards._endcard_cache["k"] = "/tmp/nonexistent_endcard.mp4"
    try:
        # An empty clip list returns early but still runs the wrapper's finally.
        assert pipeline.process_reel([]) == (0, [])
        assert pipeline.titlecards._endcard_cache == {}
    finally:
        pipeline.titlecards._endcard_cache.clear()


def test_process_single_clip_segments_releases_reservation_on_ffmpeg_failure(
    monkeypatch, make_clip, tmp_path
):
    """Failed segment encodes must not leave get_unique_filename placeholders."""
    input_dir = tmp_path / "in"
    output_dir = tmp_path / "out"
    input_dir.mkdir()
    output_dir.mkdir()
    (input_dir / "study_P01.mp4").write_bytes(b"\x00")
    monkeypatch.setattr(config, "INPUT_DIR", str(input_dir), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(output_dir), raising=False)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_k: False)

    raw_clip = pipeline.files.prepare_clip(make_clip())
    generated, paths, _ = pipeline._process_single_clip_segments(
        raw_clip, str(input_dir / "study_P01.mp4"), output_format="clip"
    )

    assert generated == 0
    assert paths == []
    assert list(output_dir.iterdir()) == []


def test_process_reel_releases_reservation_on_concat_failure(
    monkeypatch, make_clip, tmp_path
):
    """Concat failure must release the reserved final reel path placeholder."""
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    part_path = output_dir / "part.mp4"
    part_path.write_bytes(b"clip")
    monkeypatch.setattr(config, "OUTPUT_DIR", str(output_dir), raising=False)
    monkeypatch.setattr(
        pipeline,
        "_run_clip_pipeline",
        lambda clips_list, **kwargs: ([([(str(part_path), 0)], [], [], True)], set()),
    )
    monkeypatch.setattr(pipeline.video, "concatenate_clips", lambda *a, **k: False)
    monkeypatch.setattr(pipeline.utils, "use_styling", lambda: False)

    clips = [make_clip()]
    result, records = pipeline.process_reel(clips)
    assert result == 0
    assert records == []
    assert list(output_dir.iterdir()) == []


def test_process_reel_releases_output_when_concat_raises(
    monkeypatch, make_clip, tmp_path
):
    """Ctrl-C mid-concat must not leave the reserved reel placeholder behind."""
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    part_path = output_dir / "part.mp4"
    part_path.write_bytes(b"clip")
    monkeypatch.setattr(config, "OUTPUT_DIR", str(output_dir), raising=False)
    monkeypatch.setattr(
        pipeline,
        "_run_clip_pipeline",
        lambda clips_list, **kwargs: ([([(str(part_path), 0)], [], [], True)], set()),
    )

    def interrupted(*a, **k):
        raise KeyboardInterrupt

    monkeypatch.setattr(pipeline.video, "concatenate_clips", interrupted)
    monkeypatch.setattr(pipeline.utils, "use_styling", lambda: False)
    with pytest.raises(KeyboardInterrupt):
        pipeline.process_reel([make_clip()])
    assert not [p for p in output_dir.iterdir() if "reel" in p.name]


def test_process_reel_releases_caller_reserved_output_when_no_clips(
    monkeypatch, make_clip, tmp_path
):
    """A caller-supplied output reservation (e.g. a chronologic reel) must be
    reclaimed when no clips are generated, not left as a 0-byte placeholder."""
    output_dir = tmp_path / "out"
    output_dir.mkdir()
    monkeypatch.setattr(config, "OUTPUT_DIR", str(output_dir), raising=False)
    monkeypatch.setattr(
        pipeline, "_run_clip_pipeline", lambda clips_list, **kwargs: ([], set())
    )
    monkeypatch.setattr(pipeline.utils, "use_styling", lambda: False)

    reserved = pipeline.files.get_unique_filename("study_P01_chronologic.mp4")
    assert pipeline.Path(reserved).is_file()  # 0-byte placeholder created

    result, records = pipeline.process_reel([make_clip()], output_file=reserved)
    assert result == 0
    assert records == []
    assert not pipeline.Path(reserved).is_file()  # placeholder reclaimed
    assert list(output_dir.iterdir()) == []


def test_regenerate_reel_releases_reservation_on_ffmpeg_failure(monkeypatch, tmp_path):
    """A reel part whose ffmpeg encode fails must not leave a 0-byte placeholder
    behind from get_unique_filename's atomic reservation."""
    input_dir = tmp_path / "in"
    output_dir = tmp_path / "out"
    input_dir.mkdir()
    output_dir.mkdir()
    (input_dir / "study_P01.mp4").write_bytes(b"\x00")
    monkeypatch.setattr(config, "INPUT_DIR", str(input_dir), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(output_dir), raising=False)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_k: False)

    reel = {
        "file": "reel.mp4",
        "components": [{"sourceVideo": "study_P01.mp4", "start": 0, "end": 10}],
    }
    ok = pipeline._regenerate_reel(reel, set())

    assert ok is False
    # The reserved placeholder for the failed part was cleaned up.
    assert list(output_dir.iterdir()) == []


def test_regenerate_reel_aborts_when_component_source_missing(monkeypatch, tmp_path):
    """A missing source for any component must fail the whole reel rather than
    silently concatenating the surviving components into a shorter reel."""
    input_dir = tmp_path / "in"
    output_dir = tmp_path / "out"
    input_dir.mkdir()
    output_dir.mkdir()
    (input_dir / "study_P01.mp4").write_bytes(b"\x00")
    monkeypatch.setattr(config, "INPUT_DIR", str(input_dir), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(output_dir), raising=False)

    # The present component would cut fine; the second source is absent.
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_k: True)
    concat_calls: list = []
    monkeypatch.setattr(
        pipeline.video,
        "concatenate_clips",
        lambda *a, **k: concat_calls.append(a) or True,
    )

    missing: set[str] = set()
    reel = {
        "file": "reel.mp4",
        "components": [
            {"sourceVideo": "study_P01.mp4", "start": 0, "end": 10},
            {"sourceVideo": "gone_P02.mp4", "start": 0, "end": 10},
        ],
    }
    ok = pipeline._regenerate_reel(reel, missing)

    assert ok is False
    assert concat_calls == []  # never concatenated a partial reel
    assert any("gone_P02.mp4" in p for p in missing)  # missing source recorded
    # No truncated output or leftover temp segments remain.
    assert list(output_dir.iterdir()) == []


def test_regenerate_reel_aborts_on_component_ffmpeg_failure(monkeypatch, tmp_path):
    """An ffmpeg failure on any component aborts the reel without concatenating
    or leaving temp segments behind."""
    input_dir = tmp_path / "in"
    output_dir = tmp_path / "out"
    input_dir.mkdir()
    output_dir.mkdir()
    (input_dir / "study_P01.mp4").write_bytes(b"\x00")
    (input_dir / "study_P02.mp4").write_bytes(b"\x00")
    monkeypatch.setattr(config, "INPUT_DIR", str(input_dir), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(output_dir), raising=False)

    # First component's cut succeeds, second fails.
    calls = {"n": 0}

    def fake_ffmpeg(**_k):
        calls["n"] += 1
        return calls["n"] == 1

    monkeypatch.setattr(pipeline.video, "run_ffmpeg", fake_ffmpeg)
    concat_calls: list = []
    monkeypatch.setattr(
        pipeline.video,
        "concatenate_clips",
        lambda *a, **k: concat_calls.append(a) or True,
    )

    reel = {
        "file": "reel.mp4",
        "components": [
            {"sourceVideo": "study_P01.mp4", "start": 0, "end": 10},
            {"sourceVideo": "study_P02.mp4", "start": 0, "end": 10},
        ],
    }
    ok = pipeline._regenerate_reel(reel, set())

    assert ok is False
    assert concat_calls == []  # never concatenated a partial reel
    # The first component's temp segment and the failed reservation are cleaned up.
    assert list(output_dir.iterdir()) == []


def test_regenerate_from_manifest_parallel(monkeypatch):
    """Independent artifacts regenerate concurrently when workers >= 2."""
    artifacts = [
        {
            "id": f"a{i}",
            "type": "clip",
            "file": f"clip{i}.mp4",
            "sourceVideo": "study_P01.mp4",
            "start": 0,
            "end": 10,
            "description": f"clip {i}",
            "participant": "P01",
        }
        for i in range(4)
    ]
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 4)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(pipeline.utils, "print_mode_heading", lambda *a, **k: None)

    calls: list[str] = []

    def fake_regenerate(artifact, missing_videos):
        calls.append(artifact["id"])
        return True

    monkeypatch.setattr(pipeline, "_regenerate_single_artifact", fake_regenerate)

    count = pipeline.regenerate_from_manifest(artifacts)
    assert count == 4
    assert sorted(calls) == ["a0", "a1", "a2", "a3"]


def test_process_clips_skips_titlecard_cache_clear_when_disabled(
    monkeypatch, make_clip
):
    """clear_titlecard_cache=False keeps a per-cell worker from purging the
    shared endcard cache mid-flight; the default True clears it once."""
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)
    monkeypatch.setattr(config, "TITLECARD_IMAGE", "")
    monkeypatch.setattr(
        pipeline.files, "get_unique_filename", lambda *_a, **_k: "out.mp4"
    )
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_k: True)
    monkeypatch.setattr(
        pipeline.video,
        "probe_video_properties",
        lambda *_a, **_k: {"width": 1280, "height": 720},
    )
    monkeypatch.setattr(
        pipeline.titlecards, "wrap_clip_with_cards", lambda *_a, **_k: (True, True)
    )

    clear_mock = Mock()
    monkeypatch.setattr(pipeline.titlecards, "clear_endcard_cache", clear_mock)

    pipeline.process_clips(
        [raw_clip], output_format="clip", clear_titlecard_cache=False
    )
    clear_mock.assert_not_called()

    pipeline.process_clips([raw_clip], output_format="clip")
    clear_mock.assert_called_once()


def test_process_reel_forwards_cancel_and_titlecard_options_to_segments(
    monkeypatch, make_clip
):
    """process_reel must pass its cancel_flag and per-request titlecard options
    into _process_single_clip_segments for each reel part."""
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)

    captured = {}

    def fake_segments(*_args, **kwargs):
        captured.update(kwargs)
        return (1, [("_reel_part_1.mp4", 0)], True)

    monkeypatch.setattr(pipeline, "_process_single_clip_segments", fake_segments)
    monkeypatch.setattr(pipeline.video, "concatenate_clips", lambda *_a, **_k: True)
    monkeypatch.setattr(pipeline, "_build_reel_transcript", lambda *_a, **_k: [])

    sentinel = lambda: False
    pipeline.process_reel(
        [raw_clip],
        output_file="reel.mp4",
        cancel_flag=sentinel,
        titlecards_enabled=True,
        titlecard_duration_seconds=5,
    )

    assert captured["cancel_flag"] is sentinel
    assert captured["titlecards_enabled"] is True
    assert captured["titlecard_duration_seconds"] == 5


def test_process_reel_dedups_missing_video_across_parallel_clips(
    monkeypatch, make_clip
):
    """Parallel reel clips that all reference the same missing source video
    produce exactly one missing-video error, not one per worker thread."""
    clips = [make_clip(row=i, col=2) for i in range(3, 7)]
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 4)
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: False)
    monkeypatch.setattr(pipeline, "_large_input_videos", lambda _d: [])

    errors: list[tuple] = []
    monkeypatch.setattr(
        pipeline.utils, "error_print", lambda *a, **_k: errors.append(a)
    )

    result, _ = pipeline.process_reel(clips, output_file="reel.mp4")

    assert result == 0
    # The missing-video error is reported once, not once per worker thread.
    missing_errors = [e for e in errors if "Source video file not found" in e[0]]
    assert len(missing_errors) == 1
    # ...and the reel aborts rather than shipping a reel built from no clips.
    assert any("Reel aborted" in e[0] for e in errors)


def test_process_reel_aborts_when_a_clip_fails_to_cut(monkeypatch, make_clip):
    """A reel is all-or-nothing: one failed segment must not ship a short reel.

    Concatenating the survivors produces a video that looks complete but silently
    omits moments, and `compute_reel_id` hashes the truncated component list, so the
    generate-cache would then serve that truncated reel even after the source is
    fixed. Guards the abort path.
    """
    clips = [make_clip(row=3, col=2), make_clip(row=4, col=2)]
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline, "_large_input_videos", lambda _d: [])

    # Second clip's cut fails; the first succeeds.
    calls: list[str] = []

    def fake_ffmpeg(**kwargs):
        calls.append(kwargs["output_file"])
        return len(calls) == 1

    monkeypatch.setattr(pipeline.video, "run_ffmpeg", fake_ffmpeg)

    concat_calls: list = []
    monkeypatch.setattr(
        pipeline.video,
        "concatenate_clips",
        lambda *a, **k: concat_calls.append(a) or True,
    )

    errors: list[tuple] = []
    monkeypatch.setattr(
        pipeline.utils, "error_print", lambda *a, **_k: errors.append(a)
    )

    generated, records = pipeline.process_reel(clips, output_file="reel.mp4")

    assert generated == 0
    assert records == []
    # Crucially: no concatenation was attempted, so no partial reel exists.
    assert concat_calls == []
    assert any("Reel aborted" in e[0] for e in errors)


def test_build_artifact_records_for_clip_stamps_titlecard_state(make_clip):
    """Clip artifacts record their titlecard state; screen/gif artifacts do not."""
    clip = _prepared_clip(make_clip(), [("00:10", "00:20")])
    segment_details = [("out.mp4", 0)]

    clip_recs = viewer.build_artifact_records_for_clip(
        clip,
        "study_P01.mp4",
        segment_details,
        "clip",
        titlecards=True,
        titlecard_duration=5,
    )
    assert clip_recs[0]["titlecards"] is True
    assert clip_recs[0]["titlecardDuration"] == 5

    screen_recs = viewer.build_artifact_records_for_clip(
        clip,
        "study_P01.mp4",
        segment_details,
        "screen",
        titlecards=True,
        titlecard_duration=5,
    )
    assert "titlecards" not in screen_recs[0]
    assert "titlecardDuration" not in screen_recs[0]


def test_regenerate_single_artifact_applies_titlecards_from_manifest(monkeypatch):
    """A clip artifact recorded with titlecards is re-wrapped on regeneration;
    one without titlecards is not."""
    monkeypatch.setattr(pipeline.utils, "resolve_input_path", lambda p: p)
    monkeypatch.setattr(pipeline.utils, "resolve_output_path", lambda p: p)
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_k: True)

    wrap_calls: list[tuple] = []

    def fake_wrap(clip, out_path, **kwargs):
        wrap_calls.append((clip, out_path, kwargs))
        return (True, True)

    monkeypatch.setattr(pipeline.titlecards, "wrap_clip_with_cards", fake_wrap)

    with_cards = {
        "type": "clip",
        "file": "clip.mp4",
        "sourceVideo": "study_P01.mp4",
        "start": 0,
        "end": 10,
        "description": "an observation",
        "titlecards": True,
        "titlecardDuration": 4,
    }
    assert pipeline._regenerate_single_artifact(with_cards, set()) is True
    assert len(wrap_calls) == 1
    clip_arg, _out_arg, kwargs = wrap_calls[0]
    assert clip_arg["desc"] == "an observation"
    assert kwargs["titlecards_enabled"] is True
    assert kwargs["titlecard_duration_seconds"] == 4

    # Without the titlecards flag, no wrap happens.
    wrap_calls.clear()
    without_cards = dict(with_cards)
    without_cards["titlecards"] = False
    assert pipeline._regenerate_single_artifact(without_cards, set()) is True
    assert wrap_calls == []


# ---- pure helpers ----


def test_is_excel_worksheet_true_for_local(make_clip):
    from types import SimpleNamespace

    excel = SimpleNamespace(spreadsheet=SimpleNamespace(url=None))
    assert spreadsheet.is_excel_worksheet(excel) is True


def test_is_excel_worksheet_false_for_gsheet_and_missing(make_clip):
    from types import SimpleNamespace

    gsheet = SimpleNamespace(spreadsheet=SimpleNamespace(url="https://x"))
    assert spreadsheet.is_excel_worksheet(gsheet) is False
    assert spreadsheet.is_excel_worksheet(SimpleNamespace()) is False


def test_resolve_clip_workers_explicit_and_auto(monkeypatch):
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 7)
    assert pipeline._resolve_clip_workers() == 7

    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 0)
    monkeypatch.setattr(pipeline.os, "cpu_count", lambda: 16)
    assert pipeline._resolve_clip_workers() == 4  # capped at 4

    monkeypatch.setattr(pipeline.os, "cpu_count", lambda: 2)
    assert pipeline._resolve_clip_workers() == 2  # below cap -> cpu count


def test_resolve_titlecard_options_defaults_and_overrides(monkeypatch):
    monkeypatch.setattr(config, "TITLECARD_IMAGE", "")
    monkeypatch.setattr(config, "TITLECARD_DURATION_SECONDS", 3)
    # None -> fall back to config.
    assert pipeline._resolve_titlecard_options(None, None) == (True, 3)
    # Explicit values win over the config defaults.
    assert pipeline._resolve_titlecard_options(False, 5) == (False, 5)


def test_compute_reel_id_is_deterministic_and_order_independent():
    a = {"cellRow": 3, "cellCol": 2, "start": "0", "end": "10"}
    b = {"cellRow": 4, "cellCol": 2, "start": "5", "end": "15"}
    id_ab = pipeline.compute_reel_id([a, b])
    id_ba = pipeline.compute_reel_id([b, a])
    assert id_ab == id_ba  # sorted internally
    assert id_ab.startswith("reel_")
    # A different component set yields a different id.
    c = {"cellRow": 9, "cellCol": 9, "start": "0", "end": "1"}
    assert pipeline.compute_reel_id([a, c]) != id_ab


def test_run_clip_pipeline_cancel_captures_started_clip_results(monkeypatch):
    """On cancel, results from futures that already started running must not be
    dropped — otherwise the files they produced (e.g. reel _reel_part_* segments)
    are orphaned because the caller's cancel cleanup never sees their paths.

    Clip 0 finishes while clip 1 is still running; the cancel check fires on clip
    0's completion, so both results reach the caller only through the drain.
    """
    import threading

    from _concurrency import WAIT, join_all, start_threads

    monkeypatch.setattr(pipeline, "_resolve_clip_workers", lambda: 2)
    started = {0: threading.Event(), 1: threading.Event()}
    release_second = threading.Event()
    second_done = threading.Event()
    observed: list[bool] = []

    def per_clip(clip, _missing):
        started[clip["id"]].set()
        if clip["id"] == 0:
            assert started[1].wait(WAIT), "second clip never started"
        else:
            assert release_second.wait(WAIT), "second clip never released"
            second_done.set()
        return ([(f"/tmp/_reel_part_{clip['id']}.mp4", 0)], [])

    def cancel_flag():
        if observed:
            return True
        running = started[1].is_set() and not second_done.is_set()
        observed.append(running)
        release_second.set()
        assert running, "cancel must arrive while the second clip runs"
        return True

    clips = [{"id": i, "desc": f"c{i}", "participant": "P01"} for i in range(2)]
    threads, outcomes, errors = start_threads(
        lambda: pipeline._run_clip_pipeline(
            clips,
            intro_message="",
            task_label="t",
            per_clip_fn=per_clip,
            parallel=True,
            cancel_flag=cancel_flag,
        ),
        1,
    )
    try:
        join_all(threads, timeout=2 * WAIT)
    finally:
        release_second.set()
        join_all(threads)

    assert errors == []
    assert observed == [True]
    results, _missing = outcomes[0]
    assert sorted(paths[0][0] for paths, _components in results) == [
        "/tmp/_reel_part_0.mp4",
        "/tmp/_reel_part_1.mp4",
    ]


@pytest.mark.parametrize("workers", [1, 3])
def test_cut_each_yields_index_result_and_error(workers):
    """One failure is yielded like any result and does not stop the others."""

    def cut(n):
        if n == 1:
            raise ValueError("boom")
        return n * 10

    got = sorted(pipeline.cut_each([3, 1, 2, 4], cut, workers=workers))
    assert [(index, result) for index, result, _ in got] == [
        (0, 30),
        (1, None),
        (2, 20),
        (3, 40),
    ]
    assert [str(error or "") for _, _, error in got] == ["", "boom", "", ""]


def test_cut_each_one_at_a_time_stops_between_items():
    """One worker cuts on this thread, names each item first and starts none after a Stop."""
    order: list[object] = []

    def cut(n):
        order.append((n, threading.get_ident()))
        return n

    pairs = pipeline.cut_each(
        [7, 8, 9],
        cut,
        workers=1,
        on_start=lambda index: order.append(index),
        cancel_flag=lambda: len(order) >= 4,
    )
    assert list(pairs) == [(0, 7, None), (1, 8, None)]
    here = threading.get_ident()
    assert order == [0, (7, here), 1, (8, here)]


def test_cut_each_cancel_yields_what_ran_and_drops_the_rest():
    """The item running at the Stop is still yielded; waiting ones never start."""
    from _concurrency import WAIT

    stop, second_started, dropped = (threading.Event() for _ in range(3))
    checks: list[bool] = []
    ran: list[int] = []

    def cancel_flag():
        checks.append(stop.is_set())
        # The first check dropped the waiting items; now the workers may go on.
        if len(checks) == 2:
            dropped.set()
        return checks[-1]

    def cut(n):
        ran.append(n)
        if n == 0:
            assert second_started.wait(WAIT)
            stop.set()
        elif n == 1:
            second_started.set()
            assert stop.wait(WAIT)
        else:
            assert dropped.wait(WAIT)
        return n

    pairs = pipeline.cut_each(range(9), cut, workers=2, cancel_flag=cancel_flag)
    assert {index: result for index, result, _ in pairs} == {n: n for n in ran}
    # Each freed worker may pick up one more item before the drop.
    assert {0, 1} <= set(ran) <= {0, 1, 2, 3}


def test_cut_each_closed_early_finishes_the_waiting_items():
    """Closing is a page that went away, which must not stop the work."""
    ran: list[int] = []
    pairs = pipeline.cut_each(list(range(6)), ran.append, workers=2)
    next(pairs)
    pairs.close()
    assert sorted(ran) == list(range(6))


def test_parallel_map_ordered_collects_in_original_order():
    items = [3, 1, 2, 4]
    results: list = [None] * len(items)
    pipeline._parallel_map_ordered(
        items,
        lambda n: n * 10,
        workers=4,
        results=results,
        on_error=lambda idx, exc: "err",
    )
    assert results == [30, 10, 20, 40]


def test_parallel_map_ordered_on_error_fills_failing_slot():
    items = [1, 2, 3]
    results: list = [None] * len(items)

    def worker(n):
        if n == 2:
            raise ValueError("boom")
        return n

    pipeline._parallel_map_ordered(
        items,
        worker,
        workers=3,
        results=results,
        on_error=lambda idx, exc: f"failed:{idx}",
    )
    assert results == [1, "failed:1", 3]


def test_parallel_map_ordered_cancel_leaves_prefilled_sentinel():
    items = list(range(6))
    sentinel = (0, [])
    results: list = [sentinel] * len(items)

    # Cancel immediately: the as_completed loop breaks before collecting, so
    # every slot keeps the caller's pre-filled sentinel.
    pipeline._parallel_map_ordered(
        items,
        lambda n: (1, [str(n)]),
        workers=2,
        results=results,
        on_error=lambda idx, exc: sentinel,
        cancel_flag=lambda: True,
    )
    assert all(r == sentinel for r in results)


def test_process_reel_records_cards_that_actually_landed(monkeypatch, make_clip):
    """A part whose card wrap soft-failed must not be recorded as carded.

    `wrap_clip_with_cards` leaves a usable but *unwrapped* clip on a soft
    failure. If the reel record still claims `titlecards: true`, the generate
    cache matches on that flag and skips rebuilding, so the card can never be
    applied — the same bug fixed for process_clips and /api/reel-direct.
    """
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(pipeline.video, "concatenate_clips", lambda *_a, **_k: True)
    monkeypatch.setattr(pipeline, "_build_reel_transcript", lambda *_a, **_k: [])

    # The part was cut, but its wrap soft-failed → cards_applied False.
    monkeypatch.setattr(
        pipeline,
        "_process_single_clip_segments",
        lambda *_a, **_k: (1, [("_reel_part_1.mp4", 0)], False),
    )
    generated, records = pipeline.process_reel(
        [raw_clip], output_file="reel.mp4", titlecards_enabled=True
    )
    assert generated == 1
    assert records[0]["titlecards"] is False
    assert records[0]["titlecardDuration"] == 0

    # Control: when the wrap succeeds the reel is recorded as carded.
    monkeypatch.setattr(
        pipeline,
        "_process_single_clip_segments",
        lambda *_a, **_k: (1, [("_reel_part_2.mp4", 0)], True),
    )
    _generated, records = pipeline.process_reel(
        [raw_clip], output_file="reel2.mp4", titlecards_enabled=True
    )
    assert records[0]["titlecards"] is True


def test_process_reel_aborts_cleanly_when_a_clip_raises(monkeypatch, make_clip):
    """A raising clip becomes a reel failure, not an unpack crash."""
    raw_clip = make_clip()
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    concat = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "concatenate_clips", concat)

    def boom(*_a, **_k):
        raise OSError("disk full")

    monkeypatch.setattr(pipeline, "_process_single_clip_segments", boom)
    events: list = []
    result = pipeline.process_reel(
        [raw_clip], output_file="reel.mp4", progress_cb=events.append
    )
    assert result == (0, [])
    concat.assert_not_called()
    failed = [e for e in events if e.get("phase") == "failed"]
    assert len(failed) == 1 and "disk full" in failed[0]["failures"][0]


def test_process_reel_marks_parts_whose_cards_soft_failed(monkeypatch, make_clip):
    """Each reel component records whether its own part got cards."""
    clips = [make_clip(row=3, col=2), make_clip(row=4, col=2)]
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(pipeline.video, "concatenate_clips", lambda *_a, **_k: True)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", 1)

    def fake_segments(clip, _base, *, uncarded_paths=None, **_k):
        path = f"_reel_part_{clip['cell'].row}.mp4"
        if clip["cell"].row == 4 and uncarded_paths is not None:
            uncarded_paths.add(path)  # this part's wrap soft-failed
            return (1, [(path, 0)], False)
        return (1, [(path, 0)], True)

    monkeypatch.setattr(pipeline, "_process_single_clip_segments", fake_segments)
    seen = []
    monkeypatch.setattr(
        pipeline,
        "_build_reel_transcript",
        lambda comps, **_kw: seen.extend(c["carded"] for c in comps) or [],
    )
    pipeline.process_reel(clips, output_file="reel.mp4", titlecards_enabled=True)
    assert seen == [True, False]


def test_build_reel_transcript_skips_cards_on_uncarded_part(monkeypatch):
    """An uncarded part adds no card time, before or after itself."""
    _mock_two_component_transcript(monkeypatch)
    monkeypatch.setattr(
        pipeline.titlecards,
        "resolve_card_background",
        lambda kind: (None, True, False, "black"),
    )
    components = [
        {"participant": "P01", "start": 0.0, "end": 10.0, "carded": False},
        {"participant": "P02", "start": 0.0, "end": 8.0, "carded": True},
    ]

    merged = pipeline._build_reel_transcript(
        components, titlecards_enabled=True, titlecard_duration_seconds=7
    )

    # comp1 has no titlecard: 1.0 + offset(0)
    assert merged[0]["start"] == 1.0
    # offset after comp1 = clip(10) only; comp2 = 1.0 + 10 + titlecard(7)
    assert merged[1]["start"] == 18.0


def test_completion_message_reports_aborted_reel(monkeypatch, capsys):
    import app

    monkeypatch.setattr(app.utils, "get_effective_output_dir", lambda: "/tmp/out")
    app._print_completion_message(0, "clip", is_reel=True)
    aborted = capsys.readouterr().out
    assert "created 1 reel" not in aborted
    assert "No reel was created" in aborted

    app._print_completion_message(1, "clip", is_reel=True)
    assert "created 1 reel" in capsys.readouterr().out


@pytest.mark.parametrize(
    ("output_format", "noun"),
    [("clip", "videos"), ("screen", "screenshots"), ("gif", "GIFs")],
)
def test_completion_message_never_celebrates_zero_outputs(
    monkeypatch, capsys, output_format, noun
):
    import app

    monkeypatch.setattr(app.utils, "get_effective_output_dir", lambda: "/tmp/out")
    app._print_completion_message(0, output_format, is_reel=False)
    empty = capsys.readouterr().out
    assert f"No {noun} were created." in empty
    assert "All done" not in empty

    app._print_completion_message(2, output_format, is_reel=False)
    assert f"All done, created 2 {noun}!" in capsys.readouterr().out


@pytest.mark.parametrize("workers", [1, 4])
def test_process_clips_survives_one_failing_clip(monkeypatch, make_clip, workers):
    """A clip that raises is reported and skipped; the batch still completes."""
    clips = [make_clip(row=i, col=2) for i in range(3, 7)]
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", workers)
    monkeypatch.setattr(
        pipeline.files,
        "get_unique_filename",
        lambda template, file_format=None: f"{template}{file_format or ''}",
    )

    import threading

    calls = {"n": 0}
    lock = threading.Lock()

    def run_ffmpeg(*_args, **_kwargs):
        with lock:
            calls["n"] += 1
            first = calls["n"] == 1
        if first:
            raise RuntimeError("boom")
        return True

    monkeypatch.setattr(pipeline.video, "run_ffmpeg", run_ffmpeg)

    count, _artifacts = pipeline.process_clips(clips, output_format="clip")
    assert count == 3


def test_process_clips_single_failure_raises(monkeypatch, make_clip):
    """Studio cuts one clip per call and shows the raised text on its card."""
    monkeypatch.setattr(
        pipeline.files,
        "prepare_clip",
        lambda clip: _prepared_clip(clip, [("00:10", "00:20")]),
    )
    monkeypatch.setattr(pipeline.Path, "is_file", lambda self: True)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    boom = Mock(side_effect=RuntimeError("boom"))
    monkeypatch.setattr(pipeline, "_process_single_clip_segments", boom)
    with pytest.raises(RuntimeError, match="boom"):
        pipeline.process_clips([make_clip()])


@pytest.mark.parametrize("workers", [1, 4])
def test_regenerate_carries_on_past_a_failure(monkeypatch, workers):
    """One artifact that raises is reported; the others are still remade."""
    monkeypatch.setattr(config, "CLIP_PARALLEL_WORKERS", workers)
    monkeypatch.setattr(pipeline.utils, "create_progress_bar", lambda: None)
    monkeypatch.setattr(pipeline.utils, "print_mode_heading", lambda *a, **k: None)
    errors = Mock()
    monkeypatch.setattr(pipeline.utils, "error_print", errors)

    def remake(artifact, _missing):
        if artifact["file"] == "b.mp4":
            raise OSError("disk full")
        return True

    monkeypatch.setattr(pipeline, "_regenerate_single_artifact", remake)
    artifacts = [
        {"type": "clip", "file": f, "participant": "P01", "description": f}
        for f in ("a.mp4", "b.mp4", "c.mp4")
    ]
    assert pipeline.regenerate_from_manifest(artifacts) == 2
    errors.assert_called_once_with("Regenerate failed: [P01] b.mp4...", ["disk full"])


def test_regenerate_gif_artifact_keeps_default_gif_length(monkeypatch, tmp_path):
    """The stored span is the clip's; the GIF stays capped like generation."""
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path), raising=False)
    (tmp_path / "study_P01.mp4").write_text("v")
    extract_gif = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "extract_gif", extract_gif)

    artifact = {
        "type": "gif",
        "file": "clip.gif",
        "sourceVideo": "study_P01.mp4",
        "localStart": 0.0,
        "localEnd": 60.0,
    }
    assert pipeline._regenerate_single_artifact(artifact, set()) is True
    _, kwargs = extract_gif.call_args
    assert kwargs["duration_seconds"] == config.DEFAULT_GIF_DURATION_SECONDS


def test_cut_global_range_passes_milliseconds(monkeypatch):
    """A Composer span is cut to the millisecond; whole seconds keep today's form."""
    run_ffmpeg = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", run_ffmpeg)
    pipeline.cut_global_range(None, "x.mp4", 12.6, 17.4, "o.mp4", reencode=False)
    assert run_ffmpeg.call_args.kwargs["start_pos"] == "0:00:12.600"
    assert run_ffmpeg.call_args.kwargs["end_pos"] == "0:00:17.400"
    pipeline.cut_global_range(None, "x.mp4", 83, 105, "o.mp4", reencode=False)
    assert run_ffmpeg.call_args.kwargs["start_pos"] == "0:01:23"
    assert run_ffmpeg.call_args.kwargs["end_pos"] == "0:01:45"


def test_regenerate_artifact_keeps_fractional_local_times(monkeypatch, tmp_path):
    """Regeneration cuts the recorded span to the millisecond, like the original."""
    monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path), raising=False)
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path), raising=False)
    (tmp_path / "study_P01.mp4").write_text("v")
    run_ffmpeg = Mock(return_value=True)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", run_ffmpeg)

    artifact = {
        "type": "clip",
        "file": "clip.mp4",
        "sourceVideo": "study_P01.mp4",
        "localStart": 10.6,
        "localEnd": 20.4,
    }
    assert pipeline._regenerate_single_artifact(artifact, set()) is True
    _, kwargs = run_ffmpeg.call_args
    assert kwargs["start_pos"] == "0:00:10.600"
    assert kwargs["end_pos"] == "0:00:20.400"


def test_empty_reel_releases_its_reserved_output(tmp_path):
    # The CLI reserves the reel name first; no clips must not leave a 0-byte file.
    reserved = tmp_path / "P09_chronologic.mp4"
    reserved.touch()
    assert pipeline.process_reel([], output_file=str(reserved)) == (0, [])
    assert not reserved.exists()


def test_manifest_entry_without_segments_is_not_a_transcript():
    # A speakers or redaction choice creates the entry before any transcription.
    entries = {"P01": {"speakers": {"enabled": True}}, "P02": {"segments": []}}
    assert pipeline._has_manifest_transcript(entries, "P01") is False
    assert pipeline._has_manifest_transcript(entries, "P02") is True
    assert pipeline._has_manifest_transcript(entries, "P03") is False
