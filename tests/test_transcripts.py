"""Tests for the transcripts module (formatting, filtering, write/read roundtrips)."""

import copy
from pathlib import Path

import numpy as np
import pytest

import config
import transcripts
import manifest as manifest_io
import utils
from transcripts import TranscriptResult, TranscriptSegment, TranscriptWord


# ---------------------------------------------------------------------------
# Fixtures / helpers
# ---------------------------------------------------------------------------

# One second of silence in the exact shape video.decode_audio_pcm hands the
# model: 16 kHz mono float32.
_FAKE_AUDIO = np.zeros(16000, dtype=np.float32)


@pytest.fixture(autouse=True)
def _no_mac_gpu(monkeypatch):
    """Device choices must not depend on the machine running the tests."""
    monkeypatch.setattr(transcripts, "_mps_available", lambda: False)


def _sample_result(source="study_P01.mp4") -> TranscriptResult:
    return TranscriptResult(
        segments=[
            TranscriptSegment(start=0.0, end=12.5, text="First segment."),
            TranscriptSegment(start=12.5, end=25.0, text="Second segment."),
            TranscriptSegment(start=30.0, end=45.0, text="Third segment."),
            TranscriptSegment(start=3661.5, end=3675.0, text="Over one hour in."),
        ],
        language="en",
        source_file=source,
        model="base",
    )


def _empty_result() -> TranscriptResult:
    return TranscriptResult(
        segments=[], language="en", source_file="empty.mp4", model="base"
    )


# ---------------------------------------------------------------------------
# Timestamp formatting helpers
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    "fmt,seconds,expected",
    [
        ("srt", 0.0, "00:00:00,000"),
        ("srt", 12.5, "00:00:12,500"),
        ("srt", 3661.5, "01:01:01,500"),
        ("vtt", 0.0, "00:00.000"),
        ("vtt", 12.5, "00:12.500"),
        ("vtt", 3661.5, "01:01:01.500"),
        # Float error must round, not truncate to ,339; and roll over cleanly.
        ("srt", 12.34, "00:00:12,340"),
        ("vtt", 59.9996, "01:00.000"),
    ],
)
def test_format_timestamp(fmt, seconds, expected):
    assert transcripts._format_timestamp(seconds, fmt) == expected


@pytest.mark.parametrize(
    "seconds,expected",
    [(0.0, "0:00"), (5.0, "0:05"), (125.0, "2:05"), (3661.5, "1:01:01")],
)
def test_markdown_display_times_use_utils(seconds, expected):
    """Markdown transcripts share the sheet's H:MM:SS / M:SS formatter."""
    assert utils.seconds_to_timestamp(seconds) == expected


# ---------------------------------------------------------------------------
# filter_segments
# ---------------------------------------------------------------------------


class TestFilterSegments:
    def test_filters_to_range(self):
        result = _sample_result()
        filtered = transcripts.filter_segments(result, 10.0, 30.0)
        assert len(filtered["segments"]) == 2
        assert filtered["segments"][0]["text"] == "First segment."
        assert filtered["segments"][1]["text"] == "Second segment."

    def test_no_overlap_returns_empty(self):
        result = _sample_result()
        filtered = transcripts.filter_segments(result, 100.0, 200.0)
        assert filtered["segments"] == []

    def test_preserves_metadata(self):
        result = _sample_result()
        filtered = transcripts.filter_segments(result, 0.0, 13.0)
        assert filtered["language"] == "en"
        assert filtered["model"] == "base"
        assert filtered["source_file"] == "study_P01.mp4"

    def test_offset_to_zero(self):
        result = _sample_result()
        filtered = transcripts.filter_segments(result, 10.0, 30.0, offset_to_zero=True)
        assert len(filtered["segments"]) == 2
        # First segment started at 0.0, clipped start_sec=10.0 → max(0, 0-10)=0
        assert filtered["segments"][0]["start"] == 0.0
        assert filtered["segments"][0]["end"] == 2.5  # 12.5 - 10
        assert filtered["segments"][1]["start"] == 2.5  # 12.5 - 10
        assert filtered["segments"][1]["end"] == 15.0  # 25.0 - 10

    def test_offset_to_zero_clamps_negative_start(self):
        result = TranscriptResult(
            segments=[TranscriptSegment(start=5.0, end=15.0, text="Spanning.")],
            language="en",
            source_file="x.mp4",
            model="base",
        )
        filtered = transcripts.filter_segments(result, 10.0, 20.0, offset_to_zero=True)
        assert filtered["segments"][0]["start"] == 0.0
        assert filtered["segments"][0]["end"] == 5.0

    def test_empty_segments(self):
        filtered = transcripts.filter_segments(_empty_result(), 0.0, 100.0)
        assert filtered["segments"] == []

    def test_offset_to_zero_shifts_words(self):
        result = TranscriptResult(
            segments=[
                TranscriptSegment(
                    start=12.0,
                    end=14.0,
                    text="hello world",
                    words=[
                        {"start": 9.5, "end": 12.5, "text": "hello"},
                        {"start": 12.6, "end": 14.0, "text": "world"},
                    ],
                )
            ],
            language="en",
            source_file="x.mp4",
            model="base",
        )
        filtered = transcripts.filter_segments(result, 10.0, 20.0, offset_to_zero=True)
        seg = filtered["segments"][0]
        assert seg["start"] == 2.0
        # First word started before the clip window: clamped to 0, end intact.
        assert seg["words"] == [
            {"start": 0.0, "end": 2.5, "text": "hello"},
            {"start": 2.6, "end": 4.0, "text": "world"},
        ]

    def test_non_offset_path_keeps_words(self):
        result = TranscriptResult(
            segments=[
                TranscriptSegment(
                    start=1.0,
                    end=2.0,
                    text="hi",
                    words=[{"start": 1.0, "end": 2.0, "text": "hi"}],
                )
            ],
            language="en",
            source_file="x.mp4",
            model="base",
        )
        filtered = transcripts.filter_segments(result, 0.0, 10.0)
        assert filtered["segments"][0]["words"] == [
            {"start": 1.0, "end": 2.0, "text": "hi"}
        ]


# ---------------------------------------------------------------------------
# Energy edge-snap
# ---------------------------------------------------------------------------


def _tone_burst_audio(
    lead: float = 0.5, tone: float = 1.0, tail: float = 0.7, sr: int = 16000
):
    """Quiet noise floor + a loud 440 Hz burst + quiet tail (deterministic)."""

    def _sine(duration, freq, amp):
        t = np.arange(int(duration * sr)) / sr
        return (amp * np.sin(2 * np.pi * freq * t)).astype(np.float32)

    return np.concatenate(
        [_sine(lead, 3000, 0.001), _sine(tone, 440, 0.3), _sine(tail, 3000, 0.001)]
    )


class TestEnergySnap:
    """Speech spans exactly [0.5, 1.5] in _tone_burst_audio. Frames are 30 ms on
    a 10 ms hop, so onset lands in the frame at 0.48 (new start 0.45 after the
    30 ms lead-in) and the last speech frame starts at 1.49 (new end 1.58 after
    frame width + release)."""

    def test_snaps_start_to_onset_and_trims_end(self):
        snap = transcripts._build_energy_snapper(_tone_burst_audio())
        assert snap is not None
        seg = TranscriptSegment(start=0.2, end=2.0, text="x")
        snap(seg, 0.0)
        assert seg["start"] == pytest.approx(0.45)
        assert seg["end"] == pytest.approx(1.58)

    def test_end_never_extends(self):
        snap = transcripts._build_energy_snapper(_tone_burst_audio())
        assert snap is not None
        seg = TranscriptSegment(start=0.7, end=1.2, text="x")  # ends mid-speech
        snap(seg, 0.0)
        assert seg["end"] == pytest.approx(1.2)

    def test_end_unchanged_when_no_speech_in_window(self):
        # End overshoot larger than the search window: quiet trailing audio must
        # not be amputated on a guess, so the end stays put.
        snap = transcripts._build_energy_snapper(_tone_burst_audio())
        assert snap is not None
        seg = TranscriptSegment(start=0.2, end=2.15, text="x")
        snap(seg, 0.0)
        assert seg["end"] == pytest.approx(2.15)

    def test_start_never_crosses_prev_end(self):
        snap = transcripts._build_energy_snapper(_tone_burst_audio())
        assert snap is not None
        seg = TranscriptSegment(start=0.5, end=2.0, text="x")
        snap(seg, 0.47)
        assert seg["start"] == pytest.approx(0.47)

    def test_start_never_crosses_first_word_and_words_clamped(self):
        snap = transcripts._build_energy_snapper(_tone_burst_audio())
        assert snap is not None
        seg = TranscriptSegment(
            start=0.2,
            end=2.0,
            text="a b",
            words=[
                {"start": 0.4, "end": 0.46, "text": "a"},
                {"start": 1.0, "end": 1.9, "text": "b"},
            ],
        )
        snap(seg, 0.0)
        # Onset says 0.45, but the first word ends at 0.46: clamp to 0.41.
        assert seg["start"] == pytest.approx(0.41)
        words = seg["words"]
        assert words[0]["start"] == pytest.approx(0.41)  # pulled into the span
        assert words[-1]["end"] == seg["end"]  # trimmed with the segment
        # Monotonic non-decreasing across the list.
        flat = [t for w in words for t in (w["start"], w["end"])]
        assert flat == sorted(flat)

    def test_short_first_word_cannot_undo_prev_end_floor(self):
        # First word ends only 20 ms after prev_end: the word-margin ceiling
        # (word end - 50 ms) lands below prev_end and must lose to it, or the
        # segment would overlap its predecessor and steal the playhead highlight.
        snap = transcripts._build_energy_snapper(_tone_burst_audio())
        assert snap is not None
        seg = TranscriptSegment(
            start=0.5,
            end=2.0,
            text="a b",
            words=[
                {"start": 0.45, "end": 0.48, "text": "a"},
                {"start": 1.0, "end": 1.9, "text": "b"},
            ],
        )
        snap(seg, 0.46)
        assert seg["start"] == pytest.approx(0.46)

    def test_sub_min_duration_segment_cannot_overlap_predecessor(self):
        # Segment shorter than the 100 ms minimum: the min-duration ceiling
        # (end - 100 ms) lands below prev_end and must lose to it.
        snap = transcripts._build_energy_snapper(_tone_burst_audio())
        assert snap is not None
        seg = TranscriptSegment(start=0.5, end=0.58, text="x")
        snap(seg, 0.5)
        assert seg["start"] == pytest.approx(0.5)
        assert seg["end"] == pytest.approx(0.58)

    def test_low_dynamic_range_disables_snap(self):
        constant = _tone_burst_audio(lead=0.0, tone=2.0, tail=0.0)
        assert transcripts._build_energy_snapper(constant) is None
        assert transcripts._build_energy_snapper(np.zeros(32000, np.float32)) is None

    def test_short_audio_disables_snap(self):
        assert (
            transcripts._build_energy_snapper(_tone_burst_audio(0.1, 0.3, 0.1)) is None
        )
        assert transcripts._build_energy_snapper(None) is None


# ---------------------------------------------------------------------------
# Markdown format
# ---------------------------------------------------------------------------


class TestMarkdownFormat:
    def test_format_contains_header_and_segments(self):
        text = transcripts._format_markdown(_sample_result())
        assert "# Transcript: study_P01.mp4" in text
        assert "**Source:** study_P01.mp4" in text
        assert "**Model:** base" in text
        assert "**Language:** en" in text
        assert "**[0:00 - 0:12]**" in text
        assert "First segment." in text
        assert "**[1:01:01 - 1:01:15]**" in text

    def test_empty_segments_produces_header_only(self):
        text = transcripts._format_markdown(_empty_result())
        assert "# Transcript:" in text
        assert "**[" not in text

    def test_write_matches_formatter(self, tmp_path):
        result = _sample_result()
        path = tmp_path / "transcript.md"
        assert transcripts.write_transcript(result, str(path), fmt="md")

        content = path.read_text(encoding="utf-8")
        assert content == transcripts._format_markdown(result)
        assert "**[0:12 - 0:25]**\nSecond segment." in content
        assert "**[0:30 - 0:45]**\nThird segment." in content


# ---------------------------------------------------------------------------
# SRT format
# ---------------------------------------------------------------------------


class TestSrtFormat:
    def test_format_structure(self):
        text = transcripts._format_srt(_sample_result())
        assert text.startswith("1\n00:00:00,000 --> 00:00:12,500\nFirst segment.")
        assert "\n\n2\n" in text

    def test_empty_segments(self):
        assert transcripts._format_srt(_empty_result()) == ""

    def test_write_matches_formatter(self, tmp_path):
        result = _sample_result()
        path = tmp_path / "transcript.srt"
        assert transcripts.write_transcript(result, str(path), fmt="srt")

        content = path.read_text(encoding="utf-8")
        assert content == transcripts._format_srt(result)
        assert "2\n00:00:12,500 --> 00:00:25,000\nSecond segment." in content
        assert "4\n01:01:01,500 --> 01:01:15,000\nOver one hour in." in content


# ---------------------------------------------------------------------------
# VTT format
# ---------------------------------------------------------------------------


class TestVttFormat:
    def test_format_starts_with_webvtt(self):
        text = transcripts._format_vtt(_sample_result())
        assert text.startswith("WEBVTT\n")
        assert "00:12.500 --> 00:25.000" in text

    def test_hour_timestamps(self):
        text = transcripts._format_vtt(_sample_result())
        assert "01:01:01.500 --> 01:01:15.000" in text

    def test_empty_segments(self):
        text = transcripts._format_vtt(_empty_result())
        assert text.startswith("WEBVTT")
        assert "-->" not in text

    def test_write_matches_formatter(self, tmp_path):
        result = _sample_result()
        path = tmp_path / "transcript.vtt"
        assert transcripts.write_transcript(result, str(path), fmt="vtt")

        content = path.read_text(encoding="utf-8")
        assert content == transcripts._format_vtt(result)
        assert "00:30.000 --> 00:45.000\nThird segment." in content
        assert "01:01:01.500 --> 01:01:15.000\nOver one hour in." in content


# ---------------------------------------------------------------------------
# get_transcript_extension
# ---------------------------------------------------------------------------


class TestGetTranscriptExtension:
    def test_defaults_to_config(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", "vtt")
        assert transcripts.get_transcript_extension() == ".vtt"

    def test_explicit_format(self):
        assert transcripts.get_transcript_extension("srt") == ".srt"
        assert transcripts.get_transcript_extension("md") == ".md"
        assert transcripts.get_transcript_extension("vtt") == ".vtt"

    def test_unknown_format_falls_back_to_md(self):
        assert transcripts.get_transcript_extension("txt") == ".md"


# ---------------------------------------------------------------------------
# write_transcript edge cases
# ---------------------------------------------------------------------------


class TestWriteTranscript:
    def test_write_uses_config_format(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_FORMAT", "srt")
        path = str(tmp_path / "out.srt")
        assert transcripts.write_transcript(_sample_result(), path)
        content = Path(path).read_text()
        assert content.startswith("1\n")

    def test_write_bad_path_returns_false(self):
        assert not transcripts.write_transcript(_sample_result(), "/no/such/dir/out.md")


# ---------------------------------------------------------------------------
# _build_transcribe_kwargs / transcribe_video Whisper options
# ---------------------------------------------------------------------------


class TestBuildTranscribeKwargs:
    def test_defaults_include_vad(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_VAD_THRESHOLD", 0.2)
        kwargs = transcripts._build_transcribe_kwargs(
            language="en", initial_prompt="test"
        )
        assert kwargs["vad_filter"] is True
        assert kwargs["language"] == "en"
        assert kwargs["initial_prompt"] == "test"
        assert kwargs["no_speech_threshold"] == config.TRANSCRIBE_NO_SPEECH_THRESHOLD
        assert (
            kwargs["compression_ratio_threshold"]
            == config.TRANSCRIBE_COMPRESSION_RATIO_THRESHOLD
        )

    def test_vad_can_be_disabled(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_VAD_THRESHOLD", 0.0)
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert kwargs["vad_filter"] is False

    def test_vad_parameters_included_when_vad_on(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_VAD_THRESHOLD", 0.3)
        monkeypatch.setattr(config, "TRANSCRIBE_VAD_SPEECH_PAD_MS", 400)
        monkeypatch.setattr(config, "TRANSCRIBE_VAD_MIN_SILENCE_MS", 2000)
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert kwargs["vad_parameters"] == {
            "threshold": 0.3,
            "speech_pad_ms": 400,
            "min_silence_duration_ms": 2000,
        }

    def test_vad_parameters_omitted_when_vad_off(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_VAD_THRESHOLD", 0.0)
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert "vad_parameters" not in kwargs

    def test_beam_size_from_config(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_BEAM_SIZE", 2)
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert kwargs["beam_size"] == 2

    def test_hallucination_threshold_enables_word_timestamps(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD", 2.0)
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert kwargs["hallucination_silence_threshold"] == 2.0
        assert kwargs["word_timestamps"] is True

    def test_hallucination_threshold_zero_omits_the_kwarg(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD", 0.0)
        monkeypatch.setattr(config, "TRANSCRIBE_WORD_TIMESTAMPS", False)
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert "hallucination_silence_threshold" not in kwargs
        assert "word_timestamps" not in kwargs

    def test_word_timestamps_default_on(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_WORD_TIMESTAMPS", True)
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert kwargs["word_timestamps"] is True

    def test_word_timestamps_can_be_disabled(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_WORD_TIMESTAMPS", False)
        monkeypatch.setattr(config, "TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD", 0.0)
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert "word_timestamps" not in kwargs

    def test_hallucination_forces_word_timestamps_even_when_knob_off(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_WORD_TIMESTAMPS", False)
        monkeypatch.setattr(config, "TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD", 2.0)
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert kwargs["word_timestamps"] is True

    def test_hotwords_omitted_by_default(self):
        kwargs = transcripts._build_transcribe_kwargs(language=None, initial_prompt="")
        assert "hotwords" not in kwargs

    def test_hotwords_passed_through(self):
        kwargs = transcripts._build_transcribe_kwargs(
            language=None, initial_prompt="", hotwords="Frobnicator, Widget Bay"
        )
        assert kwargs["hotwords"] == "Frobnicator, Widget Bay"

    def test_empty_hotwords_omitted(self):
        kwargs = transcripts._build_transcribe_kwargs(
            language=None, initial_prompt="", hotwords=""
        )
        assert "hotwords" not in kwargs


class TestTranscribeVideoWhisperKwargs:
    def test_transcribe_passes_kwargs_to_model(self, monkeypatch):
        import video as video_mod

        captured: dict = {}

        class FakeSeg:
            text = " hello"
            start = 0.0
            end = 1.0

        class FakeInfo:
            language = "en"

        class FakeModel:
            def transcribe(self, audio, **kwargs):
                captured.update(kwargs)
                return iter([FakeSeg()]), FakeInfo()

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(
            transcripts, "_load_model", lambda model_name=None: FakeModel()
        )
        monkeypatch.setattr(
            video_mod, "decode_audio_pcm", lambda _path, _idx=0, **_kw: _FAKE_AUDIO
        )
        monkeypatch.setattr(config, "TRANSCRIBE_VAD_THRESHOLD", 0.2)
        monkeypatch.setattr(config, "TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD", 0.0)
        monkeypatch.setattr(config, "TRANSCRIBE_WORD_TIMESTAMPS", False)

        result = transcripts.transcribe_video("/fake/video.mp4")
        assert result is not None
        assert captured["vad_filter"] is True
        assert "word_timestamps" not in captured

    def test_known_terms_become_hotwords(self, monkeypatch):
        import video as video_mod

        captured: dict = {}

        class FakeSeg:
            text = " hello"
            start = 0.0
            end = 1.0

        class FakeInfo:
            language = "en"

        class FakeModel:
            def transcribe(self, audio, **kwargs):
                captured.update(kwargs)
                return iter([FakeSeg()]), FakeInfo()

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(
            transcripts, "_load_model", lambda model_name=None: FakeModel()
        )
        monkeypatch.setattr(
            video_mod, "decode_audio_pcm", lambda _path, _idx=0, **_kw: _FAKE_AUDIO
        )

        result = transcripts.transcribe_video(
            "/fake/video.mp4", known_terms=["Frobnicator", "Widget Bay"]
        )
        assert result is not None
        assert captured["hotwords"] == "Frobnicator, Widget Bay"

    def test_segments_carry_rounded_words_and_tightened_bounds(self, monkeypatch):
        """Word timing rides on the segment; segment bounds tighten to the words."""
        from types import SimpleNamespace

        import video as video_mod

        class FakeSeg:
            text = " hello world"
            start = 0.0  # looser than the words: includes the VAD pad
            end = 2.0
            words = [
                SimpleNamespace(start=0.401, end=0.9, word=" hello"),
                SimpleNamespace(start=0.95, end=1.402, word=" world"),
            ]

        class FakeInfo:
            language = "en"

        class FakeModel:
            def transcribe(self, audio, **_kwargs):
                return iter([FakeSeg()]), FakeInfo()

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(config, "TRANSCRIBE_EDGE_SNAP", False)
        monkeypatch.setattr(
            transcripts, "_load_model", lambda model_name=None: FakeModel()
        )
        monkeypatch.setattr(
            video_mod, "decode_audio_pcm", lambda _path, _idx=0, **_kw: _FAKE_AUDIO
        )

        streamed: list = []
        result = transcripts.transcribe_video(
            "/fake/video.mp4", on_segment=lambda end, seg: streamed.append((end, seg))
        )
        assert result is not None
        seg = result["segments"][0]
        assert seg["start"] == 0.4  # words[0].start, rounded to 2 dp
        assert seg["end"] == 1.4  # words[-1].end, rounded to 2 dp
        assert seg["words"] == [
            {"start": 0.4, "end": 0.9, "text": "hello"},
            {"start": 0.95, "end": 1.4, "text": "world"},
        ]
        # The streamed partial is the same (finalized) dict as the result's.
        assert streamed == [(1.4, seg)]

    def test_segments_without_words_keep_whisper_bounds(self, monkeypatch):
        import video as video_mod

        class FakeSeg:
            text = " hello"
            start = 0.25
            end = 1.75

        class FakeInfo:
            language = "en"

        class FakeModel:
            def transcribe(self, audio, **_kwargs):
                return iter([FakeSeg()]), FakeInfo()

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(config, "TRANSCRIBE_EDGE_SNAP", False)
        monkeypatch.setattr(
            transcripts, "_load_model", lambda model_name=None: FakeModel()
        )
        monkeypatch.setattr(
            video_mod, "decode_audio_pcm", lambda _path, _idx=0, **_kw: _FAKE_AUDIO
        )

        result = transcripts.transcribe_video("/fake/video.mp4")
        assert result is not None
        seg = result["segments"][0]
        assert seg["start"] == 0.25
        assert seg["end"] == 1.75
        assert "words" not in seg

    def test_edge_snap_applied_before_streaming(self, monkeypatch):
        """The snapper sees each segment with the previous (snapped) end as floor,
        and mutations land before on_segment fires."""
        import video as video_mod

        class FakeSeg:
            def __init__(self, start, end, text):
                self.start = start
                self.end = end
                self.text = text

        class FakeInfo:
            language = "en"

        class FakeModel:
            def transcribe(self, audio, **_kwargs):
                return iter([FakeSeg(0.0, 2.0, "One."), FakeSeg(2.5, 4.0, "Two.")]), (
                    FakeInfo()
                )

        snapped_with: list = []

        def _fake_snapper(segment, prev_end):
            snapped_with.append((segment["text"], prev_end))
            segment["end"] = segment["end"] - 0.5  # pretend we trimmed silence

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(config, "TRANSCRIBE_EDGE_SNAP", True)
        monkeypatch.setattr(
            transcripts, "_build_energy_snapper", lambda _audio: _fake_snapper
        )
        monkeypatch.setattr(
            transcripts, "_load_model", lambda model_name=None: FakeModel()
        )
        monkeypatch.setattr(
            video_mod, "decode_audio_pcm", lambda _path, _idx=0, **_kw: _FAKE_AUDIO
        )

        streamed: list = []
        result = transcripts.transcribe_video(
            "/fake/video.mp4", on_segment=lambda end, seg: streamed.append(end)
        )
        assert result is not None
        # Second segment's floor is the first's *snapped* end (1.5, not 2.0).
        assert snapped_with == [("One.", 0.0), ("Two.", 1.5)]
        # on_segment received the snapped end times.
        assert streamed == [1.5, 3.5]

    def test_window_shifts_segments_onto_file_timeline(self, monkeypatch):
        """With start_seconds set, the decode is windowed and every stored /
        streamed segment (words included) is shifted back by the window start."""
        from types import SimpleNamespace

        import video as video_mod

        class FakeSeg:
            text = " hello"
            start = 1.0  # window-relative: the decoded array starts at -ss
            end = 2.0
            words = [SimpleNamespace(start=1.1, end=1.9, word=" hello")]

        class FakeInfo:
            language = "en"

        class FakeModel:
            def transcribe(self, audio, **_kwargs):
                return iter([FakeSeg()]), FakeInfo()

        decode_kwargs = {}

        def fake_decode(_path, _idx=0, **kw):
            decode_kwargs.update(kw)
            return _FAKE_AUDIO

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(config, "TRANSCRIBE_EDGE_SNAP", False)
        monkeypatch.setattr(
            transcripts, "_load_model", lambda model_name=None: FakeModel()
        )
        monkeypatch.setattr(video_mod, "decode_audio_pcm", fake_decode)

        streamed: list = []
        result = transcripts.transcribe_video(
            "/fake/video.mp4",
            start_seconds=10.0,
            end_seconds=30.0,
            on_segment=lambda end, seg: streamed.append((end, seg)),
        )
        assert result is not None
        assert decode_kwargs == {"start_seconds": 10.0, "duration_seconds": 20.0}
        seg = result["segments"][0]
        # Bounds tighten to the words (window-relative 1.1–1.9), then shift.
        assert seg["start"] == 11.1
        assert seg["end"] == 11.9
        assert seg["words"] == [{"start": 11.1, "end": 11.9, "text": "hello"}]
        # The streamed partial is the shifted dict, with the shifted end time.
        assert streamed == [(11.9, seg)]

    def test_window_snap_runs_before_shift(self, monkeypatch):
        """The snapper (built on the windowed array) sees window-relative times
        and the window-relative _prev_end floor; the shift happens after."""
        import video as video_mod

        class FakeSeg:
            def __init__(self, start, end, text):
                self.start = start
                self.end = end
                self.text = text

        class FakeInfo:
            language = "en"

        class FakeModel:
            def transcribe(self, audio, **_kwargs):
                return iter([FakeSeg(0.0, 2.0, "One."), FakeSeg(2.5, 4.0, "Two.")]), (
                    FakeInfo()
                )

        snapped_with: list = []

        def _fake_snapper(segment, prev_end):
            snapped_with.append((segment["start"], prev_end))
            segment["end"] = segment["end"] - 0.5

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(config, "TRANSCRIBE_EDGE_SNAP", True)
        monkeypatch.setattr(
            transcripts, "_build_energy_snapper", lambda _audio: _fake_snapper
        )
        monkeypatch.setattr(
            transcripts, "_load_model", lambda model_name=None: FakeModel()
        )
        monkeypatch.setattr(
            video_mod, "decode_audio_pcm", lambda _path, _idx=0, **_kw: _FAKE_AUDIO
        )

        streamed: list = []
        result = transcripts.transcribe_video(
            "/fake/video.mp4",
            start_seconds=100.0,
            on_segment=lambda end, seg: streamed.append(end),
        )
        assert result is not None
        # Window-relative starts and floors — not 100.x / 101.5.
        assert snapped_with == [(0.0, 0.0), (2.5, 1.5)]
        # Streamed (and stored) ends are on the file's timeline.
        assert streamed == [101.5, 103.5]
        assert [s["end"] for s in result["segments"]] == [101.5, 103.5]

    def test_no_audio_stream_returns_none_without_loading_model(
        self, monkeypatch, capsys
    ):
        monkeypatch.setattr(config, "DEBUGGING", False)

        def _fake_probe(_path):
            return {
                "width": 1920,
                "height": 1080,
                "video_codec": "h264",
                "audio_tracks": [],
                "fps": 60.0,
                "duration": 10.0,
                "nb_frames": 600,
            }

        import video as video_mod

        monkeypatch.setattr(video_mod, "probe_video_properties", _fake_probe)

        def _fail_load(model_name=None):
            raise AssertionError("_load_model must not be called when audio is absent")

        monkeypatch.setattr(transcripts, "_load_model", _fail_load)

        result = transcripts.transcribe_video("/fake/no_audio.mp4")
        assert result is None
        assert "No audio stream" in capsys.readouterr().out


# ---------------------------------------------------------------------------
# transcribe_video audio-track selection
# ---------------------------------------------------------------------------


def _multitrack_probe(*labels):
    """probe_video_properties stub for a file with the given named audio tracks."""

    def _probe(_path):
        return {
            "width": 1920,
            "height": 1080,
            "video_codec": "h264",
            "fps": 60.0,
            "duration": 10.0,
            "nb_frames": 600,
            "audio_tracks": [
                {"index": i, "title": label, "handler": "", "label": label}
                for i, label in enumerate(labels)
            ],
            "audio_track_count": len(labels),
        }

    return _probe


def _w(start, text):
    return {"start": start, "end": start + 0.3, "text": text}


def _line(start, end, text, words=True):
    seg = {"start": start, "end": end, "text": text}
    if words:
        t = start
        seg["words"] = []
        for word in text.split():
            seg["words"].append(_w(t, word))
            t += (end - start) / max(1, len(text.split()))
    return seg


class TestLineMender:
    @staticmethod
    def _mend(lines):
        out: list = []
        feed, flush = transcripts._line_mender(out.append)
        for line in lines:
            feed(copy.deepcopy(line))
        flush()
        return out

    def test_a_line_ending_mid_sentence_merges_with_the_next(self):
        out = self._mend(
            [
                _line(0, 2, "Wanted in a card game"),
                _line(2.1, 4, "while you ran around."),
            ]
        )
        assert [o["text"] for o in out] == [
            "Wanted in a card game while you ran around."
        ]
        assert out[0]["start"] == 0 and out[0]["end"] == 4
        assert len(out[0]["words"]) == 9

    def test_whole_sentences_and_long_pauses_stay_apart(self):
        out = self._mend(
            [
                _line(0, 2, "It's close."),
                _line(2.1, 3, "Wait, take"),
                _line(6.0, 7, "this crossbow."),
            ]
        )
        assert [o["text"] for o in out] == [
            "It's close.",
            "Wait, take",
            "this crossbow.",
        ]

    def test_a_long_merged_line_splits_at_sentence_ends(self):
        first = " ".join(["word"] * 11) + " end."
        second = " ".join(["more"] * 11) + " done."
        tail = " ".join(["tail"] * 9) + " stop."
        out = self._mend(
            [_line(0, 10, first + " " + second[:-1]), _line(10.2, 14, "x " + tail)]
        )
        texts = [o["text"] for o in out]
        assert texts[0] == first
        assert all(transcripts._SENTENCE_END.search(t) for t in texts)
        assert sum(len(t.split()) for t in texts) == 35
        assert out[-1]["end"] == 14

    def test_a_long_line_whisper_ended_itself_stays_whole(self):
        paragraph = " ".join(["word"] * 20) + ". " + " ".join(["more"] * 20) + "."
        out = self._mend([_line(0, 10, paragraph)])
        assert [o["text"] for o in out] == [paragraph]

    def test_without_word_timing_lines_merge_but_cap(self):
        long = " ".join(["word"] * transcripts._MEND_RUN_ON)
        out = self._mend(
            [_line(0, 5, long, words=False), _line(5.1, 6, "more words.", words=False)]
        )
        assert len(out) == 2

    def test_split_pieces_keep_the_decoded_text(self):
        """Hyphens and punctuation survive; pieces are slices, not re-joined words."""
        first = "This is real-time feedback, " + " ".join(["word"] * 8) + " end."
        second = " ".join(["more"] * 20) + " done."
        words = [
            _w(i * 0.3, t)
            for i, t in enumerate(
                [
                    "This",
                    "is",
                    "real",
                    "-time",
                    "feedback,",
                    *["word"] * 8,
                    "end.",
                    *["more"] * 20,
                    "done.",
                ]
            )
        ]
        a = {
            "start": 0,
            "end": 5,
            "text": "This is real-time feedback, " + " ".join(["word"] * 8),
            "words": words[:13],
        }
        b = {"start": 5.1, "end": 9, "text": "end. " + second, "words": words[13:]}
        out = self._mend([a, b])
        assert [o["text"] for o in out] == [first, second]

    def test_unspaced_scripts_join_without_spaces(self):
        chars = list("今日は天気がいいですね")
        words = [_w(i * 0.2, c) for i, c in enumerate([*chars, "。"])]
        a = {"start": 0, "end": 1, "text": "今日は天気が", "words": words[:6]}
        b = {"start": 1.1, "end": 2.4, "text": "いいですね。", "words": words[6:]}
        out = self._mend([a, b])
        assert [o["text"] for o in out] == ["今日は天気がいいですね。"]

    @pytest.mark.parametrize("ending", ["。", "？", "！", "؟", "।", "。」", '?"'])
    def test_sentence_ends_in_other_scripts(self, ending):
        assert transcripts._SENTENCE_END.search("text" + ending)

    def test_streaming_holds_one_line(self):
        out: list = []
        feed, flush = transcripts._line_mender(out.append)
        feed(_line(0, 1, "One."))
        assert out == []
        feed(_line(1.2, 2, "Two."))
        assert [o["text"] for o in out] == ["One."]
        flush()
        assert [o["text"] for o in out] == ["One.", "Two."]


class TestTranscribeVideoAudioTrack:
    """The selected stream is decoded to PCM by video.decode_audio_pcm
    (``-map 0:a:N``). These pin which stream actually reaches the model."""

    def _install_model(self, monkeypatch):
        captured: dict = {}

        class FakeSeg:
            text = " hello"
            start = 0.0
            end = 1.0

        class FakeInfo:
            language = "en"

        class FakeModel:
            def transcribe(self, audio, **_kwargs):
                captured["audio"] = audio
                return iter([FakeSeg()]), FakeInfo()

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(
            transcripts, "_load_model", lambda model_name=None: FakeModel()
        )
        return captured

    @staticmethod
    def _install_decode(monkeypatch):
        import video as video_mod

        calls: list = []
        monkeypatch.setattr(
            video_mod,
            "decode_audio_pcm",
            lambda path, idx=0, **_kw: calls.append((path, idx)) or _FAKE_AUDIO,
        )
        return calls

    def test_track_zero_decodes_stream_zero(self, monkeypatch):
        import video as video_mod

        captured = self._install_model(monkeypatch)
        calls = self._install_decode(monkeypatch)
        monkeypatch.setattr(
            video_mod, "probe_video_properties", _multitrack_probe("Mic", "System")
        )

        result = transcripts.transcribe_video("/fake/video.mp4", audio_index=0)
        assert result is not None
        assert calls == [("/fake/video.mp4", 0)]
        assert captured["audio"] is _FAKE_AUDIO
        # The PCM array is transient; source_file stays the video.
        assert result["source_file"] == "/fake/video.mp4"

    def test_nonzero_track_decodes_that_stream(self, monkeypatch):
        import video as video_mod

        captured = self._install_model(monkeypatch)
        calls = self._install_decode(monkeypatch)
        monkeypatch.setattr(
            video_mod, "probe_video_properties", _multitrack_probe("System", "Mic")
        )

        result = transcripts.transcribe_video("/fake/video.mp4", audio_index=1)
        assert result is not None
        assert calls == [("/fake/video.mp4", 1)]
        assert captured["audio"] is _FAKE_AUDIO
        assert result["source_file"] == "/fake/video.mp4"

    def test_auto_detects_the_speech_track(self, monkeypatch):
        import video as video_mod

        captured = self._install_model(monkeypatch)
        calls = self._install_decode(monkeypatch)
        monkeypatch.setattr(
            video_mod,
            "probe_video_properties",
            _multitrack_probe("System Audio", "Participant Mic"),
        )

        result = transcripts.transcribe_video("/fake/video.mp4")
        assert result is not None
        assert calls == [("/fake/video.mp4", 1)]
        assert captured["audio"] is _FAKE_AUDIO

    def test_failed_decode_fails_loudly(self, monkeypatch, capsys):
        """Never fall back to another track — that transcribes the wrong audio."""
        import video as video_mod

        self._install_model(monkeypatch)
        monkeypatch.setattr(
            video_mod, "probe_video_properties", _multitrack_probe("System", "Mic")
        )
        monkeypatch.setattr(
            video_mod, "decode_audio_pcm", lambda _path, _idx=0, **_kw: None
        )

        assert transcripts.transcribe_video("/fake/video.mp4", audio_index=1) is None
        assert "Could not decode audio track 2" in capsys.readouterr().out

    def test_out_of_range_track_returns_none_without_loading_model(
        self, monkeypatch, capsys
    ):
        import video as video_mod

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(
            video_mod, "probe_video_properties", _multitrack_probe("Mic", "System")
        )

        def _fail_load(model_name=None):
            raise AssertionError("_load_model must not be called for a bad index")

        monkeypatch.setattr(transcripts, "_load_model", _fail_load)

        assert transcripts.transcribe_video("/fake/video.mp4", audio_index=5) is None
        assert "has 2 audio track(s)" in capsys.readouterr().out


# ---------------------------------------------------------------------------
# transcribe_video in debug mode
# ---------------------------------------------------------------------------


class TestDecodeAudioPcmWindow:
    """decode_audio_pcm's in/out window rides on the ffmpeg argv: input-side
    -ss (so PTS zero = window start) plus -t after the -map."""

    def _decode(self, monkeypatch, **kwargs):
        import video as video_mod

        captured = {}

        class FakeResult:
            returncode = 0
            stderr = b""

        def fake_run(cmd, **_kw):
            captured["cmd"] = cmd
            # ffmpeg writes the PCM to the temp file named last.
            np.zeros(16, dtype=np.float32).tofile(cmd[-1])
            return FakeResult()

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(video_mod.subprocess, "run", fake_run)
        result = video_mod.decode_audio_pcm("/fake/video.mp4", 0, **kwargs)
        assert result is not None
        return captured["cmd"]

    def test_windowed_argv_has_ss_before_input_and_t(self, monkeypatch):
        cmd = self._decode(monkeypatch, start_seconds=10.0, duration_seconds=20.0)
        assert cmd.index("-ss") < cmd.index("-i")
        assert cmd[cmd.index("-ss") + 1] == "10.000"
        assert cmd.index("-t") > cmd.index("-map")
        assert cmd[cmd.index("-t") + 1] == "20.000"

    def test_unwindowed_argv_is_unchanged(self, monkeypatch):
        cmd = self._decode(monkeypatch)
        assert "-ss" not in cmd
        assert "-t" not in cmd


class TestTranscribeVideoDebug:
    def test_debug_returns_stub(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", True)
        result = transcripts.transcribe_video("/fake/video.mp4")
        assert result is not None
        assert result["segments"] == []
        assert result["language"] == "en"
        assert result["source_file"] == "/fake/video.mp4"
        assert result["model"] == config.TRANSCRIBE_MODEL

    def test_debug_respects_language_arg(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", True)
        result = transcripts.transcribe_video("/fake/video.mp4", language="de")
        assert result is not None
        assert result["language"] == "de"


# ---------------------------------------------------------------------------
# apply_corrections
# ---------------------------------------------------------------------------


class TestApplyCorrections:
    def test_no_corrections_returns_copy(self):
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="hello")]
        result = transcripts.apply_corrections(segs, [])
        assert result == segs
        assert result is not segs

    def test_single_correction(self):
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="teh quick fox")]
        corrections = [{"from": "teh", "to": "the"}]
        result = transcripts.apply_corrections(segs, corrections)
        assert result[0]["text"] == "the quick fox"

    def test_multiple_corrections(self):
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="teh quck fox")]
        corrections = [
            {"from": "teh", "to": "the"},
            {"from": "quck", "to": "quick"},
        ]
        result = transcripts.apply_corrections(segs, corrections)
        assert result[0]["text"] == "the quick fox"

    def test_no_mutation_of_input(self):
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="teh fox")]
        original_text = segs[0]["text"]
        transcripts.apply_corrections(segs, [{"from": "teh", "to": "the"}])
        assert segs[0]["text"] == original_text

    def test_preserves_words(self):
        words: list[transcripts.TranscriptWord] = [
            {"start": 0.0, "end": 0.5, "text": "teh"},
            {"start": 0.5, "end": 1.0, "text": "fox"},
        ]
        segs = [
            transcripts.TranscriptSegment(start=0, end=1, text="teh fox", words=words)
        ]
        result = transcripts.apply_corrections(segs, [{"from": "teh", "to": "the"}])
        assert result[0]["text"] == "the fox"
        assert result[0]["words"] == words

    def test_case_insensitive(self):
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="Teh quick TEH fox")]
        corrections = [{"from": "teh", "to": "the"}]
        result = transcripts.apply_corrections(segs, corrections)
        assert result[0]["text"] == "the quick the fox"

    def test_correction_not_found(self):
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="hello world")]
        corrections = [{"from": "xyz", "to": "abc"}]
        result = transcripts.apply_corrections(segs, corrections)
        assert result[0]["text"] == "hello world"

    def test_skips_empty_from_or_to(self):
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="hello")]
        corrections = [{"from": "", "to": "x"}, {"from": "y", "to": ""}]
        result = transcripts.apply_corrections(segs, corrections)
        assert result[0]["text"] == "hello"


# ---------------------------------------------------------------------------
# get_known_terms
# ---------------------------------------------------------------------------


class TestGetKnownTerms:
    def test_missing_key(self):
        assert transcripts.get_known_terms({}) == []

    def test_strips_and_drops_empties(self):
        m = {"known_terms": ["  Frobnicator  ", "", "   "]}
        assert transcripts.get_known_terms(m) == ["Frobnicator"]

    def test_dedupes_case_insensitively_keeping_first_spelling(self):
        m = {"known_terms": ["Frobnicator", "frobnicator", "Widget Bay"]}
        assert transcripts.get_known_terms(m) == ["Frobnicator", "Widget Bay"]

    def test_preserves_order(self):
        m = {"known_terms": ["b", "a", "c"]}
        assert transcripts.get_known_terms(m) == ["b", "a", "c"]


# ---------------------------------------------------------------------------
# Dictionary CSV interchange
# ---------------------------------------------------------------------------


class TestDictionaryCsv:
    def test_round_trip(self):
        corrections = [{"from": "teh", "to": "the"}]
        terms = ["Frobnicator", 'a 27" display']
        text = transcripts.dictionary_to_csv(corrections, terms)
        assert transcripts.parse_dictionary_csv(text) == (corrections, terms)

    def test_empty_dictionary_still_has_a_header(self):
        text = transcripts.dictionary_to_csv([], [])
        assert text.startswith("type,from,to")
        assert transcripts.parse_dictionary_csv(text) == ([], [])

    def test_export_skips_half_filled_corrections(self):
        text = transcripts.dictionary_to_csv([{"from": "teh", "to": ""}], [])
        assert "teh" not in text

    def test_parse_skips_unknown_types_and_blank_rows(self):
        text = "type,from,to\nnonsense,a,b\ncorrection,,x\nterm,,\ncorrection,teh,the\n"
        assert transcripts.parse_dictionary_csv(text) == (
            [{"from": "teh", "to": "the"}],
            [],
        )

    def test_term_may_sit_in_either_column(self):
        text = "type,from,to\nterm,Frobnicator,\n"
        assert transcripts.parse_dictionary_csv(text) == ([], ["Frobnicator"])

    def test_parse_trims_whitespace(self):
        text = "type,from,to\ncorrection,  teh , the  \nterm,,  Widget \n"
        corrections, terms = transcripts.parse_dictionary_csv(text)
        assert corrections == [{"from": "teh", "to": "the"}]
        assert terms == ["Widget"]

    def test_garbage_input_yields_nothing(self):
        assert transcripts.parse_dictionary_csv("not a csv at all") == ([], [])

    def test_utf8_bom_does_not_drop_the_header(self):
        text = "\ufefftype,from,to\ncorrection,teh,the\nterm,,Widget\n"
        assert transcripts.parse_dictionary_csv(text) == (
            [{"from": "teh", "to": "the"}],
            ["Widget"],
        )

    def test_formula_cells_round_trip_as_text(self):
        corrections = [{"from": "=SUM(1)", "to": "+cmd"}]
        terms = ["@ref"]
        text = transcripts.dictionary_to_csv(corrections, terms)
        assert "'=SUM(1)" in text
        assert "'+cmd" in text
        assert "'@ref" in text
        assert transcripts.parse_dictionary_csv(text) == (corrections, terms)


# ---------------------------------------------------------------------------
# get_corrections_keywords
# ---------------------------------------------------------------------------


class TestGetCorrectionsKeywords:
    def test_empty(self):
        assert transcripts.get_corrections_keywords([]) == []

    def test_extracts_unique_to_values(self):
        corrections = [
            {"from": "a", "to": "alpha"},
            {"from": "b", "to": "beta"},
            {"from": "c", "to": "alpha"},  # duplicate
        ]
        result = transcripts.get_corrections_keywords(corrections)
        assert result == ["alpha", "beta"]

    def test_strips_whitespace(self):
        corrections = [{"from": "a", "to": "  alpha  "}]
        result = transcripts.get_corrections_keywords(corrections)
        assert result == ["alpha"]

    def test_skips_empty_to(self):
        corrections = [{"from": "a", "to": ""}, {"from": "b", "to": "  "}]
        assert transcripts.get_corrections_keywords(corrections) == []


# ---------------------------------------------------------------------------
# Transcripts manifest I/O
# ---------------------------------------------------------------------------


class TestTranscriptsManifest:
    def test_empty_manifest_default(self):
        m = transcripts._empty_transcripts_manifest()
        assert m == {
            "source_transcripts": {},
            "corrections": [],
            "marks": [],
            "known_terms": [],
            "redact_terms": [],
        }

    def test_load_missing_file(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        m = transcripts.load_transcripts_manifest()
        assert m == {
            "source_transcripts": {},
            "corrections": [],
            "marks": [],
            "known_terms": [],
            "redact_terms": [],
        }

    def test_save_and_load_roundtrip(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        source = {
            "P01": {
                "segments": [{"start": 0.0, "end": 1.0, "text": "hello"}],
                "language": "en",
                "model": "base",
                "source_file": "video.mp4",
                "transcribed_at": "2025-01-01T00:00:00+00:00",
            }
        }
        corrections = [
            {
                "id": "c1",
                "from": "helo",
                "to": "hello",
                "created": "2025-01-01T00:00:00+00:00",
            }
        ]
        path = transcripts.save_transcripts_manifest(source, corrections)
        assert path is not None

        loaded = transcripts.load_transcripts_manifest()
        assert loaded["corrections"] == corrections
        assert "P01" in loaded["source_transcripts"]
        assert len(loaded["source_transcripts"]["P01"]["segments"]) == 1

    def test_segment_ids_assigned_on_save(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        source = {
            "P01": {
                "segments": [
                    {"start": 0.0, "end": 1.0, "text": "first"},
                    {"start": 1.0, "end": 2.0, "text": "second"},
                ],
                "language": "en",
                "model": "base",
                "source_file": "v.mp4",
                "transcribed_at": "2025-01-01T00:00:00+00:00",
            }
        }
        transcripts.save_transcripts_manifest(source, [])
        loaded = transcripts.load_transcripts_manifest()
        segs = loaded["source_transcripts"]["P01"]["segments"]
        assert segs[0]["id"] == "P01:0"
        assert segs[1]["id"] == "P01:1"

    def test_corrections_preserved(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        corrections = [
            {
                "id": "c1",
                "from": "teh",
                "to": "the",
                "created": "2025-01-01T00:00:00+00:00",
            },
            {
                "id": "c2",
                "from": "recieve",
                "to": "receive",
                "created": "2025-01-01T00:00:00+00:00",
            },
        ]
        transcripts.save_transcripts_manifest({}, corrections)
        loaded = transcripts.load_transcripts_manifest()
        assert loaded["corrections"] == corrections

    def test_empty_save_writes_no_file(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        path = transcripts.save_transcripts_manifest({}, [])
        assert path is None
        assert not (tmp_path / config.MANIFEST_FILENAME).exists()

    def test_known_terms_round_trip(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        transcripts.save_transcripts_manifest({}, [], known_terms=["Frobnicator"])
        loaded = transcripts.load_transcripts_manifest()
        assert loaded["known_terms"] == ["Frobnicator"]

    def test_redact_terms_round_trip_and_survive_other_saves(
        self, tmp_path, monkeypatch
    ):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        transcripts.save_transcripts_manifest({}, [], redact_terms=["Anna"])
        assert transcripts.load_transcripts_manifest()["redact_terms"] == ["Anna"]
        # A CLI save that does not know the list keeps it.
        transcripts.save_transcripts_manifest({}, [], marks=[])
        assert transcripts.load_transcripts_manifest()["redact_terms"] == ["Anna"]

    def test_terms_only_manifest_persists(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        path = transcripts.save_transcripts_manifest({}, [], known_terms=["Widget"])
        assert path is not None

    def test_known_terms_preserved_when_none(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        transcripts.save_transcripts_manifest({}, [], known_terms=["Widget"])
        transcripts.save_transcripts_manifest(
            {}, [{"id": "c1", "from": "a", "to": "b"}]
        )
        loaded = transcripts.load_transcripts_manifest()
        assert loaded["known_terms"] == ["Widget"]

    def test_emptying_existing_manifest_removes_file(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        manifest = tmp_path / config.MANIFEST_FILENAME
        transcripts.save_transcripts_manifest(
            {}, [{"id": "c1", "from": "a", "to": "b", "created": "2025-01-01T00:00:00"}]
        )
        assert manifest.is_file()
        # Pass marks=[] explicitly to defeat the marks-from-disk preservation.
        transcripts.save_transcripts_manifest({}, [], marks=[])
        assert not manifest.exists()

    def test_load_corrupt_file(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        (tmp_path / config.MANIFEST_FILENAME).write_text("not json")
        m = transcripts.load_transcripts_manifest()
        assert m == {
            "source_transcripts": {},
            "corrections": [],
            "marks": [],
            "known_terms": [],
            "redact_terms": [],
        }

    def test_load_returns_independent_copies(self, tmp_path, monkeypatch):
        """Mutating a returned entry in place must not corrupt the cache."""
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        manifest_io._reset_manifest_cache()
        source = {
            "P01": {
                "segments": [{"start": 0.0, "end": 1.0, "text": "hi"}],
                "language": "en",
                "model": "base",
                "source_file": "v.mp4",
                "transcribed_at": "2025-01-01T00:00:00+00:00",
            }
        }
        transcripts.save_transcripts_manifest(source, [])

        first = transcripts.load_transcripts_manifest()
        # Deep-mutate a nested entry exactly like --analyze does.
        first["source_transcripts"]["P01"]["summary"] = "leaked"

        second = transcripts.load_transcripts_manifest()
        assert "summary" not in second["source_transcripts"]["P01"]

    def test_repeated_load_reuses_cache(self, tmp_path, monkeypatch):
        """A second load with an unchanged file must not re-read/parse from disk."""
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        manifest_io._reset_manifest_cache()
        transcripts.save_transcripts_manifest(
            {}, [{"id": "c1", "from": "a", "to": "b", "created": "2025-01-01T00:00:00"}]
        )
        manifest_io._reset_manifest_cache()

        calls = {"n": 0}
        real_read = manifest_io._read_sections

        def _counting_read(*args, **kwargs):
            calls["n"] += 1
            return real_read(*args, **kwargs)

        monkeypatch.setattr(manifest_io, "_read_sections", _counting_read)

        transcripts.load_transcripts_manifest()  # miss -> one disk read
        transcripts.load_transcripts_manifest()  # hit  -> no disk read
        assert calls["n"] == 1

    def test_save_busts_cache(self, tmp_path, monkeypatch):
        """After a save the next load must reflect the new data, not the cache."""
        monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
        manifest_io._reset_manifest_cache()
        transcripts.save_transcripts_manifest(
            {}, [{"id": "c1", "from": "a", "to": "b", "created": "2025-01-01T00:00:00"}]
        )
        assert len(transcripts.load_transcripts_manifest()["corrections"]) == 1

        transcripts.save_transcripts_manifest(
            {},
            [
                {"id": "c1", "from": "a", "to": "b", "created": "2025-01-01T00:00:00"},
                {"id": "c2", "from": "c", "to": "d", "created": "2025-01-01T00:00:00"},
            ],
        )
        assert len(transcripts.load_transcripts_manifest()["corrections"]) == 2


# ---------------------------------------------------------------------------
# ManifestSegment type
# ---------------------------------------------------------------------------


class TestManifestSegment:
    def test_fields(self):
        seg = transcripts.ManifestSegment(id="P01:0", start=0.0, end=1.0, text="hi")
        assert seg["id"] == "P01:0"
        assert seg["start"] == 0.0
        assert seg["end"] == 1.0
        assert seg["text"] == "hi"


# ---------------------------------------------------------------------------
# Shared participant video discovery
# ---------------------------------------------------------------------------


class TestDiscoverParticipantVideos:
    def test_discovers_participant_videos(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
        (tmp_path / "study_P01.mp4").touch()
        (tmp_path / "study_P02.mp4").touch()
        (tmp_path / "study_G01.mp4").touch()
        (tmp_path / "other.mp4").touch()  # no underscore-separated participant ID
        result = utils.discover_participant_videos()
        ids = [p["id"] for p in result]
        assert "P01" in ids
        assert "P02" in ids
        assert "G01" in ids
        assert len(result) == 3
        for p in result:
            assert p["has_video"] is True

    def test_empty_dir(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
        result = utils.discover_participant_videos()
        assert result == []

    def test_nonexistent_dir(self, monkeypatch):
        monkeypatch.setattr(config, "INPUT_DIR", "/nonexistent/path")
        result = utils.discover_participant_videos()
        assert result == []

    def test_ignores_non_participant_prefix(self, tmp_path, monkeypatch):
        monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
        (tmp_path / "study_X01.mp4").touch()
        (tmp_path / "study_notes.mp4").touch()
        result = utils.discover_participant_videos()
        assert result == []

    def test_caches_scan_for_unchanged_dir(self, tmp_path, monkeypatch):
        """A second call on an unchanged dir is served from the mtime cache."""
        monkeypatch.setattr(config, "INPUT_DIR", str(tmp_path))
        (tmp_path / "study_P01.mp4").touch()

        calls = {"n": 0}
        real_glob = Path.glob

        def counting_glob(self, pattern):
            calls["n"] += 1
            return real_glob(self, pattern)

        monkeypatch.setattr(Path, "glob", counting_glob)

        first = utils.discover_participant_videos()
        second = utils.discover_participant_videos()
        assert [p["id"] for p in first] == ["P01"]
        assert first == second
        assert calls["n"] == 1  # second call did not re-glob


# ---------------------------------------------------------------------------
# TranscriptWorker and task creation
# ---------------------------------------------------------------------------


class TestCreateTranscriptTask:
    def test_task_shape(self):
        task = transcripts.create_transcript_task("P01", ["/path/to/video.mp4"])
        assert task["id"].startswith("tr_")
        assert len(task["id"]) == 11  # "tr_" + 8 hex chars
        assert task["participant"] == "P01"
        assert task["video_paths"] == ["/path/to/video.mp4"]
        assert task["status"] == "queued"
        assert task["phase"] == "queued"
        assert task["progress"] == 0.0
        assert task["result"] is None
        assert task["error"] is None
        assert task["created_at"] is not None
        assert task["completed_at"] is None

    def test_unique_ids(self):
        t1 = transcripts.create_transcript_task("P01", ["/path/v.mp4"])
        t2 = transcripts.create_transcript_task("P01", ["/path/v.mp4"])
        assert t1["id"] != t2["id"]


class TestTranscriptWorker:
    def test_get_task(self):
        worker = transcripts.TranscriptWorker()
        task_id = worker.enqueue(transcripts.create_transcript_task("P01", ["/v.mp4"]))
        task = worker.get_task(task_id)
        assert task is not None
        assert task["id"] == task_id
        assert worker.get_task("nonexistent") is None

    def test_enqueue_records_an_operation(self, monkeypatch):
        """The queued task is an operation record keyed by its own id."""
        import profiling

        monkeypatch.setattr(config, "PROFILING", True)
        profiling.ops_reset()
        worker = transcripts.TranscriptWorker()
        task_id = worker.enqueue(transcripts.create_transcript_task("P01", ["/v.mp4"]))
        active = profiling.operations()["active"]
        assert [(a["id"], a["kind"], a["meta"]) for a in active] == [
            (task_id, "transcribe", {"participant": "P01"})
        ]
        profiling.ops_reset()

    def test_cancel_all_cancels_queued_and_flags_running(self):
        """cancel_all marks queued tasks cancelled and flags running ones."""
        worker = transcripts.TranscriptWorker()
        queued_id = worker.enqueue(
            transcripts.create_transcript_task("P01", ["/v.mp4"])
        )
        running_id = worker.enqueue(
            transcripts.create_transcript_task("P02", ["/v.mp4"])
        )
        with worker._lock:
            worker._tasks[running_id]["status"] = transcripts.TASK_STATUS_RUNNING
        worker.cancel_all()
        queued = worker.get_task(queued_id)
        running = worker.get_task(running_id)
        assert queued is not None and running is not None
        assert queued["status"] == transcripts.TASK_STATUS_CANCELLED
        assert running["_cancelled"] is True

    def test_get_all_tasks_slim_omits_partial_segments(self):
        """include_partials=False drops the growing segment tail, reports count."""
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        worker.enqueue(task)
        with worker._lock:
            worker._tasks[task["id"]]["partial_segments"] = [
                {"start": 0.0, "end": 1.0, "text": "a"},
                {"start": 1.0, "end": 2.0, "text": "b"},
            ]
        slim = worker.get_all_tasks(include_partials=False)[0]
        assert "partial_segments" not in slim
        assert slim["partial_count"] == 2
        # Default path still carries the full array.
        full = worker.get_all_tasks()[0]
        assert len(full["partial_segments"]) == 2

    def test_get_partial_segments_tail(self):
        """Since-cursor returns exactly the appended tail plus the running total."""
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        worker.enqueue(task)
        segs = [{"start": float(i), "end": i + 1.0, "text": str(i)} for i in range(3)]
        with worker._lock:
            worker._tasks[task["id"]]["partial_segments"] = segs
        tail, total = worker.get_partial_segments(task["id"], since=1)
        assert total == 3
        assert [s["text"] for s in tail] == ["1", "2"]
        # A cursor at/after the end yields no new segments.
        assert worker.get_partial_segments(task["id"], since=3) == ([], 3)
        # Unknown task → empty tail (the endpoint just reports no new segments).
        assert worker.get_partial_segments("nope", 0) == ([], 0)

    def test_cancel_queued_task(self):
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        worker.enqueue(task)
        assert worker.cancel(task["id"]) is True
        t = worker.get_task(task["id"])
        assert t is not None
        assert t["status"] == "cancelled"

    def test_cancel_running_task(self):
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        worker.enqueue(task)
        # Simulate the worker picking up the task
        with worker._lock:
            worker._tasks[task["id"]]["status"] = "running"
        assert worker.cancel(task["id"]) is True
        t = worker.get_task(task["id"])
        assert t is not None
        assert t["_cancelled"] is True

    def test_queue_runs_in_enqueue_order(self):
        """Equal-priority tasks dequeue in enqueue order, not by random id."""
        worker = transcripts.TranscriptWorker()
        ids = ["t_zz", "t_aa", "t_mm"]
        for i, task_id in enumerate(ids):
            task = transcripts.create_transcript_task(f"P0{i}", ["/v.mp4"])
            task["id"] = task_id
            task["created_at"] = f"2026-01-01T00:00:0{i}"
            worker.enqueue(task)
        drained = [worker._queue.get_nowait()[-1] for _ in ids]
        assert drained == ids

    def test_cancel_nonexistent(self):
        worker = transcripts.TranscriptWorker()
        assert worker.cancel("nonexistent") is False

    def test_execute_task_empty_video_paths_fails_cleanly(self, monkeypatch):
        """A task with no video files fails cleanly instead of raising IndexError."""
        from unittest.mock import Mock

        import video as video_mod

        probe = Mock()
        monkeypatch.setattr(video_mod, "probe_video_properties", probe)

        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", [])
        task["status"] = "running"

        worker._execute_task(task)

        assert task["status"] == transcripts.TASK_STATUS_FAILED
        assert task["partial_segments"] == []
        assert task["error"]
        probe.assert_not_called()

    def test_execute_task_cancelled_before_model_load(self, monkeypatch):
        """A task cancelled before model load aborts without loading a model."""
        from unittest.mock import Mock

        import video as video_mod

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(video_mod, "probe_video_properties", lambda *_a, **_k: None)
        monkeypatch.setattr(
            transcripts, "load_transcripts_manifest", lambda: {"corrections": []}
        )
        load_model = Mock()
        monkeypatch.setattr(transcripts, "_load_model", load_model)

        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        task["status"] = "running"
        task["_cancelled"] = True

        worker._execute_task(task)

        assert task["status"] == "cancelled"
        assert task["partial_segments"] == []
        load_model.assert_not_called()

    def test_execute_task_cancelled_between_segments(self, monkeypatch):
        """Cancelling mid-transcription stops between segments and clears the
        partial-segment buffer."""
        from types import SimpleNamespace

        import video as video_mod

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(
            video_mod,
            "probe_video_properties",
            lambda *_a, **_k: {"duration": 100.0, "audio_tracks": [{"index": 0}]},
        )
        monkeypatch.setattr(
            video_mod, "decode_audio_pcm", lambda _path, _idx=0, **_kw: _FAKE_AUDIO
        )
        monkeypatch.setattr(
            transcripts, "load_transcripts_manifest", lambda: {"corrections": []}
        )

        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        task["status"] = "running"

        class FakeSeg:
            def __init__(self, t):
                self.start = float(t)
                self.end = float(t + 1)
                self.text = f"seg {t}"

        def fake_segments():
            for i in range(5):
                if i == 1:
                    # Trip cancellation once the first segment is consumed.
                    task["_cancelled"] = True
                yield FakeSeg(i)

        class FakeModel:
            def transcribe(self, path, **kwargs):
                return fake_segments(), SimpleNamespace(language="en")

        monkeypatch.setattr(transcripts, "_load_model", lambda *_a, **_k: FakeModel())

        worker._execute_task(task)

        assert task["status"] == "cancelled"
        assert task["partial_segments"] == []

    def test_execute_task_fails_fast_when_video_has_no_audio(self, monkeypatch):
        """A video with no audio stream fails immediately with a friendly error
        and never loads the Whisper model."""
        from unittest.mock import Mock

        import video as video_mod

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(
            video_mod,
            "probe_video_properties",
            lambda *_a, **_k: {"duration": 100.0, "audio_tracks": []},
        )
        monkeypatch.setattr(
            transcripts, "load_transcripts_manifest", lambda: {"corrections": []}
        )
        load_model = Mock()
        monkeypatch.setattr(transcripts, "_load_model", load_model)

        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        task["status"] = "running"

        worker._execute_task(task)

        assert task["status"] == "failed"
        assert "No audio stream" in task["error"]
        assert task["partial_segments"] == []
        load_model.assert_not_called()

    def test_execute_task_phase_progression_in_debug(self, monkeypatch):
        """Debug mode skips the loading_model phase by design (stub results,
        no Whisper) and lands on transcribing with a start stamp."""
        import video as video_mod

        monkeypatch.setattr(config, "DEBUGGING", True)
        monkeypatch.setattr(video_mod, "timeline_or_none", lambda *_a: None)
        monkeypatch.setattr(
            video_mod,
            "probe_video_properties",
            lambda *_a, **_k: {"duration": 100.0, "audio_tracks": [{"index": 0}]},
        )
        monkeypatch.setattr(
            transcripts, "load_transcripts_manifest", lambda: {"corrections": []}
        )
        monkeypatch.setattr(transcripts, "_resolve_audio_index", lambda *_a: 0)

        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        task["status"] = "running"
        assert task["phase"] == "queued"

        worker._execute_task(task)

        assert task["status"] == "completed"
        assert task["phase"] == "transcribing"
        assert task["transcribe_started_at"]

    def test_execute_task_model_load_failure_fails_task(self, monkeypatch):
        """A model that fails to construct fails the task under the
        loading_model phase instead of dying inside transcribe_video."""
        from unittest.mock import Mock

        import video as video_mod

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(video_mod, "timeline_or_none", lambda *_a: None)
        monkeypatch.setattr(
            video_mod,
            "probe_video_properties",
            lambda *_a, **_k: {"duration": 100.0, "audio_tracks": [{"index": 0}]},
        )
        monkeypatch.setattr(
            transcripts, "load_transcripts_manifest", lambda: {"corrections": []}
        )
        monkeypatch.setattr(transcripts, "_resolve_audio_index", lambda *_a: 0)
        load_model = Mock(return_value=None)
        monkeypatch.setattr(transcripts, "_load_model", load_model)

        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        task["status"] = "running"

        worker._execute_task(task)

        assert task["status"] == "failed"
        assert "model failed to load" in task["error"]
        assert task["phase"] == "loading_model"
        load_model.assert_called_once()

    def test_execute_task_model_load_raising_fails_task(self, monkeypatch):
        """_load_model raises as well as returning None (run_with_spinner calls
        its callback bare, and the WhisperModel construction has no except), so
        the preload must catch it rather than let it escape _execute_task."""
        import video as video_mod

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(video_mod, "timeline_or_none", lambda *_a: None)
        monkeypatch.setattr(
            video_mod,
            "probe_video_properties",
            lambda *_a, **_k: {"duration": 100.0, "audio_tracks": [{"index": 0}]},
        )
        monkeypatch.setattr(
            transcripts, "load_transcripts_manifest", lambda: {"corrections": []}
        )
        monkeypatch.setattr(transcripts, "_resolve_audio_index", lambda *_a: 0)

        def _raising_load(*_a, **_k):
            raise RuntimeError("Library cublas64_12.dll is not found")

        monkeypatch.setattr(transcripts, "_load_model", _raising_load)

        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        task["status"] = "running"

        worker._execute_task(task)

        assert task["status"] == "failed"
        assert "cublas64_12" in task["error"]
        assert task["completed_at"]

    def test_worker_loop_survives_a_raising_task(self, monkeypatch):
        """A task that raises anywhere outside _execute_task's own try must not
        kill the worker thread: there is no restart path, so the next task
        would queue into a loop nothing drains."""
        import time

        monkeypatch.setattr(config, "DEBUGGING", False)

        seen = []

        # Keyed on the participant, not execution order: both tasks enqueue at
        # the same priority and the tie breaks on a random task id, so which
        # one the worker picks up first is not deterministic.
        def _boom(task):
            seen.append(task["id"])
            if task["participant"] == "P01":
                raise RuntimeError("model exploded")
            task["status"] = "completed"

        worker = transcripts.TranscriptWorker()
        monkeypatch.setattr(worker, "_execute_task", _boom)
        worker.start()
        try:
            first = worker.enqueue(
                transcripts.create_transcript_task("P01", ["/v.mp4"])
            )
            second = worker.enqueue(
                transcripts.create_transcript_task("P02", ["/v.mp4"])
            )
            deadline = time.monotonic() + 5
            while len(seen) < 2 and time.monotonic() < deadline:
                time.sleep(0.02)
        finally:
            worker.stop()

        assert len(seen) == 2, "worker died on the first task"
        failed = worker.get_task(first)
        completed = worker.get_task(second)
        assert failed is not None and completed is not None
        assert failed["status"] == "failed"
        assert "model exploded" in failed["error"]
        assert completed["status"] == "completed"

    def test_remove_task(self):
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        worker.enqueue(task)
        assert worker.remove_task(task["id"]) is True
        assert worker.get_task(task["id"]) is None

    def test_remove_running_task_sets_cancelled(self):
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        worker.enqueue(task)
        with worker._lock:
            worker._tasks[task["id"]]["status"] = "running"
        assert worker.remove_task(task["id"]) is True
        # Task is removed, but the _cancelled flag was set before removal
        assert worker.get_task(task["id"]) is None

    def test_remove_nonexistent(self):
        worker = transcripts.TranscriptWorker()
        assert worker.remove_task("nonexistent") is False

    def test_is_alive_before_start(self):
        worker = transcripts.TranscriptWorker()
        assert worker.is_alive is False

    def test_start_and_stop(self):
        worker = transcripts.TranscriptWorker()
        worker.start()
        assert worker.is_alive is True
        worker.stop()
        assert worker.is_alive is False

    def test_stop_does_not_wait_out_a_model_load(self, monkeypatch):
        """Quitting during a Whisper load used to sit out the whole join timeout."""
        import threading
        import time

        release = threading.Event()
        worker = transcripts.TranscriptWorker()
        worker._threads = [threading.Thread(target=release.wait, daemon=True)]
        worker._threads[0].start()
        monkeypatch.setattr(transcripts, "_model_loading", True)
        started = time.monotonic()
        worker.stop(join_timeout=5)
        assert time.monotonic() - started < 1
        release.set()

    def test_jobs_on_different_models_never_overlap(self, monkeypatch):
        """One model is cached; a second model would evict it mid-run."""
        import threading
        import time

        monkeypatch.setattr(transcripts, "_workers_running", 1)
        monkeypatch.setattr(config, "TRANSCRIBE_PARALLEL_JOBS", 2)
        monkeypatch.setattr(config, "TRANSCRIBE_MODEL", "base")
        running: set = set()
        overlaps: list = []
        gate = threading.Event()

        def fake_execute(task):
            running.add(task["participant"])
            overlaps.append(set(running))
            gate.wait(0.3)
            running.discard(task["participant"])
            task["status"] = transcripts.TASK_STATUS_COMPLETED

        worker = transcripts.TranscriptWorker()
        monkeypatch.setattr(worker, "_execute_task", fake_execute)
        tasks = [
            transcripts.create_transcript_task("P01", ["/a.mp4"]),
            transcripts.create_transcript_task("P02", ["/b.mp4"], model="small"),
            transcripts.create_transcript_task("P03", ["/c.mp4"]),
        ]
        for i, task in enumerate(tasks):
            task["created_at"] = f"2026-01-01T00:00:0{i}"
            worker.enqueue(task)
        worker.start()
        try:
            deadline = time.monotonic() + 5
            while (
                any(t["status"] != "completed" for t in tasks)
                and time.monotonic() < deadline
            ):
                time.sleep(0.02)
        finally:
            gate.set()
            worker.stop()
        assert all(t["status"] == "completed" for t in tasks)
        # P01 and P03 share base and may overlap; P02 (small) never runs beside them.
        assert not any("P02" in seen and len(seen) > 1 for seen in overlaps)
        assert any(seen == {"P01", "P03"} for seen in overlaps)

    def test_runs_participants_in_parallel_but_one_task_each(self, monkeypatch):
        """Two participants overlap; a participant's second task waits its turn."""
        import threading
        import time

        monkeypatch.setattr(config, "TRANSCRIBE_PARALLEL_JOBS", 2)
        gates = {}
        started: list[str] = []
        both_running = threading.Event()

        def fake_execute(task):
            started.append(task["id"])
            if len(started) == 2:
                both_running.set()
            gates[task["id"]].wait(5)
            task["status"] = transcripts.TASK_STATUS_COMPLETED

        worker = transcripts.TranscriptWorker()
        monkeypatch.setattr(worker, "_execute_task", fake_execute)
        tasks = [
            transcripts.create_redact_task(pid, []) for pid in ("P01", "P01", "P02")
        ]
        for i, task in enumerate(tasks):
            task["created_at"] = f"2026-01-01T00:00:0{i}"
            gates[task["id"]] = threading.Event()
            worker.enqueue(task)
        worker.start()
        try:
            assert both_running.wait(5)
            # P01's first task and P02's run together; P01's second waits.
            assert set(started) == {tasks[0]["id"], tasks[2]["id"]}
            gates[tasks[0]["id"]].set()
            deadline = time.monotonic() + 5
            while tasks[1]["id"] not in started and time.monotonic() < deadline:
                time.sleep(0.02)
            assert started[-1] == tasks[1]["id"]
        finally:
            for gate in gates.values():
                gate.set()
            worker.stop()


class TestParallelJobs:
    @pytest.mark.parametrize(
        ("setting", "threads", "device", "expected"),
        [
            (0, 8, "cpu", 2),
            (0, 6, "cpu", 1),
            (0, 8, "cuda", 1),
            (0, 4, "mps", 2),
            (3, 2, "cpu", 3),
            (9, 8, "cpu", transcripts.MAX_PARALLEL_JOBS),
        ],
    )
    def test_auto_and_clamp(self, monkeypatch, setting, threads, device, expected):
        monkeypatch.setattr(transcripts, "_workers_running", 1)
        monkeypatch.setattr(config, "TRANSCRIBE_PARALLEL_JOBS", setting)
        monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", 0)
        monkeypatch.setattr(transcripts, "_auto_cpu_threads", lambda: threads)
        monkeypatch.setattr(transcripts, "_resolve_transcribe_device", lambda: device)
        assert transcripts.parallel_jobs() == expected

    @pytest.mark.parametrize(
        ("jobs", "threads_setting", "expected"),
        [(1, 0, 8), (2, 0, 6), (2, 10, 5), (1, 7, 7)],
    )
    def test_threads_split_between_jobs(
        self, monkeypatch, jobs, threads_setting, expected
    ):
        """One job keeps to fast cores; two split every core; a set count is the total."""
        monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", threads_setting)
        monkeypatch.setattr(transcripts, "_auto_cpu_threads", lambda: 8)
        monkeypatch.setattr(transcripts.os, "cpu_count", lambda: 12)
        assert transcripts._threads_per_job(jobs) == expected

    def test_auto_on_an_nvidia_machine_runs_one_job(self, monkeypatch):
        monkeypatch.setattr(transcripts, "_workers_running", 1)
        monkeypatch.setattr(config, "TRANSCRIBE_PARALLEL_JOBS", 0)
        monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", 0)
        monkeypatch.setattr(transcripts, "_auto_cpu_threads", lambda: 12)
        monkeypatch.setattr(transcripts, "_resolve_transcribe_device", lambda: "auto")
        monkeypatch.setattr(transcripts, "_cuda_available", lambda: True)
        assert transcripts.parallel_jobs() == 1

    def test_one_job_outside_the_worker(self, monkeypatch):
        """The CLI and pipeline transcribe one file at a time, at full speed."""
        monkeypatch.setattr(transcripts, "_workers_running", 0)
        monkeypatch.setattr(config, "TRANSCRIBE_PARALLEL_JOBS", 3)
        assert transcripts.parallel_jobs() == 1

    def test_gpu_jobs_need_few_cpu_threads(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", 0)
        monkeypatch.setattr(transcripts, "_resolve_transcribe_device", lambda: "mps")
        assert transcripts._threads_per_job(2) == 4


# ---------------------------------------------------------------------------
# Whisper model cache detection (gates silent downloads)
# ---------------------------------------------------------------------------


class TestLoadModelCpuThreads:
    @staticmethod
    def _capture_model(monkeypatch):
        """Patch faster_whisper.WhisperModel to record constructor kwargs and
        reset the module-level model cache so the load actually runs."""
        seen: dict = {}

        class FakeModel:
            def __init__(self, name, **kwargs):
                seen["name"] = name
                seen["kwargs"] = kwargs

        import sys
        import types
        from typing import Any

        fake_fw: Any = types.ModuleType("faster_whisper")
        fake_fw.WhisperModel = FakeModel
        monkeypatch.setitem(sys.modules, "faster_whisper", fake_fw)
        monkeypatch.setattr(
            transcripts, "is_whisper_model_cached", lambda *_a, **_k: True
        )
        monkeypatch.setattr(transcripts, "_cached_model", None)
        monkeypatch.setattr(transcripts, "_cached_model_name", None)
        monkeypatch.setattr(transcripts, "_cached_model_key", None)
        monkeypatch.setattr(config, "TRANSCRIBE_PARALLEL_JOBS", 1)
        return seen

    def test_a_failed_gpu_load_falls_back_to_the_cpu(self, monkeypatch):
        """The Metal backend is experimental; a load failure must not stop transcription."""
        import sys

        loads: list = []

        class FlakyModel:
            def __init__(self, name, **kwargs):
                loads.append(kwargs)
                if kwargs["device"] == "mps":
                    raise RuntimeError("Metal said no")

        self._capture_model(monkeypatch)
        from typing import Any

        fake_fw: Any = sys.modules["faster_whisper"]
        fake_fw.WhisperModel = FlakyModel
        monkeypatch.setattr(transcripts, "_mps_available", lambda: True)
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "auto")
        assert transcripts._load_model("base") is not None
        assert [k["device"] for k in loads] == ["mps", "cpu"]
        assert loads[1]["compute_type"] == "int8"

    def test_a_slow_cached_load_is_reported(self, monkeypatch):
        self._capture_model(monkeypatch)
        warnings: list[str] = []
        monkeypatch.setattr(
            transcripts.utils,
            "warning_print",
            lambda msg, *_a, **_k: warnings.append(msg),
        )
        clock = iter([100.0, 140.0])
        monkeypatch.setattr(transcripts.time, "monotonic", lambda: next(clock))
        transcripts._load_model("base")
        assert warnings == ["Transcription model 'base' took 40s to load."]

    def test_cpu_threads_passed_when_set(self, monkeypatch):
        seen = self._capture_model(monkeypatch)
        monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", 7)
        transcripts._load_model("base")
        assert seen["kwargs"].get("cpu_threads") == 7

    @pytest.mark.parametrize(
        ("perf_cores", "cpu_count", "expected"),
        [(8, 12, 8), (0, 6, 6), (0, None, None)],
    )
    def test_cpu_threads_auto_prefers_performance_cores(
        self, monkeypatch, perf_cores, cpu_count, expected
    ):
        """Auto skips Apple efficiency cores, else uses every core, else omits."""
        import hardware

        seen = self._capture_model(monkeypatch)
        monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", 0)
        monkeypatch.setattr(
            hardware, "profile", lambda: {"performance_cores": perf_cores}
        )
        monkeypatch.setattr(transcripts.os, "cpu_count", lambda: cpu_count)
        transcripts._load_model("base")
        assert seen["kwargs"].get("cpu_threads") == expected

    def test_parallel_jobs_load_replicas(self, monkeypatch):
        seen = self._capture_model(monkeypatch)
        monkeypatch.setattr(transcripts, "_workers_running", 1)
        monkeypatch.setattr(config, "TRANSCRIBE_PARALLEL_JOBS", 2)
        monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", 12)
        transcripts._load_model("base")
        assert seen["kwargs"]["num_workers"] == 2
        assert seen["kwargs"]["cpu_threads"] == 6

    def test_changing_the_device_reloads_the_cached_model(self, monkeypatch):
        """TRANSCRIBE_DEVICE is a user-editable Studio setting, but device is
        read at WhisperModel() time — keying the cache on the model name alone
        meant a cpu→cuda change saved, persisted and displayed while every
        later transcription silently kept running the model loaded for cpu."""
        seen = self._capture_model(monkeypatch)
        loads: list[str] = []
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "cpu")
        transcripts._load_model("base")
        loads.append(seen["kwargs"]["device"])

        # Same name, different device → must construct again.
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "cuda")
        assert transcripts.is_transcription_model_loaded() is False
        transcripts._load_model("base")
        loads.append(seen["kwargs"]["device"])
        assert loads == ["cpu", "cuda"]

        # ...and an unchanged signature must still hit the cache.
        seen.clear()
        transcripts._load_model("base")
        assert seen == {}, "an unchanged load signature must not reconstruct"

    def test_changing_the_thread_count_reloads_the_cached_model(self, monkeypatch):
        """Same contract for the other construction-time settings."""
        seen = self._capture_model(monkeypatch)
        monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", 4)
        transcripts._load_model("base")
        assert seen["kwargs"]["cpu_threads"] == 4
        monkeypatch.setattr(config, "TRANSCRIBE_CPU_THREADS", 8)
        transcripts._load_model("base")
        assert seen["kwargs"]["cpu_threads"] == 8

    def test_download_gate_stays_keyed_on_the_name(self, monkeypatch):
        """is_whisper_model_cached answers "is this model downloaded", which
        device and thread count do not affect — it must not start reporting
        False (and re-prompting for a download) after a device change."""
        self._capture_model(monkeypatch)
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "cpu")
        transcripts._load_model("base")
        assert transcripts.is_whisper_model_cached("base") is True
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "cuda")
        assert transcripts.is_whisper_model_cached("base") is True

    def test_device_is_always_passed_explicitly(self, monkeypatch):
        """Never leave it to faster-whisper's ``device="auto"`` default."""
        seen = self._capture_model(monkeypatch)
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "auto")
        transcripts._load_model("base")
        assert seen["kwargs"].get("device") in ("auto", "cpu")


class TestResolveTranscribeDevice:
    """The frozen bundle ships no CUDA runtime, so an auto-selected GPU can
    only fail at first inference with ``Library cublas64_12.dll is not found
    or cannot be loaded``."""

    def test_auto_is_cpu_when_frozen(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "auto")
        monkeypatch.setattr(transcripts.sys, "frozen", True, raising=False)
        assert transcripts._resolve_transcribe_device() == "cpu"

    def test_auto_stays_auto_from_source(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "auto")
        monkeypatch.delattr(transcripts.sys, "frozen", raising=False)
        assert transcripts._resolve_transcribe_device() == "auto"

    def test_explicit_cuda_survives_freezing(self, monkeypatch):
        """A user who installed cuBLAS/cuDNN themselves gets what they asked
        for — including CTranslate2's own error if they were wrong."""
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "cuda")
        monkeypatch.setattr(transcripts.sys, "frozen", True, raising=False)
        assert transcripts._resolve_transcribe_device() == "cuda"

    def test_case_and_whitespace_tolerated(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "  CPU ")
        assert transcripts._resolve_transcribe_device() == "cpu"

    def test_unknown_value_falls_back_to_auto(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "tpu")
        monkeypatch.delattr(transcripts.sys, "frozen", raising=False)
        assert transcripts._resolve_transcribe_device() == "auto"

    @pytest.mark.parametrize("frozen", [True, False])
    def test_auto_uses_the_mac_gpu_when_there_is_one(self, monkeypatch, frozen):
        monkeypatch.setattr(config, "TRANSCRIBE_DEVICE", "auto")
        monkeypatch.setattr(transcripts, "_mps_available", lambda: True)
        monkeypatch.setattr(transcripts.sys, "frozen", frozen, raising=False)
        assert transcripts._resolve_transcribe_device() == "mps"

    def test_gpu_runs_float16(self, monkeypatch):
        monkeypatch.setattr(config, "TRANSCRIBE_COMPUTE_TYPE", "int8")
        assert transcripts._resolve_compute_type("mps") == "float16"
        assert transcripts._resolve_compute_type("cpu") == "int8"


class TestIsWhisperModelCached:
    def test_debugging_short_circuits_true(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", True)
        assert transcripts.is_whisper_model_cached("large-v3") is True

    def test_true_when_snapshot_resolves(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", False)
        import huggingface_hub

        monkeypatch.setattr(
            huggingface_hub, "snapshot_download", lambda *a, **k: "/cache/path"
        )
        assert transcripts.is_whisper_model_cached("base") is True

    def test_false_when_snapshot_raises(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", False)
        import huggingface_hub

        def _boom(*a, **k):
            raise FileNotFoundError("not in cache")

        monkeypatch.setattr(huggingface_hub, "snapshot_download", _boom)
        assert transcripts.is_whisper_model_cached("large-v3") is False

    def test_passes_local_files_only_and_repo_id(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", False)
        import huggingface_hub

        seen: dict = {}

        def _capture(repo_id, **kwargs):
            seen["repo_id"] = repo_id
            seen["local_files_only"] = kwargs.get("local_files_only")
            return "/cache/path"

        monkeypatch.setattr(huggingface_hub, "snapshot_download", _capture)
        transcripts.is_whisper_model_cached("medium")
        assert seen["repo_id"] == "Systran/faster-whisper-medium"
        assert seen["local_files_only"] is True

    def test_full_repo_id_is_passed_through(self, monkeypatch):
        """download_model's rule: anything with a '/' is already a repo id."""
        monkeypatch.setattr(config, "DEBUGGING", False)
        import huggingface_hub

        seen: dict = {}

        def _capture(repo_id, **kwargs):
            seen["repo_id"] = repo_id
            return "/cache/path"

        monkeypatch.setattr(huggingface_hub, "snapshot_download", _capture)
        transcripts.is_whisper_model_cached("mobiuslabs/faster-whisper-large-v3-turbo")
        assert seen["repo_id"] == "mobiuslabs/faster-whisper-large-v3-turbo"

    def test_mirror_stays_pinned_to_faster_whisper(self):
        """The hf-direct check must keep matching faster_whisper's own logic.

        is_whisper_model_cached deliberately avoids importing faster_whisper
        (~600 ms package import on the /api/models request path) and mirrors
        download_model instead: repo id from the Systran prefix, cache probe
        via snapshot_download with the same allow_patterns. This test pays the
        import once to pin both halves of that mirror, so a faster-whisper
        upgrade that remaps a curated model or fetches different files fails
        here instead of silently mis-gating downloads.
        """
        import inspect
        import re

        # av is deliberately not installed; the package import needs the stub.
        transcripts._ensure_av_stub()
        import faster_whisper.utils as fwu

        for m in transcripts.WHISPER_MODELS:
            assert fwu._MODELS.get(m["name"]) == transcripts.whisper_repo(m["name"]), (
                f"faster_whisper remapped '{m['name']}'"
            )
        source = inspect.getsource(fwu.download_model)
        match = re.search(r"allow_patterns = \[(.*?)\]", source, re.DOTALL)
        assert match, "download_model no longer builds a literal allow_patterns"
        theirs = set(re.findall(r'"([^"]+)"', match.group(1)))
        assert theirs == set(transcripts._WHISPER_ALLOW_PATTERNS)


def test_faster_whisper_imports_with_av_stub_only():
    """The PyAV-free import contract, pinned from both ends.

    PyAV is overridden out of the dependency tree (pyproject.toml): its wheel
    bundles a second ~40 MB FFmpeg, and faster-whisper only calls ``av`` to
    decode *path* inputs while clipgen always passes ffmpeg-decoded ndarrays.
    Two ways this can silently rot, both caught here: the real ``av``
    distribution reappearing (reinstating it must be a deliberate change —
    it drags licensing sections of build/THIRD-PARTY-LICENSES and the
    clipgen.spec exclude back with it), and a faster-whisper upgrade that
    starts *executing* ``av`` at import time, which the empty stub module
    cannot satisfy.
    """
    import importlib.metadata

    with pytest.raises(importlib.metadata.PackageNotFoundError):
        importlib.metadata.distribution("av")

    transcripts._ensure_av_stub()
    import faster_whisper

    assert hasattr(faster_whisper, "WhisperModel")


class TestConfirmModelDownload:
    """The CLI consent gate in front of a first Whisper download."""

    @staticmethod
    def _uncached(monkeypatch, *, interactive):
        monkeypatch.setattr(
            transcripts, "is_whisper_model_cached", lambda n=None: False
        )
        monkeypatch.setattr(transcripts, "_stdin_is_interactive", lambda: interactive)
        monkeypatch.setattr(utils, "NO_INPUT_MODE", False)

    def test_cached_model_never_prompts(self, monkeypatch):
        monkeypatch.setattr(transcripts, "is_whisper_model_cached", lambda n=None: True)
        monkeypatch.setattr(
            utils, "read_user_input", lambda _p: pytest.fail("should not prompt")
        )
        assert transcripts._confirm_model_download("large-v3") is True

    def test_non_interactive_stdin_proceeds_without_prompting(self, monkeypatch):
        """A piped or closed stdin has nothing to answer with, and input()
        raises there — a scripted --transcribe must download, not crash. This is
        also how CI hits it: pytest's capture stub reports isatty() False."""
        self._uncached(monkeypatch, interactive=False)
        monkeypatch.setattr(
            utils, "read_user_input", lambda _p: pytest.fail("should not prompt")
        )
        assert transcripts._confirm_model_download("base") is True

    def test_no_input_mode_proceeds_without_prompting(self, monkeypatch):
        self._uncached(monkeypatch, interactive=True)
        monkeypatch.setattr(utils, "NO_INPUT_MODE", True)
        monkeypatch.setattr(
            utils, "read_user_input", lambda _p: pytest.fail("should not prompt")
        )
        assert transcripts._confirm_model_download("base") is True

    @pytest.mark.parametrize(
        "answer,expected", [("y", True), ("yes", True), ("n", False), ("", False)]
    )
    def test_interactive_answer_decides(self, monkeypatch, answer, expected):
        self._uncached(monkeypatch, interactive=True)
        monkeypatch.setattr(utils, "read_user_input", lambda _p: answer)
        assert transcripts._confirm_model_download("large-v3") is expected

    def test_declining_aborts_the_load(self, monkeypatch):
        """_load_model returns None rather than downloading behind the spinner."""
        self._uncached(monkeypatch, interactive=True)
        monkeypatch.setattr(utils, "read_user_input", lambda _p: "n")
        monkeypatch.setattr(transcripts, "_cached_model", None)
        monkeypatch.setattr(transcripts, "_cached_model_name", None)
        transcripts._ensure_av_stub()  # av is deliberately not installed
        import faster_whisper

        monkeypatch.setattr(
            faster_whisper,
            "WhisperModel",
            lambda *a, **k: pytest.fail("must not load after a decline"),
        )
        assert transcripts._load_model("large-v3") is None


class TestApplyCorrectionsBoundaries:
    def test_word_boundary_does_not_rewrite_substrings(self):
        """ "the" -> "they" must not turn "there" into "theyre"."""
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="the cat sat there")]
        result = transcripts.apply_corrections(segs, [{"from": "the", "to": "they"}])
        assert result[0]["text"] == "they cat sat there"

    def test_punctuation_edges_still_match(self):
        """\\b against a punctuation edge never matches, so it is only applied
        to word-character edges."""
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="use e.g. this")]
        result = transcripts.apply_corrections(
            segs, [{"from": "e.g.", "to": "for example"}]
        )
        assert result[0]["text"] == "use for example this"

    def test_replacement_is_literal_not_template(self):
        """A backslash in the replacement is text, not a re.sub escape —
        previously this raised re.error and 500'd every corrected route."""
        segs = [transcripts.TranscriptSegment(start=0, end=1, text="the path")]
        result = transcripts.apply_corrections(
            segs, [{"from": "path", "to": "C:\\Users\\path \\g<0>"}]
        )
        assert result[0]["text"] == "the C:\\Users\\path \\g<0>"


# ---- Speaker attribution -----------------------------------------------------


class TestSpeakerCarry:
    def test_shift_segment_keeps_speaker(self):
        seg = TranscriptSegment(start=1.0, end=2.0, text="hi")
        seg["speaker"] = "2"
        shifted = transcripts._shift_segment(seg, 10.0)
        assert shifted["speaker"] == "2"
        assert "speaker" not in transcripts._shift_segment(
            TranscriptSegment(start=1.0, end=2.0, text="hi"), 1.0
        )

    def test_apply_corrections_keeps_speaker(self):
        seg = TranscriptSegment(start=0.0, end=1.0, text="teh cat")
        seg["speaker"] = "1"
        out = transcripts.apply_corrections(
            [seg], [{"from": "teh", "to": "the", "case_sensitive": False}]
        )
        assert out[0]["text"] == "the cat"
        assert out[0]["speaker"] == "1"

    def test_filter_segments_keeps_speaker_labels(self):
        seg = TranscriptSegment(start=1.0, end=2.0, text="hi")
        seg["speaker"] = "1"
        result = TranscriptResult(
            segments=[seg], language="en", source_file="v.mp4", model="base"
        )
        result["speaker_labels"] = {"1": "Moderator"}
        out = transcripts.filter_segments(result, 0.0, 5.0)
        assert out["speaker_labels"] == {"1": "Moderator"}
        assert out["segments"][0]["speaker"] == "1"


class TestRedactCarry:
    def _seg(self):
        seg = TranscriptSegment(start=0.0, end=1.0, text="mail anna@ex.se")
        seg["pii"] = [
            {
                "label": "EMAIL",
                "start": 5,
                "end": 15,
                "score": 1.0,
                "text": "anna@ex.se",
            }
        ]
        seg["pii_crc"] = 7
        return seg

    def test_shift_segment_keeps_pii(self):
        shifted = transcripts._shift_segment(self._seg(), 10.0)
        assert shifted["pii"][0]["label"] == "EMAIL"
        assert shifted["pii_crc"] == 7

    def test_apply_corrections_keeps_pii(self):
        out = transcripts.apply_corrections(
            [self._seg()], [{"from": "mail", "to": "email"}]
        )
        assert out[0]["text"] == "email anna@ex.se"
        assert out[0]["pii_crc"] == 7

    def test_filter_segments_keeps_pii(self):
        result = TranscriptResult(
            segments=[self._seg()], language="en", source_file="v.mp4", model="base"
        )
        out = transcripts.filter_segments(result, 0.0, 5.0)
        assert out["segments"][0]["pii_crc"] == 7


class TestRedactFormatting:
    def _result(self, redact_on):
        import redact

        text = "Anna wrote to anna@ex.se"
        a = TranscriptSegment(start=0.0, end=1.0, text=text)
        a["pii"] = [
            {"label": "GIVEN_NAME", "start": 0, "end": 4, "score": 0.9, "text": "Anna"},
            {
                "label": "EMAIL",
                "start": 14,
                "end": 24,
                "score": 1.0,
                "text": "anna@ex.se",
            },
        ]
        a["pii_crc"] = redact.text_crc(text)
        a["speaker"] = "1"
        b = TranscriptSegment(start=1.0, end=2.0, text="Plain line")
        entry = {"segments": [a, b], "redaction": {"enabled": redact_on}}
        return TranscriptResult(
            segments=redact.entry_segments(entry, [a, b]),
            language="en",
            source_file="v.mp4",
            model="base",
        )

    def test_formats_substitute_placeholders_when_on(self):
        for fmt in (
            transcripts._format_markdown,
            transcripts._format_srt,
            transcripts._format_vtt,
        ):
            text = fmt(self._result(True))
            assert "[GIVEN_NAME_1] wrote to [EMAIL_1]" in text
            assert "Anna" not in text
            assert "Plain line" in text

    def test_formats_keep_surface_when_off(self):
        text = transcripts._format_vtt(self._result(False))
        assert "Anna wrote to anna@ex.se" in text


class TestRedactWorkerTasks:
    def test_redact_task_shape_and_slim_status(self):
        task = transcripts.create_redact_task(
            "P01", [{"id": "P01:0", "start": 0, "end": 1, "text": "x"}]
        )
        assert task["id"].startswith("rd_")
        assert task["kind"] == "redact"
        assert task["video_paths"] == []
        worker = transcripts.TranscriptWorker()
        worker.enqueue(task)
        slim = worker.get_all_tasks(include_partials=False)[0]
        assert "segments" not in slim
        assert slim["kind"] == "redact"

    def test_redact_task_executes_under_debugging(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", True)
        worker = transcripts.TranscriptWorker()
        segs = [
            {"id": "P01:0", "start": 0, "end": 1, "text": "mail a@b.se now"},
            {"id": "P01:1", "start": 1, "end": 2, "text": "nothing"},
        ]
        task = transcripts.create_redact_task("P01", segs)
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_COMPLETED
        assert task["progress"] == 1.0
        result = task["result"]
        assert list(result) == ["segments"]
        assert [s["id"] for s in result["segments"]] == ["P01:0", "P01:1"]
        assert result["segments"][0]["pii"][0]["text"] == "a@b.se"
        assert result["segments"][1]["pii"] == []
        assert "text" not in result["segments"][0]

    def test_redact_task_without_segments_fails(self):
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_redact_task("P01", [])
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_FAILED
        assert "No transcript" in task["error"]

    def test_redact_task_without_model_fails(self, monkeypatch, tmp_path):
        import redact

        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(redact, "models_dir", lambda: tmp_path / "none")
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_redact_task("P01", [{"id": "P01:0", "text": "x"}])
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_FAILED
        assert "not installed" in task["error"]

    def test_redact_task_cancel_marks_cancelled(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", True)
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_redact_task("P01", [{"id": "P01:0", "text": "x"}])

        def cancel_late(segments, **kwargs):
            task["_cancelled"] = True
            return True

        monkeypatch.setattr(transcripts, "redact_entry", cancel_late)
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_CANCELLED
        assert task["result"] is None

    def test_redact_task_crash_fails(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", True)

        def boom(*a, **k):
            raise RuntimeError("tflite exploded")

        monkeypatch.setattr(transcripts, "redact_entry", boom)
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_redact_task("P01", [{"id": "P01:0", "text": "x"}])
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_FAILED
        assert "exploded" in task["error"]


class TestSpeakerFormatting:
    def _result(self):
        a = TranscriptSegment(start=0.0, end=1.0, text="Hello")
        a["speaker"] = "1"
        b = TranscriptSegment(start=1.0, end=2.0, text="Hi there")
        b["speaker"] = "2"
        c = TranscriptSegment(start=2.0, end=3.0, text="Unlabelled")
        result = TranscriptResult(
            segments=[a, b, c], language="en", source_file="v.mp4", model="base"
        )
        result["speaker_labels"] = {"1": "Moderator"}
        return result

    def test_markdown_prefixes_names(self):
        text = transcripts._format_markdown(self._result())
        assert "Moderator: Hello" in text
        assert "Speaker 2: Hi there" in text
        assert "\nUnlabelled\n" in text

    def test_srt_prefixes_names(self):
        text = transcripts._format_srt(self._result())
        assert "Moderator: Hello" in text
        assert "Speaker 2: Hi there" in text

    def test_vtt_uses_voice_tags(self):
        text = transcripts._format_vtt(self._result())
        assert "<v Moderator>Hello" in text
        assert "<v Speaker 2>Hi there" in text
        assert "\nUnlabelled\n" in text

    def test_no_labels_means_plain_text(self):
        result = TranscriptResult(
            segments=[TranscriptSegment(start=0.0, end=1.0, text="Hello")],
            language="en",
            source_file="v.mp4",
            model="base",
        )
        assert "Speaker" not in transcripts._format_vtt(result)


class TestSpeakerWorkerTasks:
    def test_speakers_task_shape_and_slim_status(self):
        task = transcripts.create_speakers_task(
            "P01", ["/v.mp4"], [{"id": "P01:0", "start": 0, "end": 1, "text": "x"}]
        )
        assert task["id"].startswith("sp_")
        assert task["kind"] == "speakers"
        assert task["segments"][0]["id"] == "P01:0"
        worker = transcripts.TranscriptWorker()
        worker.enqueue(task)
        slim = worker.get_all_tasks(include_partials=False)[0]
        assert "segments" not in slim
        assert slim["kind"] == "speakers"

    def test_transcribe_task_defaults_to_transcribe_kind(self):
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        assert task["kind"] == "transcribe"
        assert task["diarize"] is False
        assert transcripts.create_transcript_task("P01", ["/v.mp4"], diarize=True)[
            "diarize"
        ]

    def test_speakers_task_executes_under_debugging(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", True)
        monkeypatch.setattr(transcripts, "_resolve_audio_index", lambda p, r: 0)
        worker = transcripts.TranscriptWorker()
        segs = [
            {"id": f"P01:{i}", "start": i, "end": i + 1, "text": "x"} for i in range(3)
        ]
        task = transcripts.create_speakers_task("P01", ["/v.mp4"], segs)
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_COMPLETED
        assert task["result"]["speakers"]["count"] == 2
        assert [s["speaker"] for s in task["result"]["segments"]] == ["1", "2", "1"]
        assert task["progress"] == 1.0

    def test_speakers_task_without_segments_fails(self):
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_speakers_task("P01", ["/v.mp4"], [])
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_FAILED
        assert "No transcript" in task["error"]

    def test_speakers_task_cancel_marks_cancelled(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", False)
        monkeypatch.setattr(transcripts, "_resolve_audio_index", lambda p, r: 0)
        import speakers

        monkeypatch.setattr(speakers, "is_speaker_model_available", lambda: True)

        def raise_cancel(*a, **k):
            raise speakers.DiarizationCancelled

        monkeypatch.setattr(transcripts, "label_speakers", raise_cancel)
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_speakers_task(
            "P01", ["/v.mp4"], [{"id": "P01:0", "start": 0, "end": 1, "text": "x"}]
        )
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_CANCELLED

    def test_speakers_task_cancelled_after_last_segment_does_not_complete(
        self, monkeypatch
    ):
        """A cancel that lands during the final embed must not report completed."""
        monkeypatch.setattr(config, "DEBUGGING", True)
        monkeypatch.setattr(transcripts, "_resolve_audio_index", lambda p, r: 0)
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_speakers_task(
            "P01", ["/v.mp4"], [{"id": "P01:0", "start": 0, "end": 1, "text": "x"}]
        )
        real = transcripts.label_speakers

        def cancel_late(*a, **k):
            block = real(*a, **k)
            task["_cancelled"] = True
            return block

        monkeypatch.setattr(transcripts, "label_speakers", cancel_late)
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_CANCELLED
        assert task["result"] is None

    def _transcribed(self, monkeypatch):
        import video

        monkeypatch.setattr(config, "DEBUGGING", True)
        monkeypatch.setattr(
            video,
            "probe_video_properties",
            lambda p: {"duration": 10.0, "audio_tracks": [{"label": ""}]},
        )
        monkeypatch.setattr(video, "timeline_or_none", lambda paths: None)
        monkeypatch.setattr(
            transcripts,
            "transcribe_video",
            lambda *a, **k: TranscriptResult(
                segments=[TranscriptSegment(start=0.0, end=1.0, text="x")],
                language="en",
                source_file="/v.mp4",
                model="base",
            ),
        )

    def test_stop_during_speaker_phase_keeps_transcript(self, monkeypatch):
        import speakers

        self._transcribed(monkeypatch)

        def stop(*a, **k):
            raise speakers.DiarizationCancelled

        monkeypatch.setattr(transcripts, "label_speakers", stop)
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"], diarize=True)
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_COMPLETED
        assert task["result"]["segments"][0]["text"] == "x"
        assert "speaker" not in task["result"]["segments"][0]
        assert task["result"]["speakers"]["error"] == "Speaker detection stopped"

    def test_crash_in_speaker_phase_keeps_transcript(self, monkeypatch):
        self._transcribed(monkeypatch)

        def boom(*a, **k):
            raise RuntimeError("bad onnx")

        monkeypatch.setattr(transcripts, "label_speakers", boom)
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"], diarize=True)
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_COMPLETED
        assert task["result"]["speakers"]["count"] == 0
        assert "bad onnx" in task["result"]["speakers"]["error"]

    def test_speaker_phase_labels_a_copy_then_writes_back(self, monkeypatch):
        """The worker never mutates the shared dicts outside its lock."""
        self._transcribed(monkeypatch)
        seen: list[int] = []
        real = transcripts.label_speakers

        def spy(paths, segments, *a, **k):
            seen.append(id(segments[0]))
            return real(paths, segments, *a, **k)

        monkeypatch.setattr(transcripts, "label_speakers", spy)
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"], diarize=True)
        worker._execute_task(task)
        assert seen and seen[0] != id(task["result"]["segments"][0])
        assert task["result"]["segments"][0]["speaker"] == "1"

    def test_diarize_flag_runs_speaker_phase_after_transcription(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", True)
        import video

        monkeypatch.setattr(
            video,
            "probe_video_properties",
            lambda p: {"duration": 10.0, "audio_tracks": [{"label": ""}]},
        )
        monkeypatch.setattr(video, "timeline_or_none", lambda paths: None)
        segs = [
            TranscriptSegment(start=float(i), end=float(i + 1), text="x")
            for i in range(2)
        ]
        monkeypatch.setattr(
            transcripts,
            "transcribe_video",
            lambda *a, **k: TranscriptResult(
                segments=segs, language="en", source_file="/v.mp4", model="base"
            ),
        )
        phases: list[str] = []
        real = transcripts.label_speakers

        def spy(*a, **k):
            phases.append("diarizing")
            return real(*a, **k)

        monkeypatch.setattr(transcripts, "label_speakers", spy)
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"], diarize=True)
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_COMPLETED
        assert phases == ["diarizing"]
        assert task["result"]["speakers"]["count"] == 2
        assert task["result"]["segments"][0]["speaker"] == "1"

    def test_no_diarize_flag_leaves_result_without_speakers(self, monkeypatch):
        monkeypatch.setattr(config, "DEBUGGING", True)
        import video

        monkeypatch.setattr(
            video,
            "probe_video_properties",
            lambda p: {"duration": 10.0, "audio_tracks": [{"label": ""}]},
        )
        monkeypatch.setattr(video, "timeline_or_none", lambda paths: None)
        monkeypatch.setattr(
            transcripts,
            "transcribe_video",
            lambda *a, **k: TranscriptResult(
                segments=[TranscriptSegment(start=0.0, end=1.0, text="x")],
                language="en",
                source_file="/v.mp4",
                model="base",
            ),
        )
        worker = transcripts.TranscriptWorker()
        task = transcripts.create_transcript_task("P01", ["/v.mp4"])
        task["created_at"] = "2000-01-01T00:00:00+00:00"  # queued long ago
        worker._execute_task(task)
        assert task["status"] == transcripts.TASK_STATUS_COMPLETED
        assert "speakers" not in task["result"]
        # The merge drops marks older than this, so it must be the run start.
        assert task["started_at"] > task["created_at"]


# ---- windowed transcription ----------------------------------------------------


def _span_recorder(monkeypatch, languages=("sv",)):
    """Stub the per-span pass; record each window's bounds and language."""
    calls = []

    def fake_span(path, *, language, audio_index, start_seconds, end_seconds, **_k):
        calls.append((start_seconds, end_seconds, language, audio_index))
        lo = start_seconds or 0.0
        seg = TranscriptSegment(start=lo + 1.0, end=lo + 2.0, text=f"at {lo:.0f}")
        lang = languages[min(len(calls) - 1, len(languages) - 1)]
        return TranscriptResult(
            segments=[seg], language=lang, source_file=path, model="base"
        )

    monkeypatch.setattr(transcripts, "_transcribe_span", fake_span)
    monkeypatch.setattr(transcripts, "_resolve_audio_index", lambda _p, i: i or 0)
    monkeypatch.setattr(
        transcripts, "_quiet_point", lambda _p, _i, around, _r: around + 2.0
    )
    return calls


def test_long_file_transcribes_in_windows(monkeypatch):
    import video

    monkeypatch.setattr(config, "TRANSCRIBE_WINDOW_SECONDS", 900)
    monkeypatch.setattr(video, "get_file_duration", lambda _p: 3600)
    calls = _span_recorder(monkeypatch)
    result = transcripts.transcribe_video("study_P01.mp4")
    assert result is not None
    starts = [c[0] for c in calls]
    ends = [c[1] for c in calls]
    # Cuts land on the quiet point, later windows start 60 s early for warm-up.
    assert starts == [None, 842.0, 1744.0, 2646.0]
    assert ends == [902.0, 1804.0, 2706.0, None]
    # The first window's detected language carries forward.
    assert [c[2] for c in calls] == [None, "sv", "sv", "sv"]
    assert result["language"] == "sv"
    # Each fake window yields one segment at lo + 1, inside its overlap: dropped.
    assert [s["start"] for s in result["segments"]] == [1.0]


def test_short_file_and_short_tail_take_one_pass(monkeypatch):
    import video

    monkeypatch.setattr(config, "TRANSCRIBE_WINDOW_SECONDS", 900)
    monkeypatch.setattr(video, "get_file_duration", lambda _p: 1300)
    calls = _span_recorder(monkeypatch)
    transcripts.transcribe_video("study_P01.mp4")
    assert [(c[0], c[1]) for c in calls] == [(None, None)]


def test_window_respects_in_out_markers(monkeypatch):
    import video

    monkeypatch.setattr(config, "TRANSCRIBE_WINDOW_SECONDS", 900)
    monkeypatch.setattr(
        video, "get_file_duration", lambda _p: pytest.fail("bounded span: no probe")
    )
    calls = _span_recorder(monkeypatch)
    transcripts.transcribe_video("study_P01.mp4", start_seconds=600, end_seconds=2700)
    assert [(c[0], c[1]) for c in calls] == [(600, 1502.0), (1442.0, 2700)]


def test_window_failure_fails_the_whole_file(monkeypatch):
    import video

    monkeypatch.setattr(config, "TRANSCRIBE_WINDOW_SECONDS", 900)
    monkeypatch.setattr(video, "get_file_duration", lambda _p: 3600)
    _span_recorder(monkeypatch)
    real = transcripts._transcribe_span
    monkeypatch.setattr(
        transcripts,
        "_transcribe_span",
        lambda p, **k: None if k["start_seconds"] else real(p, **k),
    )
    assert transcripts.transcribe_video("study_P01.mp4") is None


def test_quiet_point_finds_the_pause(monkeypatch):
    import video

    rate = 16000
    audio = np.full(rate * 30, 0.5, dtype=np.float32)
    audio[rate * 21 : rate * 21 + rate // 10] = 0.0  # 100 ms of silence at 21 s
    monkeypatch.setattr(video, "decode_audio_pcm", lambda *_a, **_k: audio)
    # The read starts at 85 s, so the pause lands at 106 s.
    assert transcripts._quiet_point("x.mp4", 0, 100.0, 15.0) == pytest.approx(106.05)
    monkeypatch.setattr(video, "decode_audio_pcm", lambda *_a, **_k: None)
    assert transcripts._quiet_point("x.mp4", 0, 100.0, 15.0) == 100.0


def test_overlap_segments_are_dropped_and_not_streamed(monkeypatch):
    import video

    monkeypatch.setattr(config, "TRANSCRIBE_WINDOW_SECONDS", 900)
    monkeypatch.setattr(video, "get_file_duration", lambda _p: 2000)
    monkeypatch.setattr(transcripts, "_resolve_audio_index", lambda _p, i: 0)
    monkeypatch.setattr(transcripts, "_quiet_point", lambda _p, _i, around, _r: around)

    def fake_span(path, *, start_seconds, on_segment=None, **_k):
        lo = start_seconds or 0.0
        segs = [
            TranscriptSegment(start=t, end=t + 1, text=str(t))
            for t in (lo + 10, lo + 70)
        ]
        for seg in segs:
            if on_segment:
                on_segment(seg["end"], seg)
        return TranscriptResult(
            segments=segs, language="en", source_file=path, model="b"
        )

    monkeypatch.setattr(transcripts, "_transcribe_span", fake_span)
    streamed = []
    result = transcripts.transcribe_video(
        "study_P01.mp4", on_segment=lambda _e, seg: streamed.append(seg["start"])
    )
    assert result is not None
    # Window 2 runs 840..EOF: 850 is warm-up overlap, 910 is past the 900 cut.
    assert [s["start"] for s in result["segments"]] == [10.0, 70.0, 910.0]
    assert streamed == [10.0, 70.0, 910.0]


def test_segment_straddling_a_cut_keeps_its_tail(monkeypatch):
    """A later window's segment that crosses the cut keeps what lies past it."""
    import video

    monkeypatch.setattr(config, "TRANSCRIBE_WINDOW_SECONDS", 900)
    monkeypatch.setattr(video, "get_file_duration", lambda _p: 2000)
    monkeypatch.setattr(transcripts, "_resolve_audio_index", lambda _p, i: 0)
    monkeypatch.setattr(transcripts, "_quiet_point", lambda _p, _i, around, _r: around)

    def word(start, end, text):
        return TranscriptWord(start=start, end=end, text=text)

    def fake_span(path, *, start_seconds, on_segment=None, **_k):
        segs = []
        if start_seconds:  # the second window, cut at 900
            with_words = TranscriptSegment(start=898.5, end=906.0, text="so then click")
            with_words["words"] = [
                word(898.5, 899.5, "so"),
                word(900.2, 901.0, "then"),
                word(901.5, 906.0, "click"),
            ]
            segs = [
                with_words,
                TranscriptSegment(start=897.0, end=901.0, text="mostly before"),
                TranscriptSegment(start=899.0, end=905.0, text="mostly after"),
            ]
        for seg in segs:
            if on_segment:
                on_segment(seg["end"], seg)
        return TranscriptResult(
            segments=segs, language="en", source_file=path, model="b"
        )

    monkeypatch.setattr(transcripts, "_transcribe_span", fake_span)
    streamed = []
    result = transcripts.transcribe_video(
        "study_P01.mp4", on_segment=lambda _e, seg: streamed.append(seg)
    )
    assert result is not None
    assert [(s["start"], s["text"]) for s in result["segments"]] == [
        (900.2, "then click"),
        (899.0, "mostly after"),
    ]
    assert streamed == result["segments"]
