"""Tests for OCR text/number scanning and confidence scoring."""

from typing import Any

import numpy as np
import pytest

import config
import screenspace
import screenspace_frames
import screenspace_ocr
import screenspace_scans


@pytest.fixture(autouse=True)
def _reset_ocr_engine(monkeypatch):
    """Drop the shared engine around each test, so a fake never leaks.

    One read at a time, for fakes that count or order their calls.
    """
    monkeypatch.setattr(config, "SCREENSPACE_OCR_READS", 1)
    screenspace_ocr._ocr_engines.clear()
    yield
    screenspace_ocr._ocr_engines.clear()


# The bbox every fake detection carries; scorers ignore it, the mask filter
# consumes it as four (x, y) points.
_BOX = [(0, 0), (10, 0), (10, 10), (0, 10)]


class _FakeEngine:
    """OCR engine stub: a callable returning ``(bbox, text, conf)`` readings.

    Empty by default (detects nothing). ``on_call`` lets input-inspecting tests
    capture the pixels handed to the engine.
    """

    def __init__(self, readings=(), on_call=None):
        self._readings = list(readings)
        self._on_call = on_call

    def __call__(self, pixels):
        if self._on_call is not None:
            self._on_call(pixels)
        return list(self._readings)


class TestOcrPreprocess:
    def test_small_roi_upscaled(self):
        """Crops shorter than the min height are upscaled, preserving aspect."""
        small = np.full((20, 120, 3), 128, dtype=np.uint8)
        out = screenspace._preprocess_for_ocr(small)
        assert out.shape[0] >= 60
        # Aspect ratio preserved (6:1 → width scales with height).
        assert out.shape[1] >= 360

    def test_large_roi_size_unchanged(self):
        """Crops already tall enough are not resized."""
        large = np.full((200, 500, 3), 128, dtype=np.uint8)
        out = screenspace._preprocess_for_ocr(large)
        assert out.shape[0] == 200
        assert out.shape[1] == 500

    def test_clahe_increases_contrast(self):
        """CLAHE stretches a low-contrast crop, raising pixel variance."""
        base = np.random.RandomState(0).randint(100, 116, (60, 120)).astype(np.uint8)
        lowc = np.stack([base, base, base], axis=-1)  # equal channels → true gray
        out = screenspace._preprocess_for_ocr(lowc)
        in_var = float(np.var(lowc[:, :, 0]))
        out_var = float(np.var(out[:, :, 0]))
        assert out_var > in_var

    def test_returns_three_channels(self):
        small = np.full((20, 120, 3), 128, dtype=np.uint8)
        out = screenspace._preprocess_for_ocr(small)
        assert out.ndim == 3 and out.shape[2] == 3

    def test_empty_region_returned_unchanged(self):
        empty = np.zeros((0, 10, 3), dtype=np.uint8)
        out = screenspace._preprocess_for_ocr(empty)
        assert out.shape[0] == 0

    def test_scan_text_preprocess_enlarges_ocr_input(self, monkeypatch):
        """ocr_preprocess=True feeds an upscaled crop to the OCR reader."""
        frame = np.full((20, 120, 3), 128, dtype=np.uint8)
        seen: dict[str, int] = {}

        monkeypatch.setattr(
            screenspace_ocr,
            "_build_ocr_reader",
            lambda _m: _FakeEngine(on_call=lambda px: seen.update(h=px.shape[0])),
        )
        monkeypatch.setattr(
            screenspace_frames, "_probe_video_meta", lambda p: (30.0, 1.0)
        )
        monkeypatch.setattr(
            screenspace_scans,
            "scan_video_frames",
            lambda v, r, i, cb, **k: cb(0.0, frame),
        )

        screenspace.scan_text(
            "/fake.mp4",
            {"x": 0, "y": 0, "w": 120, "h": 20},
            search_string="x",
            ocr_preprocess=True,
        )
        assert seen["h"] >= 60

    def test_scan_text_no_preprocess_keeps_native_size(self, monkeypatch):
        """Default (ocr_preprocess=False) passes the raw crop to the reader."""
        frame = np.full((20, 120, 3), 128, dtype=np.uint8)
        seen: dict[str, int] = {}

        monkeypatch.setattr(
            screenspace_ocr,
            "_build_ocr_reader",
            lambda _m: _FakeEngine(on_call=lambda px: seen.update(h=px.shape[0])),
        )
        monkeypatch.setattr(
            screenspace_frames, "_probe_video_meta", lambda p: (30.0, 1.0)
        )
        monkeypatch.setattr(
            screenspace_scans,
            "scan_video_frames",
            lambda v, r, i, cb, **k: cb(0.0, frame),
        )

        screenspace.scan_text(
            "/fake.mp4",
            {"x": 0, "y": 0, "w": 120, "h": 20},
            search_string="x",
            ocr_preprocess=False,
        )
        assert seen["h"] == 20


class TestScanText:
    def test_require_consecutive(self, monkeypatch):
        """require_consecutive=N coalesces N consecutive matches into one median event."""
        # Distinct fills so the static-frame-skip never fires between frames.
        frames = [np.full((20, 60, 3), v, dtype=np.uint8) for v in (40, 90, 140)]

        monkeypatch.setattr(
            screenspace_ocr,
            "_build_ocr_reader",
            lambda _m: _FakeEngine([(_BOX, "hello", 0.9)]),
        )
        monkeypatch.setattr(
            screenspace_frames, "_probe_video_meta", lambda p: (30.0, 1.0)
        )

        def fake_scan(video_path, region, interval, callback, **kwargs):
            for i, frame in enumerate(frames):
                callback(float(i), frame)

        monkeypatch.setattr(screenspace_scans, "scan_video_frames", fake_scan)

        region = {"x": 0, "y": 0, "w": 60, "h": 20}

        # Default (require_consecutive=1): one event per matching frame.
        default = screenspace.scan_text(
            "/fake.mp4", region, search_string="hello", fuzzy_threshold=0.8
        )
        assert len(default) == 3

        # require_consecutive=3: a single event stamped with the median timestamp.
        coalesced = screenspace.scan_text(
            "/fake.mp4",
            region,
            search_string="hello",
            fuzzy_threshold=0.8,
            require_consecutive=3,
        )
        assert len(coalesced) == 1
        assert coalesced[0]["timestamp"] == 1.0  # median([0.0, 1.0, 2.0])

    def test_require_consecutive_survives_static_frames(self, monkeypatch):
        """Static (skipped) frames carry an active run forward instead of starving it.

        The first frame matches and is OCR'd; the next two are identical to it,
        so the static-frame-skip drops them before OCR. Carry-over keeps the
        require_consecutive=3 run alive, so one event still emits (the old
        behavior would have stalled at one push and emitted nothing)."""
        base = np.full((20, 60, 3), 40, dtype=np.uint8)
        frames = [base, base.copy(), base.copy()]  # identical → static-skip fires

        reads = {"n": 0}

        monkeypatch.setattr(
            screenspace_ocr,
            "_build_ocr_reader",
            lambda _m: _FakeEngine(
                [(_BOX, "hello", 0.9)],
                on_call=lambda _px: reads.update(n=reads["n"] + 1),
            ),
        )
        monkeypatch.setattr(
            screenspace_frames, "_probe_video_meta", lambda p: (30.0, 1.0)
        )

        def fake_scan(video_path, region, interval, callback, **kwargs):
            for i, frame in enumerate(frames):
                callback(float(i), frame)

        monkeypatch.setattr(screenspace_scans, "scan_video_frames", fake_scan)

        region = {"x": 0, "y": 0, "w": 60, "h": 20}
        out = screenspace.scan_text(
            "/fake.mp4",
            region,
            search_string="hello",
            fuzzy_threshold=0.8,
            require_consecutive=3,
        )
        assert reads["n"] == 1  # frames 2 & 3 were skipped as static (no OCR)
        assert len(out) == 1
        assert out[0]["timestamp"] == 1.0  # median([0, 1, 2]) across carried frames


def test_scans_pass_their_options_on(monkeypatch):
    calls = []
    monkeypatch.setattr(
        screenspace_scans, "_run_ocr_scan", lambda *_a, **kw: calls.append(kw) or []
    )
    shared: dict[str, Any] = {
        "ocr_preprocess": True,
        "require_consecutive": 3,
        "languages": ["ja"],
        "start_seconds": 1.0,
        "end_seconds": 9.0,
    }
    region = {"x": 0, "y": 0, "w": 60, "h": 20}
    text: dict[str, Any] = {"ocr_confidence_threshold": 0.0, "ocr_normalize": "digits"}
    numbers: dict[str, Any] = {"range_min": 1, "range_max": 5, "integers_only": True}
    screenspace.scan_text("/v.mp4", region, "hi", **text, **shared)
    screenspace.scan_numbers("/v.mp4", region, "range", 2, **numbers, **shared)
    for call in calls:
        assert {key: call[key] for key in shared} == shared
    default_fuzzy = config.SCREENSPACE_OCR_FUZZY_THRESHOLD
    assert [(call["scorer"], call["params"]) for call in calls] == [
        (
            screenspace._score_text_readings,
            {"search_string": "hi", "fuzzy_threshold": default_fuzzy, **text},
        ),
        (
            screenspace._score_numbers_readings,
            {
                "operator": "range",
                "target_value": 2,
                "ocr_confidence_threshold": config.SCREENSPACE_OCR_MIN_CONFIDENCE,
                **numbers,
            },
        ),
    ]


class TestConsecutiveBuffer:
    def test_n1_emits_immediately(self):
        buf = screenspace._ConsecutiveBuffer(1)
        out = buf.push(5.0, {"timestamp": 5.0, "magnitude": 0.4})
        assert out is not None
        assert out["timestamp"] == 5.0
        assert out["magnitude"] == 0.4

    def test_emits_after_n_with_median_ts(self):
        buf = screenspace._ConsecutiveBuffer(3)
        assert buf.push(10.0, {"timestamp": 10.0, "v": "a"}) is None
        assert buf.push(12.0, {"timestamp": 12.0, "v": "b"}) is None
        out = buf.push(20.0, {"timestamp": 20.0, "v": "c"})
        assert out is not None
        assert out["timestamp"] == 12.0  # median([10, 12, 20])
        assert out["v"] == "b"  # middle frame's payload

    def test_miss_clears(self):
        buf = screenspace._ConsecutiveBuffer(3)
        assert buf.push(0.0, {"timestamp": 0.0}) is None
        assert buf.push(1.0, {"timestamp": 1.0}) is None
        buf.reset()
        # Only two matches accumulate after the reset, so nothing emits.
        assert buf.push(2.0, {"timestamp": 2.0}) is None
        assert buf.push(3.0, {"timestamp": 3.0}) is None

    def test_size_floor_of_one(self):
        # 0 / negative sizes clamp to 1 (passthrough behavior).
        buf = screenspace._ConsecutiveBuffer(0)
        assert buf.push(7.0, {"timestamp": 7.0}) is not None

    def test_carry_continues_active_run(self):
        # A static (skipped) frame carries the last match forward so the run
        # still reaches the threshold on stable content.
        buf = screenspace._ConsecutiveBuffer(3)
        assert buf.push(0.0, {"timestamp": 0.0, "text_found": "Save"}) is None
        assert buf.carry(1.0) is None  # static frame #1
        out = buf.carry(2.0)  # static frame #2 completes the run
        assert out is not None
        assert out["text_found"] == "Save"
        assert out["timestamp"] == 1.0  # median([0, 1, 2])

    def test_carry_noop_when_no_active_run(self):
        # Nothing to carry before any match has been pushed.
        buf = screenspace._ConsecutiveBuffer(3)
        assert buf.carry(5.0) is None

    def test_carry_noop_for_size_one(self):
        # size==1 emits and resets on every push, so no run is ever active to
        # carry — keeps the legacy passthrough path unchanged.
        buf = screenspace._ConsecutiveBuffer(1)
        assert buf.push(1.0, {"timestamp": 1.0}) is not None
        assert buf.carry(2.0) is None

    def test_even_size_pairs_median_with_nearest_frame(self):
        # Even runs interpolate the median between two frames; the payload comes
        # from the nearer real frame, not an arbitrary upper-middle one.
        buf = screenspace._ConsecutiveBuffer(2)
        assert buf.push(0.0, {"timestamp": 0.0, "v": "a"}) is None
        out = buf.push(4.0, {"timestamp": 4.0, "v": "b"})
        assert out is not None
        assert out["timestamp"] == 2.0  # median([0, 4])
        assert out["v"] in ("a", "b")  # nearest real frame to the median


class TestScanNumbers:
    def test_unknown_operator_raises(self):
        with pytest.raises(ValueError, match="Unknown.*operator"):
            screenspace.scan_numbers(
                "/nonexistent.mp4",
                {"x": 0, "y": 0, "w": 10, "h": 10},
                operator="invalid",
                target_value=100,
            )

    def test_valid_operators_accepted(self, monkeypatch):
        # scan_numbers builds the OCR engine before opening the video, so a
        # missing-video test would otherwise load the real OCR models.
        # Stub it out to stay fast and offline.
        monkeypatch.setattr(
            screenspace_ocr, "_build_ocr_reader", lambda _m: _FakeEngine()
        )
        for op in ("eq", "gt", "lt", "gte", "lte", "range"):
            # Should not raise ValueError -- returns [] because video doesn't exist
            result = screenspace.scan_numbers(
                "/nonexistent.mp4",
                {"x": 0, "y": 0, "w": 10, "h": 10},
                operator=op,
                target_value=100,
                range_min=0,
                range_max=200,
            )
            assert result == []

    def test_dispatch_unknown_type_raises(self):
        worker = screenspace.ScreenspaceWorker()
        task = screenspace.create_task(
            "bogus",
            "P01",
            "s.mp4",
            ["/v.mp4"],
            "r",
            {"x": 0, "y": 0, "w": 1, "h": 1},
        )
        with pytest.raises(ValueError, match="Unknown task type"):
            worker._dispatch(task, lambda p: None, lambda: False)

    @pytest.mark.parametrize("threshold", [-0.1, 1.1])
    def test_invalid_ocr_confidence_threshold_raises(self, monkeypatch, threshold):
        monkeypatch.setattr(
            screenspace_frames, "_probe_video_meta", lambda p: (30.0, 1.0)
        )
        with pytest.raises(ValueError, match="ocr_confidence_threshold"):
            screenspace.scan_numbers(
                "/fake.mp4",
                {"x": 0, "y": 0, "w": 60, "h": 20},
                operator="gte",
                target_value=5,
                ocr_confidence_threshold=threshold,
            )


# ---------------------------------------------------------------------------
# Flow grid and heatmap visualization
# ---------------------------------------------------------------------------


class TestExtractConfidence:
    def test_color(self):
        assert screenspace._extract_confidence("color", {"_confidence": 0.8}) == 0.8

    def test_change(self):
        assert screenspace._extract_confidence("change", {"magnitude": 0.5}) == 0.5

    def test_similarity(self):
        assert screenspace._extract_confidence("similarity", {"score": 0.95}) == 0.95

    def test_numbers(self):
        assert screenspace._extract_confidence("numbers", {}) == 1.0

    def test_numbers_uses_ocr_conf(self):
        assert screenspace._extract_confidence("numbers", {"confidence": 0.42}) == 0.42

    def test_multitool(self):
        assert (
            screenspace._extract_confidence("multitool", {"min_confidence": 0.7}) == 0.7
        )

    def test_inactivity_short(self):
        assert screenspace._extract_confidence("inactivity", {"duration": 3.0}) == 0.1

    def test_inactivity_per_frame_confidence(self):
        assert (
            screenspace._extract_confidence(
                "inactivity", {"distance": 2, "_confidence": 0.8}
            )
            == 0.8
        )

    def test_inactivity_capped(self):
        assert screenspace._extract_confidence("inactivity", {"duration": 60.0}) == 1.0

    def test_boundary_per_frame_confidence(self):
        assert (
            screenspace._extract_confidence(
                "boundary", {"distance": 20, "_confidence": 0.43}
            )
            == 0.43
        )

    def test_boundary_from_distance(self):
        # Fallback when _confidence is absent: (distance - threshold) / threshold,
        # clamped to [0, 1] against the default threshold (14).
        assert screenspace._extract_confidence("boundary", {"distance": 28}) == 1.0
        assert screenspace._extract_confidence("boundary", {"distance": 21}) == 0.5
        assert screenspace._extract_confidence("boundary", {"distance": 10}) == 0.0

    def test_unknown_type(self):
        assert screenspace._extract_confidence("bogus", {}) == 1.0


class TestScoreOcrReadings:
    def test_text_best_ratio_among_clearing_readings(self):
        readings = [
            (None, "hello", 0.9),
            (None, "xxxxx", 0.95),
            (None, "hello", 0.2),  # below the conf floor -> ignored
        ]
        params = {
            "search_string": "hello",
            "fuzzy_threshold": 0.8,
            "ocr_confidence_threshold": 0.5,
        }
        passed, detail = screenspace._score_text_readings(readings, params)
        assert passed is True
        assert detail["fuzzy_ratio"] == 1.0
        assert detail["text_found"] == "hello"

    def test_text_no_clearing_reading_scores_zero(self):
        readings = [(None, "hello", 0.2)]
        params = {
            "search_string": "hello",
            "fuzzy_threshold": 0.8,
            "ocr_confidence_threshold": 0.5,
        }
        passed, detail = screenspace._score_text_readings(readings, params)
        assert passed is False
        assert detail["fuzzy_ratio"] == 0.0
        assert detail["text_found"] == ""

    @pytest.mark.parametrize(
        ("read", "search", "modes"),
        [
            ("l00", "100", {"digits", "letters"}),
            ("5top", "stop", {"digits", "letters"}),
            ("1n", "in", {"digits"}),  # letters turns 1 into l, never i
        ],
    )
    def test_look_alikes_match_only_when_folded(self, read, search, modes):
        params = {"search_string": search, "fuzzy_threshold": 0.9}
        for mode in ("off", "digits", "letters"):
            passed, detail = screenspace._score_text_readings(
                [(None, read, 0.9)], {**params, "ocr_normalize": mode}
            )
            assert passed is (mode in modes)
            assert detail["text_found"] == read

    def test_numbers_matching_conf_is_scalar_operator_is_polarity(self):
        readings = [(None, "5", 0.9), (None, "99", 0.6)]
        params = {
            "operator": "gte",
            "target_value": 50,
            "ocr_confidence_threshold": 0.5,
        }
        passed, detail = screenspace._score_numbers_readings(readings, params)
        # Scalar = best OCR confidence among readings satisfying the operator.
        assert detail["confidence"] == 0.6
        assert passed is True
        assert detail["number_found"] == 99.0

    def test_numbers_no_operator_match(self):
        readings = [(None, "5", 0.9)]
        params = {
            "operator": "gte",
            "target_value": 50,
            "ocr_confidence_threshold": 0.5,
        }
        passed, detail = screenspace._score_numbers_readings(readings, params)
        assert passed is False
        assert detail["confidence"] == 0.0
        assert "number_found" not in detail

    def test_numbers_low_confidence_operator_match_still_scores(self):
        readings = [(None, "99", 0.4)]
        params = {
            "operator": "gte",
            "target_value": 50,
            "ocr_confidence_threshold": 0.5,
        }
        passed, detail = screenspace._score_numbers_readings(readings, params)
        assert passed is False
        assert detail["confidence"] == 0.4
        assert detail["number_found"] == 99.0

    def test_numbers_integers_only_is_a_scoring_filter(self):
        readings = [(None, "3.5", 0.9), (None, "-12", 0.9), (None, "1,234", 0.8)]
        params = {
            "operator": "gt",
            "target_value": 0,
            "ocr_confidence_threshold": 0.5,
            "integers_only": True,
        }
        passed, detail = screenspace._score_numbers_readings(readings, params)
        assert passed is True
        assert detail["number_found"] == 1234.0  # 3.5 and -12 rejected outright


class TestFuzzyMatchRatio:
    def test_search_inside_whole_line_reading_is_full_match(self):
        # PP-OCR's detector returns whole chat lines; a single-word search must
        # match a line containing it (plain two-string ratio scored ~0.4 here
        # and silently killed every chatbox search — the WoW regression).
        readings = [(None, "Your Stamina increases by 1.", 0.98)]
        params = {"search_string": "Stamina", "fuzzy_threshold": 0.75}
        passed, detail = screenspace._score_text_readings(readings, params)
        assert passed is True
        assert detail["fuzzy_ratio"] == 1.0
        assert detail["text_found"] == "Your Stamina increases by 1."

    def test_windowed_match_tolerates_misreads(self):
        # "Derense" for "Defense" — one glyph off inside a long line still
        # clears a moderate threshold via the best same-length window.
        readings = [(None, "Your skill in Derense has increased to 18.", 0.97)]
        params = {"search_string": "Defense", "fuzzy_threshold": 0.75}
        passed, detail = screenspace._score_text_readings(readings, params)
        assert passed is True
        assert detail["fuzzy_ratio"] >= 0.8

    def test_search_longer_than_reading_uses_plain_ratio(self):
        readings = [(None, "Save", 0.9)]
        params = {"search_string": "Save changes now?", "fuzzy_threshold": 0.9}
        passed, detail = screenspace._score_text_readings(readings, params)
        assert passed is False
        assert detail["fuzzy_ratio"] < 0.5

    def test_empty_search_never_matches_via_windowing(self):
        # An empty needle must not degenerate into ratio("", "") == 1.0.
        assert screenspace_ocr._fuzzy_match_ratio("", "anything") == 0.0

    @pytest.mark.parametrize(
        ("search", "read"),
        [
            ("¡Sí", "Sí!"),
            ("¡Hola", "iHola, amigo!"),
            ("„Ja", 'Ja"'),
            ("¡Hola", "¡Hola"),
        ],
    )
    def test_search_ignores_marks_ocr_cannot_read(self, search, read):
        params = {"search_string": search}
        passed, detail = screenspace._score_text_readings([(None, read, 0.99)], params)
        assert passed and detail["fuzzy_ratio"] == 1.0

    def test_search_of_only_such_marks_matches_nothing_else(self):
        params = {"search_string": "¡"}
        passed, _ = screenspace._score_text_readings([(None, "Hola", 0.99)], params)
        assert passed is False

    def test_unrelated_text_still_scores_low(self):
        readings = [(None, "You loot 2 Copper", 0.99)]
        params = {"search_string": "Ironforge", "fuzzy_threshold": 0.75}
        passed, detail = screenspace._score_text_readings(readings, params)
        assert passed is False
        assert detail["fuzzy_ratio"] < 0.6


class TestResolveOcrModel:
    def test_language_table(self):
        assert screenspace._resolve_ocr_model(None) == "default"
        for lang in ("en", "zh", "es", "fr", "de", "ja"):
            assert screenspace._resolve_ocr_model([lang]) == "default"
        assert screenspace._resolve_ocr_model(["ko"]) == "korean"

    @pytest.mark.parametrize(
        ("langs", "model"),
        [
            (["en", "ja"], "default"),
            (["zh", "de", "ja"], "default"),
            (["fr", "es", "de"], "default"),
            (["en", "ko"], "korean"),
        ],
    )
    def test_mix_one_model_can_read(self, langs, model):
        assert screenspace._resolve_ocr_model(langs) == model
        assert screenspace._resolve_ocr_model(langs[::-1]) == model

    @pytest.mark.parametrize("other", ["ja", "zh", "de", "fr", "es"])
    def test_korean_mixes_only_with_english(self, other):
        with pytest.raises(ValueError, match="Korean can only") as refused:
            screenspace._resolve_ocr_model(["en", "ko", other])
        assert len(str(refused.value).split()) <= 10

    def test_unknown_language_raises(self):
        with pytest.raises(ValueError, match="Unsupported"):
            screenspace._resolve_ocr_model(["ch_sim"])


class TestIconReadings:
    CROP = np.zeros((20, 60, 3), dtype=np.uint8)

    @staticmethod
    def _fake_reads(monkeypatch, *texts):
        engine = _FakeEngine([(_BOX, text, 0.9) for text in texts])
        monkeypatch.setattr(screenspace_ocr, "_build_ocr_reader", lambda _m: engine)

    @pytest.mark.parametrize(
        ("text", "kept"),
        [
            ("自", False),
            ("スタート", False),
            ("自 十", False),
            ("十 +", False),
            ("金 1234", True),
            ("王伟: hello", True),
            ("Café", True),
            ("†", True),
        ],
    )
    def test_lone_characters_dropped(self, monkeypatch, text, kept):
        self._fake_reads(monkeypatch, text)
        readings = screenspace_ocr._ocr_region_readings(self.CROP)
        assert [r[1] for r in readings] == ([text] if kept else [])

    @pytest.mark.parametrize(
        ("langs", "kept"),
        [
            (["en"], False),
            (["es"], False),
            (["fr"], False),
            (["de"], False),
            (["en", "fr"], False),
            (["zh"], True),
            (["ja"], True),
            (["en", "ja"], True),
            (["ko"], True),
        ],
    )
    def test_only_western_languages_filter(self, monkeypatch, langs, kept):
        self._fake_reads(monkeypatch, "自")
        readings = screenspace_ocr._ocr_region_readings(self.CROP, languages=langs)
        assert bool(readings) is kept

    def test_numbers_keep_their_value(self, monkeypatch):
        self._fake_reads(monkeypatch, "自", "金 1234")
        region = {"x": 0, "y": 0, "w": 60, "h": 20}
        params = {"operator": "eq", "target_value": 1234}
        tool = screenspace.TOOLS["numbers"]
        readout = tool.explain_frame(self.CROP, region, params, {})
        assert [(r["text"], r["value"]) for r in readout["readings"]] == [
            ("金 1234", 1234.0)
        ]

    def test_chinese_search_still_matches(self, monkeypatch):
        self._fake_reads(monkeypatch, "开始")
        monkeypatch.setattr(
            screenspace_frames, "_probe_video_meta", lambda p: (30.0, 1.0)
        )
        monkeypatch.setattr(
            screenspace_scans,
            "scan_video_frames",
            lambda v, r, i, cb, **k: cb(0.0, self.CROP),
        )
        region = {"x": 0, "y": 0, "w": 60, "h": 20}
        found = screenspace.scan_text("/v.mp4", region, search_string="开始")
        assert [r["text_found"] for r in found] == ["开始"]
        step = {"type": "text", "search_string": "开始"}
        matched, _detail = screenspace.check_frame_for_tool(
            self.CROP, None, region, "text", step, {}, None
        )
        assert matched

    def test_korean_never_gains_chinese(self):
        params = {"languages": ["ko"], "search_string": "开始"}
        assert screenspace.ocr_languages(params) == ["ko"]
