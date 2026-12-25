from concurrent.futures import ThreadPoolExecutor

import numpy as np
import pytest

import ocr_engine
import screenspace_ocr


@pytest.mark.parametrize(
    ("box", "expected"),
    [
        # Reference outputs from pyclipper + cv2.minAreaRect, as RapidOCR ran them.
        (
            [
                [197.957275, 441.977203],
                [430.887266, 441.977203],
                [430.887266, 456.264435],
                [197.957275, 456.264435],
            ],
            [[186.0, 430.0], [441.0, 430.0], [441.0, 467.0], [186.0, 467.0]],
        ),
        (
            [
                [144.788330, 460.554443],
                [159.925563, 413.475647],
                [162.376317, 414.263617],
                [147.239071, 461.342406],
            ],
            [
                [141.211, 461.472],
                [157.567, 410.223],
                [164.789, 412.528],
                [148.433, 463.776],
            ],
        ),
        (
            [
                [194.111846, 149.417176],
                [278.221832, 144.574157],
                [279.143737, 160.584930],
                [195.033752, 165.427947],
            ],
            [
                [182.324, 138.635],
                [288.412, 132.321],
                [290.676, 170.365],
                [184.588, 176.679],
            ],
        ),
    ],
)
def test_unclip_matches_pyclipper(box, expected):
    grown = ocr_engine._unclip(np.array(box, dtype=np.float32), ocr_engine.DET_UNCLIP)
    corners, _side = ocr_engine._mini_box(grown)
    assert np.allclose(corners, expected, atol=1e-3)


def test_lines_sort_top_to_bottom_then_left_to_right():
    def box(x, y):
        return [[x, y], [x + 10, y], [x + 10, y + 5], [x, y + 5]]

    boxes = np.array(
        [box(50, 40), box(80, 3), box(10, 0), box(5, 42)], dtype=np.float32
    )
    ordered = ocr_engine._sort_lines(boxes)
    assert [tuple(b[0]) for b in ordered] == [(10, 0), (80, 3), (5, 42), (50, 40)]


@pytest.mark.parametrize(
    ("height", "width", "expected"),
    [
        (60, 170, (160, 448)),  # small HUD crop scales up
        (100, 400, (160, 640)),
        (400, 600, (384, 608)),  # larger regions stay near their own size
        (1080, 1920, (1088, 1920)),
    ],
)
def test_detection_input_stays_near_the_crop_size(height, width, expected):
    engine = object.__new__(ocr_engine.Engine)
    engine.det = "det"
    seen = []

    def run(sess, batch):
        seen.append(batch)
        return np.zeros((1, 1, *batch.shape[2:]), dtype=np.float32)

    engine._run = run
    image = np.zeros((height, width, 3), np.uint8)
    image[:, :, 2] = 255
    assert len(engine._detect(image)) == 0
    [batch] = seen
    assert batch.shape == (1, 3, *expected)
    assert batch.dtype == np.float32
    assert (batch[0, 0].max(), batch[0, 2].min()) == (-1.0, 1.0)


@pytest.mark.parametrize(
    ("height", "width"),
    [
        (60, 260),
        (60, 180),
        (70, 800),
        (40, 1900),
        (20, 100),
        (12, 1800),
        (760, 1320),
        (900, 60),
    ]
    + [(1080, 1920), (2160, 3840), (1440, 3440), (3000, 3000)],
)
def test_detect_pixels_matches_what_detection_gets(height, width):
    engine = object.__new__(ocr_engine.Engine)
    engine.det = "det"
    seen = []

    def run(sess, batch):
        seen.append(batch.shape[2] * batch.shape[3])
        return np.zeros((1, 1, *batch.shape[2:]), dtype=np.float32)

    engine._run = run
    assert engine(np.zeros((height, width, 3), np.uint8)) == []
    # Detection snaps each side to 32 px, which the estimate leaves out.
    assert ocr_engine.detect_pixels(height, width) == pytest.approx(seen[0], rel=0.15)


def _engine_with_rec(preds):
    engine = object.__new__(ocr_engine.Engine)
    engine.chars = ["blank", "a", "b", "1", " "]
    engine.rec = "rec"
    engine._run = lambda sess, batch: preds[: len(batch)]
    return engine


def test_recognition_collapses_repeats_and_drops_blanks():
    steps = [(1, 0.9), (1, 0.8), (0, 0.99), (1, 0.7), (2, 0.6), (0, 0.5), (3, 0.95)]
    preds = np.full((1, len(steps), 5), 0.01, dtype=np.float32)
    for t, (token, prob) in enumerate(steps):
        preds[0, t, token] = prob
    engine = _engine_with_rec(preds)
    [(text, score)] = engine._recognize([np.zeros((48, 100, 3), np.uint8)])
    assert text == "aab1"
    assert score == pytest.approx(np.mean([0.9, 0.7, 0.6, 0.95]), abs=1e-5)


def test_recognition_of_nothing_scores_zero():
    preds = np.zeros((1, 4, 5), dtype=np.float32)
    preds[0, :, 0] = 1.0
    engine = _engine_with_rec(preds)
    assert engine._recognize([np.zeros((48, 60, 3), np.uint8)]) == [("", 0.0)]


@pytest.mark.parametrize(
    ("upright", "turned", "expected"),
    [
        (("90%", 0.95), None, "90%"),  # confident: never read twice
        (("ab", 0.6), ("ba", 0.8), "ba"),
        (("ab", 0.6), ("ba", 0.65), "ab"),
    ],
)
def test_only_a_clearly_better_turned_reading_wins(upright, turned, expected):
    engine = object.__new__(ocr_engine.Engine)
    readings = [r for r in (upright, turned) if r]
    # Dark top row, so a turned crop is told apart by its first pixel.
    crop = np.full((48, 100, 3), 255, np.uint8)
    crop[0] = 0
    engine._recognize = lambda crops: [readings[int(c[0, 0, 0] == 255)] for c in crops]
    [(text, _score)] = engine._recognize_both_ways([crop])
    assert text == expected


def _models_present() -> bool:
    try:
        for name in ("det", "default_rec"):
            screenspace_ocr._vendored_model(name)
    except FileNotFoundError:
        return False
    return True


@pytest.mark.skipif(not _models_present(), reason="run build/fetch_binaries.py")
def test_reads_rendered_text_upright_and_upside_down():
    import cv2

    img = np.full((60, 320, 3), 255, np.uint8)
    cv2.putText(
        img, "Score 1234", (10, 42), cv2.FONT_HERSHEY_SIMPLEX, 1.2, (0, 0, 0), 2
    )
    engine = screenspace_ocr._build_ocr_reader("default")
    for image in (img, cv2.rotate(img, cv2.ROTATE_180)):
        readings = engine(image)
        words = " ".join(text for _box, text, _conf in readings).split()
        assert sorted(words) == ["1234", "Score"]
        for box, _text, conf in readings:
            assert conf > 0.9
            assert all(isinstance(v, float) for point in box for v in point)


@pytest.mark.skipif(not _models_present(), reason="run build/fetch_binaries.py")
def test_short_numbers_stay_upright_and_sideways_labels_read():
    import cv2
    from PIL import Image, ImageDraw, ImageFont

    engine = screenspace_ocr._build_ocr_reader("default")

    def read(text, size, width, turn=None):
        img = Image.new("RGB", (width, 60), (235, 235, 235))
        font = ImageFont.load_default(size=size)
        ImageDraw.Draw(img).text((12, 10), text, font=font, fill=(20, 20, 20))
        pixels = np.array(img)
        if turn is not None:
            pixels = cv2.rotate(pixels, turn)
        return [found for _box, found, _conf in engine(pixels)]

    # The angle model turned both of these over at this size.
    for number in ("90%", "0:09"):
        assert read(number, 36, 120) == [number]
    for turn in (cv2.ROTATE_90_COUNTERCLOCKWISE, cv2.ROTATE_90_CLOCKWISE):
        assert read("Revenue (USD)", 32, 300, turn) == ["Revenue (USD)"]


@pytest.mark.skipif(not _models_present(), reason="run build/fetch_binaries.py")
def test_reads_at_once_match_reads_one_by_one():
    """Text, boxes and scores, to the last digit, from one shared engine."""
    import cv2

    rng = np.random.default_rng(0)
    images = []
    for i in range(24):
        noise = rng.integers(0, 90, (12, 40, 3), np.uint8)
        img = cv2.resize(noise, (320 + 40 * (i % 4), 60 + 50 * (i % 3)))
        at = (10, 42)
        cv2.putText(
            img, f"Score {i * 37}", at, cv2.FONT_HERSHEY_SIMPLEX, 1.2, (255,) * 3, 2
        )
        images.append(img)
    engine = screenspace_ocr._build_ocr_reader("default")
    one_by_one = [engine(img) for img in images]
    assert all(one_by_one)
    with ThreadPoolExecutor(8) as pool:
        for _ in range(3):
            assert list(pool.map(engine, images)) == one_by_one
