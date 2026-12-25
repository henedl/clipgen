"""PP-OCR text reading on onnxruntime: DB text detection, CTC recognition.

A port of the RapidOCR 3.9.2 pipeline, tuned for screen regions, so readings
differ from it: detection scales the short side up to 160 px instead of 736,
recognition reads one line at a time, and a low-scoring line is also read turned
by 180 degrees instead of asking an angle model.
Models are PP-OCR ONNX exports; a recognition model carries its character
list in the ``character`` metadata key. Pure cv2/numpy; onnxruntime loads at
engine construction.
"""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

import cv2
import numpy as np

import config

Reading = tuple[list[tuple[float, float]], str, float]

# RapidOCR's Global, Det and Rec defaults.
MIN_SIDE, MAX_SIDE = 30, 2000
PAD_MIN_HEIGHT, PAD_RATIO = 30, 8
DET_LIMIT_SIDE = 160  # RapidOCR uses 736; screen text needs far less
DET_THRESH, DET_BOX_THRESH, DET_UNCLIP, DET_MAX_CANDIDATES = 0.3, 0.5, 1.6, 1000
DET_MIN_SIZE = 3
LINE_Y_GAP = 10
REC_HEIGHT, REC_WIDTH = 48, 320
# A line turned by 180 degrees must score this much higher to win.
TURN_GAIN = 0.1


def _round32(n: float) -> int:
    return int(round(n / 32) * 32)


def _scale_side(
    img: np.ndarray, side: float, longest: bool
) -> tuple[np.ndarray, float, float]:
    """Scale the longest side down to, or the shortest up to, *side*; snaps to 32."""
    h, w = img.shape[:2]
    ratio = 1.0
    if longest and max(h, w) > side:
        ratio = side / (max(w, h))
    elif not longest and min(h, w) < side:
        ratio = side / (min(w, h))
    rh, rw = _round32(int(h * ratio)), _round32(int(w * ratio))
    if rh <= 0 or rw <= 0:
        raise ValueError("Image too small to read")
    return cv2.resize(img, (rw, rh)), h / rh, w / rw


def detect_pixels(h: int, w: int) -> int:
    """About how many pixels detection runs on for an *h* x *w* image; sets a read's memory."""
    shrink = min(1.0, MAX_SIDE / max(h, w))
    high, wide = h * shrink, w * shrink
    if min(high, wide) < MIN_SIDE:
        # Snaps to 32 px on the way up, so the short side lands there.
        up = 32 / min(high, wide)
        high, wide = high * up, wide * up
    if high <= PAD_MIN_HEIGHT or wide / high > PAD_RATIO:
        high = 2 * max(wide / PAD_RATIO, PAD_MIN_HEIGHT)
    grow = max(1.0, DET_LIMIT_SIDE / min(high, wide))
    return int(high * wide * grow * grow)


def _box_score(pred: np.ndarray, box: np.ndarray) -> float:
    """Mean probability inside the box."""
    h, w = pred.shape
    xmin = int(np.clip(np.floor(box[:, 0].min()), 0, w - 1))
    xmax = int(np.clip(np.ceil(box[:, 0].max()), 0, w - 1))
    ymin = int(np.clip(np.floor(box[:, 1].min()), 0, h - 1))
    ymax = int(np.clip(np.ceil(box[:, 1].max()), 0, h - 1))
    mask = np.zeros((ymax - ymin + 1, xmax - xmin + 1), dtype=np.uint8)
    shifted = box - np.array([xmin, ymin], dtype=box.dtype)
    cv2.fillPoly(mask, shifted.reshape(1, -1, 2).astype(np.int32), 1)
    return cv2.mean(pred[ymin : ymax + 1, xmin : xmax + 1], mask)[0]


def _order_clockwise(pts: np.ndarray) -> np.ndarray:
    by_x = pts[np.argsort(pts[:, 0]), :]
    left, right = by_x[:2], by_x[2:]
    tl, bl = left[np.argsort(left[:, 1])]
    tr, br = right[np.argsort(right[:, 1])]
    return np.array([tl, tr, br, bl], dtype=np.float32)


def _sort_lines(boxes: np.ndarray) -> np.ndarray:
    """Top-to-bottom lines (a new line past a 10 px gap), left-to-right within one."""
    if len(boxes) == 0:
        return boxes
    ys = boxes[:, 0, 1]
    order = np.argsort(ys, kind="stable")
    boxes = boxes[order]
    lines = np.concatenate([[0], np.cumsum(np.diff(ys[order]) >= LINE_Y_GAP)])
    return boxes[np.lexsort((boxes[:, 0, 0], lines))]


def _crop(img: np.ndarray, box: np.ndarray) -> np.ndarray:
    """Warp a quad upright; a tall result is turned to read sideways."""
    w = int(max(np.linalg.norm(box[0] - box[1]), np.linalg.norm(box[2] - box[3])))
    h = int(max(np.linalg.norm(box[0] - box[3]), np.linalg.norm(box[1] - box[2])))
    target = np.array([[0, 0], [w, 0], [w, h], [0, h]], dtype=np.float32)
    matrix = cv2.getPerspectiveTransform(box, target)
    out = cv2.warpPerspective(
        img, matrix, (w, h), borderMode=cv2.BORDER_REPLICATE, flags=cv2.INTER_CUBIC
    )
    if out.shape[0] / out.shape[1] >= 1.5:
        out = np.rot90(out)
    return out


def _norm(img: np.ndarray, width: int, height: int) -> np.ndarray:
    """Resize to *height* keeping aspect (capped at *width*), scale to -1..1, right-pad."""
    h, w = img.shape[:2]
    resized_w = min(width, math.ceil(height * w / float(h)))
    resized = cv2.resize(img, (resized_w, height)).astype(np.float32)
    out = np.zeros((3, height, width), dtype=np.float32)
    out[:, :, :resized_w] = (resized.transpose((2, 0, 1)) / 255 - 0.5) / 0.5
    return out


class Engine:
    """Read text from a BGR (or grey) image; returns ``[(corners, text, score)]``.

    Calls keep no state on the engine, so threads may share one.
    """

    def __init__(self, det: Path, rec: Path, threads: int, min_score: float) -> None:
        ort = config.load_onnxruntime()

        opts = ort.SessionOptions()
        opts.log_severity_level = 4
        opts.enable_cpu_mem_arena = False
        opts.graph_optimization_level = ort.GraphOptimizationLevel.ORT_ENABLE_ALL
        opts.intra_op_num_threads = threads
        # Idle threads sleep: spinning ones slow the other reads in flight.
        opts.add_session_config_entry("session.intra_op.allow_spinning", "0")

        def session(path: Path) -> Any:
            return ort.InferenceSession(
                str(path), sess_options=opts, providers=["CPUExecutionProvider"]
            )

        self.det, self.rec = session(det), session(rec)
        meta = self.rec.get_modelmeta().custom_metadata_map
        if "character" not in meta:
            raise ValueError(f"{rec.name} has no character list")
        self.chars = ["blank", *meta["character"].splitlines(), " "]
        self.min_score = min_score

    @staticmethod
    def _run(sess: Any, batch: np.ndarray) -> np.ndarray:
        return sess.run(None, {sess.get_inputs()[0].name: batch})[0]

    def __call__(self, image: np.ndarray) -> list[Reading]:
        if image.ndim == 2 or image.shape[2] == 1:
            image = cv2.cvtColor(image, cv2.COLOR_GRAY2BGR)
        elif image.shape[2] == 4:
            image = cv2.cvtColor(image, cv2.COLOR_BGRA2BGR)
        ori_h, ori_w = image.shape[:2]
        img, ratio_h, ratio_w = image, 1.0, 1.0
        if max(ori_h, ori_w) > MAX_SIDE:
            img, ratio_h, ratio_w = _scale_side(img, MAX_SIDE, longest=True)
        if min(img.shape[:2]) < MIN_SIDE:
            img, ratio_h, ratio_w = _scale_side(img, MIN_SIDE, longest=False)
        # Short or very wide images get black bands above and below.
        h, w = img.shape[:2]
        top = 0
        if h <= PAD_MIN_HEIGHT or w / h > PAD_RATIO:
            top = int(abs(max(int(w / PAD_RATIO), PAD_MIN_HEIGHT) * 2 - h) / 2)
            img = cv2.copyMakeBorder(
                img, top, top, 0, 0, cv2.BORDER_CONSTANT, value=(0, 0, 0)
            )
        boxes = self._detect(img)
        if len(boxes) == 0:
            return []
        texts = self._recognize_both_ways([_crop(img, box.copy()) for box in boxes])
        boxes[:, :, 1] -= top
        boxes[:, :, 0] *= ratio_w
        boxes[:, :, 1] *= ratio_h
        boxes = np.where(boxes < 0, 0, boxes)
        boxes[..., 0] = np.minimum(boxes[..., 0], ori_w)
        boxes[..., 1] = np.minimum(boxes[..., 1], ori_h)
        return [
            ([(float(px), float(py)) for px, py in box], text, score)
            for box, (text, score) in zip(boxes, texts, strict=True)
            if text.strip() and score >= self.min_score
        ]

    def _detect(self, img: np.ndarray) -> np.ndarray:
        """DB text boxes in *img* pixels, float32 corners, reading order."""
        src_h, src_w = img.shape[:2]
        resized, _, _ = _scale_side(img, DET_LIMIT_SIDE, longest=False)
        batch = (resized.astype(np.float32) / 127.5 - 1).transpose((2, 0, 1))
        pred = self._run(self.det, batch[np.newaxis])[0, 0]
        mask = cv2.dilate((pred > DET_THRESH).astype(np.uint8), np.ones((2, 2)))
        height, width = mask.shape
        contours, _ = cv2.findContours(
            mask * 255, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE
        )
        boxes = []
        for contour in contours[:DET_MAX_CANDIDATES]:
            center, (w, h), angle = cv2.minAreaRect(contour)
            points = cv2.boxPoints((center, (w, h), angle))
            if min(w, h) < DET_MIN_SIZE or _box_score(pred, points) < DET_BOX_THRESH:
                continue
            # The detector draws text smaller than it is.
            grow = w * h * DET_UNCLIP / (w + h)
            box = cv2.boxPoints((center, (w + grow, h + grow), angle))
            box[:, 0] = np.clip(np.round(box[:, 0] / width * src_w), 0, src_w)
            box[:, 1] = np.clip(np.round(box[:, 1] / height * src_h), 0, src_h)
            box = _order_clockwise(box.astype(np.int32))
            box[:, 0] = np.clip(box[:, 0], 0, src_w - 1).astype(np.int32)
            box[:, 1] = np.clip(box[:, 1], 0, src_h - 1).astype(np.int32)
            if (
                int(np.linalg.norm(box[0] - box[1])) <= 3
                or int(np.linalg.norm(box[0] - box[3])) <= 3
            ):
                continue
            boxes.append(box)
        return _sort_lines(np.array(boxes, dtype=np.float32))

    def _recognize_both_ways(self, crops: list[np.ndarray]) -> list[tuple[str, float]]:
        """Read each crop as it is; a low score also tries it upside down."""
        texts = self._recognize(crops)
        # Accepted: upside-down "86" confidently reads "98"; upright numbers come first.
        for i, (_text, score) in enumerate(texts):
            # Scores stop at 1, so nothing can beat a higher one by enough.
            if score < 1 - TURN_GAIN:
                [turned] = self._recognize([cv2.rotate(crops[i], cv2.ROTATE_180)])
                if turned[1] > score + TURN_GAIN:
                    texts[i] = turned
        return texts

    def _recognize(self, crops: list[np.ndarray]) -> list[tuple[str, float]]:
        """CTC-decode each crop: greedy, repeats collapsed, blanks dropped."""
        out: list[tuple[str, float]] = []
        for crop in crops:
            # One line per run: a batch pads every line to its widest.
            ratio = max(REC_WIDTH / REC_HEIGHT, crop.shape[1] / float(crop.shape[0]))
            line = _norm(crop, int(REC_HEIGHT * ratio), REC_HEIGHT)
            pred = self._run(self.rec, line[np.newaxis])[0]
            tokens, probs = pred.argmax(axis=1), pred.max(axis=1)
            keep = np.ones(len(tokens), dtype=bool)
            keep[1:] = tokens[1:] != tokens[:-1]
            keep &= tokens != 0
            confs = [round(float(c), 5) for c in probs[keep]] or [0.0]
            text = "".join(self.chars[t] for t in tokens[keep])
            out.append((text, np.mean(confs).round(5).item()))
        return out
