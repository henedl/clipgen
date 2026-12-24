"""PP-OCR text reading on onnxruntime: DB text detection, 0/180 angle check, CTC recognition.

A port of the RapidOCR 3.9.2 pipeline, tuned for screen regions, so readings
differ from it: detection scales the short side up to 160 px instead of 736,
and recognition reads one line at a time. The DB "unclip" step ports Clipper's
round-join polygon offset, which RapidOCR ran through pyclipper.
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

# RapidOCR's Global, Det, Cls and Rec defaults.
MIN_SIDE, MAX_SIDE = 30, 2000
PAD_MIN_HEIGHT, PAD_RATIO = 30, 8
DET_LIMIT_SIDE = 160  # RapidOCR uses 736; screen text needs far less
DET_THRESH, DET_BOX_THRESH, DET_UNCLIP, DET_MAX_CANDIDATES = 0.3, 0.5, 1.6, 1000
DET_MIN_SIZE = 3
LINE_Y_GAP = 10
CLS_SHAPE, CLS_THRESH = (48, 192), 0.9
REC_HEIGHT, REC_WIDTH = 48, 320
CLS_BATCH = 6
ARC_TOLERANCE = 0.25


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


def _mini_box(points: np.ndarray) -> tuple[np.ndarray, float]:
    """Corners of the min-area rectangle, ordered top-left first, and its short side."""
    rect = cv2.minAreaRect(points)
    pts = sorted(cv2.boxPoints(rect), key=lambda p: p[0])
    first, fourth = (0, 1) if pts[1][1] > pts[0][1] else (1, 0)
    second, third = (2, 3) if pts[3][1] > pts[2][1] else (3, 2)
    return np.array([pts[first], pts[second], pts[third], pts[fourth]]), min(rect[1])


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


def _clipper_round(v: float) -> int:
    return int(v - 0.5) if v < 0 else int(v + 0.5)


def _unclip(box: np.ndarray, ratio: float) -> np.ndarray:
    """Grow a quad by ``area * ratio / perimeter`` with Clipper's round-join offset.

    A line-for-line port of ClipperOffset for one closed path, as pyclipper
    runs it: integer (truncated) corners, arc tolerance 0.25, rounded output.
    It skips Clipper's closing union, which only matters below a 3 px short
    side, and the detector drops those boxes first.
    """
    x, y = box[:, 0].astype(np.float64), box[:, 1].astype(np.float64)
    area = abs(np.dot(x, np.roll(y, -1)) - np.dot(y, np.roll(x, -1))) / 2
    perimeter = float(np.sum(np.hypot(np.roll(x, -1) - x, np.roll(y, -1) - y)))
    delta = area * ratio / perimeter if perimeter else 0.0
    pts = [(int(px), int(py)) for px, py in box.tolist()]
    # Clipper drops repeated points, then orients the path so positive delta grows it.
    path = [pt for i, pt in enumerate(pts) if pt != pts[i - 1]] or pts[:1]
    signed = sum(
        (path[i - 1][0] + p[0]) * (path[i - 1][1] - p[1]) for i, p in enumerate(path)
    )
    if -signed < 0:
        path.reverse()
    n = len(path)
    if n < 3 or delta <= 0:
        return np.array(path, dtype=np.int32).reshape(-1, 1, 2)
    tol = min(ARC_TOLERANCE, delta * ARC_TOLERANCE)
    steps = min(math.pi / math.acos(1 - tol / delta), delta * math.pi)
    sin_s, cos_s = math.sin(2 * math.pi / steps), math.cos(2 * math.pi / steps)
    per_rad = steps / (2 * math.pi)
    normals = []
    for i in range(n):
        dx, dy = path[(i + 1) % n][0] - path[i][0], path[(i + 1) % n][1] - path[i][1]
        f = 1 / math.hypot(dx, dy)
        normals.append((dy * f, -dx * f))
    out: list[tuple[int, int]] = []

    def push(px: float, py: float, nx: float, ny: float) -> None:
        out.append((_clipper_round(px + nx * delta), _clipper_round(py + ny * delta)))

    k = n - 1
    for j in range(n):
        (px, py), (kx, ky), (jx, jy) = path[j], normals[k], normals[j]
        sin_a = kx * jy - jx * ky
        cos_a = kx * jx + ky * jy
        if abs(sin_a * delta) < 1.0 and cos_a > 0:
            # Clipper returns here without advancing k.
            push(px, py, kx, ky)
            continue
        sin_a = max(-1.0, min(1.0, sin_a))
        if sin_a * delta < 0:
            push(px, py, kx, ky)
            out.append((px, py))
            push(px, py, jx, jy)
        else:
            turns = max(_clipper_round(per_rad * abs(math.atan2(sin_a, cos_a))), 1)
            ax, ay = kx, ky
            for _ in range(turns):
                push(px, py, ax, ay)
                ax, ay = ax * cos_s - sin_s * ay, ax * sin_s + ay * cos_s
            push(px, py, jx, jy)
        k = j
    return np.array(out, dtype=np.int32).reshape(-1, 1, 2)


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

    def __init__(
        self, det: Path, cls: Path, rec: Path, threads: int, min_score: float
    ) -> None:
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

        self.det, self.cls, self.rec = session(det), session(cls), session(rec)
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
        crops = self._turn_upside_down([_crop(img, box.copy()) for box in boxes])
        texts = self._recognize(crops)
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
            points, side = _mini_box(contour)
            if (
                side < DET_MIN_SIZE
                or _box_score(pred, points.reshape(-1, 2)) < DET_BOX_THRESH
            ):
                continue
            box, side = _mini_box(_unclip(points, DET_UNCLIP))
            if side < DET_MIN_SIZE + 2:
                continue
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

    def _turn_upside_down(self, crops: list[np.ndarray]) -> list[np.ndarray]:
        """Rotate crops the angle model reads as 180 degrees."""
        height, width = CLS_SHAPE
        order = np.argsort([c.shape[1] / float(c.shape[0]) for c in crops])
        for start in range(0, len(crops), CLS_BATCH):
            idx = order[start : start + CLS_BATCH]
            batch = np.stack([_norm(crops[i], width, height) for i in idx])
            probs = self._run(self.cls, batch)
            for i, p in zip(idx, probs, strict=True):
                if int(p.argmax()) == 1 and p.max() > CLS_THRESH:
                    crops[i] = cv2.rotate(crops[i], cv2.ROTATE_180)
        return crops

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
