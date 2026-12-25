"""Correct clipgen's text readings by hand, then score OCR settings against them.

    uv run python scripts/ocr_lab.py            # opens the page: pick, correct, score
    uv run python scripts/ocr_lab.py score --try "ocr_preprocess=true"

Samples and answers stay in ``~/clipgen-ocr-samples``. Agents read only
``~/clipgen-ocr-handover``. How-to: agents/skills/ocr-lab/SKILL.md.
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import random
import re
import shlex
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import webbrowser
from collections import Counter, defaultdict
from collections.abc import Callable
from itertools import product
from pathlib import Path
from typing import Any

import cv2
import numpy as np
from flask import Flask, Response, abort, jsonify, request, send_from_directory

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "source"))
import config
import native_dialogs
import screenspace_ocr as ocr
import video
from screenspace_frames import scan_video_frames
from screenspace_primitives import compute_phash
from screenspace_tools import TOOLS, tool_param_schema, tool_param_ui

PORT = 8097
VIDEO_SUFFIXES = {".mp4", ".mov", ".mkv", ".webm", ".m4v"}
CANDIDATES, READINGS_WANTED, PAIRS_WANTED = 12, 50, 10
ASK_FROM = 0.3  # weaker readings are not worth your time
WEAK = 0.8
TAGS = ("small", "textured", "coloured", "low contrast")

SCALE = "SCREENSPACE_CV_RESOLUTION_SCALE"
# The setting shown beside today's on the Compare step.
PAIR = f"{SCALE}=2 ocr_confidence_threshold=0.8"
TODAY = "today's settings"
TRIES = [
    "",
    *(f"ocr_confidence_threshold={v}" for v in (0.7, 0.8, 0.9)),
    "ocr_preprocess=true",
    *(f"{SCALE}={v}" for v in (1.5, 2, 3)),
    "ocr_normalize=digits",
    "ocr_normalize=letters",
    PAIR,
    "experiment=drop_cjk",
    "experiment=drop_cjk ocr_confidence_threshold=0.8",
]

CJK = re.compile("[\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff]")

Box = list[float]  # x0, y0, x1, y1
Reading = tuple[Box, str, float]
Read = Callable[[np.ndarray], list[Reading]]


def drop_short(read: Read, pixels: np.ndarray) -> list[Reading]:
    """Drop one- and two-character readings unless clipgen is very sure."""
    return [r for r in read(pixels) if len(tight(r[1])) > 2 or r[2] >= 0.95]


def drop_cjk(read: Read, pixels: np.ndarray) -> list[Reading]:
    """Remove Chinese and Japanese characters, which icons are often read as."""
    kept = ((b, CJK.sub("", text).strip(), c) for b, text, c in read(pixels))
    return [r for r in kept if r[1]]


# Add a function here, then: score --try "experiment=NAME". Boxes are fractions.
EXPERIMENTS: dict[str, Callable[[Read, np.ndarray], list[Reading]]] = {
    "drop_short": drop_short,
    "drop_cjk": drop_cjk,
}


def load_json(path: Path, default: Any) -> Any:
    return json.loads(path.read_text("utf-8")) if path.is_file() else default


def save_json(path: Path, data: Any) -> None:
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False), "utf-8")
    os.replace(tmp, path)


def load_samples(folder: Path) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    samples = load_json(folder / "samples.json", {"samples": []})["samples"]
    return samples, load_json(folder / "answers.json", {})


# ---- Reading ----


def parse_settings(text: str) -> dict[str, Any]:
    """``"a=1 B=2"`` as a dict; Text task parameters, config names, or our own."""
    schema = tool_param_schema(TOOLS["text"]) or {}
    out: dict[str, Any] = {}
    for part in shlex.split(text):
        key, _, raw = part.partition("=")
        known = key in schema["properties"] or key in ("region", "experiment")
        if not known and not (key.isupper() and hasattr(config, key)):
            raise SystemExit(f"Unknown setting: {key}")
        try:
            out[key] = json.loads(raw)
        except ValueError:
            out[key] = raw
    if out.get("experiment", "drop_short") not in EXPERIMENTS:
        raise SystemExit(f"Unknown experiment: {out['experiment']}")
    if "region" in out:
        out["region"] = [float(v) / 100 for v in str(out["region"]).split(",")]
    return out


def grab_pixels(path: Path, region: Box | None, scale: float = 1.0) -> np.ndarray:
    """A saved frame's region, cropped and scaled by clipgen's scan reader."""
    props = video.probe_video_properties(str(path)) or {}
    w, h = props["width"], props["height"]
    x, y, rw, rh = region or (0, 0, 1, 1)
    crop = {"x": round(x * w), "y": round(y * h)}
    crop |= {"w": round(rw * w), "h": round(rh * h)}
    got: list[np.ndarray] = []
    scan_video_frames(
        str(path),
        crop if region else None,
        1.0,
        lambda _ts, pixels: got.append(pixels.copy()) or False,
        duration=1.0,
        cv_scale=scale,
    )
    return got[0]


def read_frame(
    path: Path, region: Box | None, languages: list[str], settings: dict[str, Any]
) -> list[Reading]:
    """Every reading a scan would get, boxes as fractions of the whole frame."""
    region = settings.get("region", region)
    enhance = bool(settings.get("ocr_preprocess", False))
    saved = {k: getattr(config, k) for k in settings if k.isupper()}
    for key in saved:
        setattr(config, key, settings[key])

    def read(pixels: np.ndarray) -> list[Reading]:
        h, w = pixels.shape[:2]
        size = ocr._ocr_input_size(w, h) if enhance else (w, h)
        found = ocr._ocr_region_readings(
            pixels,
            languages=settings.get("languages", languages),
            preprocess=enhance,
        )
        return [(ocr._reading_box(p, size), text, float(c)) for p, text, c in found]

    try:
        pixels = grab_pixels(path, region, config.SCREENSPACE_CV_RESOLUTION_SCALE)
        name = settings.get("experiment")
        rows = EXPERIMENTS[name](read, pixels) if name else read(pixels)
    finally:
        for key, value in saved.items():
            setattr(config, key, value)
    x, y, w, h = region or (0, 0, 1, 1)
    return [
        ([x + b[0] * w, y + b[1] * h, x + b[2] * w, y + b[3] * h], text, conf)
        for b, text, conf in rows
    ]


def min_confidence(settings: dict[str, Any]) -> float:
    return ocr._effective_ocr_confidence_threshold(
        settings.get("ocr_confidence_threshold")
    )


# ---- Collecting ----


def has_center(area: Box, box: Box) -> bool:
    x, y = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
    return area[0] <= x <= area[2] and area[1] <= y <= area[3]


def inside(area: Box, box: Box) -> bool:
    slack = 0.002
    low = area[0] - slack <= box[0] and area[1] - slack <= box[1]
    return low and box[2] <= area[2] + slack and box[3] <= area[3] + slack


def pick_frames(source: Path, folder: Path, region: Box | None, keep: int) -> list[str]:
    """Save the *keep* least alike of several frames, losslessly."""
    props = video.probe_video_properties(str(source))
    if not props or not props["duration"]:
        raise RuntimeError(f"Could not read {source.name}")
    frames = folder / "frames"
    frames.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=folder) as tmp:
        shots = []
        for k in range(CANDIDATES):
            at = props["duration"] * 0.99 * (k + random.random()) / CANDIDATES
            shot = Path(tmp) / f"{k}.mkv"
            cmd = ["ffmpeg", "-v", "error", "-ss", f"{at:.3f}", "-i", str(source)]
            # Lossless in the recording's own pixel format, so a scan reads the same.
            cmd += ["-map", "0:v:0", "-map_metadata", "-1", "-frames:v", "1"]
            subprocess.run([*cmd, "-c:v", "ffv1", str(shot)], check=True)
            if video.probe_video_properties(str(shot)):
                shots.append((shot, compute_phash(grab_pixels(shot, region))))
        chosen = shots[:1]
        while len(chosen) < min(keep, len(shots)):
            rest = [s for s in shots if s not in chosen]
            chosen.append(max(rest, key=lambda s: min(s[1] - c[1] for c in chosen)))
        names = []
        for shot, _ in chosen:
            names.append(f"f{len(list(frames.iterdir())) + 1:03}.mkv")
            shutil.move(shot, frames / names[-1])
    return names


def split_region(region: Box | None) -> list[Box]:
    """The region as 3x3 cells; a small region stays whole."""
    x, y, w, h = region or (0.0, 0.0, 1.0, 1.0)
    n = 1 if w * h < 0.15 else 3
    return [
        [x + w * c / n, y + h * r / n, x + w * (c + 1) / n, y + h * (r + 1) / n]
        for r in range(n)
        for c in range(n)
    ]


def make_cell(cell: Box, base: list[Reading], other: list[Reading]) -> dict[str, Any]:
    """One cut-out: the cell grown to hold its lines, and what each setting read."""
    base = [r for r in base if r[2] >= ASK_FROM]
    asked = [r for r in base if has_center(cell, r[0])]
    limits = min_confidence({}), min_confidence(parse_settings(PAIR))
    kept = [
        [r for r in rows if r[2] >= limit and has_center(cell, r[0])]
        for rows, limit in zip((base, other), limits, strict=True)
    ]
    boxes = [cell, *(r[0] for r in [*asked, *kept[1]])]
    low, high = np.min(boxes, axis=0), np.max(boxes, axis=0)
    area = [float(v) for v in (low[0], low[1], high[2], high[3])]
    differ = sorted(tight(r[1]) for r in kept[0]) != sorted(
        tight(r[1]) for r in kept[1]
    )
    return {
        "area": area,
        "readings": asked,
        "ignore": [r[0] for r in base if r not in asked and has_center(area, r[0])],
        "pair": kept if differ else None,
        "weak": sum(r[2] < WEAK for r in asked),
    }


def collect_samples(
    folder: Path, sources: list[Path], region: Box | None, say: Callable[[str], None]
) -> None:
    """Add about READINGS_WANTED readings and some pairs from *sources*."""
    keep = 4 if len(split_region(region)) > 1 else 8
    cells: list[dict[str, Any]] = []
    for n, source in enumerate(sources, 1):
        say(f"Picking frames from recording {n} of {len(sources)}")
        for k, name in enumerate(pick_frames(source, folder, region, keep), 1):
            say(f"Reading frame {k} of {keep}, recording {n} of {len(sources)}")
            path = folder / "frames" / name
            base = read_frame(path, region, ["en"], {})
            other = read_frame(path, region, ["en"], parse_settings(PAIR))
            mine = [make_cell(c, base, other) for c in split_region(region)]
            mine.sort(key=lambda c: -c["weak"])
            shared = {"frame": name, "region": region, "languages": ["en"]}
            cells += [{**c, **shared, "rank": i} for i, c in enumerate(mine)]
    # Every third is a hard cell, spread over frames; the rest follow the text.
    hard = sorted(cells, key=lambda c: (c["rank"], -c["weak"]))
    chosen: list[dict[str, Any]] = []
    while sum(len(c["readings"]) for c in chosen) < READINGS_WANTED and hard:
        pick, cell = "hard", hard[0]
        if len(chosen) % 3:
            weights = [len(c["readings"]) + 0.5 for c in hard]
            pick, cell = "random", random.choices(hard, weights)[0]
        hard.remove(cell)
        chosen.append({**cell, "pick": pick, "kind": "correct"})
    loose = random.sample(hard, len(hard))
    pairs = [c for c in loose if c["pair"]][:PAIRS_WANTED]
    chosen += [
        {**c, "kind": "pair", "setting": PAIR, "swap": random.random() < 0.5}
        for c in pairs
    ]
    data = load_json(folder / "samples.json", {"samples": []})
    (folder / "crops").mkdir(exist_ok=True)
    for cell in chosen:
        cell["id"] = str(len(data["samples"]) + 1)
        frame = grab_pixels(folder / "frames" / cell["frame"], None)
        h, w = frame.shape[:2]
        x0, y0, x1, y1 = cell["area"]
        cut = frame[int(y0 * h) : round(y1 * h), int(x0 * w) : round(x1 * w)]
        cv2.imwrite(str(folder / "crops" / f"{cell['id']}.png"), cut)
        data["samples"].append({**cell, "height": h})
    save_json(folder / "samples.json", data)


# ---- Scoring ----


def tight(text: str, mode: str = "off") -> str:
    return "".join(ocr._normalize_ocr_text(text, mode).split())


def covers(a: Box, b: Box) -> bool:
    """True when the boxes share at least half of the smaller one."""
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    small = min((v[2] - v[0]) * (v[3] - v[1]) for v in (a, b))
    return w > 0 and h > 0 and w * h >= small / 2


def find_numbers(text: str) -> list[str]:
    return ocr._NUMBERS_RE.findall(text.replace(",", ""))


def judge_line(truth: str, box: Box, hits: list[Reading], mode: str = "off") -> str:
    """right, close (a Text search still finds it), wrong or missed."""
    want, texts = tight(truth, mode), [r[1] for r in hits]
    if not hits:
        return "missed"
    # A much wider reading may span two lines you corrected apart.
    wide = [r[1] for r in hits if r[0][2] - r[0][0] > 1.3 * (box[2] - box[0])]
    if tight("".join(texts), mode) == want or any(want in tight(t, mode) for t in wide):
        return "right"
    needle = ocr._normalize_search(truth, mode)
    best = max(
        ocr._fuzzy_match_ratio(needle, ocr._normalize_ocr_text(t, mode)) for t in texts
    )
    return "close" if best >= config.SCREENSPACE_OCR_FUZZY_THRESHOLD else "wrong"


def true_lines(sample: dict[str, Any], answer: dict[str, Any]) -> list[dict[str, Any]]:
    """The text that is really in the cut-out, from the answers."""
    lines = list(answer.get("missed", []))
    for i, (box, text, _) in enumerate(sample["readings"]):
        said = answer["lines"][str(i)]
        if said["v"] in ("right", "text"):
            text = said["text"] if said["v"] == "text" else text
            lines.append({"box": box, "text": text, "tags": said["tags"]})
    return lines


def score_sample(
    sample: dict[str, Any],
    answer: dict[str, Any],
    readings: list[Reading],
    settings: dict[str, Any],
) -> tuple[Counter, list[tuple[dict[str, Any], str, list[Reading]]], list[Reading]]:
    """Counts, each true line with its verdict and readings, and false readings."""
    kept = [r for r in readings if r[2] >= min_confidence(settings)]
    mode = settings.get("ocr_normalize", "off")
    count: Counter = Counter()
    rows, used = [], []
    x, y, w, h = settings.get("region") or (0, 0, 1, 1)
    for line in true_lines(sample, answer):
        if not has_center([x, y, x + w, y + h], line["box"]):
            continue
        hits = sorted(
            (r for r in kept if covers(line["box"], r[0])), key=lambda r: r[0]
        )
        used += hits
        verdict = judge_line(line["text"], line["box"], hits, mode)
        rows.append((line, verdict, hits))
        count.update(["lines", verdict])
        for tag in [*line["tags"], f"{sample['pick']} images"]:
            count.update([("lines", tag), (verdict, tag)])
        if wanted := find_numbers(line["text"]):
            found = find_numbers(" ".join(r[1] for r in hits))
            count["numbers"] += 1
            count["numbers right"] += all(n in found for n in wanted)
    skips = list(sample["ignore"])
    for i, (box, _, _) in enumerate(sample["readings"]):
        if answer["lines"][str(i)]["v"] == "skip":
            skips.append(box)
    false = [
        r
        for r in kept
        if r not in used
        and has_center(sample["area"], r[0])
        and not any(covers(s, r[0]) for s in skips)
    ]
    count["false"] = len(false)
    count["false", f"{sample['pick']} images"] = len(false)
    return count, rows, false


def name_choice(sample: dict[str, Any], choice: str) -> str:
    """Which setting the picked side was; the page never says."""
    if choice not in ("left", "right"):
        return choice
    return TODAY if (choice == "left") != sample["swap"] else sample["setting"]


def score_all(folder: Path, tries: list[str], say: Callable[[str], None]) -> dict:
    """Read every finished sample with each setting; counts plus per-sample detail."""
    samples, answers = load_samples(folder)
    done = [s for s in samples if answers.get(s["id"], {}).get("done")]
    cache: dict[str, tuple[list[Reading], float]] = {}
    table: list[dict[str, Any]] = []
    details: dict[str, dict[str, Any]] = {}
    for n, text in enumerate(tries, 1):
        say(f"Scoring setting {n} of {len(tries)}")
        settings, total, spent = parse_settings(text), Counter(), []
        # These two only sort readings, so they need no new read.
        later = ("ocr_confidence_threshold", "ocr_normalize")
        reading = {k: v for k, v in settings.items() if k not in later}
        details[text or TODAY] = {}
        for s in done:
            key = json.dumps([s["frame"], s["region"], s["languages"], reading])
            if key not in cache:
                start = time.perf_counter()
                path = folder / "frames" / s["frame"]
                rows = read_frame(path, s["region"], s["languages"], reading)
                cache[key] = rows, time.perf_counter() - start
            found, seconds = cache[key]
            spent.append(seconds)
            count, *detail = score_sample(s, answers[s["id"]], found, settings)
            total += count
            details[text or TODAY][s["id"]] = detail
        tags: dict[str, dict[str, int]] = defaultdict(dict)
        for key, value in total.items():
            if isinstance(key, tuple):
                tags[key[1]][key[0]] = value
        row = {k: v for k, v in total.items() if isinstance(k, str)}
        ms = round(1000 * float(np.median(spent or [0])))
        table.append({"setting": text or TODAY, **row, "ms": ms})
        table[-1]["tags"] = dict(tags)
    pairs = Counter()
    for s in samples:
        if choice := answers.get(s["id"], {}).get("choice"):
            pairs[name_choice(s, choice)] += 1
    return {"table": table, "pairs": dict(pairs), "details": details}


def format_tables(result: dict[str, Any]) -> str:
    """The counts-only tables, for the terminal and the handover file."""
    cols = ["lines", "right", "close", "wrong", "missed", "false"]
    cols += ["numbers", "numbers right", "ms"]
    out = [f"| setting | {' | '.join(cols)} |", "|---" * (len(cols) + 1) + "|"]
    for row in result["table"]:
        out.append(
            f"| {row['setting']} | {' | '.join(str(row.get(c, 0)) for c in cols)} |"
        )
    tags = sorted({t for row in result["table"] for t in row["tags"]})
    if tags:
        out += ["", "Lines right, by tag:", ""]
        out += [f"| setting | {' | '.join(tags)} |", "|---" * (len(tags) + 1) + "|"]
        for row in result["table"]:
            cells = [row["tags"].get(t, {}) for t in tags]
            shown = [f"{c.get('right', 0)}/{c.get('lines', 0)}" for c in cells]
            out.append(f"| {row['setting']} | {' | '.join(shown)} |")
    if result["pairs"]:
        out += ["", "Side by side, times each was picked:", ""]
        out += [f"- {name}: {n}" for name, n in result["pairs"].items()]
    return "\n".join(out)


# ---- Handover ----


def clear_handover(handover: Path) -> None:
    (handover / "handover.md").unlink(missing_ok=True)
    shutil.rmtree(handover / "images", ignore_errors=True)


def write_handover(folder: Path, handover: Path, result: dict[str, Any]) -> None:
    """Counts for everything; pictures and text for ticked images only."""
    samples, answers = load_samples(folder)
    clear_handover(handover)
    handover.mkdir(mode=0o700, exist_ok=True)
    (handover / "images").mkdir()
    # Today's settings come first, so they win a tie.
    best = max(result["table"], key=lambda r: r.get("right", 0) - r.get("false", 0))
    out = ["# OCR readings and corrections", "", "Counts cover every finished image."]
    out += ["`close`: wrong, but a Text search finds it. `false`: no text there.", ""]
    out += [format_tables(result), "", "## Images", ""]
    out += [f"Shared images only. `best` is `{best['setting']}`.", ""]

    def show(area: Box, readings: list[Reading]) -> str:
        cells = [
            f"{r[1]} ({r[2]:.2f})" if inside(area, r[0]) else "(runs past the image)"
            for r in readings
        ]
        return " / ".join(cells).replace("|", "\\|") or "(nothing)"

    for s in samples:
        answer = answers.get(s["id"], {})
        if not answer.get("share") or not (answer.get("done") or answer.get("choice")):
            continue
        name, area = f"images/{s['id']}.png", s["area"]
        shutil.copyfile(folder / "crops" / f"{s['id']}.png", handover / name)
        out += [f"### Image {s['id']}", "", f"![]({name})", ""]
        if s["kind"] == "pair":
            out += [f"- picked: {name_choice(s, answer['choice'])}"]
            sides = zip((TODAY, s["setting"]), s["pair"], strict=True)
            out += [f"- {who}: {show(area, rows)}" for who, rows in sides] + [""]
            continue
        now, new = (result["details"][t][s["id"]] for t in (TODAY, best["setting"]))
        out += ["| correct text | today | verdict | best | verdict | px high | tags |"]
        out += ["|---" * 7 + "|"]
        for (line, verdict, hits), (_, verdict2, hits2) in zip(now[0], new[0]):
            high = round((line["box"][3] - line["box"][1]) * s["height"])
            text = line["text"].replace("|", "\\|")
            cells = [text, show(area, hits), verdict, show(area, hits2), verdict2]
            out.append(
                f"| {' | '.join([*cells, str(high), ', '.join(line['tags'])])} |"
            )
        out += ["", f"- false today: {show(area, now[1])}"]
        out += [f"- false with best: {show(area, new[1])}", ""]
    (handover / "handover.md").write_text("\n".join(out) + "\n", encoding="utf-8")


# ---- Page ----

PAGE = """<!doctype html><html lang="en"><meta charset="utf-8"><title>OCR lab</title>
<link rel="stylesheet" href="tokens.css"><style>
body{margin:0 auto;max-width:1160px;padding:var(--space-4);background:var(--bg);color:var(--fg);font:var(--text-base) var(--font-sans)}
nav,.row{display:flex;gap:var(--space-2);align-items:center;flex-wrap:wrap;margin:var(--space-3) 0}
nav .on,.tag.on{border-color:var(--accent);background:var(--color-selected)}
.shot{position:relative;display:inline-block;cursor:crosshair;user-select:none}.shot img{display:block}
.box{position:absolute;box-sizing:border-box;border:1px solid var(--fg-faint);pointer-events:none}
.box.on{border:2px solid var(--severity-medium)}.box.skip{border-style:dotted;background:var(--color-backdrop)}
.box.new{border:2px dashed var(--severity-positive)}
.zoom{background-repeat:no-repeat;border:1px solid var(--border-strong)}
.text{font:var(--text-2xl) var(--font-mono);white-space:pre-wrap;margin:var(--space-3) 0}
input[type=text]{width:100%;box-sizing:border-box;font:var(--text-2xl) var(--font-mono);background:var(--bg-input);color:var(--fg);border:1px solid var(--accent);padding:var(--space-2)}
.dim{color:var(--fg-muted)}.bad{color:var(--severity-high)}kbd{font:var(--text-xs) var(--font-mono);color:var(--fg-muted);margin-right:var(--space-1)}
.sides{display:grid;align-items:start;grid-template-columns:1fr 1fr;gap:var(--space-4)}.sides>div{border:1px solid var(--border-strong);border-radius:var(--radius);padding:var(--space-3);font:var(--text-md) var(--font-mono);white-space:pre-wrap}
table{border-collapse:collapse;margin:var(--space-3) 0}td,th{padding:var(--space-1) var(--space-3);text-align:right;border-bottom:1px solid var(--border)}td:first-child,th:first-child{text-align:left}
label{cursor:pointer}</style><nav id="nav"></nav><p id="note" class="bad"></p><main id="main"></main>
<script src="lab.js"></script></html>"""


def list_videos(source: str) -> list[Path]:
    if not source or not Path(source).is_dir():
        return []
    found = Path(source).iterdir()
    return sorted(
        p for p in found if p.suffix.lower() in VIDEO_SUFFIXES and p.name[0] != "."
    )


def create_app(folder: Path, handover: Path) -> Flask:
    """The local page: pick recordings, answer, score."""
    app = Flask(__name__, static_folder=None)
    job: dict[str, Any] = {"busy": False, "text": "", "error": ""}
    lock = threading.Lock()

    def chosen_folder() -> str:
        return load_json(folder / "source.json", "")

    def start_job(work: Callable[[], Any]) -> Response:
        def run() -> None:
            try:
                work()
            except Exception as exc:
                job["error"] = str(exc)
            job["busy"] = False

        with lock:
            if job["busy"]:
                abort(409)
            job.update(busy=True, text="Starting", error="")
        threading.Thread(target=run, daemon=True).start()
        return jsonify(job)

    def say(text: str) -> None:
        job["text"] = text

    @app.before_request
    def only_this_page() -> None:
        # Another name means a web page pointed its own address at this Mac.
        if request.host.partition(":")[0] not in ("127.0.0.1", "localhost"):
            abort(403)
        if request.method == "POST":
            request.get_json()  # 415 unless JSON, which other sites cannot send

    @app.after_request
    def lock_down(response: Response) -> Response:
        policy = "default-src 'self'; style-src 'self' 'unsafe-inline'"
        response.headers["Content-Security-Policy"] = policy
        response.headers["Cross-Origin-Resource-Policy"] = "same-origin"
        response.headers["Cache-Control"] = "no-store"
        return response

    @app.get("/")
    def page() -> str:
        return PAGE

    @app.get("/<any('lab.js', 'tokens.css'):name>")
    def asset(name: str) -> Response:
        if name == "tokens.css":
            return send_from_directory(ROOT / "assets" / "web", name)
        return send_from_directory(Path(__file__).parent, "ocr_lab.js")

    @app.get("/crops/<name>")
    def crop(name: str) -> Response:
        return send_from_directory(folder / "crops", name)

    @app.get("/preview/<int:index>")
    def preview(index: int) -> Response:
        source = list_videos(chosen_folder())[index]
        half = (video.probe_video_properties(str(source)) or {})["duration"] / 2
        cmd = ["ffmpeg", "-v", "error", "-ss", str(half), "-i", str(source)]
        cmd += ["-frames:v", "1", "-f", "image2pipe", "-c:v", "png", "-"]
        shot = subprocess.run(cmd, capture_output=True, check=True).stdout
        return Response(shot, mimetype="image/png")

    @app.get("/api/state")
    def state() -> Response:
        samples, answers = load_samples(folder)
        for s in samples:
            sides = s.pop("pair") or [[], []]
            if s["kind"] == "pair":
                # The page must not learn which side is which.
                flip = s.pop("swap")
                del s["setting"]
                s["sides"] = [
                    [r[1] for r in x] for x in (sides[::-1] if flip else sides)
                ]
        source = chosen_folder()
        labels = {k: v["label"] for k, v in tool_param_ui(TOOLS["text"]).items()}
        labels[SCALE] = "Analysis scale"
        return jsonify(
            samples=samples,
            answers=answers,
            job=job,
            tags=TAGS,
            labels=labels,
            folder=source,
            videos=[p.name for p in list_videos(source)],
            limit=min_confidence({}),
            result=load_json(folder / "result.json", None),
        )

    @app.get("/api/job")
    def progress() -> Response:
        return jsonify(job)

    @app.post("/api/pick")
    def pick() -> Response:
        picked = native_dialogs.open_native_folder_picker(chosen_folder())
        if picked:
            save_json(folder / "source.json", picked)
        return state()

    # Ad blockers drop requests to any address ending in /api/collect.
    @app.post("/api/gather")
    def collect() -> Response:
        body, videos = request.get_json(), list_videos(chosen_folder())
        if not all(i in range(len(videos)) for i in body["videos"]):
            abort(400)
        sources = [videos[i] for i in body["videos"]]
        return start_job(lambda: collect_samples(folder, sources, body["region"], say))

    @app.post("/api/answer")
    def answer() -> Response:
        body = request.get_json()
        with lock:
            answers = load_samples(folder)[1]
            before = answers.get(body["id"], {}).get("share", False)
            answers[body["id"]] = body["answer"]
            save_json(folder / "answers.json", answers)
            if before != body["answer"].get("share", False):
                clear_handover(handover)
        return jsonify(ok=True)

    @app.post("/api/score")
    def score() -> Response:
        return start_job(lambda: run_score(folder, handover, TRIES, say))

    @app.post("/api/reveal")
    def reveal() -> Response:
        return jsonify(ok=native_dialogs.reveal_in_file_manager(handover))

    return app


def run_score(
    folder: Path, handover: Path, tries: list[str], say: Callable[[str], None]
) -> dict[str, Any]:
    result = score_all(folder, tries, say)
    # Read again: a tick may have changed while scoring ran.
    write_handover(folder, handover, result)
    save_json(folder / "result.json", {k: result[k] for k in ("table", "pairs")})
    return result


# ---- Maintenance ----


def make_demo(folder: Path) -> None:
    """Synthetic frames with known text, already answered."""
    from PIL import Image, ImageDraw, ImageFont

    fonts = Path("/System/Library/Fonts")
    helv, cjk = "Helvetica.ttc", "Hiragino Sans GB.ttc"
    loot = [
        f"You receive loot: [{a} Blade]x{n}"
        for n, a in enumerate(("Ashen", "Runed"), 2)
    ]
    sets = [
        ("small", helv, 13, "en", loot),
        ("ordinary", helv, 30, "en", ["Press START to continue", "Café déjà vu"]),
        ("numbers", helv, 24, "en", ["HP 87/100", "12:34", "1,234,567", "-15%"]),
        ("chinese", cjk, 28, "zh", ["打开设置", "得分 1234"]),
        ("korean", "AppleSDGothicNeo.ttc", 28, "ko", ["설정 열기", "점수 1234"]),
        ("textured", helv, 20, "en", []),
    ]
    rng = np.random.default_rng(0)
    samples: list[dict[str, Any]] = []
    answers = {}
    (folder / "frames").mkdir()
    for (tag, name, size, language, lines), noise in product(sets, (0, 60, 120)):
        grain = rng.integers(0, noise + 1, (90, 160, 3)).astype(np.uint8)
        back = cv2.resize(grain, (1280, 720), interpolation=cv2.INTER_CUBIC) + 30
        picture = Image.fromarray(back)
        draw = ImageDraw.Draw(picture)
        font = ImageFont.truetype(str(fonts / name), size)
        truth = []
        for i, line in enumerate(lines):
            at = (60, 60 + i * size * 2)
            draw.text(at, line, font=font, fill=(255, 225, 120))
            x0, y0, x1, y1 = draw.textbbox(at, line, font=font)
            box = [x0 / 1280, y0 / 720, x1 / 1280, y1 / 720]
            truth.append({"box": box, "text": line, "tags": [tag]})
        key = str(len(samples) + 1)
        cmd = ["ffmpeg", "-v", "error", "-f", "rawvideo", "-pix_fmt", "rgb24"]
        cmd += ["-s", "1280x720", "-i", "-", "-c:v", "ffv1"]
        frame = folder / "frames" / f"{key}.mkv"
        subprocess.run([*cmd, str(frame)], input=picture.tobytes(), check=True)
        sample: dict[str, Any] = {
            "id": key,
            "kind": "correct",
            "pick": "random",
            "frame": frame.name,
        }
        sample |= {"area": [0, 0, 1, 1], "readings": [], "ignore": [], "pair": None}
        samples.append(
            {**sample, "region": None, "languages": [language], "height": 720}
        )
        answers[key] = {"lines": {}, "missed": truth, "done": True}
    save_json(folder / "samples.json", {"samples": samples})
    save_json(folder / "answers.json", answers)


def check_memory(reads: int = 25, warm_up: int = 5) -> str:
    """Peak memory, and what each new whole frame adds after a warm-up."""
    import profiling_sampler

    def peak() -> float:
        return profiling_sampler.os_usage()["peak_footprint_mb"]

    rng, warm = np.random.default_rng(0), 0.0
    for i in range(reads):
        # Never repeated, like game footage behind a HUD.
        noise = rng.integers(0, 90, (68, 120, 3), np.uint8)
        frame = cv2.resize(noise, (1920, 1080), interpolation=cv2.INTER_CUBIC)
        for row in range(8):
            at = (80 + 200 * (row % 4), 120 + 110 * row)
            font = cv2.FONT_HERSHEY_SIMPLEX
            cv2.putText(frame, f"Score {row} {i:02}34", at, font, 1.6, (255,) * 3, 3)
        ocr._ocr_region_readings(frame)
        if i == warm_up - 1:
            warm = peak()
    growth = (peak() - warm) / (reads - warm_up)
    return f"peak {peak():.0f} MB, {growth:+.1f} MB per read (more than +5 is a leak)"


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    parser.add_argument(
        "command",
        nargs="?",
        default="open",
        choices=["open", "score", "demo", "memory"],
    )
    parser.add_argument("--folder", type=Path, default=Path.home() / "clipgen-ocr")
    parser.add_argument("--try", dest="tries", action="append", metavar="SETTINGS")
    parser.add_argument("--label", help="keep this run and show it beside later ones")
    args = parser.parse_args(argv)
    if args.command == "memory":
        print(check_memory())
        return
    base = args.folder.expanduser().resolve()
    if base.is_relative_to(ROOT):
        raise SystemExit("Choose a folder outside the repo.")
    folder, handover = (
        base.with_name(f"{base.name}-{n}") for n in ("samples", "handover")
    )
    folder.mkdir(mode=0o700, parents=True, exist_ok=True)
    if args.command == "demo":
        if (folder / "samples.json").exists():
            raise SystemExit("That folder has samples. Choose another with --folder.")
        make_demo(folder)
    if args.command == "open":
        logging.getLogger("werkzeug").setLevel(logging.ERROR)
        url = f"http://127.0.0.1:{PORT}/"
        print(f"Open at {url} (Ctrl+C stops it)")
        threading.Timer(1, webbrowser.open, [url]).start()
        create_app(folder, handover).run("127.0.0.1", PORT, threaded=True)
        return
    tries = ["", *args.tries] if args.tries else TRIES
    result = run_score(folder, handover, tries, lambda text: None)
    runs = load_json(folder / "runs.json", {})
    kept = [
        {**row, "setting": f"{label}: {row['setting']}"}
        for label, rows in runs.items()
        for row in rows
        if row["setting"] in (TODAY, *tries)
    ]
    print(format_tables({**result, "table": result["table"] + kept}))
    if args.label:
        save_json(folder / "runs.json", {**runs, args.label: result["table"]})


if __name__ == "__main__":
    main()
