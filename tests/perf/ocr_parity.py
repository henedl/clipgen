"""OCR parity and speed bench for ``source/ocr_engine.py``.

Three steps, so a pipeline change can be judged on real readings:

    uv run python tests/perf/ocr_parity.py corpus DIR VIDEO_OR_FOLDER...
    uv run python tests/perf/ocr_parity.py run DIR before.json
    # ...change ocr_engine.py...
    uv run python tests/perf/ocr_parity.py run DIR after.json
    uv run python tests/perf/ocr_parity.py diff before.json after.json

``corpus`` grabs a few evenly spaced frames per video (ffmpeg), saves each
whole frame plus the crops Screenspace regions tend to be (top and bottom
strips, corners, a middle block, a small downscaled corner, a grey crop), and
adds synthetic text: latin, japan, korean and zh lines, upside-down copies,
low contrast, a blank. Fonts that are missing are skipped. ``manifest.tsv``
names each image and the recognition model it reads with.

``run`` reads every image (crops also through ``_preprocess_for_ocr``, as an
opted-in task would) and writes readings plus per-image and per-stage times
(detection, upside-down check, recognition). It starts with a memory check:
``MEMORY_READS`` whole frames, no two alike, and how far each one past the
warm-up raises the process's peak.

``--model`` reads everything with one recognition model, for comparing two;
``ocr_languages.py`` builds and scores a corpus for that.

``diff`` compares readings: identical, same text, or changed, with the worst
score and box drift, then prints each changed image, both timings and both
memory readings. It exits 1 when any text changed, or when the second run grew
more than ``GROWTH_LIMIT_MB`` per read, so it can gate a change meant to keep
output. On Macs with SME (M4 and newer) onnxruntime 1.24.4 gained about 60 MB
per read, 1.32.0 none. Other chips skip that code path, so check an
onnxruntime bump on such a Mac.

Needs the vendored models (``uv run build/fetch_binaries.py``) and, for
``corpus``, ffprobe on PATH. Keep corpora outside the repo (a workspace's
``.context/tmp/`` works); real recordings can be large and private. Not
collected by pytest; ``test_ocr_parity_parse.py`` covers the diff.
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import time
from collections import defaultdict
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[2]
# Whole-frame reads in the memory check; the first ones only warm up.
MEMORY_READS, MEMORY_WARMUP = 25, 5
GROWTH_LIMIT_MB = 5.0
VIDEO_SUFFIXES = {".mp4", ".mov", ".mkv", ".webm", ".m4v"}

FONTS = {
    "helv": ["/System/Library/Fonts/Helvetica.ttc", "C:/Windows/Fonts/arial.ttf"],
    "mono": ["/System/Library/Fonts/Menlo.ttc", "C:/Windows/Fonts/consola.ttf"],
    "bold": [
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "C:/Windows/Fonts/arialbd.ttf",
    ],
}
CJK_FONTS = {
    "japan": [
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "C:/Windows/Fonts/meiryo.ttc",
    ],
    "korean": [
        "/System/Library/Fonts/AppleSDGothicNeo.ttc",
        "C:/Windows/Fonts/malgun.ttf",
    ],
    "default": [
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "C:/Windows/Fonts/msyh.ttc",
    ],
}
SAMPLES = [
    ["12:34"],
    ["HP 87/100"],
    ["Score: 1,234,567"],
    ["Level 5"],
    ["00:01:45.250"],
    ["Press START to continue"],
    ["Settings", "Audio", "Graphics"],
    ["Gold 4520  Gems 37"],
    ["x3 COMBO!"],
    ["-15%"],
    ["Wave 12 of 20"],
    ["The quick brown fox jumps over the lazy dog"],
]
CJK_SAMPLES = {
    "japan": ["設定を開く", "スコア 1234"],
    "korean": ["설정 열기", "점수 1234"],
    "default": ["打开设置", "得分 1234"],
}
LATIN_SAMPLES = [["Café déjà vu", "Ñandú über Größe"], ["Résumé: Paramètres"]]


def _first_font(paths: list[str]) -> str | None:
    return next((p for p in paths if Path(p).is_file()), None)


def _videos(paths: list[str]) -> list[Path]:
    out: list[Path] = []
    for raw in paths:
        p = Path(raw).expanduser()
        if p.is_dir():
            out += sorted(f for f in p.iterdir() if f.suffix.lower() in VIDEO_SUFFIXES)
        elif p.is_file():
            out.append(p)
    return out


def _duration(video: Path) -> float:
    if shutil.which("ffprobe") is None:
        raise SystemExit("ocr_parity corpus needs ffprobe on PATH.")
    raw = subprocess.run(
        [
            "ffprobe",
            "-v",
            "error",
            "-show_entries",
            "format=duration",
            "-of",
            "csv=p=0",
            str(video),
        ],
        capture_output=True,
        text=True,
        check=False,
    ).stdout.strip()
    try:
        return float(raw)
    except ValueError:
        return 0.0


def _frame(video: Path, seconds: float) -> Any:
    import cv2
    import numpy as np

    raw = subprocess.run(
        [
            "ffmpeg",
            "-v",
            "error",
            "-ss",
            f"{seconds:.2f}",
            "-i",
            str(video),
            "-frames:v",
            "1",
            "-vf",
            "scale='min(1920,iw)':-2",
            "-f",
            "image2pipe",
            "-vcodec",
            "png",
            "-",
        ],
        capture_output=True,
        check=False,
    ).stdout
    return cv2.imdecode(np.frombuffer(raw, np.uint8), cv2.IMREAD_COLOR) if raw else None


def _text_image(
    lines: list[str], font_path: str, size: int, fg: tuple, bg: tuple
) -> Any:
    import cv2
    import numpy as np
    from PIL import Image, ImageDraw, ImageFont

    font = ImageFont.truetype(font_path, size)
    probe = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    boxes = [probe.textbbox((0, 0), line, font=font) for line in lines]
    pad, step = 8, int(max(b[3] for b in boxes)) + size // 3
    img = Image.new(
        "RGB",
        (int(max(b[2] for b in boxes)) + 2 * pad, step * len(lines) + 2 * pad),
        bg,
    )
    draw = ImageDraw.Draw(img)
    for i, line in enumerate(lines):
        draw.text((pad, pad + i * step), line, font=font, fill=fg)
    return cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)


def build_corpus(out: Path, videos: list[Path], frames: int) -> int:
    """Write images and ``manifest.tsv`` into *out*; returns the image count."""
    import cv2
    import numpy as np

    out.mkdir(parents=True, exist_ok=True)
    manifest: list[str] = []

    def save(name: str, img: Any, model: str = "default") -> None:
        cv2.imwrite(str(out / f"{name}.png"), img)
        manifest.append(f"{name}\t{model}")

    for video in videos:
        length = _duration(video)
        for k in range(frames):
            at = length * (k + 1) / (frames + 1)
            frame = _frame(video, at)
            if frame is None:
                continue
            h, w = frame.shape[:2]
            base = f"{video.stem}_{int(at)}"
            save(f"{base}_full", frame)
            save(f"{base}_top", frame[: h // 8])
            save(f"{base}_bottom", frame[-h // 8 :])
            save(f"{base}_tl", frame[: h // 6, : w // 4])
            save(f"{base}_br", frame[-h // 6 :, -w // 4 :])
            save(f"{base}_mid", frame[h // 3 : 2 * h // 3, w // 4 : 3 * w // 4])
            corner = frame[: h // 10, : w // 6]
            small = (max(1, corner.shape[1] // 2), max(1, corner.shape[0] // 2))
            save(
                f"{base}_tiny", cv2.resize(corner, small, interpolation=cv2.INTER_AREA)
            )
            save(
                f"{base}_gray",
                cv2.cvtColor(frame[: h // 6, : w // 3], cv2.COLOR_BGR2GRAY),
            )

    colors = [
        ((20, 20, 20), (235, 235, 235)),
        ((255, 255, 255), (30, 40, 60)),
        ((240, 200, 40), (60, 20, 20)),
    ]
    n = 0
    for key, paths in FONTS.items():
        font = _first_font(paths)
        if font is None:
            continue
        for size in (11, 16, 24, 40):
            for fg, bg in colors:
                img = _text_image(SAMPLES[n % len(SAMPLES)], font, size, fg, bg)
                n += 1
                save(f"syn_{key}_{size}_{n}", img)
                if n % 4 == 0:
                    save(
                        f"syn_{key}_{size}_{n}_rot180", cv2.rotate(img, cv2.ROTATE_180)
                    )
                if n % 5 == 0:
                    faded = cv2.addWeighted(img, 0.35, np.full_like(img, 128), 0.65, 0)
                    save(f"syn_{key}_{size}_{n}_lowc", faded)
    latin = _first_font(FONTS["helv"])
    if latin:
        for i, lines in enumerate(LATIN_SAMPLES):
            save(
                f"syn_latin_{i}",
                _text_image(lines, latin, 24, (0, 0, 0), (255, 255, 255)),
                "latin",
            )
    for model, paths in CJK_FONTS.items():
        font = _first_font(paths)
        if font:
            img = _text_image(CJK_SAMPLES[model], font, 28, (0, 0, 0), (255, 255, 255))
            # The default model reads Japanese too.
            save(f"syn_cjk_{model}", img, model if model == "korean" else "default")
    save("syn_blank", np.full((60, 200, 3), 128, np.uint8))
    (out / "manifest.tsv").write_text("\n".join(manifest) + "\n")
    return len(manifest)


def run_corpus(corpus: Path, only_model: str | None = None) -> dict[str, Any]:
    """Read every corpus image; returns readings, per-image and per-stage seconds."""
    sys.path.insert(0, str(ROOT / "source"))
    import cv2

    import screenspace_ocr

    stages: defaultdict[str, float] = defaultdict(float)
    engines: dict[str, Any] = {}

    def engine(model: str) -> Any:
        if model not in engines:
            eng = screenspace_ocr._build_ocr_reader(model)
            for stage in ("_detect", "_turn_upside_down", "_recognize"):
                setattr(eng, stage, _timed(getattr(eng, stage), stage, stages))
            engines[model] = eng
        return engines[model]

    # First, while the process is fresh: the check reads the lifetime peak.
    memory = _memory_check(engine(only_model or "default"))
    stages.clear()
    results: dict[str, list] = {}
    timing: dict[str, float] = {}
    for line in (corpus / "manifest.tsv").read_text().splitlines():
        name, model = line.split("\t")
        img = cv2.imread(str(corpus / f"{name}.png"), cv2.IMREAD_COLOR)
        if img is None:
            continue
        variants = {name: img}
        if not name.startswith("syn_") and not name.endswith("_full"):
            variants[f"{name}+pp"] = screenspace_ocr._preprocess_for_ocr(img)
        for key, image in variants.items():
            start = time.perf_counter()
            readings = engine(only_model or model)(image)
            timing[key] = time.perf_counter() - start
            results[key] = [
                [[list(p) for p in box], text, conf] for box, text, conf in readings
            ]
    return {
        "results": results,
        "timing": timing,
        "stages": dict(stages),
        "memory": memory,
    }


def _memory_check(engine: Any) -> dict[str, float] | None:
    """Peak MB and MB the peak gains per new frame; None where the OS won't say."""
    import cv2
    import numpy as np

    import profiling_sampler

    if "peak_footprint_mb" not in profiling_sampler.os_usage():
        return None
    rng = np.random.default_rng(0)
    warm = 0.0
    for i in range(MEMORY_READS):
        # Textured and never repeated, like game footage behind a HUD.
        noise = rng.integers(0, 90, (68, 120, 3), np.uint8)
        frame = cv2.resize(noise, (1920, 1080), interpolation=cv2.INTER_CUBIC)
        for row in range(8):
            at = (80 + 200 * (row % 4), 120 + 110 * row)
            text = f"Score {row} {i:02}34"
            cv2.putText(frame, text, at, cv2.FONT_HERSHEY_SIMPLEX, 1.6, (255,) * 3, 3)
        engine(frame)
        if i == MEMORY_WARMUP - 1:
            warm = profiling_sampler.os_usage()["peak_footprint_mb"]
    peak = profiling_sampler.os_usage()["peak_footprint_mb"]
    return {
        "peak_mb": round(peak),
        "growth_mb_per_read": round((peak - warm) / (MEMORY_READS - MEMORY_WARMUP), 1),
    }


def _memory_line(memory: dict[str, float] | None) -> str:
    if memory is None:
        return "not measured"
    return f"peak {memory['peak_mb']} MB, {memory['growth_mb_per_read']:+} MB per read"


def _timed(fn: Any, stage: str, totals: defaultdict[str, float]) -> Any:
    def wrapper(*args: Any, **kwargs: Any) -> Any:
        start = time.perf_counter()
        try:
            return fn(*args, **kwargs)
        finally:
            totals[stage] += time.perf_counter() - start

    return wrapper


def diff_runs(before: dict[str, Any], after: dict[str, Any]) -> dict[str, Any]:
    """Compare two ``run`` outputs image by image."""
    a, b = before["results"], after["results"]
    identical = same_text = 0
    score_drift = box_drift = 0.0
    changed: list[dict[str, Any]] = []
    for key in sorted(set(a) | set(b)):
        ra, rb = a.get(key, []), b.get(key, [])
        ta, tb = [r[1] for r in ra], [r[1] for r in rb]
        if ta != tb:
            changed.append({"image": key, "before": ta, "after": tb})
            continue
        same_text += 1
        identical += ra == rb
        for x, y in zip(ra, rb, strict=True):
            score_drift = max(score_drift, abs(x[2] - y[2]))
            for p, q in zip(x[0], y[0], strict=True):
                box_drift = max(box_drift, abs(p[0] - q[0]), abs(p[1] - q[1]))
    return {
        "images": len(set(a) | set(b)),
        "identical": identical,
        "same_text": same_text,
        "changed": changed,
        "score_drift": round(score_drift, 5),
        "box_drift": round(box_drift, 2),
        "seconds": (
            round(sum(before["timing"].values()), 1),
            round(sum(after["timing"].values()), 1),
        ),
        "memory": (before["memory"], after["memory"]),
        "memory_grows": after["memory"] is not None
        and after["memory"]["growth_mb_per_read"] > GROWTH_LIMIT_MB,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    sub = parser.add_subparsers(dest="cmd", required=True)
    corpus = sub.add_parser("corpus", help="build an image corpus")
    corpus.add_argument("out", type=Path)
    corpus.add_argument("videos", nargs="*", help="video files or folders")
    corpus.add_argument("--frames", type=int, default=3, help="frames per video")
    run = sub.add_parser("run", help="read a corpus to JSON")
    run.add_argument("corpus", type=Path)
    run.add_argument("out", type=Path)
    run.add_argument("--model", help="read every image with this recognition model")
    diff = sub.add_parser("diff", help="compare two run outputs")
    diff.add_argument("before", type=Path)
    diff.add_argument("after", type=Path)
    args = parser.parse_args(argv)

    if args.cmd == "corpus":
        count = build_corpus(args.out, _videos(args.videos), args.frames)
        print(f"{count} images in {args.out}")
        return 0
    if args.cmd == "run":
        data = run_corpus(args.corpus, args.model)
        args.out.write_text(json.dumps(data, ensure_ascii=False))
        total = sum(data["timing"].values())
        print(f"{len(data['results'])} images, {total:.1f}s")
        for stage, secs in sorted(data["stages"].items(), key=lambda kv: -kv[1]):
            print(f"  {stage.strip('_'):18s} {secs:6.1f}s  {secs / total:5.0%}")
        print(f"memory: {_memory_line(data['memory'])}")
        return 0
    report = diff_runs(
        json.loads(args.before.read_text()), json.loads(args.after.read_text())
    )
    print(
        f"images {report['images']}  identical {report['identical']}  "
        f"same text {report['same_text']}  changed {len(report['changed'])}  "
        f"score drift {report['score_drift']}  box drift {report['box_drift']} px"
    )
    for item in report["changed"]:
        print(f"{item['image']}\n  before: {item['before']}\n  after:  {item['after']}")
    print(f"seconds: before {report['seconds'][0]}  after {report['seconds'][1]}")
    print(
        f"memory: before {_memory_line(report['memory'][0])}; "
        f"after {_memory_line(report['memory'][1])}"
    )
    if report["memory_grows"]:
        print(f"memory grows past {GROWTH_LIMIT_MB} MB per read")
    return 1 if report["changed"] or report["memory_grows"] else 0


if __name__ == "__main__":
    sys.exit(main())
