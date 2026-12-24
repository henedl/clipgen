"""Compare two OCR recognition models per language, on synthetic text only.

    uv run python tests/perf/ocr_languages.py corpus DIR de fr es
    uv run python tests/perf/ocr_parity.py run DIR old.json --model latin
    uv run python tests/perf/ocr_parity.py run DIR new.json --model default
    uv run python tests/perf/ocr_languages.py score DIR old.json new.json

``--model NAME`` reads ``build/vendor/ocr/NAME_rec.onnx``; put a candidate or a
retired model there to compare it.

``corpus`` draws the lines of ``ocr_lines.tsv`` under the conditions screen
recordings have: small, faint or outlined text, busy, moving and compressed
backgrounds, condensed and stylised fonts. A fixed seed makes it repeatable,
and a font that lacks a letter is skipped for that line. ``truth.json`` holds
the text and a search term per image. Videos are kept, so scans can run on them.

``score`` prints, per language and condition, old and new percentages:
``line`` (whole line right, spaces collapsed), ``loose`` (also ignoring spaces
and full-width forms), ``char`` (letters right), ``accent`` (non-ASCII letters
right) and ``found`` (clipgen's default Text search finds the term). ``WORSE``
marks a line or found loss of 2 points whose 95% interval, resampled by text,
excludes zero, where the old model read at least half the lines. It also lists
the letters each model gets wrong most, and exits 1 on any ``WORSE``.
"""

from __future__ import annotations

import argparse
import difflib
import json
import random
import subprocess
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[2]
LINES = Path(__file__).with_name("ocr_lines.tsv")
METRICS = ("line", "loose", "char", "accent", "found")
WORSE_BY, OLD_READS = 0.02, 0.5
FPS, HOLD = 20, 8

_SUP = "/System/Library/Fonts/Supplemental/"
_SYS = "/System/Library/Fonts/"
_ADOBE = "/Library/Fonts/"
FONTS: dict[str, dict[str, list[str]]] = {
    "latin": {
        "plain": [
            _SYS + "Helvetica.ttc",
            _SUP + "Arial Bold.ttf",
            _SYS + "Menlo.ttc",
            _SUP + "Georgia.ttf",
            _SUP + "Verdana.ttf",
            "C:/Windows/Fonts/arial.ttf",
        ],
        "condensed": [
            _SYS + "Avenir Next Condensed.ttc",
            _SUP + "DIN Condensed Bold.ttf",
            _SUP + "Arial Narrow.ttf",
            _SUP + "Impact.ttf",
        ],
        "stylised": [
            _SUP + "Chalkduster.ttf",
            _SYS + "MarkerFelt.ttc",
            _SUP + "Copperplate.ttc",
            _SUP + "Futura.ttc",
            _SUP + "Luminari.ttf",
            _SUP + "Bradley Hand Bold.ttf",
            _SUP + "Rockwell.ttc",
        ],
    },
    "cjk": {
        "plain": [
            _SYS + "ヒラギノ角ゴシック W3.ttc",
            _SYS + "ヒラギノ角ゴシック W6.ttc",
            _ADOBE + "KozGoPr6N-Medium.otf",
            "C:/Windows/Fonts/meiryo.ttc",
        ],
        "stylised": [
            _SYS + "ヒラギノ丸ゴ ProN W4.ttc",
            _SYS + "ヒラギノ明朝 ProN.ttc",
            _SYS + "ヒラギノ角ゴシック W9.ttc",
            _ADOBE + "KozGoPr6N-Heavy.otf",
            _ADOBE + "KozMinPr6N-Bold.otf",
        ],
    },
    "zh": {"plain": [_SYS + "Hiragino Sans GB.ttc", "C:/Windows/Fonts/msyh.ttc"]},
    "ko": {"plain": [_SYS + "AppleSDGothicNeo.ttc", "C:/Windows/Fonts/malgun.ttf"]},
}
CONDITIONS = (
    "clean",
    "small",
    "faint",
    "outline",
    "busy",
    "condensed",
    "stylised",
    "compressed",
    "moving",
)
COLORS = [
    ((20, 20, 20), (235, 235, 235)),
    ((255, 255, 255), (30, 40, 60)),
    ((240, 200, 40), (60, 20, 20)),
]


def _script(lang: str) -> str:
    if lang.startswith(("zh", "ko")):
        return lang[:2]
    return "cjk" if "ja" in lang else "latin"


def _covers(font: Any, text: str) -> bool:
    missing = bytes(font.getmask("\uffff"))
    return all(c.isspace() or bytes(font.getmask(c)) != missing for c in text)


def _font(lang: str, style: str, size: int, text: str, rng: random.Random) -> Any:
    from PIL import ImageFont

    families = FONTS[_script(lang)]
    paths = [p for p in families.get(style, families["plain"]) if Path(p).is_file()]
    rng.shuffle(paths)
    for path in [*paths, *families["plain"]]:
        if Path(path).is_file():
            font = ImageFont.truetype(path, size)
            if _covers(font, text):
                return font
    return None


def _texture(w: int, h: int, strength: int, rng: random.Random) -> Any:
    """Blobs and streaks around mid grey, like game scenery behind a caption."""
    import cv2
    import numpy as np

    gen = np.random.default_rng(rng.getrandbits(32))
    out = np.full((h, w, 3), 110.0, np.float32)
    for cell in (48, 14, 5):
        noise = gen.normal(0, strength / 1.5, (h // cell + 2, w // cell + 2, 3))
        out += cv2.resize(
            noise.astype(np.float32), (w, h), interpolation=cv2.INTER_CUBIC
        )
    # Mostly light and dark, a little colour.
    grey = out.mean(axis=2, keepdims=True)
    return np.clip(0.75 * grey + 0.25 * out, 0, 255).astype(np.uint8)


def _draw(
    lang: str, text: str, condition: str, rng: random.Random, vertical: bool = False
) -> Any:
    """One RGB image of *text* under *condition*; None when no font has its letters."""
    import cv2
    import numpy as np
    from PIL import Image, ImageDraw

    size = rng.randint(10, 16) if condition == "small" else rng.randint(20, 38)
    style = condition if condition in ("condensed", "stylised") else "plain"
    font = _font(lang, style, size, text, rng)
    if font is None:
        return None
    shown = "\n".join(text.replace(" ", "")) if vertical else text
    probe = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    box = probe.multiline_textbbox((0, 0), shown, font=font, spacing=2)
    pad = max(8, size // 2)
    w, h = int(box[2]) + 2 * pad, int(box[3]) + 2 * pad
    fg, bg = rng.choice(COLORS)
    stroke = 0
    if condition == "faint":
        grey = rng.randint(60, 190)
        shift = rng.choice((-1, 1)) * rng.randint(26, 40)
        bg, fg = (grey,) * 3, (grey + shift,) * 3
    if condition in ("outline", "busy", "moving"):
        fg = rng.choice([(255, 255, 255), (255, 225, 90)])
        stroke = 0 if condition == "busy" else max(1, size // 14)
        img = Image.fromarray(_texture(w, h, 60 if condition == "busy" else 90, rng))
    else:
        img = Image.new("RGB", (w, h), bg)
    draw = ImageDraw.Draw(img)
    if stroke:
        draw.multiline_text((pad + 2, pad + 2), shown, font=font, fill=(0, 0, 0))
    draw.multiline_text(
        (pad, pad),
        shown,
        font=font,
        fill=fg,
        spacing=2,
        stroke_width=stroke,
        stroke_fill=(0, 0, 0),
    )
    out = np.array(img)
    if condition == "condensed" and _script(lang) != "latin":
        out = cv2.resize(out, (int(w * 0.7), h), interpolation=cv2.INTER_AREA)
    return out


def _film(path: Path, shots: list[Any], moving: bool, rng: random.Random) -> list[Any]:
    """Encode *shots* as a low-bitrate H.264 video and return one frame of each.

    Moving shots slide a new background under the text every frame.
    """
    import cv2
    import numpy as np

    w = max(s.shape[1] for s in shots) + 16
    h = max(s.shape[0] for s in shots) + 16
    w, h = max(w + w % 2, 640), max(h + h % 2, 96)
    size = f"{w}x{h}"
    cmd = ["ffmpeg", "-y", "-v", "error", "-f", "rawvideo", "-pix_fmt", "rgb24"]
    cmd += ["-s", size, "-r", str(FPS), "-i", "-", "-threads", "2", "-c:v", "libx264"]
    cmd += ["-crf", "32", "-preset", "veryfast", "-pix_fmt", "yuv420p", str(path)]
    scene = _texture(w + 4 * HOLD, h, 90, rng) if moving else None
    with subprocess.Popen(cmd, stdin=subprocess.PIPE) as proc:
        assert proc.stdin
        for shot in shots:
            sh, sw = shot.shape[:2]
            for k in range(HOLD):
                if scene is None:
                    frame = np.full((h, w, 3), shot[0, 0], np.uint8)
                    frame[8 : 8 + sh, 8 : 8 + sw] = shot
                else:
                    frame = scene[:, 4 * k : 4 * k + w].copy()
                    area = frame[8 : 8 + sh, 8 : 8 + sw]
                    alpha = shot[:, :, 3:].astype(np.float32) / 255
                    area[:] = shot[:, :, :3] * alpha + area * (1 - alpha)
                proc.stdin.write(frame.tobytes())
    if proc.returncode:
        raise SystemExit(f"ffmpeg failed on {path}")
    cap = cv2.VideoCapture(str(path))
    frames = []
    for i in range(len(shots) * HOLD):
        good, frame = cap.read()
        if good and i % HOLD == HOLD // 2:
            frames.append(cv2.cvtColor(frame, cv2.COLOR_BGR2RGB))
    return frames


def _cutout(lang: str, text: str, rng: random.Random) -> Any:
    """Outlined text on transparency, for a background that moves."""
    import numpy as np
    from PIL import Image, ImageDraw

    size = rng.randint(20, 38)
    font = _font(lang, "plain", size, text, rng)
    if font is None:
        return None
    box = ImageDraw.Draw(Image.new("RGB", (1, 1))).textbbox((0, 0), text, font=font)
    img = Image.new("RGBA", (int(box[2]) + 12, int(box[3]) + 12), (0, 0, 0, 0))
    ImageDraw.Draw(img).text(
        (6, 6),
        text,
        font=font,
        fill=rng.choice([(255, 255, 255), (255, 225, 90)]),
        stroke_width=max(1, size // 14),
        stroke_fill=(0, 0, 0),
    )
    return np.array(img)


def _search_term(text: str, cjk: bool, rng: random.Random) -> str:
    """What someone would search for: a word with an accent, or four CJK letters."""
    if cjk:
        joined = max(text.split(), key=lambda w: (not w.isascii(), len(w)))
        start = rng.randrange(max(1, len(joined) - 3))
        return joined[start : start + 4]
    words = [w.strip(".,:;!?¿¡«»„“…()") for w in text.split()]
    return max(words, key=lambda w: (not w.isascii(), len(w)))


def read_lines() -> dict[str, list[str]]:
    lines: dict[str, list[str]] = defaultdict(list)
    for row in LINES.read_text(encoding="utf-8").splitlines():
        lang, text = row.split("\t")
        lines[lang].append(text)
    return lines


def build_corpus(out: Path, langs: list[str], repeats: int, seed: int) -> int:
    """Write images, videos, ``manifest.tsv`` and ``truth.json``; returns the count."""
    import cv2

    out.mkdir(parents=True, exist_ok=True)
    lines = read_lines()
    truth: dict[str, dict[str, str]] = {}

    def save(lang: str, condition: str, text: str, image: Any) -> None:
        name = f"{lang}_{condition}_{len(truth)}"
        cv2.imwrite(str(out / f"{name}.png"), cv2.cvtColor(image, cv2.COLOR_RGB2BGR))
        term = _search_term(text, _script(lang) != "latin", rng)
        truth[name] = {"lang": lang, "condition": condition, "text": text, "term": term}

    for lang in langs:
        rng = random.Random(f"{seed}-{lang}")
        conditions = [*CONDITIONS, *(["vertical"] if lang == "ja" else [])]
        for condition in conditions:
            filmed: list[tuple[str, Any]] = []
            for text in lines[lang] * repeats:
                if condition == "moving":
                    image = _cutout(lang, text, rng)
                elif condition == "vertical":
                    image = _draw(lang, text, "clean", rng, vertical=True)
                else:
                    image = _draw(lang, text, condition, rng)
                if image is None:
                    continue
                if condition in ("moving", "compressed"):
                    filmed.append((text, image))
                else:
                    save(lang, condition, text, image)
            if filmed:
                video = out / f"{lang}_{condition}.mp4"
                shots = [image for _, image in filmed]
                frames = _film(video, shots, condition == "moving", rng)
                for (text, _), frame in zip(filmed, frames, strict=True):
                    save(lang, condition, text, frame)
    (out / "manifest.tsv").write_text("".join(f"{n}\tdefault\n" for n in truth))
    (out / "truth.json").write_text(json.dumps(truth, ensure_ascii=False, indent=0))
    return len(truth)


def _squash(text: str) -> str:
    return " ".join(unicodedata.normalize("NFC", text).split())


def _loosen(text: str) -> str:
    return "".join(unicodedata.normalize("NFKC", text).split())


def score_reading(truth: dict[str, str], readings: list[Any]) -> dict[str, float]:
    """Every metric for one image, 0 to 1."""
    sys.path.insert(0, str(ROOT / "source"))
    import screenspace_ocr

    read = _squash(" ".join(r[1] for r in readings))
    text = _squash(truth["text"])
    want, got = _loosen(text), _loosen(read)
    blocks = difflib.SequenceMatcher(None, want, got, autojunk=False)
    kept = {i for m in blocks.get_matching_blocks() for i in range(m.a, m.a + m.size)}
    marks = [i for i, c in enumerate(want) if not c.isascii()]
    found, _ = screenspace_ocr._score_text_readings(
        readings, {"search_string": truth["term"]}
    )
    return {
        "line": float(text == read),
        "loose": float(want == got),
        "char": 2 * len(kept) / (len(want) + len(got)),
        "accent": sum(i in kept for i in marks) / len(marks) if marks else 1.0,
        "found": float(found),
    }


def lost_letters(truth: dict[str, dict], results: dict[str, list]) -> Counter[str]:
    """Letters of the true text missing from the readings, over all images."""
    lost: Counter[str] = Counter()
    for name, item in truth.items():
        want = _loosen(item["text"])
        got = _loosen(" ".join(r[1] for r in results.get(name, [])))
        for op, a, b, _, _ in difflib.SequenceMatcher(
            None, want, got, autojunk=False
        ).get_opcodes():
            if op in ("replace", "delete") and got:
                lost.update(want[a:b])
    return lost


def interval(rows: list[tuple[str, float]], rng: random.Random) -> tuple[float, float]:
    """95% interval of the mean difference, resampling whole texts."""
    groups: dict[str, list[float]] = defaultdict(list)
    for text, delta in rows:
        groups[text].append(delta)
    sums = [(sum(g), len(g)) for g in groups.values()]
    means = []
    for _ in range(1000):
        pick = rng.choices(sums, k=len(sums))
        means.append(sum(s for s, _ in pick) / sum(n for _, n in pick))
    means.sort()
    return means[24], means[974]


def score_runs(truth: dict[str, dict], old: dict, new: dict) -> list[dict[str, Any]]:
    """One row per language, condition and variant, plus an ``all`` row each."""
    groups: dict[tuple[str, str], list[tuple[str, dict, dict]]] = defaultdict(list)
    for key, before in old.items():
        item = truth[key.removesuffix("+pp")]
        pair = (score_reading(item, before), score_reading(item, new[key]))
        suffix = "+pp" if key.endswith("+pp") else ""
        groups[item["lang"], item["condition"] + suffix].append((item["text"], *pair))
        if item["condition"] != "vertical":
            groups[item["lang"], "all" + suffix].append((item["text"], *pair))
    rows = []
    for (lang, condition), items in sorted(groups.items()):
        row: dict[str, Any] = {"lang": lang, "condition": condition, "n": len(items)}
        row["worse"] = []
        for metric in METRICS:
            a = sum(o[metric] for _, o, _ in items) / len(items)
            b = sum(n[metric] for _, _, n in items) / len(items)
            row[metric] = (a, b)
            if metric in ("line", "found"):
                deltas = [(t, n[metric] - o[metric]) for t, o, n in items]
                low, high = interval(deltas, random.Random(0))
                row[metric + "_ci"] = (low, high)
                readable = row["line"][0] >= OLD_READS
                if readable and b - a <= -WORSE_BY and high < 0:
                    row["worse"].append(metric)
        rows.append(row)
    return rows


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    sub = parser.add_subparsers(dest="cmd", required=True)
    corpus = sub.add_parser("corpus", help="draw synthetic text")
    corpus.add_argument("out", type=Path)
    corpus.add_argument("langs", nargs="+", help="languages in ocr_lines.tsv")
    corpus.add_argument("--repeats", type=int, default=3)
    corpus.add_argument("--seed", type=int, default=1)
    score = sub.add_parser("score", help="compare two ocr_parity runs")
    score.add_argument("corpus", type=Path)
    score.add_argument("old", type=Path)
    score.add_argument("new", type=Path)
    args = parser.parse_args(argv)

    if args.cmd == "corpus":
        count = build_corpus(args.out, args.langs, args.repeats, args.seed)
        print(f"{count} images in {args.out}")
        return 0
    truth = json.loads((args.corpus / "truth.json").read_text())
    old = json.loads(args.old.read_text())["results"]
    new = json.loads(args.new.read_text())["results"]
    rows = score_runs(truth, old, new)
    print(f"{'':18s}{'n':>5s}" + "".join(f"{m:>14s}" for m in METRICS))
    for row in rows:
        cells = "".join(
            f"{100 * row[m][0]:7.1f}{100 * row[m][1]:7.1f}" for m in METRICS
        )
        flag = f"  WORSE {','.join(row['worse'])}" if row["worse"] else ""
        print(f"{row['lang'] + ' ' + row['condition']:18s}{row['n']:5d}{cells}{flag}")
    for lang in sorted({t["lang"] for t in truth.values()}):
        mine = {n: t for n, t in truth.items() if t["lang"] == lang}
        for label, results in (("old", old), ("new", new)):
            top = lost_letters(mine, results).most_common(14)
            print(f"{lang} {label} loses " + " ".join(f"{c}:{n}" for c, n in top))
    return 1 if any(row["worse"] for row in rows) else 0


if __name__ == "__main__":
    sys.exit(main())
