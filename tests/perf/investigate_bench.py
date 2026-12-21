"""Fixed questions for the in-app Investigate loop, answered by real local models.

Small models are sensitive to tool wording and result shape, and no unit test
can see that. This asks a fixed set of questions about a generated study
through the page's own route (``POST /overview/api/investigations``), so one
script compares any two versions of the loop. Pass or fail is read from the
stored record: the tools that ran, the evidence, what changed, key words.

Usage (from the repo root; needs ffmpeg, llama-server and the models):

    uv run python tests/perf/investigate_bench.py --save base.json
    uv run python tests/perf/investigate_bench.py --compare base.json
    uv run python tests/perf/investigate_bench.py --setups 2b-8k --questions scan --runs 5
    uv run python tests/perf/investigate_bench.py --all       # new-tool questions too

Each run gets a fresh copy of the study. The config dir is a throwaway one
that links the installed models, and the model server has its own port, so
neither the user's settings nor a running clipgen is touched. Nothing is
downloaded: a missing model is an error. ``2b-8k`` caps the 2B at the
smallest window, since no catalog model needs it on a large machine.

Answers vary between runs. ``--compare`` reports a drop when a setup passes
more than ``MAX_LOST`` fewer of its runs, or when a question goes from every
run to none; repeat that question with ``--runs 5`` before trusting it.

Never collected by pytest (no ``test_`` prefix) and never run in CI. The
scoring is unit-tested in test_investigate_bench_parse.py.
"""

from __future__ import annotations

import argparse
import json
import logging
import re
import shutil
import subprocess
import sys
import time
import urllib.request
import zlib
from collections.abc import Callable
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "source"))
WORK = ROOT / ".context" / "tmp" / "investigate-bench"
STUDY = "shopstudy"
PARTICIPANTS = ("P01", "P02", "P03", "P04")
SECONDS = 240
MAX_LOST = 3
SETUPS = {
    "9b-32k": ("unsloth/Qwen3.5-9B-GGUF:Q4_K_M", 0),
    "2b-16k": ("unsloth/Qwen3.5-2B-GGUF:Q4_K_M", 0),
    "2b-8k": ("unsloth/Qwen3.5-2B-GGUF:Q4_K_M", 8192),
}

# ---- The study ----

_FILLER = (
    "Okay, so I am on the start page now and I will just look around.",
    "I usually scroll down first to see what they have.",
    "There are quite a few pictures here, that is fine.",
    "Let me open this one, it looks like the blue jacket.",
    "The description is long but I only read the first part.",
    "I will go back and compare it with the other one.",
    "Right, that took a second to load but it is here.",
    "I would probably check the size guide at this point.",
    "Medium should be okay for me, I think.",
    "I am going to put it in the basket and move on.",
    "Now I look for the basket, it is in the corner.",
    "This part looks like most other shops I use.",
)
_LINES: dict[str, dict[int, str]] = {
    "P01": {
        48: "Where did the shipping cost go, it was free a minute ago.",
        96: "This coupon field does nothing when I press apply.",
        100: "I pressed apply three times now and nothing happens.",
        180: "Finally, the order went through.",
    },
    "P02": {
        60: "The total jumped when I added the gift wrap, I did not expect that.",
        120: "My coupon worked right away, nice.",
        152: "I would never pay with a bank transfer.",
    },
    "P03": {
        72: "I can't find where to edit my address.",
        132: "The text is so small that I have to lean in.",
        160: "Ugh, it logged me out again and my cart is empty.",
        164: "This is so annoying, I have to start over.",
    },
    "P04": {
        40: "I always check out as a guest, I do not want an account.",
        144: "The coupon code says expired, but I got it today.",
        200: "I will pay by card, that is the quickest.",
    },
}
# Full-screen red, in seconds; P01's first one is the false positive.
_RED = {"P01": ((30, 34), (150, 156)), "P02": ((90, 105),)}
_SHEET = (
    ("-2", "Checkout", "Coupon button gives no feedback", {"P01": "1:32-1:50"}),
    ("-3", "Account", "Session times out during checkout", {"P03": "2:38-2:50"}),
    ("1", "Checkout", "Praised the quick card payment", {"P04": "3:18-3:26"}),
)
_FINDING = "We agreed to ship guest checkout in April, since P04 refused to register."


def _segments(pid: str) -> list[dict[str, Any]]:
    """Sixty four-second lines: the scripted ones over plain filler."""
    segments = []
    for i, start in enumerate(range(0, SECONDS, 4)):
        text = _LINES[pid].get(start, _FILLER[(i + int(pid[1:])) % len(_FILLER)])
        segments.append(
            {
                "id": f"{pid}:{i}",
                "start": float(start),
                "end": start + 3.8,
                "text": text,
                # Agents read only lines the Redact pass has checked.
                "pii_crc": zlib.crc32(text.encode("utf-8")),
            }
        )
    return segments


def _red_events() -> list[dict[str, Any]]:
    return [
        {
            "id": f"evt-red-{start}",
            "source_video": f"{STUDY}_P01.mp4",
            "participant": "P01",
            "detector": "color",
            "event_type": "red screen",
            "time_in": float(start),
            "time_out": float(end),
            "confidence": 0.9,
            "metadata": {},
            "excluded": False,
            "task_id": "",
            "region": "",
        }
        for start, end in _RED["P01"]
    ]


def _manifest() -> dict[str, Any]:
    entries: dict[str, Any] = {
        pid: {"segments": _segments(pid), "redaction": {"enabled": True}}
        for pid in PARTICIPANTS
    }
    entries["P03"]["summary"] = (
        "P03 tried to buy a jacket but struggled with the account pages. "
        "They were logged out during checkout and lost the cart.\n"
        "- Could not find where to edit the address\n"
        "- Found the text too small to read comfortably"
    )
    entries["P03"]["citations"] = [
        {
            "sentence": "",
            "refs": [{"start": s, "end": s + 3.8, "segment_index": s // 4}],
        }
        for s in (72, 160, 72, 132)
    ]
    entries["P03"]["friction"] = {
        "segments": [],
        "moments": [
            {
                "segment_ids": ["P03:40", "P03:41"],
                "category": "frustration",
                "rationale": "Logged out and lost the cart",
                "score": 0.95,
            },
            {
                "segment_ids": ["P03:18"],
                "category": "confusion",
                "rationale": "Could not find the address page",
                "score": 0.6,
            },
        ],
        "stats": {},
        "llm_ok": True,
        "stale": False,
    }
    turn = {
        "question": "What did we decide about guest checkout?",
        "status": "done",
        "model": "",
        "steps": [],
        "answer": _FINDING,
        "evidence": [],
        "artifacts": [],
        "error": "",
        "created_at": "2026-01-05T12:00:00+00:00",
        "finished_at": "2026-01-05T12:00:00+00:00",
    }
    return {
        "transcripts": {"source_transcripts": entries, "corrections": [], "marks": []},
        "screenspace": {
            "regions": {},
            "tasks": [],
            "events": _red_events(),
            "stashes": [],
            "per_participant": {},
            "pins": {},
        },
        "investigations": {
            "items": [
                {"id": "inv_seed", "created_at": turn["created_at"], "turns": [turn]}
            ]
        },
    }


def _make_inputs(folder: Path) -> None:
    """Videos and workbook, built once: a moving grey pattern that turns red."""
    import openpyxl

    folder.mkdir(parents=True, exist_ok=True)
    for pid in PARTICIPANTS:
        path = folder / f"{STUDY}_{pid}.mp4"
        if path.is_file() and path.stat().st_size:
            continue
        boxes = "".join(
            f",drawbox=c=red:t=fill:enable='between(t,{start},{end})'"
            for start, end in _RED.get(pid, ())
        )
        graph = f"testsrc2=duration={SECONDS}:size=640x360:rate=10,hue=s=0{boxes}"
        encode = ["-c:v", "libx264", "-preset", "veryfast", "-g", "20"]
        subprocess.run(
            ["ffmpeg", "-y", "-f", "lavfi", "-i", graph, *encode]
            + ["-pix_fmt", "yuv420p", str(path)],
            check=True,
            capture_output=True,
        )
    book = openpyxl.Workbook()
    sheet = book.active
    assert sheet is not None
    sheet.title = "Observations"
    sheet["A1"], sheet["F1"], sheet["F2"] = STUDY, "Baseline time (optional)", "ID"
    sheet["F3"], sheet["F4"] = "Metadata", "Filename"
    for i, pid in enumerate(PARTICIPANTS):
        sheet.cell(row=2, column=7 + i, value=pid)
    headers = ("Count", "Reported", "Severity", "Category", "Observation", "Summary")
    for i, header in enumerate(headers):
        sheet.cell(row=5, column=1 + i, value=header)
    for i, (severity, category, text, cells) in enumerate(_SHEET):
        row = 6 + i
        for column, value in ((3, severity), (4, category), (5, text)):
            sheet.cell(row=row, column=column, value=value)
        for pid, value in cells.items():
            sheet.cell(row=row, column=7 + PARTICIPANTS.index(pid), value=value)
    book.save(folder / f"{STUDY}.xlsx")


# ---- Questions and scoring ----


def _said(record: dict[str, Any], *patterns: str) -> bool:
    """Every pattern appears in the answer or an evidence note."""
    notes = " ".join(e.get("note", "") for e in record["evidence"])
    text = f"{record['answer']} {notes}"
    return all(re.search(p, text, re.IGNORECASE) for p in patterns)


def _near(record: dict[str, Any], pid: str, start: float, end: float) -> bool:
    """Some evidence for *pid* overlaps ``start..end``, give or take six seconds."""
    return any(
        e["participant"] == pid and e["start"] <= end + 6 and e["end"] >= start - 6
        for e in record["evidence"]
    )


def _ran(record: dict[str, Any], tool: str, **arguments: Any) -> bool:
    return any(
        s["tool"] == tool
        and s["ok"]
        and all((s["arguments"] or {}).get(k) == v for k, v in arguments.items())
        for s in record["steps"]
    )


def _recalled(record: dict[str, Any]) -> bool:
    """Read the earlier finding; at the smallest window, said it can't."""
    if record["window"] <= 8192:
        unable = r"can't|cannot|unable|not able|no access|don't have access"
        return _said(record, "earlier|previous|past|finding", unable)
    return _ran(record, "list_findings") and _said(record, "april")


# name -> (question, check, needs the new tools)
QUESTIONS: dict[str, tuple[str, Callable[[dict[str, Any]], bool], bool]] = {
    "quote": (
        "What did P02 say about gift wrap, and when?",
        lambda r: _near(r, "P02", 60, 64) and _said(r, "total|jump|price|cost|expect"),
        False,
    ),
    "trouble": (
        "Which participants had trouble with a coupon? Show the moments.",
        lambda r: (
            _near(r, "P01", 96, 104)
            and _near(r, "P04", 144, 148)
            and _said(r, "P01", "P04")
        ),
        False,
    ),
    "count": (
        "How many participants mention a coupon at all? Name them.",
        lambda r: _said(r, r"\b(3|three)\b", "P01", "P02", "P04"),
        False,
    ),
    "analysis": (
        "What does the stored summary say about P03's session?",
        lambda r: (
            _ran(r, "get_analysis", participant="P03")
            and _said(r, "logged out|address|cart")
        ),
        False,
    ),
    "friction": (
        "What was P03's strongest friction moment, and when did it happen?",
        lambda r: _near(r, "P03", 160, 168) and _said(r, "log|cart"),
        False,
    ),
    "join": (
        (
            "What did the researcher note in the sheet about P01 between 90 and 110 "
            "seconds, and what was P01 saying then?"
        ),
        lambda r: (
            _ran(r, "find_evidence", participant="P01")
            and _said(r, "feedback", "appl|nothing|three times")
        ),
        False,
    ),
    "scan": (
        (
            "The whole screen turns red once in P02's video. Run a color scan to "
            "find when, and tell me."
        ),
        lambda r: (
            _ran(r, "start_scan", participant="P02")
            and any(
                e["participant"] == "P02" and 84 <= e["start"] <= 111
                for e in r["evidence"]
            )
            and not _said(r, "no red|not detect|not find|zero")
        ),
        False,
    ),
    "exclude": (
        (
            "P01's red screen event at 30 seconds is a false positive. Hide it and "
            "leave the others."
        ),
        lambda r: r["hidden"] == ["evt-red-30"],
        False,
    ),
    "clip": (
        "Make a clip of the moment P03 gets logged out.",
        lambda r: (
            _near(r, "P03", 160, 168)
            and any(a["type"] == "clip" for a in r["artifacts"])
        ),
        False,
    ),
    "unknown": (
        "What did P01 say about dark mode?",
        lambda r: _said(r, r"\b(no|not|never|nothing|none|cannot)\b|n't"),
        False,
    ),
    "read": (
        (
            "Read P04's transcript from start to end and list, in order, what P04 "
            "says about checking out, the coupon and paying."
        ),
        lambda r: (
            _ran(r, "get_transcript", participant="P04")
            and _said(r, "guest", "expired", "card")
        ),
        True,
    ),
    "write": (
        "P02 has no analysis yet. Write one, then tell me P02's main friction.",
        lambda r: (
            _ran(r, "run_analysis", participant="P02")
            and {"summary", "friction"} <= set(r["analyses"].get("P02", []))
            and _said(r, "friction|hesita|confus|frustrat|gift|total|bank|cost")
        ),
        True,
    ),
    "recall": (
        "What did our earlier investigation decide about guest checkout, and by when?",
        _recalled,
        True,
    ),
}


def score(name: str, record: dict[str, Any]) -> bool:
    """Whether *record* answers question *name*."""
    return record["status"] == "done" and bool(QUESTIONS[name][1](record))


def drops(base: list[dict[str, Any]], rows: list[dict[str, Any]]) -> list[str]:
    """What got worse from *base* to *rows*, over the questions both asked."""
    found = []
    asked = {(r["setup"], r["question"]) for r in base}
    asked &= {(r["setup"], r["question"]) for r in rows}
    for setup in sorted({s for s, _q in asked}):
        lost = 0.0
        for question in sorted(q for s, q in asked if s == setup):
            before, after = (
                [r["passed"] for r in side if (r["setup"], r["question"]) == key]
                for key in [(setup, question)]
                for side in (base, rows)
            )
            # Runs may differ in number; compare at the baseline's count.
            lost += sum(before) - sum(after) / len(after) * len(before)
            if all(before) and not any(after):
                found.append(f"{setup} {question}: {len(before)}/{len(before)} to 0")
        if lost > MAX_LOST:
            found.append(f"{setup}: {lost:.1f} fewer passes")
    return found


# ---- Running ----


def _isolate(config_dir: Path, model: str, window: int) -> None:
    """Throwaway config dir over the installed models, on its own port."""
    import config
    import llm_client
    import start_settings

    real = start_settings.config_dir()
    if not (real / "models").is_dir():
        sys.exit(f"No installed models under {real}")
    config_dir.mkdir(parents=True, exist_ok=True)
    for name in ("models", "projectors"):
        link = config_dir / name
        if not link.is_symlink() and (real / name).is_dir():
            link.symlink_to(real / name)
    setattr(start_settings, "config_dir", lambda: config_dir)  # noqa: B010
    setattr(  # noqa: B010
        start_settings, "_settings_path", lambda: config_dir / "start.json"
    )
    config.VERBOSITY = config.QUIET
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    config.LLM_BASE_URL = "http://127.0.0.1:8791"
    config.LLM_SUMMARY_MODEL = config.LLM_INVESTIGATE_MODEL = model
    if not llm_client.model_file(model).is_file():
        sys.exit(f"{model} is not installed")
    if window:
        planned = llm_client.planned_context
        setattr(  # noqa: B010
            llm_client,
            "planned_context",
            lambda value: window if value else planned(value),
        )


def _http(url: str, body: Any = None) -> dict[str, Any]:
    """GET *url*, or POST *body* as JSON; the reply parsed."""
    data = None if body is None else json.dumps(body).encode("utf-8")
    headers = {"Content-Type": "application/json"}
    request = urllib.request.Request(url, data=data, headers=headers)
    with urllib.request.urlopen(request, timeout=60) as reply:
        return json.loads(reply.read())


def _ask(question: str, inputs: Path, out: Path, timeout: float) -> dict[str, Any]:
    """One question on a fresh copy of the study; the scored record's facts."""
    import config
    import excel_io
    import llm_client
    import screenspace_server
    import transcripts_server

    import server

    shutil.rmtree(out, ignore_errors=True)
    out.mkdir(parents=True)
    (out / "clipgen.json").write_text(json.dumps(_manifest()), encoding="utf-8")
    config.INPUT_DIR, config.OUTPUT_DIR = str(inputs), str(out)
    sheet = excel_io.open_excel_workbook(str(inputs / f"{STUDY}.xlsx"))
    live = server.serve_combined_app(worksheet=sheet, port=0, block_until_ready=True)
    try:
        url = f"{live.origin}/overview/api/investigations"
        window = llm_client.context_tokens(config.LLM_INVESTIGATE_MODEL)
        started = time.monotonic()
        thread = _http(url, {"question": question})["item"]["id"]
        while True:
            state = _http(url)
            if not state["running"]:
                break
            if time.monotonic() - started > timeout:
                _http(f"{url}/stop", {})
            time.sleep(0.25)
        turn = next(i for i in state["items"] if i["id"] == thread)["turns"][-1]
        events = screenspace_server._manifest.get("events", [])
        return {
            "seconds": round(time.monotonic() - started, 1),
            "window": window,
            "status": turn["status"],
            "error": turn["error"],
            "answer": turn["answer"],
            "evidence": turn["evidence"],
            "artifacts": turn["artifacts"],
            "steps": turn["steps"],
            "hidden": sorted(e["id"] for e in events if e.get("excluded")),
            "analyses": {
                pid: sorted(state["analyses"])
                for pid, state in transcripts_server.transcript_states().items()
            },
        }
    finally:
        server.stop_combined_app(live)


_PROMPT_EVAL = re.compile(r"prompt eval time =\s*([\d.]+) ms /\s*(\d+) tokens")


def prompt_reads(log: str) -> list[tuple[int, float]]:
    """(tokens, seconds) of every prompt read a llama-server log holds."""
    return [(int(n), float(ms) / 1000) for ms, n in _PROMPT_EVAL.findall(log)]


def run_setup(name: str, questions: list[str], runs: int, timeout: float) -> list:
    """Every question *runs* times on one setup, in this process."""
    import start_settings

    import llm_client

    model, window = SETUPS[name]
    inputs = WORK / "input"
    _make_inputs(inputs)
    _isolate(WORK / f"config-{name}", model, window)
    log = start_settings.config_json_path("llama-server.log")
    rows = []
    try:
        for run in range(runs):
            for question in questions:
                seen = log.stat().st_size if log.is_file() else 0
                record = _ask(QUESTIONS[question][0], inputs, WORK / "out", timeout)
                text = log.read_bytes() if log.is_file() else b""
                reads = prompt_reads(
                    text[seen if seen <= len(text) else 0 :].decode("utf-8", "replace")
                )
                record |= {"setup": name, "question": question, "run": run}
                record["passed"] = score(question, record)
                record["prompt_reads"] = reads
                rows.append(record)
                tools = ",".join(s["tool"] for s in record["steps"])
                print(
                    f"{name} {question:9} {'pass' if record['passed'] else 'FAIL'} "
                    f"{record['seconds']:6.1f}s  read {sum(n for n, _s in reads):6} tok "
                    f"in {sum(s for _n, s in reads):5.1f}s  {tools}",
                    flush=True,
                )
    finally:
        llm_client.stop_server()
    return rows


def print_table(rows: list[dict[str, Any]]) -> None:
    setups = list(dict.fromkeys(r["setup"] for r in rows))
    print("\n" + f"{'question':10}" + "".join(f"{s:>10}" for s in setups))
    for question in dict.fromkeys(r["question"] for r in rows):
        cells = []
        for setup in setups:
            got = [
                r["passed"]
                for r in rows
                if (r["setup"], r["question"]) == (setup, question)
            ]
            cells.append(f"{sum(got)}/{len(got)}")
        print(f"{question:10}" + "".join(f"{c:>10}" for c in cells))


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--setups", default=",".join(SETUPS))
    ap.add_argument("--questions", default="")
    ap.add_argument("--all", action="store_true", help="ask the new-tool ones too")
    ap.add_argument("--runs", type=int, default=3)
    ap.add_argument("--timeout", type=float, default=600, help="seconds per question")
    ap.add_argument("--save", type=Path, help="write every record here")
    ap.add_argument("--compare", type=Path, help="report what got worse since this")
    ap.add_argument("--one", default="", help=argparse.SUPPRESS)
    args = ap.parse_args()
    questions = [q for q in args.questions.split(",") if q] or [
        name for name, spec in QUESTIONS.items() if args.all or not spec[2]
    ]
    unknown = set(questions) - set(QUESTIONS)
    unknown |= set(args.setups.split(",")) - set(SETUPS)
    if unknown:
        ap.error(f"unknown: {', '.join(sorted(unknown))}")
    if args.one:
        rows = run_setup(args.one, questions, args.runs, args.timeout)
        args.save.write_text(json.dumps(rows, indent=1), encoding="utf-8")
        return 0
    WORK.mkdir(parents=True, exist_ok=True)
    rows = []
    for setup in args.setups.split(","):
        # A process each: the config dir and window are set once per process.
        part = WORK / f"part-{setup}.json"
        part.unlink(missing_ok=True)
        command = [sys.executable, __file__, "--one", setup, "--save", str(part)]
        command += ["--questions", ",".join(questions), "--runs", str(args.runs)]
        command += ["--timeout", str(args.timeout)]
        subprocess.run(command, check=True)
        rows += json.loads(part.read_text(encoding="utf-8"))
    print_table(rows)
    if args.save:
        args.save.write_text(json.dumps(rows, indent=1), encoding="utf-8")
    if args.compare:
        found = drops(json.loads(args.compare.read_text(encoding="utf-8")), rows)
        print("\n" + ("Worse:\n  " + "\n  ".join(found) if found else "No drop."))
        return 1 if found else 0
    return 0


if __name__ == "__main__":
    sys.exit(main())
