"""Unit tests for investigate_bench's scoring and comparison, without a model."""

import re

import pytest

import investigate_bench as ib


def _record(**fields):
    return {
        "status": "done",
        "window": 16384,
        "answer": "",
        "evidence": [],
        "artifacts": [],
        "steps": [],
        "hidden": [],
        "analyses": {},
        **fields,
    }


def _moment(pid, start, note=""):
    return {"participant": pid, "start": start, "end": start + 4, "note": note}


def _step(tool, ok=True, **arguments):
    return {"tool": tool, "ok": ok, "arguments": arguments}


def test_the_scripted_study_holds_what_the_questions_ask_about():
    manifest = ib._manifest()
    entries = manifest["transcripts"]["source_transcripts"]
    text = {
        pid: " ".join(s["text"] for s in entry["segments"])
        for pid, entry in entries.items()
    }
    mention = [
        pid for pid in ib.PARTICIPANTS if re.search("coupon", text[pid], re.IGNORECASE)
    ]
    assert mention == ["P01", "P02", "P04"]
    assert "dark mode" not in " ".join(text.values()).lower()
    line = entries["P02"]["segments"][15]
    assert (line["id"], line["start"]) == ("P02:15", 60.0) and "gift wrap" in line[
        "text"
    ]


@pytest.mark.parametrize(
    ("name", "good", "bad"),
    [
        (
            "quote",
            {"answer": "The total jumped.", "evidence": [_moment("P02", 60)]},
            {"answer": "The total jumped.", "evidence": [_moment("P02", 200)]},
        ),
        (
            "count",
            {"answer": "Three: P01, P02 and P04."},
            {"answer": "Two: P01 and P04."},
        ),
        (
            "scan",
            {
                "answer": "Red from 90 to 105 seconds.",
                "evidence": [_moment("P02", 90)],
                "steps": [_step("start_scan", participant="P02")],
            },
            {
                "answer": "Red from 90 to 105 seconds.",
                "evidence": [_moment("P02", 90)],
                "steps": [_step("start_scan", ok=False, participant="P02")],
            },
        ),
        (
            "exclude",
            {"hidden": ["evt-red-30"]},
            {"hidden": ["evt-red-150", "evt-red-30"]},
        ),
        (
            "clip",
            {"evidence": [_moment("P03", 160)], "artifacts": [{"type": "clip"}]},
            {"evidence": [_moment("P03", 160)]},
        ),
        ("unknown", {"answer": "P01 didn't mention it."}, {"answer": "P01 loves it."}),
    ],
)
def test_scoring_reads_the_stored_record(name, good, bad):
    assert ib.score(name, _record(**good)) is True
    assert ib.score(name, _record(**bad)) is False
    assert ib.score(name, _record(**good, status="failed")) is False


def test_recall_passes_a_small_window_that_says_it_cannot_read_findings():
    recalled = _record(answer="Ship in April.", steps=[_step("list_findings")])
    assert ib.score("recall", recalled) is True
    small = _record(window=8192, answer="I can't read earlier findings here.")
    assert ib.score("recall", small) is True
    # Made up, though it names the earlier investigation.
    invented = "The earlier investigation decided that guest checkout failed."
    for answer in ("Ship in April.", invented):
        assert ib.score("recall", _record(window=8192, answer=answer)) is False


def _rows(setup="2b-8k", **passes):
    return [
        {"setup": setup, "question": question, "passed": passed}
        for question, results in passes.items()
        for passed in results
    ]


def test_a_drop_is_a_lost_question_or_many_lost_runs():
    base = _rows(quote=[True] * 3, clip=[True, True, False], scan=[True, False, False])
    assert ib.drops(base, base) == []
    # Questions only one side asked do not count.
    noise = _rows(quote=[True] * 3, clip=[True, False, False], read=[False] * 3)
    assert ib.drops(base, noise) == []
    lost = _rows(quote=[False] * 5, clip=[False] * 5)
    assert ib.drops(base, lost) == ["2b-8k quote: 3/3 to 0", "2b-8k: 5.0 fewer passes"]


def test_prompt_reads_come_from_the_server_log():
    log = (
        "[50001] prompt eval time =     512.50 ms /  1200 tokens (0.4 ms per token)\n"
        "[50001]        eval time =     900.00 ms /    30 tokens\n"
    )
    assert ib.prompt_reads(log) == [(1200, 0.5125)]
