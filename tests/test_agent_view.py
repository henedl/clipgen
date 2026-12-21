"""How a tool result reads to the in-app loop's local model."""

import json

import agent_view

LIMIT = 3000


def _render(name, result, limit=LIMIT, **args):
    text = agent_view.render(name, args, result, limit)
    assert agent_view.cost(text) <= limit
    return json.loads(text)


def _rows(table):
    """A view's table as the dicts it stands for."""
    return [
        {**table.get("every_row", {}), **dict(zip(table["cols"], row, strict=True))}
        for row in table["rows"]
    ]


def _line(n, text="I am looking for the export button.", speaker=""):
    return {
        "segment_id": f"P01:{n}",
        "start": n * 4.0,
        "end": n * 4 + 3.81234,
        "text": text,
        "speaker_name": speaker,
    }


def _project(participants=2):
    return {
        "input_dir": "/Users/someone/in",
        "output_dir": "/Users/someone/out",
        "sheet": {"loaded": True, "label": "study.xlsx"},
        "participants": [
            {
                "id": f"P{n:02}",
                "has_video": True,
                "in_sheet": True,
                "duration": 3600.25,
                "transcript": {
                    "segments": 900,
                    "redacted": True,
                    "screened": True,
                    "redacting": False,
                    "analyses": {"summary": "app"},
                    "readable": n % 2 == 1,
                },
            }
            for n in range(1, participants + 1)
        ],
        "regions": {"toolbar": {"x": 0.1, "y": 0, "w": 0.5, "h": 0.2}},
        "mark_categories": {"quote": "Quote"},
        "detectors": [
            {"name": "color", "described": True, "readable": True, "ai": False},
            {"name": "timelapse", "described": True, "readable": False, "ai": False},
            {"name": "multitool", "described": False, "readable": False, "ai": False},
        ],
        "ai_enabled": True,
        "transcription_enabled": True,
    }


def test_digits_cost_what_the_tokenizer_charges():
    assert agent_view.cost("abc") == 3
    assert agent_view.cost("a1.25") == 11
    # A numeric table is cut sooner than prose of the same length.
    digits = agent_view.render("read_frame", {}, "1" * 3000, LIMIT)
    prose = agent_view.render("read_frame", {}, "a" * 2900, LIMIT)
    assert "more characters cut" in digits and "more characters cut" not in prose


def test_a_project_names_detectors_before_its_participants():
    shown = _render("get_project", _project())
    keys = list(shown)
    assert keys.index("detectors") < keys.index("participants")
    assert shown["detectors"] == ["color", "timelapse"]
    assert shown["not_for_read_frame"] == ["timelapse"]
    assert "/Users/" not in json.dumps(shown)
    first, second = _rows(shown["participants"])
    assert first == {
        "id": "P01",
        "video_seconds": 3600.25,
        "in_sheet": True,
        "transcript": "readable",
        "lines": 900,
        "analyses": ["summary"],
    }
    assert second["transcript"] == "unchecked"


def test_fifteen_participants_fit_the_smallest_window_with_detectors():
    shown = _render("get_project", _project(15))
    assert "not_shown" not in shown
    assert len(shown["participants"]["rows"]) == 15
    # A very large study loses participants from the end, and says which.
    crowded = _render("get_project", _project(200))
    kept = len(crowded["participants"]["rows"])
    assert crowded["detectors"] == ["color", "timelapse"]
    assert crowded["not_shown"]["participants"] == {
        "rows": 200 - kept,
        "from": f"P{kept + 1:02}",
    }


def test_missing_transcripts_say_so():
    project = _project()
    project["participants"][0].update(transcript=None, transcribing=True)
    project["participants"][1].update(transcript=None)
    states = [
        r["transcript"] for r in _rows(_render("get_project", project)["participants"])
    ]
    assert states == ["transcribing", "none"]


def _evidence(lines=3):
    return {
        "participant": "P01",
        "start": 0,
        "end": 60,
        "redacted": True,
        "totals": {"events": 2, "transcript": lines, "marks": 0, "observations": 1},
        "events": [
            {
                "id": f"ev_{n}",
                "detector": "color",
                "event_type": "red",
                "time_in": n * 10.0,
                "time_out": n * 10 + 2.5,
                "confidence": 0.98765,
                "region": "",
                "task_id": "ss_1",
            }
            for n in (1, 2)
        ],
        "transcript": [_line(n) for n in range(lines)],
        "marks": [],
        "observations": [
            {
                "row": 7,
                "category": "Bug",
                "severity": "Major",
                "text": "Silent failure",
                "spans": [[10.0, 13.0]],
            }
        ],
    }


def test_evidence_becomes_columns_with_shared_values_said_once():
    result = _evidence()
    shown = _render("find_evidence", result)
    assert next(iter(shown)) == "totals"
    events = shown["events"]
    assert events["every_row"] == {
        "detector": "color",
        "type": "red",
        "confidence": 0.988,
        "task_id": "ss_1",
    }
    assert (events["cols"], events["rows"][0]) == (
        ["id", "start", "end"],
        ["ev_1", 10, 12.5],
    )
    assert _rows(shown["transcript"])[1] == {
        "line_id": "P01#1",
        "start": 4,
        "end": 7.812,
        "text": "I am looking for the export button.",
    }
    # Empty kinds are only in the totals.
    assert "marks" not in shown
    assert len(json.dumps(shown)) < 0.7 * len(json.dumps(result))


def test_a_cut_falls_between_rows_and_says_where_it_happened():
    shown = _render("find_evidence", _evidence(400))
    kept = len(shown["transcript"]["rows"])
    assert 0 < kept < 400
    assert shown["not_shown"] == {"transcript": {"rows": 400 - kept, "from": kept * 4}}
    # The long table paid; the short ones are whole.
    assert len(shown["events"]["rows"]) == 2 and len(shown["observations"]["rows"]) == 1


def test_rows_the_handler_left_out_are_counted_too():
    result = _evidence()
    result["totals"]["transcript"] = 900
    assert _render("find_evidence", result)["not_shown"] == {
        "transcript": {"rows": 897}
    }


def test_a_transcript_page_names_the_line_after_the_last_one_shown():
    page = {
        "participant": "P01",
        "total": 700,
        "redacted": False,
        "screened": True,
        "segments": [_line(n, speaker="Speaker 1") for n in range(100, 600)],
        "next_offset": 600,
    }
    shown = _render("get_transcript", page, participant="P01", offset=100)
    kept = len(shown["segments"]["rows"])
    assert list(shown)[:3] == ["total", "next_offset", "rows_left"]
    assert (shown["next_offset"], shown["rows_left"]) == (100 + kept, 600 - kept)
    assert shown["segments"]["every_row"] == {"speaker": "Speaker 1"}
    last = {**page, "segments": page["segments"][-5:], "total": 700}
    assert "next_offset" not in _render("get_transcript", last, offset=695)


def test_search_hits_keep_their_neighbours_as_text():
    hit = {**_line(5), "participant": "P01", "count": 1, "speaker": ""}
    result = {
        "query": "export",
        "total_count": 1,
        "matching_lines": 1,
        "counts_by_participant": {"P01": 1},
        "redacted": {"P01": False},
        "results": [{**hit, "before": [_line(4, "Hm.")], "after": []}],
        "unchecked": ["P02"],
    }
    shown = _render("search_transcript", result)
    assert shown["unchecked"] == ["P02"]
    (row,) = _rows(shown["results"])
    assert (row["participant"], row["line_id"], row["before"]) == (
        "P01",
        "P01#5",
        ["Hm."],
    )
    empty = {**result, "total_count": 0, "counts_by_participant": {}, "results": []}
    assert _render("search_transcript", empty) == {
        "total_count": 0,
        "unchecked": ["P02"],
    }


def test_a_scan_names_its_detector_once():
    result = {
        "task_id": "ss_1",
        "status": "completed",
        "progress": 1.0,
        "detector": "color",
        "participant": "P01",
        "region": "",
        "events_total": 2,
        "events": _evidence()["events"],
    }
    shown = _render("get_scan", result)
    assert shown["events_total"] == 2
    assert shown["events"]["cols"] == ["id", "start", "end"]
    assert "task_id" not in shown["events"]["every_row"]
    running = {k: v for k, v in result.items() if not k.startswith("events")}
    assert _render("get_scan", {**running, "status": "running"})["status"] == "running"


_ANALYSIS = {
    "participant": "P01",
    "made_by": {"summary": "app", "citations": "agent:scout", "friction": "app"},
    "summary": "They got lost. They gave up.",
    "claims": ["They got lost.", "They gave up."],
    "citations": [{"claim": 2, "segment_ids": ["P01:7"], "starts": [28.0]}],
    "friction": {
        "moments": [
            {
                "segment_ids": ["P01:7"],
                "category": "frustration",
                "rationale": "Gave up",
                "score": 0.9,
                "start": 28.0,
                "end": 31.0,
            }
        ],
        "stale": True,
    },
    "report": "## Overview\n" + "Long. " * 900,
}


def test_an_analysis_puts_each_claims_lines_beside_it():
    shown = _render("get_analysis", _ANALYSIS, participant="P01")
    assert _rows(shown["summary"]) == [
        {"claim": "They got lost.", "said_at": [], "line_ids": []},
        {"claim": "They gave up.", "said_at": [28], "line_ids": ["P01#7"]},
    ]
    assert json.dumps(shown).count("They gave up.") == 1
    assert shown["made_by"] == {"citations": "agent:scout"}
    assert shown["friction_is_older_than_the_summary"] is True
    (moment,) = _rows(shown["friction"])
    assert (moment["start"], moment["why"], moment["line_ids"]) == (
        28,
        "Gave up",
        ["P01#7"],
    )
    # The report takes what is left.
    assert shown["report"].startswith("## Overview")
    assert "more characters]" in shown["report"]


def test_asking_for_citations_brings_the_claims_they_support():
    for kind in ("summary", "citations"):
        asked = {"participant": "P01", "kind": kind}
        assert agent_view.sent_args("get_analysis", asked) == {"participant": "P01"}
        shown = _render("get_analysis", _ANALYSIS, **asked)
        assert len(shown["summary"]["rows"]) == 2
        assert "friction" not in shown and "report" not in shown
    # The registry still sees, and refuses, a kind it does not know.
    odd = {"participant": "P01", "kind": "observations"}
    assert agent_view.sent_args("get_analysis", odd) == odd


def test_a_line_id_never_looks_like_a_time_and_marks_still_find_it():
    text = agent_view.render("find_evidence", {}, _evidence(), LIMIT)
    assert "P01#1" in text and "P01:" not in text
    asked = {"segment_ids": ["P01#1", "P01:2"], "label": "lost #1"}
    assert agent_view.sent_args("add_marks", asked) == {
        "segment_ids": ["P01:1", "P01:2"],
        "label": "lost #1",
    }


def test_an_analysis_names_what_is_not_stored():
    nothing = {"participant": "P02", "made_by": {}}
    assert _render("get_analysis", nothing) == {
        "participant": "P02",
        "not_stored": ["summary", "citations", "friction"],
    }
    asked = _render("get_analysis", nothing, participant="P02", kind="report")
    assert asked["not_stored"] == ["report"]


def test_findings_keep_whole_threads_and_page_by_them():
    def thread(n, answer="They want guest checkout"):
        return {
            "id": f"inv_{n}",
            "created_at": "2026-01-05T12:00:00+00:00",
            "turns": [
                {
                    "question": "Why?",
                    "status": "done",
                    "answer": answer,
                    "evidence": [
                        {"participant": "P01", "start": 4.0, "end": 9.5, "note": "asks"}
                    ],
                    "steps": 3,
                }
            ],
        }

    result = {"total": 40, "running": "", "items": []}
    result["items"] = [thread(n, f"Answer {n}.") for n in range(20)]
    shown = _render("list_findings", result, 1200, offset=10)
    kept = _rows(shown["findings"])
    assert 0 < len(kept) < 20 and shown["next_offset"] == 10 + len(kept)
    assert kept[0] == {
        "id": "inv_0",
        "date": "2026-01-05",
        "turns": [
            {
                "question": "Why?",
                "answer": "Answer 0.",
                "evidence": ["P01 4-9.5s asks"],
            }
        ],
    }
    # The running turn is the one asking, and has no answer yet.
    asking = {"total": 1, "running": "inv_1", "items": [thread(1, "")]}
    assert _rows(_render("list_findings", asking)["findings"]) == [
        {"id": "inv_1", "date": "2026-01-05"}
    ]


def test_a_finding_too_long_for_a_page_is_shortened_not_skipped():
    moment = {"participant": "P01", "start": 1.0, "end": 2.0, "note": "word " * 40}

    def shown(answer):
        turn = {"question": "Why?", "answer": answer, "evidence": [moment] * 20}
        item = {"id": "inv_1", "created_at": "2026-01-05", "turns": [turn] * 3}
        result = {"total": 1, "running": "", "items": [item]}
        view = _render("list_findings", result)
        assert "next_offset" not in view
        (row,) = _rows(view["findings"])
        assert row["shortened"] is True
        return row["turns"]

    assert shown("Guests.") == [{"question": "Why?", "answer": "Guests."}] * 3
    cut = shown("Long. " * 900)
    assert len(cut) == 3 and all(turn["answer"].endswith("…") for turn in cut)


def test_search_counts_the_lines_the_handler_left_out():
    hits = [{**_line(n), "participant": "P01"} for n in range(500)]
    result = {
        "total_count": 950,
        "matching_lines": 900,
        "counts_by_participant": {"P01": 950},
        "results": hits,
    }
    shown = _render("search_transcript", result)
    kept = len(shown["results"]["rows"])
    assert shown["not_shown"]["results"]["rows"] == 900 - kept


def test_other_results_pass_through_rounded_and_cut():
    text = agent_view.render(
        "read_frame",
        {},
        {"mean": {"h": 88.00911458333333}, "spans": [(1.23456, 2)]},
        3000,
    )
    assert json.loads(text) == {"mean": {"h": 88.009}, "spans": [[1.235, 2]]}
    long = agent_view.render("describe_detector", {}, {"rows": ["line"] * 2000}, 3000)
    assert len(long) < 3080
    assert "more characters cut; narrow the request" in long
    assert _render("find_evidence", {"error": "No."}) == {"error": "No."}
