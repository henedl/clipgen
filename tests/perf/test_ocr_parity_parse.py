"""Unit tests for ocr_parity's diff, the part that decides pass or fail."""

import json

import ocr_parity

BOX = [[0.0, 0.0], [10.0, 0.0], [10.0, 5.0], [0.0, 5.0]]


def _run(readings, seconds=1.0, growth=0.1):
    return {
        "results": readings,
        "timing": dict.fromkeys(readings, seconds),
        "stages": {},
        "memory": {"peak_mb": 900, "growth_mb_per_read": growth},
    }


def test_identical_runs_pass():
    run = _run({"a": [[BOX, "Score", 0.99]], "b": []})
    report = ocr_parity.diff_runs(run, run)
    assert (report["identical"], report["same_text"], report["changed"]) == (2, 2, [])


def test_drift_without_text_change_is_measured():
    moved = [[x + 1.5, y] for x, y in BOX]
    report = ocr_parity.diff_runs(
        _run({"a": [[BOX, "Score", 0.9]]}), _run({"a": [[moved, "Score", 0.85]]})
    )
    assert report["identical"] == 0 and report["same_text"] == 1
    assert report["score_drift"] == 0.05 and report["box_drift"] == 1.5


def test_changed_and_missing_images_fail(tmp_path, capsys):
    before = _run({"a": [[BOX, "Score", 0.9]], "gone": [[BOX, "x", 0.9]]})
    after = _run({"a": [[BOX, "Sc0re", 0.9]]}, seconds=0.5)
    (tmp_path / "b.json").write_text(json.dumps(before))
    (tmp_path / "a.json").write_text(json.dumps(after))
    assert (
        ocr_parity.main(["diff", str(tmp_path / "b.json"), str(tmp_path / "a.json")])
        == 1
    )
    out = capsys.readouterr().out
    assert "changed 2" in out and "Sc0re" in out and "after 0.5" in out


def test_growing_memory_fails_with_equal_text(tmp_path, capsys):
    steady, growing = _run({"a": []}), _run({"a": []}, growth=40.0)
    (tmp_path / "ok.json").write_text(json.dumps(steady))
    (tmp_path / "bad.json").write_text(json.dumps(growing))
    ok, bad = str(tmp_path / "ok.json"), str(tmp_path / "bad.json")
    assert ocr_parity.main(["diff", ok, bad]) == 1
    assert "+40.0 MB per read" in capsys.readouterr().out
    # A fixed limit, so only the new run decides.
    assert ocr_parity.main(["diff", bad, ok]) == 0


def test_unmeasured_memory_passes():
    run = {**_run({"a": []}), "memory": None}
    assert ocr_parity.diff_runs(run, run)["memory_grows"] is False
