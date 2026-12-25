"""The OCR lab's scoring, saved answers and what reaches the handover folder."""

import json
import sys
import threading
from pathlib import Path

import numpy as np
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import ocr_lab

LINE = [0.1, 0.1, 0.5, 0.2]
LOW = [0.1, 0.4, 0.5, 0.5]
SHARED, PRIVATE = "Runed Blade 12", "secret name"


def _sample(key, text, **extra):
    base = {"id": key, "kind": "correct", "pick": "random", "frame": f"{key}.mkv"}
    base |= {"region": None, "languages": ["en"], "height": 1000, "pair": None}
    base |= {"area": [0, 0, 1, 1], "readings": [[LINE, text, 0.9]], "ignore": []}
    return base | extra


def _answer(v="right", text="", **extra):
    line = {"v": v, "text": text, "tags": ["small"]}
    return {"lines": {"0": line}, "missed": [], "done": True, "share": False} | extra


def _score(sample, answer, readings, settings=None):
    return ocr_lab.score_sample(sample, answer, readings, settings or {})[0]


@pytest.mark.parametrize(
    ("texts", "verdict"),
    [
        (["runed blade12"], "right"),
        (["Runed", "Blade 12"], "right"),
        (["Runed Blade 120"], "close"),
        (["Runed B1ade 12"], "close"),
        (["PuMN Bh"], "wrong"),
        ([], "missed"),
    ],
)
def test_judge_line(texts, verdict):
    hits = [(LINE, text, 0.9) for text in texts]
    assert ocr_lab.judge_line(SHARED, LINE, hits) == verdict


def test_a_wider_reading_may_hold_the_line():
    wide = [([0.1, 0.1, 0.9, 0.2], "Wren: Runed Blade 12 x3", 0.9)]
    assert ocr_lab.judge_line(SHARED, LINE, wide) == "right"


def test_look_alikes_and_numbers():
    assert (
        ocr_lab.judge_line("HP 100", LINE, [(LINE, "HP lOO", 0.9)], "digits") == "right"
    )
    count = _score(
        _sample("1", "x"), _answer("text", "HP 100"), [(LINE, "HP 700", 0.9)]
    )
    assert (count["numbers"], count["numbers right"]) == (1, 0)


def test_false_readings_and_the_limit():
    sample, answer = _sample("1", SHARED), _answer()
    readings = [(LINE, SHARED, 0.7), (LOW, "vvN", 0.9)]
    count = _score(sample, answer, readings)
    assert (count["right"], count["false"]) == (1, 1)
    strict = _score(sample, answer, readings, {"ocr_confidence_threshold": 0.8})
    assert (strict["missed"], strict["false"]) == (1, 1)
    # Unclear text and neighbours outside the question never count.
    assert _score(sample, _answer("skip"), readings[:1]) == {"false": 0} | {
        ("false", "random images"): 0
    }
    assert _score({**sample, "ignore": [LOW]}, answer, readings)["false"] == 0


def test_text_the_user_added_counts_as_missed():
    answer = _answer("none", missed=[{"box": LOW, "text": "Ore", "tags": []}])
    count = _score(_sample("1", "vvN"), answer, [(LINE, "vvN", 0.9)])
    assert (count["lines"], count["missed"], count["false"]) == (1, 1, 1)


def test_settings_are_checked():
    parsed = ocr_lab.parse_settings("ocr_preprocess=true region=0,50,100,50")
    assert parsed == {"ocr_preprocess": True, "region": [0, 0.5, 1, 0.5]}
    with pytest.raises(SystemExit):
        ocr_lab.parse_settings("ocr_confidence=1")


@pytest.fixture
def lab(tmp_path, monkeypatch):
    folder, handover = tmp_path / "lab-samples", tmp_path / "lab-handover"
    (folder / "crops").mkdir(parents=True)
    pair = {"kind": "pair", "setting": ocr_lab.PAIR, "swap": True}
    pair["pair"] = [[[LINE, PRIVATE, 0.9]], [[LINE, "other", 0.9]]]
    samples = [_sample("1", SHARED), _sample("2", PRIVATE), _sample("3", "", **pair)]
    for s in samples:
        (folder / "crops" / f"{s['id']}.png").write_bytes(s["id"].encode())
    ocr_lab.save_json(folder / "samples.json", {"samples": samples})
    rows = {f"{k}.mkv": [(LINE, t, 0.9)] for k, t in (("1", SHARED), ("2", PRIVATE))}
    # A setting can join shared text with private text outside the image.
    rows["1.mkv"].append(([0.4, 0.8, 1.4, 0.9], PRIVATE, 0.9))
    monkeypatch.setattr(ocr_lab, "read_frame", lambda path, *_: rows[path.name])
    return folder, handover, ocr_lab.create_app(folder, handover).test_client()


def _post(client, key, answer):
    return client.post("/api/answer", json={"id": key, "answer": answer})


def test_answers_survive_a_restart(lab):
    folder, handover, client = lab
    assert _post(client, "1", _answer("text", "Runed Blade 13")).status_code == 200
    again = (
        ocr_lab.create_app(folder, handover).test_client().get("/api/state").get_json()
    )
    assert again["answers"]["1"]["lines"]["0"]["text"] == "Runed Blade 13"
    # The page must not learn which side is which.
    assert again["samples"][2]["sides"] == [["other"], [PRIVATE]]
    assert "swap" not in again["samples"][2]


def test_handover_holds_ticked_images_only(lab):
    folder, handover, client = lab
    ocr_lab.save_json(folder / "source.json", "/Users/someone/Recordings")
    _post(client, "1", _answer(share=True))
    _post(client, "2", _answer())
    _post(client, "3", {"choice": "left", "share": False})
    ocr_lab.run_score(folder, handover, ["", "ocr_preprocess=true"], lambda _: None)
    text = (handover / "handover.md").read_text("utf-8")
    assert SHARED in text and "| today's settings | 2 | 2 |" in text
    assert f"- {ocr_lab.PAIR}: 1" in text
    for private in (PRIVATE, "someone", ".mkv", str(folder)):
        assert private not in text
    assert [p.name for p in (handover / "images").iterdir()] == ["1.png"]
    assert PRIVATE not in json.dumps(ocr_lab.load_json(folder / "result.json", {}))

    _post(client, "1", _answer(share=False))
    assert list(handover.iterdir()) == []


def test_page_takes_only_its_own_requests(lab, tmp_path):
    folder, _, client = lab
    (tmp_path / "P01.mp4").touch()
    ocr_lab.save_json(folder / "source.json", str(tmp_path))
    assert client.get("/api/state").json["videos"] == ["P01.mp4"]
    wanted = {"videos": [1], "region": None}
    assert client.post("/api/gather", json=wanted).status_code == 400
    assert client.get("/", headers={"Host": "evil.example"}).status_code == 403
    assert client.post("/api/score", data="x").status_code == 415


def test_drop_cjk_keeps_other_text():
    rows = [(LINE, "自", 0.98), (LINE, "十 Catholicism", 0.9), (LOW, "† +0.1", 0.9)]
    kept = ocr_lab.drop_cjk(lambda pixels: rows, np.zeros(1))
    assert [r[1] for r in kept] == ["Catholicism", "† +0.1"]


def test_a_second_job_waits(lab, monkeypatch):
    client, gate = lab[2], threading.Event()
    monkeypatch.setattr(ocr_lab, "run_score", lambda *a: gate.wait(5))
    assert client.post("/api/score", json={}).status_code == 200
    # The page follows the running job when it sees this code.
    assert client.post("/api/score", json={}).status_code == 409
    gate.set()


def test_samples_stay_out_of_the_repo():
    with pytest.raises(SystemExit):
        ocr_lab.main(["score", "--folder", str(ocr_lab.ROOT / "lab")])
