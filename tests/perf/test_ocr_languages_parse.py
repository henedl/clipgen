"""Unit tests for ocr_languages' scoring, the part that says a model is worse."""

import ocr_languages

BOX = [[0.0, 0.0], [10.0, 0.0], [10.0, 5.0], [0.0, 5.0]]


def _truth(text, term="Größe"):
    return {"lang": "de", "condition": "small", "text": text, "term": term}


def test_reading_scores_accents_and_spaces_apart():
    full = ocr_languages.score_reading(_truth("Größe 12"), [(BOX, "Größe 12", 0.9)])
    assert set(full.values()) == {1.0}
    # A lost space fails the strict line only.
    tight = ocr_languages.score_reading(_truth("Größe 12"), [(BOX, "Größe12", 0.9)])
    assert (tight["line"], tight["loose"], tight["found"]) == (0.0, 1.0, 1.0)
    plain = ocr_languages.score_reading(_truth("Größe 12"), [(BOX, "Grosse 12", 0.9)])
    assert plain["accent"] == 0.0 and plain["char"] > 0.5
    assert ocr_languages.score_reading(_truth("Größe 12"), [])["found"] == 0.0


def test_worse_needs_a_loss_across_texts():
    truth = {f"a_{i}": _truth(f"Größe {i}") for i in range(12)}
    right = {n: [(BOX, t["text"], 0.9)] for n, t in truth.items()}
    wrong = {n: [(BOX, "Grobe", 0.9)] for n in truth}
    one_off = {**right, "a_3": wrong["a_3"]}

    def flagged(old, new):
        rows = ocr_languages.score_runs(truth, old, new)
        return {row["condition"]: "line" in row["worse"] for row in rows}

    assert flagged(right, wrong) == {"all": True, "small": True}
    assert flagged(right, one_off) == {"all": False, "small": False}
    # A line the old model could not read either proves nothing.
    assert flagged(wrong, wrong) == {"all": False, "small": False}


def test_every_line_has_a_language():
    lines = ocr_languages.read_lines()
    assert {"de", "fr", "es", "ja"} <= set(lines)
    assert all(text.strip() for texts in lines.values() for text in texts)
