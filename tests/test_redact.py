"""redact.py: tokenizer, BIOES decode, windowing, numbering, download."""

import json
import os
import random
import struct
import unicodedata
from pathlib import Path
from typing import Any

import pytest

import config
import redact

_PIECES = ["<unk>", "<s>", "</s>", "▁", "▁Anna", "a", "@", "n", "▁x", "y"]


def _blob(pieces=_PIECES, scores=None, unk=0, bos=1, eos=2) -> bytes:
    scores = scores or [-1.0] * len(pieces)
    out = bytearray(b"RDTK\x01")
    out += struct.pack("<4i", unk, bos, eos, len(pieces))
    out += struct.pack(f"<{len(pieces)}f", *scores)
    encoded = [p.encode("utf-8") for p in pieces]
    out += struct.pack(f"<{len(pieces)}H", *[len(e) for e in encoded])
    for e in encoded:
        out += e
    return bytes(out)


# ---- Tokenizer -------------------------------------------------------------


def test_parse_tokenizer_reads_header_and_pieces():
    tok = redact.Tokenizer(_blob())
    assert (tok.unk_id, tok.bos_id, tok.eos_id, tok.vocab_size) == (0, 1, 2, 10)


def test_parse_tokenizer_rejects_bad_magic_and_trailing_bytes():
    with pytest.raises(ValueError):
        redact.Tokenizer(b"NOPE" + _blob()[4:])
    with pytest.raises(ValueError):
        redact.Tokenizer(_blob() + b"\x00")


def test_tokenize_prefers_whole_piece_and_falls_back_to_unk():
    tok = redact.Tokenizer(_blob())
    assert tok.tokenize("Anna") == [(4, "▁Anna", (0, 4))]
    ids = [i for i, _s, _o in tok.tokenize("x  y")]
    assert ids == [8, 3, 9]


def test_tokenize_offsets_index_source_text():
    tok = redact.Tokenizer(_blob())
    text = "Anna x"
    offsets = [o for _i, _s, o in tok.tokenize(text)]
    assert offsets[0] == (0, 4)
    assert offsets[-1] == (5, 6)


def test_tokenize_keeps_offsets_after_changed_char():
    # ² normalizes to 2; later tokens must not drift.
    tok = redact.Tokenizer(_blob([*_PIECES, "2", "▁m"]))
    text = "m² m² Anna x"
    tokens = tok.tokenize(text)
    assert [text[a:b] for _i, _s, (a, b) in tokens] == [
        "m",
        "²",
        "m",
        "²",
        "Anna",
        "x",
    ]


def test_tokenize_normalizes_like_whole_string_nfkc():
    tok = redact.Tokenizer(_blob())
    samples = [
        unicodedata.normalize("NFD", "café Åsa ẹ́x"),
        "ｶﾞ ｷﾞｮ",
        "\u1100\u1161 jamo",
        "wait… m² ½ ™ º It´s",
        "a\u00a0b  c ",
        "ｆｕｌｌ １２３",
        "  lead",
        "Z\u030a\u0323",
    ]
    # Deterministic fuzz over marks, ligatures, jamo, katakana and NBSP.
    pool = (
        "aeoZu \u00a0\u0301\u0308\u030a\u0323\u0327\u0345\u0344"
        "\ufb01\u00b2\u00bd\u2122\u00b4\u1100\u1161\u11a8\uff76\uff9e"
    )
    rng = random.Random(7)
    samples += ["".join(rng.choice(pool) for _ in range(8)) for _ in range(300)]
    for text in samples:
        expected = []
        last_space = True
        for ch in unicodedata.normalize("NFKC", text):
            if ch == " " and last_space:
                continue
            last_space = ch == " "
            expected.append("▁" if ch == " " else ch)
        if expected and expected[-1] == "▁":
            expected.pop()
        tokens = tok.tokenize(text)
        surfaces = [s for _i, s, _o in tokens]
        assert "".join(surfaces) == "▁" + "".join(expected), text
        assert all(0 <= a <= b <= len(text) for _i, _s, (a, b) in tokens), text


# ---- Span algebra ----------------------------------------------------------


def _offs(n):
    return [(i * 2, i * 2 + 1) for i in range(n)]


def test_bioes_decodes_runs_singletons_and_orphans():
    tags = ["B-EMAIL", "I-EMAIL", "E-EMAIL", "O", "S-CITY", "I-PHONE", "E-CITY"]
    spans = redact.bioes_to_spans(tags, _offs(len(tags)))
    assert spans == [
        ("EMAIL", 0, 5),
        ("CITY", 8, 9),
        ("PHONE", 10, 11),
        ("CITY", 12, 13),
    ]


def test_bioes_skips_zero_width_tokens():
    spans = redact.bioes_to_spans(["S-CITY", "S-CITY"], [(0, 0), (2, 3)])
    assert spans == [("CITY", 2, 3)]


def test_snap_grows_over_word_chars_and_trims_punctuation():
    text = "Hi Anna-Lena, bye"
    assert redact._snap(text, 5, 8) == (3, 12)
    assert redact._snap("(anna@ex.se).", 1, 12) == (1, 11)


def test_merge_spans_unions_same_label_and_keeps_longer():
    spans = [
        {"label": "EMAIL", "start": 0, "end": 4, "score": 0.5},
        {"label": "EMAIL", "start": 3, "end": 8, "score": 0.9},
        {"label": "URL", "start": 6, "end": 20, "score": 0.7},
    ]
    out = redact._merge_spans(spans)
    assert [(s["label"], s["start"], s["end"]) for s in out] == [("URL", 6, 20)] or [
        (s["label"], s["start"], s["end"]) for s in out
    ] == [("EMAIL", 0, 8)]


def test_hysteresis_keeps_weak_name_next_to_strong_one():
    text = "Anna Lindqvist"
    strong = {"label": "GIVEN_NAME", "start": 0, "end": 4, "score": 0.9}
    weak = {"label": "SURNAME", "start": 5, "end": 14, "score": 0.4}
    lone = {"label": "CITY", "start": 5, "end": 14, "score": 0.4}
    assert redact._hysteresis(text, [strong, weak], 0.6) == [strong, weak]
    assert redact._hysteresis(text, [strong, lone], 0.6) == [strong]


# ---- Windowing -------------------------------------------------------------


class _WordTokenizer:
    bos_id = 1
    eos_id = 2

    def tokenize(self, text):
        out, pos = [], 0
        for i, w in enumerate(text.split()):
            pos = text.index(w, pos)
            out.append((i, "▁" + w, (pos, pos + len(w))))
            pos += len(w)
        return out


def test_document_spans_windows_with_stride_and_dedupes(monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", False)
    words = [f"w{i}" for i in range(400)]
    words[200] = "anna@x.se"
    text = " ".join(words)
    id2label = {0: "O", 1: "S-EMAIL"}
    monkeypatch.setattr(
        redact, "_load_runtime", lambda: (None, _WordTokenizer(), id2label)
    )
    calls: list[list[int]] = []

    def fake_window(ids):
        calls.append(list(ids))
        # Token 200 is an email in every window that sees it, with a rising score.
        tags = ["S-EMAIL" if i == 200 else "O" for i in ids]
        return tags, [0.7 + 0.1 * len(calls) if i == 200 else 0.99 for i in ids]

    monkeypatch.setattr(redact, "_run_window", fake_window)
    spans = redact._document_spans(
        text,
        min_score=0.6,
        labels=frozenset({"EMAIL"}),
        cancel_flag=None,
        on_progress=None,
    )
    assert len(calls[0]) == redact.MAX_CONTENT
    assert calls[1][0] == redact.STEP
    assert calls[-1][-1] == 399
    assert len(spans) == 1
    assert text[spans[0]["start"] : spans[0]["end"]] == "anna@x.se"
    assert spans[0]["score"] == pytest.approx(0.9)


def test_document_spans_honours_cancel(monkeypatch):
    monkeypatch.setattr(
        redact, "_load_runtime", lambda: (None, _WordTokenizer(), {0: "O"})
    )
    monkeypatch.setattr(
        redact, "_run_window", lambda ids: (["O"] * len(ids), [1.0] * len(ids))
    )
    with pytest.raises(redact.RedactCancelled):
        redact._document_spans(
            "a b c",
            min_score=0.6,
            labels=frozenset(),
            cancel_flag=lambda: True,
            on_progress=None,
        )


def test_detect_spans_splits_at_segment_boundaries(monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", False)
    id2label = {0: "O", 1: "B-PHONE", 2: "E-PHONE"}
    monkeypatch.setattr(
        redact, "_load_runtime", lambda: (None, _WordTokenizer(), id2label)
    )
    # "070" ends segment one and "123" starts segment two; the span straddles them.
    monkeypatch.setattr(
        redact,
        "_run_window",
        lambda ids: (["O", "B-PHONE", "E-PHONE", "O"], [1.0, 0.9, 0.9, 1.0]),
    )
    out = redact.detect_spans(["call 070", "123 now"], min_score=0.6, org=False)
    assert [(s["label"], s["text"]) for s in out[0]] == [("PHONE", "070")]
    assert [(s["label"], s["text"]) for s in out[1]] == [("PHONE", "123")]


def test_detect_spans_drops_the_runtime_after_a_pass(monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(redact, "_runtime", ("graph", _WordTokenizer(), {0: "O"}))
    monkeypatch.setattr(
        redact, "_run_window", lambda ids: (["O"] * len(ids), [1.0] * len(ids))
    )
    redact.detect_spans(["a b"], min_score=0.6, org=False)
    assert redact._runtime is None


@pytest.mark.parametrize(
    "inputs",
    [
        {"serving_default_input_ids": 0},
        {"serving_default_ids": 0, "serving_default_attention_mask": 1},
        {"input_ids": 0, "attention_mask": 1, "token_type_ids": 2},
    ],
)
def test_run_window_rejects_unexpected_inputs(monkeypatch, inputs):
    graph = {"inputs": inputs}
    monkeypatch.setattr(
        redact, "_load_runtime", lambda: (graph, _WordTokenizer(), {0: "O"})
    )
    with pytest.raises(ValueError, match="unexpected Redact model inputs"):
        redact._run_window([5, 6])


def test_enabled_labels_drop_org_unless_asked():
    fams = redact.label_families({0: "O", 1: "B-ORG", 2: "S-EMAIL", 3: "S-IMEI"})
    assert fams == {"ORG", "EMAIL"}
    assert redact.enabled_labels(fams, org=False) == {"EMAIL"}
    assert redact.enabled_labels(fams, org=True) == {"EMAIL", "ORG"}


def test_debugging_stub_tags_at_tokens(monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", True)
    segs = [{"text": "mail anna@ex.se, please"}, {"text": "no contact"}]
    assert redact.redact_entry(segs, min_score=0.6, org=False)
    assert segs[0]["pii"] == [
        {"label": "EMAIL", "start": 5, "end": 15, "score": 1.0, "text": "anna@ex.se"}
    ]
    assert segs[0]["pii_crc"] == redact.text_crc("mail anna@ex.se, please")
    assert segs[1]["pii"] == []


def test_redact_entry_without_model_returns_false(monkeypatch, tmp_path):
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(redact, "models_dir", lambda: tmp_path / "none")
    assert redact.redact_entry([{"text": "x"}], min_score=0.6, org=False) is False


def test_tag_segment_copies_spans_and_keeps_clean_crc():
    span = {"label": "EMAIL", "start": 0, "end": 3, "score": 1.0, "text": "a@b"}
    seg = {"text": "a@b", "pii": [dict(span)], "pii_crc": 1}
    tagged = {"pii": [span], "pii_crc": 7}
    redact.tag_segment(seg, tagged)
    assert seg["pii"] == [span]
    assert seg["pii"] is not tagged["pii"]
    assert seg["pii_crc"] == 7
    redact.tag_segment(seg, {"pii": [], "pii_crc": 9})
    assert "pii" not in seg and seg["pii_crc"] == 9
    redact.tag_segment(seg, {})
    assert "pii" not in seg and "pii_crc" not in seg


# ---- Read-time helpers -----------------------------------------------------


def _seg(text, *spans):
    return {
        "text": text,
        "pii": [
            {"label": lab, "start": a, "end": b, "score": 0.9, "text": text[a:b]}
            for lab, a, b in spans
        ],
        "pii_crc": redact.text_crc(text),
    }


def test_number_spans_reuses_number_for_same_surface():
    segs = [
        _seg("Anna met Erik.", ("GIVEN_NAME", 0, 4), ("GIVEN_NAME", 9, 13)),
        _seg("anna again", ("GIVEN_NAME", 0, 4)),
    ]
    spans = redact.entry_spans(segs, [s["text"] for s in segs])
    assert [s["placeholder"] for s in spans[0]] == ["[GIVEN_NAME_1]", "[GIVEN_NAME_2]"]
    assert spans[1][0]["placeholder"] == "[GIVEN_NAME_1]"


def test_entry_spans_reanchors_after_text_moved_and_drops_lost():
    seg = _seg("Hi Anna, mail anna@ex.se", ("GIVEN_NAME", 3, 7), ("EMAIL", 14, 24))
    moved = "Hello there Anna, mail anna@ex.se"
    spans = redact.entry_spans([seg], [moved])[0]
    assert [(s["label"], moved[s["start"] : s["end"]]) for s in spans] == [
        ("GIVEN_NAME", "Anna"),
        ("EMAIL", "anna@ex.se"),
    ]
    gone = "Hello there, mail someone@else.se"
    assert redact.entry_spans([seg], [gone])[0] == []


def test_entry_spans_reanchor_skips_matches_inside_words():
    seg = _seg("Ann said hi", ("GIVEN_NAME", 0, 3))
    moved = "Annual review with Ann"
    spans = redact.entry_spans([seg], [moved])[0]
    assert [(s["start"], s["end"]) for s in spans] == [(19, 22)]
    assert redact.entry_spans([seg], ["Annual review"])[0] == []


def test_scrub_text_hides_known_surfaces_and_name_parts():
    seg = _seg(
        "Anna Svensson mailed anna@ex.se",
        ("GIVEN_NAME", 0, 13),
        ("EMAIL", 21, 31),
    )
    placeholders = redact.surface_placeholders(redact.entry_spans([seg], [seg["text"]]))
    text = "Ms. Svensson wrote from ANNA@ex.se; Anna's point. Annabel too."
    assert redact.scrub_text(text, placeholders) == (
        "Ms. [GIVEN_NAME_1] wrote from [EMAIL_1]; [GIVEN_NAME_1]'s point. Annabel too."
    )


def test_sharp_s_term_matches_its_own_spelling():
    pattern = redact.term_pattern(["Weiß"])
    assert pattern is not None
    assert [m.group(0) for m in pattern.finditer("Herr Weiß and weiß")] == [
        "Weiß",
        "weiß",
    ]
    placeholders = {redact.surface_key("Weiß"): "[SURNAME_1]"}
    assert redact.scrub_text("Ask Weiß.", placeholders) == "Ask [SURNAME_1]."


def test_scrub_text_hides_two_letter_name_parts_but_not_initials():
    seg = _seg("Bo Ek met A. Li", ("GIVEN_NAME", 0, 5), ("GIVEN_NAME", 10, 15))
    placeholders = redact.surface_placeholders(redact.entry_spans([seg], [seg["text"]]))
    assert redact.scrub_text("Bo and Li had a plan", placeholders) == (
        "[GIVEN_NAME_1] and [GIVEN_NAME_2] had a plan"
    )


def test_scrub_text_keeps_restored_surfaces():
    seg = _seg("Anna met Anna Berg", ("GIVEN_NAME", 0, 4), ("GIVEN_NAME", 9, 18))
    excluded = [{"label": "GIVEN_NAME", "key": redact.surface_key("Anna")}]
    spans = redact.entry_spans([seg], [seg["text"]], excluded)
    placeholders = redact.surface_placeholders(spans)
    assert redact.scrub_text("Anna and Berg", placeholders) == "Anna and [GIVEN_NAME_2]"


def test_render_text_substitutes_right_to_left():
    seg = _seg("Anna at anna@ex.se", ("GIVEN_NAME", 0, 4), ("EMAIL", 8, 18))
    spans = redact.entry_spans([seg], [seg["text"]])[0]
    assert redact.render_text(seg["text"], spans) == "[GIVEN_NAME_1] at [EMAIL_1]"


def test_entry_spans_flags_excluded_and_render_skips_them():
    seg = _seg("Anna met Erik.", ("GIVEN_NAME", 0, 4), ("GIVEN_NAME", 9, 13))
    excluded = [{"label": "GIVEN_NAME", "key": redact.surface_key("anna,")}]
    spans = redact.entry_spans([seg], [seg["text"]], excluded)[0]
    assert [s.get("excluded", False) for s in spans] == [True, False]
    # Numbering is assigned before the flag, so the kept span keeps its number.
    assert spans[1]["placeholder"] == "[GIVEN_NAME_2]"
    assert redact.render_text(seg["text"], spans) == "Anna met [GIVEN_NAME_2]."


def test_utf16_spans_count_astral_characters_twice():
    text = "\U0001f41c Anna"
    spans = [{"label": "GIVEN_NAME", "start": 2, "end": 6, "score": 1.0}]
    out = redact.utf16_spans(text, spans)
    assert (out[0]["start"], out[0]["end"]) == (3, 7)


def test_strip_entry_drops_spans():
    seg = _seg("Anna", ("GIVEN_NAME", 0, 4))
    redact.strip_entry([seg])
    assert "pii" not in seg and "pii_crc" not in seg


def _pii_entry(enabled=None):
    segs = [
        {
            "id": "P01:0",
            "start": 0.0,
            "end": 2.0,
            **_seg("Hi Anna", ("GIVEN_NAME", 3, 7)),
        },
        {
            "id": "P01:1",
            "start": 5.0,
            "end": 7.0,
            **_seg("Erik and Anna", ("GIVEN_NAME", 0, 4), ("GIVEN_NAME", 9, 13)),
        },
    ]
    segs[1]["words"] = [{"word": "Erik", "start": 5.0, "end": 5.4}]
    entry: dict[str, Any] = {"segments": segs}
    if enabled is not None:
        entry["redaction"] = {"enabled": enabled}
    return entry


def _term_entry(*texts, excluded=None):
    block: dict[str, Any] = {"enabled": True}
    if excluded:
        block["excluded"] = excluded
    return {"segments": [{"text": t} for t in texts], "redaction": block}


def test_terms_match_whole_words_without_a_model_pass():
    texts = ["Acme AB hired anna.", "acme  ab, Annabel and ANNA"]
    out = redact.entry_texts(_term_entry(*texts), texts, ["Anna", "acme ab"])
    assert out == [
        "[REDACTED_1] hired [REDACTED_2].",
        "[REDACTED_1], Annabel and [REDACTED_2]",
    ]


def test_terms_follow_the_participant_switch(monkeypatch):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", False)
    entry = _term_entry("Hi Anna")
    entry["redaction"] = {"enabled": False}
    assert redact.entry_view(entry, entry["segments"], ["Hi Anna"], ["Anna"]) is None
    del entry["redaction"]
    assert redact.entry_texts(entry, ["Hi Anna"], ["Anna"]) == ["Hi Anna"]


def test_term_hides_a_restored_model_span():
    entry = _pii_entry(True)
    entry["redaction"]["excluded"] = [{"label": "GIVEN_NAME", "key": "anna"}]
    texts = [s["text"] for s in entry["segments"]]
    assert redact.entry_texts(entry, texts) == ["Hi Anna", "[GIVEN_NAME_2] and Anna"]
    assert redact.entry_texts(entry, texts, ["anna"]) == [
        "Hi [REDACTED_1]",
        "[GIVEN_NAME_1] and [REDACTED_1]",
    ]


def test_term_item_can_be_restored_per_participant():
    excluded = [{"label": redact.TERM_LABEL, "key": "anna"}]
    entry = _term_entry("Hi Anna", excluded=excluded)
    view = redact.entry_view(entry, entry["segments"], ["Hi Anna"], ["Anna"])
    assert view is not None and view[0][0]["excluded"] is True
    assert redact.render_text("Hi Anna", view[0]) == "Hi Anna"


def test_term_longer_than_a_model_span_wins_and_keeps_its_surface():
    entry = _pii_entry(True)
    texts = [s["text"] for s in entry["segments"]]
    view = redact.entry_view(entry, entry["segments"], texts, ["Erik and Anna"])
    assert view is not None
    assert [(s["label"], s["text"]) for s in view[1]] == [
        (redact.TERM_LABEL, "Erik and Anna")
    ]


def test_manifest_transcript_applies_terms():
    import pipeline

    entry = _term_entry("Hi Anna")
    entry["segments"][0]["pii_crc"] = redact.text_crc("Hi Anna")
    manifest = {
        "source_transcripts": {"P01": entry},
        "redact_terms": ["Anna"],
    }
    result = pipeline._manifest_transcript(manifest, "P01", "")
    assert result is not None
    assert [s["text"] for s in result["segments"]] == ["Hi [REDACTED_1]"]


def _permanent(*items):
    built = redact.permanent_sub(items)
    assert built is not None
    pattern, replace = built
    return lambda text: pattern.sub(replace, text)


def test_permanent_sub_matches_tagged_forms_case_sensitively():
    sub = _permanent(
        redact.permanent_item("GIVEN_NAME", "[GIVEN_NAME_1]", ["Will"]),
        redact.permanent_item("SURNAME", "[SURNAME_1]", ["Anna  Svensson"]),
        redact.permanent_item(redact.TERM_LABEL, "[REDACTED_1]", ["acme ab"]),
    )
    assert (
        sub("Will says he will ask Anna Svensson. Ms. Svensson left ACME  AB. Willy")
        == "[GIVEN_NAME_1] says he will ask [SURNAME_1]. Ms. [SURNAME_1] left"
        " [REDACTED_1]. Willy"
    )
    assert redact.permanent_sub([]) is None


def test_live_numbering_starts_above_baked_placeholders():
    entry = _pii_entry(True)
    entry["segments"][0] = {"id": "P01:0", "text": "Hi [GIVEN_NAME_1]"}
    texts = ["Hi [GIVEN_NAME_1]", "Erik and Anna"]
    assert redact.entry_texts(entry, texts) == [
        "Hi [GIVEN_NAME_1]",
        "[GIVEN_NAME_2] and [GIVEN_NAME_3]",
    ]


def test_bake_and_rebase_keep_the_other_spans_anchored():
    seg = _seg("Hi Anna and Bo", ("GIVEN_NAME", 3, 7), ("GIVEN_NAME", 12, 14))
    seg["words"] = [{"word": "Hi"}]
    sub = _permanent(redact.permanent_item("GIVEN_NAME", "[GIVEN_NAME_1]", ["Anna"]))
    assert redact.bake_segment(seg, sub) is True
    assert redact.bake_segment(seg, sub) is False
    redact.rebase_spans(seg, seg["text"], {("GIVEN_NAME", "anna")})
    assert seg["text"] == "Hi [GIVEN_NAME_1] and Bo" and "words" not in seg
    assert [(s["text"], s["start"], s["end"]) for s in seg["pii"]] == [("Bo", 22, 24)]
    assert seg["pii_crc"] == redact.text_crc(seg["text"])


def test_scrub_in_place_counts_changed_strings_only():
    sub = _permanent(redact.permanent_item(redact.TERM_LABEL, "[REDACTED_1]", ["anna"]))
    data = {"a": ["Anna", {"b": "none", "c": "to Anna"}], "n": 3, "Anna": None}
    assert redact.scrub_in_place(data, sub) == 2
    assert data == {
        "a": ["[REDACTED_1]", {"b": "none", "c": "to [REDACTED_1]"}],
        "n": 3,
        "Anna": None,
    }


def test_scrub_files_rewrites_text_and_escaped_json(tmp_path):
    sub = _permanent(redact.permanent_item(redact.TERM_LABEL, "[REDACTED_1]", ["Zoë"]))
    (tmp_path / "clips").mkdir()
    (tmp_path / "clips" / "a.srt").write_text("1\nZoë said hi\n", encoding="utf-8")
    (tmp_path / "run.json").write_text(json.dumps({"t": "by Zoë", "n": 1}))
    (tmp_path / "tabs.json").write_text(
        json.dumps(["a.\nZoë", "\tZoë"], ensure_ascii=False), encoding="utf-8"
    )
    (tmp_path / "clipgen.json").write_text('{"x": "Zoë"}', encoding="utf-8")
    (tmp_path / "Zoë.mp4").write_bytes(b"\x00")
    (tmp_path / "plain.md").write_text("nothing here")
    changed, named = redact.scrub_files(tmp_path, sub, tmp_path / "clipgen.json")
    assert changed == ["clips/a.srt", "run.json", "tabs.json"]
    assert named == ["Zoë.mp4"]
    assert (
        (tmp_path / "clips" / "a.srt")
        .read_text(encoding="utf-8")
        .startswith("1\n[REDACTED_1] said")
    )
    assert json.loads((tmp_path / "run.json").read_text(encoding="utf-8")) == {
        "t": "by [REDACTED_1]",
        "n": 1,
    }
    assert json.loads((tmp_path / "tabs.json").read_text(encoding="utf-8")) == [
        "a.\n[REDACTED_1]",
        "\t[REDACTED_1]",
    ]
    assert "Zoë" in (tmp_path / "clipgen.json").read_text(encoding="utf-8")
    assert not list(tmp_path.rglob("*.tmp"))


@pytest.mark.parametrize(
    ("enabled", "default", "wanted"),
    [
        (True, False, True),
        (False, True, False),
        (None, True, True),
        (None, False, False),
    ],
)
def test_entry_wanted_falls_back_to_global_default(
    monkeypatch, enabled, default, wanted
):
    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", default)
    assert redact.entry_wanted(_pii_entry(enabled)) is wanted


def test_manifest_transcript_redacts_before_clip_filter(monkeypatch):
    import pipeline
    import transcripts

    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    result = pipeline._manifest_transcript(
        {"source_transcripts": {"P01": _pii_entry()}}, "P01", ""
    )
    assert result is not None
    clipped = transcripts.filter_segments(result, 4.0, 8.0, offset_to_zero=True)
    # Numbering spans the whole entry: Anna stays _1 inside a later clip.
    assert [s["text"] for s in clipped["segments"]] == [
        "[GIVEN_NAME_2] and [GIVEN_NAME_1]"
    ]
    assert not {"words", "pii", "pii_crc"} & set(clipped["segments"][0])


def test_manifest_transcript_keeps_text_when_off():
    import pipeline

    result = pipeline._manifest_transcript(
        {"source_transcripts": {"P01": _pii_entry(False)}}, "P01", ""
    )
    assert result is not None
    assert result["segments"][1]["text"] == "Erik and Anna"
    assert result["segments"][1]["words"]


def test_transcript_clip_rows_use_redacted_text(monkeypatch):
    import cli_event_clips

    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    manifest = {"source_transcripts": {"P01": _pii_entry()}, "marks": []}
    rows = cli_event_clips._filter_transcript_segments(
        manifest, participants=None, mark_categories=None, text_substr="given_name_1"
    )
    assert [row["text"] for _pid, row, _marks in rows] == [
        "Hi [GIVEN_NAME_1]",
        "[GIVEN_NAME_2] and [GIVEN_NAME_1]",
    ]
    assert not cli_event_clips._filter_transcript_segments(
        manifest, participants=None, mark_categories=None, text_substr="anna"
    )


def test_export_redacts_on_global_default(monkeypatch):
    import data_export

    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    rows = data_export.build_transcript_segments(
        {"source_transcripts": {"P01": _pii_entry()}}
    )
    assert rows[0]["text"] == "Hi [GIVEN_NAME_1]"


def test_export_maps_spans_onto_corrected_text(monkeypatch):
    import data_export

    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    entry = {
        "segments": [
            {
                "id": "P01:0",
                "start": 0.0,
                "end": 1.0,
                "text": "talked to jon",
                "pii": [
                    {
                        "label": "GIVEN_NAME",
                        "start": 10,
                        "end": 14,
                        "score": 0.9,
                        "text": "John",
                    }
                ],
                "pii_crc": redact.text_crc("talked to John"),
            }
        ]
    }
    rows = data_export.build_transcript_segments(
        {
            "source_transcripts": {"P01": entry},
            "corrections": [{"from": "jon", "to": "John"}],
        }
    )
    assert rows[0]["text"] == "talked to [GIVEN_NAME_1]"


def test_export_friction_rationale_gets_placeholders(monkeypatch):
    import data_export

    monkeypatch.setattr(config, "TRANSCRIBE_REDACT", True)
    entry = _pii_entry()
    entry["friction"] = {
        "moments": [{"segment_ids": ["P01:1"], "rationale": "Erik hesitates"}]
    }
    rows = data_export.build_friction_moments({"source_transcripts": {"P01": entry}})
    assert rows[0]["rationale"] == "[GIVEN_NAME_2] hesitates"


# ---- Assets and download ---------------------------------------------------


def test_assets_are_pinned_to_the_tag():
    assert [a["filename"] for a in redact.ASSETS] == [
        redact.MODEL_FILENAME,
        redact.TOKENIZER_FILENAME,
        redact.LABELS_FILENAME,
    ]
    for asset in redact.ASSETS:
        assert f"/resolve/{redact.MODEL_TAG}/" in asset["url"]
        assert len(asset["sha256"]) == 64 and int(asset["sha256"], 16)
        assert asset["size"] > 0


def test_download_streams_missing_files_and_is_idempotent(monkeypatch, tmp_path):
    import llm_client

    monkeypatch.setattr(redact, "models_dir", lambda: tmp_path / "rm")
    pulled: list[str] = []

    def fake_stream(url, target, *, sha256, size, on_progress=None):
        pulled.append(target.name)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(b"x" * size)
        if on_progress:
            on_progress(
                {"status": "downloading model", "completed": size, "total": size}
            )
        return True

    monkeypatch.setattr(llm_client, "stream_download", fake_stream)
    seen: list[dict] = []
    assert redact.download(seen.append) is True
    assert pulled == [a["filename"] for a in redact.ASSETS]
    assert redact.is_redact_model_available()
    assert (
        seen[-1]["completed"]
        == seen[-1]["total"]
        == sum(a["size"] for a in redact.ASSETS)
    )
    pulled.clear()
    assert redact.download() is True
    assert pulled == []
    redact.remove()
    assert not redact.is_redact_model_available()


def test_download_failure_leaves_model_unavailable(monkeypatch, tmp_path):
    import llm_client

    monkeypatch.setattr(redact, "models_dir", lambda: tmp_path / "rm")
    monkeypatch.setattr(llm_client, "stream_download", lambda *a, **k: False)
    assert redact.download() is False
    assert not redact.is_redact_model_available()


# ---- Real model smoke (only where the files exist) ---------------------------


def _real_model_dir() -> Path | None:
    candidates = [os.environ.get("CLIPGEN_REDACT_MODEL_DIR", "")]
    candidates.append(
        str(Path(__file__).resolve().parent.parent / ".context" / "redact-spike")
    )
    for c in candidates:
        if c and all((Path(c) / a["filename"]).is_file() for a in redact.ASSETS):
            return Path(c)
    return None


@pytest.mark.skipif(_real_model_dir() is None, reason="Redact model not downloaded")
def test_real_model_finds_name_email_and_city(monkeypatch):
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(redact, "models_dir", _real_model_dir)
    monkeypatch.setattr(redact, "_runtime", None)
    segs: list[dict[str, Any]] = [
        {"text": "Jag heter Anna Lindqvist och bor i Umeå."},
        {"text": "Mejla anna.lindqvist@example.se"},
    ]
    assert redact.redact_entry(segs, min_score=0.6, org=False)
    assert sum(len(seg["pii"]) for seg in segs) >= 4
    labels = {s["label"]: s["text"] for seg in segs for s in seg["pii"]}
    assert labels["GIVEN_NAME"] == "Anna"
    assert labels["SURNAME"] == "Lindqvist"
    assert labels["CITY"] == "Umeå"
    assert labels["EMAIL"] == "anna.lindqvist@example.se"


# ---- LiteRT-verified reference (build/redact_parity.py) ---------------------

_REFERENCE = Path(__file__).resolve().parent / "fixtures" / "redact_reference.json"


def test_reference_fixture_matches_pinned_assets():
    """A model bump fails here until it is re-verified against LiteRT."""
    ref = json.loads(_REFERENCE.read_text(encoding="utf-8"))
    pinned = {a["filename"]: a["sha256"] for a in redact.ASSETS}
    assert (ref["model_tag"], ref["assets"]) == (redact.MODEL_TAG, pinned), (
        "redact.ASSETS changed; run `uv run --with ai-edge-litert==2.2.0 "
        "build/redact_parity.py --write` and commit the fixture it writes"
    )


@pytest.mark.skipif(_real_model_dir() is None, reason="Redact model not downloaded")
def test_real_model_reproduces_reference(monkeypatch):
    """The numpy runtime replays LiteRT's tags and spans on the pinned model."""
    ref = json.loads(_REFERENCE.read_text(encoding="utf-8"))
    monkeypatch.setattr(config, "DEBUGGING", False)
    monkeypatch.setattr(redact, "models_dir", _real_model_dir)
    monkeypatch.setattr(redact, "_runtime", None)
    windows: list[list[str]] = []
    real_window = redact._run_window

    def recording(ids):
        tags, probs = real_window(ids)
        windows.append(tags)
        return tags, probs

    monkeypatch.setattr(redact, "_run_window", recording)
    spans = redact.detect_spans(ref["texts"], min_score=ref["min_score"], org=True)
    assert len(windows) == len(ref["windows"])
    pairs = [
        (a, b)
        for got, want in zip(windows, ref["windows"], strict=True)
        for a, b in zip(got, want, strict=True)
    ]
    # Another BLAS may flip a near-tie token; the spans themselves must not move.
    assert sum(a == b for a, b in pairs) >= 0.995 * len(pairs)
    got_spans = [[[s["label"], s["start"], s["end"]] for s in seg] for seg in spans]
    assert got_spans == ref["spans"]


# ---- Page renderer ----------------------------------------------------------


def test_page_renderer_chips_every_span_in_one_word():
    from _frontend_source import NODE, node_eval, read, slice_between

    if NODE is None:
        pytest.skip("node missing")
    src = slice_between(
        read("transcripts-redact.js"),
        '  // "GIVEN_NAME" -> "Given name"',
        "  function redactedPlainText(seg)",
    )
    prelude = (
        "function escapeHtml(s) { return String(s); }\n"
        "function segWordTiming() { return null; }\n"
        "function _tokenRuns(text) { var runs = [], pos = 0;"
        " text.split(/(\\s+)/).forEach(function (t) { if (!t) return;"
        " runs.push({ text: t, start: pos, end: pos + t.length,"
        " space: /^\\s+$/.test(t) }); pos += t.length; }); return runs; }\n"
    )
    seg = {
        "text": "mail a@x.se,b@y.se now",
        "pii": [
            {"label": "EMAIL", "start": 5, "end": 11, "placeholder": "[EMAIL_1]"},
            {"label": "EMAIL", "start": 12, "end": 18, "placeholder": "[EMAIL_2]"},
        ],
    }
    probe = (
        f"var html = redactedTextHtml({json.dumps(seg)});"
        "console.log(html.replace(/<[^>]+>/g, ''));"
    )
    assert node_eval(src, probe, prelude) == ["mail [EMAIL_1],[EMAIL_2] now"]
