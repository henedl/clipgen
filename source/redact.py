"""PII detection for transcripts with Desert Ant Labs' Redact model.

A standalone pass over an existing transcript, like ``speakers.py``: the
worker runs ``redact_entry`` on a participant's corrected segments and writes
``segment["pii"]`` (``[{label, start, end, score, text}]``, code-point offsets
into that segment's text) plus ``segment["pii_crc"]`` (crc32 of the text the
offsets index). The text itself is never rewritten; every reader that wants
placeholders calls ``entry_spans`` + ``render_text`` at read time, which also
re-anchors spans after a correction moved the text and numbers them so the
same surface gets the same ``[GIVEN_NAME_1]`` across a participant. The study's
manual redaction terms (``redact_terms`` in the manifest) need no model: readers
pass them in and ``entry_spans`` matches them as ``[REDACTED_N]`` spans.

The one exception to "never rewritten" is a permanent redaction, which the
user confirms by typing a word: ``permanent_sub`` builds the replacer, and
``bake_segment`` / ``rebase_spans`` / ``scrub_in_place`` / ``scrub_files``
apply it to stored text. The server owns the order of work.

The model (``ASSETS``) is an opt-in download into ``models_dir()``: a 23M
parameter 6-layer BERT token classifier over 89 BIOES tags (int8 TFLite),
evaluated in numpy by ``tflite_numpy``. Text is tokenized by the model's own unigram
tokenizer (``redact_tokenizer.bin``: ``RDTK`` magic, one version byte,
``<4i`` unk/bos/eos/count, ``count`` float32 scores, ``count`` uint16 piece
lengths, UTF-8 pieces; Viterbi over NFKC text with runs of spaces squeezed
to one ``▁``) and fed in overlapping windows of ``MAX_CONTENT`` tokens
(``input_ids``/``attention_mask`` int32 ``[1, SEQ]`` → logits ``[1, SEQ,
labels]``). The span algebra (BIOES decode, best-score dedupe across
windows, name hysteresis, overlap resolution, word snapping) follows the
vendor SDK; the deterministic checksum layer (IBAN, Luhn, IMEI) and the
US-address regexes are not ported — spoken transcripts rarely carry them.

Module-level imports stay light on purpose: numpy and ``tflite_numpy``
load inside functions, so ``data_export`` and the server can import the
read-time helpers for free.
"""

from __future__ import annotations

import functools
import json
import os
import re
import struct
import threading
import unicodedata
import zlib
from collections.abc import Callable, Iterable
from pathlib import Path
from typing import Any

import config
import profiling
import utils

MODEL_TAG = "v0.4.0"
MODEL_FILENAME = "redact.tflite"
TOKENIZER_FILENAME = "redact_tokenizer.bin"
LABELS_FILENAME = "labels.json"
_HF_BASE = f"https://huggingface.co/desert-ant-labs/redact/resolve/{MODEL_TAG}"
# Pinned to the tag; the sha256 values are the repo's LFS oids.
ASSETS: list[dict[str, Any]] = [
    {
        "filename": MODEL_FILENAME,
        "url": f"{_HF_BASE}/{MODEL_FILENAME}",
        "size": 24529472,
        "sha256": "ee36727f07e3237569e71427bfe661463a82e526f7e97e92b0fa583cad16ed27",
    },
    {
        "filename": TOKENIZER_FILENAME,
        "url": f"{_HF_BASE}/{TOKENIZER_FILENAME}",
        "size": 391416,
        "sha256": "81bc354dc99285e05b8f70edca9df3afbd83dfa4b0cea18d0448ab17ce58aae2",
    },
    {
        "filename": LABELS_FILENAME,
        "url": f"{_HF_BASE}/{LABELS_FILENAME}",
        "size": 3842,
        "sha256": "228835734235f85ec4bf31391a296aa6e8a36684e1171e841ac94f7b3f9b430a",
    },
]
MODEL_SIZE_MB = round(sum(a["size"] for a in ASSETS) / (1024 * 1024))
LICENSE_NAME = "Desert Ant Labs Source-Available License 1.0"
LICENSE_URL = "https://license.desertant.com/1.0"
MODEL_URL = "https://huggingface.co/desert-ant-labs/redact"
VENDOR_URL = "https://desertant.com"

SEQ = 256
MAX_CONTENT = SEQ - 2
STRIDE = 64
STEP = MAX_CONTENT - STRIDE
# Tags below this confidence are read as "O" before decoding.
LOW_SCORE = 0.3
PAD_ID = 1
# Regex-only in the vendor SDK; the classifier never emits it.
DETERMINISTIC_LABELS = frozenset({"IMEI"})
OPTIONAL_LABELS = frozenset({"ORG"})
NAME_LABELS = frozenset({"GIVEN_NAME", "SURNAME"})
# Spans from the study's manual redaction terms; never stored on a segment.
TERM_LABEL = "REDACTED"
TERM_MIN_CHARS = 2
# The word a caller must send to run a permanent redaction.
PERMANENT_CONFIRM = "redact"
# Generated text a permanent redaction rewrites in the output dir.
_TEXT_SUFFIXES = frozenset({".md", ".srt", ".vtt", ".csv", ".txt", ".html", ".json"})
_JSON_STRING = re.compile(r'"(?:[^"\\]|\\.)*"')
_BAKED = re.compile(r"\[([A-Z][A-Z_]*)_(\d+)\]")
_META = "▁"
_CONNECT = frozenset({"-", "'", "’"})
_TRIM = " \t\n\r.,;:!?()[]{}\"'«»‘’“”"
SEGMENT_JOIN = "\n"

_runtime_lock = threading.Lock()
_runtime: tuple[dict[str, Any], Tokenizer, dict[int, str]] | None = None


class RedactCancelled(Exception):
    """Raised when the cancel flag trips mid-pass."""


# ---------------------------------------------------------------------------
# Model files
# ---------------------------------------------------------------------------


def models_dir() -> Path:
    """Where the downloaded Redact files live, under the per-user config dir."""
    import start_settings

    return start_settings.config_dir() / "redact_models"


def is_redact_model_available() -> bool:
    """True when every asset is present; a hand-copied set counts."""
    base = models_dir()
    return all((base / a["filename"]).is_file() for a in ASSETS)


def download(on_progress: Callable[[dict[str, Any]], None] | None = None) -> bool:
    """Fetch the missing assets; progress sums across files. Never raises."""
    import llm_client

    if utils.ai_blocked():
        utils.warning_print(utils.ai_off_message())
        return False

    base = models_dir()
    total = sum(int(a["size"]) for a in ASSETS)
    done_before = 0
    for asset in ASSETS:
        target = base / asset["filename"]
        if target.is_file() and target.stat().st_size == asset["size"]:
            done_before += int(asset["size"])
            continue

        def _relay(chunk: dict[str, Any], _base: int = done_before) -> None:
            if on_progress is not None:
                on_progress(
                    {
                        "status": "downloading model",
                        "completed": _base + int(chunk.get("completed") or 0),
                        "total": total,
                    }
                )

        if not llm_client.stream_download(
            asset["url"],
            target,
            sha256=asset["sha256"],
            size=int(asset["size"]),
            on_progress=_relay,
        ):
            return False
        done_before += int(asset["size"])
    utils.info_print("Downloaded the Redact model.")
    return True


def remove() -> None:
    """Delete the downloaded assets and drop the cached runtime."""
    base = models_dir()
    for asset in ASSETS:
        (base / asset["filename"]).unlink(missing_ok=True)
    _drop_runtime()


def on_block(entry: dict[str, Any]) -> dict[str, Any]:
    """Enabled ``redaction`` block that keeps the entry's restore list."""
    excluded = (entry.get("redaction") or {}).get("excluded")
    return {"enabled": True, "excluded": list(excluded or [])}


# ---------------------------------------------------------------------------
# Tokenizer
# ---------------------------------------------------------------------------


class Tokenizer:
    """The model's unigram tokenizer, parsed from the ``RDTK`` blob."""

    def __init__(self, data: bytes) -> None:
        if len(data) < 21 or data[:4] != b"RDTK":
            raise ValueError("invalid tokenizer header")
        offset = 5
        unk_id, bos_id, eos_id, count = struct.unpack_from("<4i", data, offset)
        offset += 16
        if count <= 0 or count > (len(data) - offset) // 6:
            raise ValueError("invalid tokenizer vocabulary count")
        scores = struct.unpack_from(f"<{count}f", data, offset)
        offset += count * 4
        lengths = struct.unpack_from(f"<{count}H", data, offset)
        offset += count * 2
        pieces: dict[str, int] = {}
        longest = 1
        for piece_id, length in enumerate(lengths):
            end = offset + length
            if end > len(data):
                raise ValueError("truncated tokenizer piece")
            piece = data[offset:end].decode("utf-8")
            offset = end
            pieces[piece] = piece_id
            longest = max(longest, len(piece))
        if offset != len(data):
            raise ValueError("unexpected trailing tokenizer data")
        if not all(0 <= i < count for i in (unk_id, bos_id, eos_id)):
            raise ValueError("tokenizer special id out of range")
        self.bos_id = bos_id
        self.eos_id = eos_id
        self.unk_id = unk_id
        self.vocab_size = count
        self._scores = scores
        self._pieces = pieces
        self._max_len = min(longest, 32)
        self._unknown_penalty = min(scores) - 10.0

    def tokenize(self, text: str) -> list[tuple[int, str, tuple[int, int]]]:
        """Viterbi-optimal ``(id, surface, (start, end))``; offsets index *text*."""
        # Normalize per cluster so each output char knows its source range.
        squeezed: list[str] = []
        origin: list[tuple[int, int]] = []
        last_space = True
        i = 0
        while i < len(text):
            j = i + 1
            norm = unicodedata.normalize("NFKC", text[i:j])
            while j < len(text):
                nxt = unicodedata.normalize("NFKC", text[j])
                joined = unicodedata.normalize("NFKC", text[i : j + 1])
                # Marks stay in the cluster; reordering can compose them later.
                mark = unicodedata.combining(text[j]) or unicodedata.combining(nxt[:1])
                if joined == norm + nxt and not mark:
                    break
                j += 1
                norm = joined
            for ch in norm:
                if ch == " ":
                    if last_space:
                        continue
                    last_space = True
                else:
                    last_space = False
                squeezed.append(ch)
                origin.append((i, j))
            i = j
        if squeezed and squeezed[-1] == " ":
            squeezed.pop()
            origin.pop()
        s = _META + "".join(_META if c == " " else c for c in squeezed)
        n = len(s)
        best = [-1e18] * (n + 1)
        best[0] = 0.0
        back_pos = [-1] * (n + 1)
        back_id = [-1] * (n + 1)
        pieces, scores, max_len = self._pieces, self._scores, self._max_len
        for end in range(1, n + 1):
            for start in range(max(0, end - max_len), end):
                tid = pieces.get(s[start:end])
                if tid is None:
                    continue
                score = best[start] + scores[tid]
                if score > best[end]:
                    best[end] = score
                    back_pos[end] = start
                    back_id[end] = tid
            unknown = best[end - 1] + self._unknown_penalty
            if unknown > best[end]:
                best[end] = unknown
                back_pos[end] = end - 1
                back_id[end] = self.unk_id
        cuts: list[int] = []
        pos = n
        while pos > 0:
            cuts.append(pos)
            pos = back_pos[pos]
        cuts.reverse()
        out: list[tuple[int, str, tuple[int, int]]] = []
        start = 0
        cursor = 0
        for end in cuts:
            # Index k of s is squeezed[k - 1]; the leading ▁ has no source.
            real = [k - 1 for k in range(max(start, 1), end) if squeezed[k - 1] != " "]
            if real:
                cursor = origin[real[-1]][1]
                out.append((back_id[end], s[start:end], (origin[real[0]][0], cursor)))
            else:
                out.append((back_id[end], s[start:end], (cursor, cursor)))
            start = end
        return out


# ---------------------------------------------------------------------------
# Runtime
# ---------------------------------------------------------------------------


def _load_runtime() -> tuple[dict[str, Any], Tokenizer, dict[int, str]]:
    """Model graph, tokenizer and id→label map, cached until ``_drop_runtime``."""
    global _runtime
    if _runtime is not None:
        return _runtime
    with _runtime_lock:
        if _runtime is not None:
            return _runtime
        import tflite_numpy

        base = models_dir()
        with profiling.span("redact.runtime_load"):
            graph = tflite_numpy.load_graph(base / MODEL_FILENAME)
            tokenizer = Tokenizer((base / TOKENIZER_FILENAME).read_bytes())
            labels = json.loads((base / LABELS_FILENAME).read_text(encoding="utf-8"))
            id2label = {int(k): str(v) for k, v in labels["id2label"].items()}
        _runtime = (graph, tokenizer, id2label)
        return _runtime


def _drop_runtime() -> None:
    """Free the ~90 MB of float weights; a reload takes ~60 ms."""
    global _runtime
    with _runtime_lock:
        _runtime = None


def label_families(id2label: dict[int, str]) -> set[str]:
    """Label families the classifier can emit (``B-EMAIL`` → ``EMAIL``)."""
    return {
        tag.split("-", 1)[1]
        for tag in id2label.values()
        if "-" in tag and tag.split("-", 1)[1] not in DETERMINISTIC_LABELS
    }


def enabled_labels(families: Iterable[str], *, org: bool) -> frozenset[str]:
    """Families to keep: everything except the optional ones unless asked."""
    return frozenset(f for f in families if org or f not in OPTIONAL_LABELS)


def _run_window(ids: list[int]) -> tuple[list[str], list[float]]:
    """Tags and confidences for one content window (bos/eos stripped)."""
    import numpy as np

    import tflite_numpy

    graph, tokenizer, id2label = _load_runtime()
    seq = [tokenizer.bos_id, *ids, tokenizer.eos_id]
    padded = np.full((1, SEQ), PAD_ID, dtype=np.int32)
    mask = np.zeros((1, SEQ), dtype=np.int32)
    padded[0, : len(seq)] = seq
    mask[0, : len(seq)] = 1
    inputs = graph["inputs"]
    ids_index = next((i for n, i in inputs.items() if "input_ids" in n), None)
    mask_index = next((i for n, i in inputs.items() if "attention_mask" in n), None)
    if len(inputs) != 2 or ids_index is None or mask_index is None:
        raise ValueError(f"unexpected Redact model inputs: {sorted(inputs)}")
    feeds = {ids_index: padded, mask_index: mask}
    logits = tflite_numpy.run_graph(graph, feeds)[0]
    logits = logits[0, : len(seq)].astype(np.float32)
    shifted = logits - logits.max(axis=-1, keepdims=True)
    probs = np.exp(shifted)
    probs /= probs.sum(axis=-1, keepdims=True)
    picks = probs.argmax(axis=-1)
    tags = [id2label.get(int(i), "O") for i in picks][1:-1]
    scores = [float(p) for p in probs[np.arange(len(seq)), picks]][1:-1]
    return tags, scores


# ---------------------------------------------------------------------------
# Span algebra
# ---------------------------------------------------------------------------


def bioes_to_spans(
    tags: list[str], offsets: list[tuple[int, int]]
) -> list[tuple[str, int, int]]:
    """Decode BIOES tags over token offsets into ``(label, start, end)``."""
    out: list[tuple[str, int, int]] = []
    label: str | None = None
    start = end = 0

    def close() -> None:
        nonlocal label
        if label is not None and end > start:
            out.append((label, start, end))
        label = None

    for tag, (tok_start, tok_end) in zip(tags, offsets, strict=True):
        if tok_end <= tok_start:
            continue
        if tag == "O" or "-" not in tag:
            close()
            continue
        prefix, family = tag.split("-", 1)
        if prefix == "S":
            close()
            out.append((family, tok_start, tok_end))
        elif prefix == "B":
            close()
            label, start, end = family, tok_start, tok_end
        elif prefix == "I":
            if label == family:
                end = tok_end
            else:
                close()
                label, start, end = family, tok_start, tok_end
        elif prefix == "E":
            if label == family:
                end = tok_end
                close()
            else:
                close()
                out.append((family, tok_start, tok_end))
        else:
            close()
    close()
    return out


def _is_word_char(ch: str) -> bool:
    return ch.isalnum() or ch == "_"


def _snap(text: str, start: int, end: int) -> tuple[int, int]:
    """Grow a span over adjacent word characters and in-word connectors."""
    start = max(0, min(start, len(text)))
    end = max(0, min(end, len(text)))
    while start > 0 and (
        _is_word_char(text[start - 1])
        or (
            text[start - 1] in _CONNECT
            and start >= 2
            and _is_word_char(text[start - 2])
        )
    ):
        start -= 1
    while end < len(text) and (
        _is_word_char(text[end])
        or (
            text[end] in _CONNECT
            and end + 1 < len(text)
            and _is_word_char(text[end + 1])
        )
    ):
        end += 1
    while end > start and text[end - 1] in _TRIM:
        end -= 1
    while start < end and text[start] in _TRIM:
        start += 1
    return start, end


def _merge_spans(spans: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Merge overlaps: same label unions, different labels keep the longer."""
    out: list[dict[str, Any]] = []
    for span in sorted(
        spans, key=lambda s: (s["start"], -(s["end"] - s["start"]), s["label"])
    ):
        if not out or span["start"] >= out[-1]["end"]:
            out.append(dict(span))
        elif span["label"] == out[-1]["label"]:
            out[-1]["end"] = max(out[-1]["end"], span["end"])
            out[-1]["score"] = max(out[-1]["score"], span["score"])
        elif span["end"] - span["start"] > out[-1]["end"] - out[-1]["start"]:
            out[-1] = dict(span)
    return out


def _name_like_gap(gap: str) -> bool:
    if not gap.strip() or len(gap) > 20 or any(c in gap for c in ',;:/&|()[]{}"<>\n\t'):
        return False
    return all(
        len(w.strip(".-'’")) <= 1 or w.strip(".-'’")[0].isupper() for w in gap.split()
    )


def _adjacent_names(text: str, a: dict[str, Any], b: dict[str, Any]) -> bool:
    left, right = sorted((a, b), key=lambda s: s["start"])
    if right["start"] < left["end"]:
        return True
    gap = text[left["end"] : right["start"]]
    return (gap.isspace() and len(gap) <= 3) or _name_like_gap(gap)


def _hysteresis(
    text: str, spans: list[dict[str, Any]], min_score: float
) -> list[dict[str, Any]]:
    """Keep confident spans, plus weak name parts touching a kept name."""
    kept = [s for s in spans if s["score"] >= min_score]
    weak = [s for s in spans if s["score"] < min_score and s["label"] in NAME_LABELS]
    changed = True
    while changed and weak:
        changed = False
        for span in list(weak):
            if any(
                k["label"] in NAME_LABELS and _adjacent_names(text, span, k)
                for k in kept
            ):
                kept.append(span)
                weak.remove(span)
                changed = True
                break
    return kept


# ---------------------------------------------------------------------------
# Detection
# ---------------------------------------------------------------------------


def _stub_spans(texts: list[str]) -> list[list[dict[str, Any]]]:
    """DEBUGGING stand-in: every token containing ``@`` is an EMAIL."""
    out: list[list[dict[str, Any]]] = []
    for text in texts:
        spans: list[dict[str, Any]] = []
        pos = 0
        for token in text.split(" "):
            if "@" in token:
                start, end = _snap(text, pos, pos + len(token))
                if end > start:
                    spans.append(
                        {
                            "label": "EMAIL",
                            "start": start,
                            "end": end,
                            "score": 1.0,
                            "text": text[start:end],
                        }
                    )
            pos += len(token) + 1
        out.append(spans)
    return out


def _document_spans(
    text: str,
    *,
    min_score: float,
    labels: frozenset[str],
    cancel_flag: Callable[[], bool] | None,
    on_progress: Callable[[float], None] | None,
) -> list[dict[str, Any]]:
    """Windowed inference over one document; spans carry code-point offsets."""
    _graph, tokenizer, _id2label = _load_runtime()
    tokens = tokenizer.tokenize(text)
    offsets = [span for _tid, _surface, span in tokens]
    ids = [tid for tid, _surface, _span in tokens]
    low = min(LOW_SCORE, min_score)
    best: dict[tuple[int, int, str], dict[str, Any]] = {}
    index = 0
    while tokens:
        if cancel_flag is not None and cancel_flag():
            raise RedactCancelled
        end = min(index + MAX_CONTENT, len(tokens))
        tags, probs = _run_window(ids[index:end])
        window_offsets = offsets[index:end]
        usable = [t if p >= low else "O" for t, p in zip(tags, probs, strict=True)]
        for label, start, stop in bioes_to_spans(usable, window_offsets):
            score = max(
                (
                    p
                    for (a, b), p in zip(window_offsets, probs, strict=True)
                    if b > a and max(a, start) < min(b, stop)
                ),
                default=0.0,
            )
            key = (start, stop, label)
            if key not in best or score > best[key]["score"]:
                best[key] = {
                    "label": label,
                    "start": start,
                    "end": stop,
                    "score": score,
                }
        if on_progress is not None:
            on_progress(end / len(tokens))
        if end == len(tokens):
            break
        index += STEP
    kept = _hysteresis(text, list(best.values()), min_score)
    snapped = []
    for span in kept:
        start, stop = _snap(text, span["start"], span["end"])
        if stop > start and span["label"] in labels:
            snapped.append({**span, "start": start, "end": stop})
    return _merge_spans(snapped)


def detect_spans(
    texts: list[str],
    *,
    min_score: float,
    org: bool,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
) -> list[list[dict[str, Any]]]:
    """PII spans per text, detected over the texts joined as one document.

    Windows then see context across segment boundaries. A span that straddles
    a boundary is cut at it. Each span carries its surface as ``text`` so a
    reader can re-anchor it after the segment text changes.
    """
    if config.DEBUGGING:
        return _stub_spans(texts)
    if not texts:
        return []
    try:
        _graph, _tokenizer, id2label = _load_runtime()
        labels = enabled_labels(label_families(id2label), org=org)
        with profiling.span("redact.detect"):
            spans = _document_spans(
                SEGMENT_JOIN.join(texts),
                min_score=min_score,
                labels=labels,
                cancel_flag=cancel_flag,
                on_progress=on_progress,
            )
    finally:
        _drop_runtime()
    out: list[list[dict[str, Any]]] = [[] for _ in texts]
    starts: list[int] = []
    pos = 0
    for text in texts:
        starts.append(pos)
        pos += len(text) + len(SEGMENT_JOIN)
    for span in spans:
        for i, text in enumerate(texts):
            seg_start = starts[i]
            seg_end = seg_start + len(text)
            start = max(span["start"], seg_start) - seg_start
            end = min(span["end"], seg_end) - seg_start
            if end <= start:
                continue
            out[i].append(
                {
                    "label": span["label"],
                    "start": start,
                    "end": end,
                    "score": round(float(span["score"]), 3),
                    "text": text[start:end],
                }
            )
    return out


def text_crc(text: str) -> int:
    return zlib.crc32(text.encode("utf-8"))


def redact_entry(
    segments: list[Any],
    *,
    min_score: float,
    org: bool,
    cancel_flag: Callable[[], bool] | None = None,
    on_progress: Callable[[float], None] | None = None,
) -> bool:
    """Tag *segments* in place; False when the model is missing or AI is off."""
    if utils.ai_blocked():
        utils.warning_print(utils.ai_off_message())
        return False
    if not segments:
        return True
    if not config.DEBUGGING and not is_redact_model_available():
        utils.warning_print("Redact model is not installed; skipping redaction.")
        return False
    texts = [str(seg.get("text") or "") for seg in segments]
    per_segment = detect_spans(
        texts,
        min_score=min_score,
        org=org,
        cancel_flag=cancel_flag,
        on_progress=on_progress,
    )
    for seg, text, spans in zip(segments, texts, per_segment, strict=True):
        seg["pii"] = spans
        seg["pii_crc"] = text_crc(text)
    return True


def tag_segment(seg: dict[str, Any], tagged: dict[str, Any]) -> None:
    """Copy *tagged*'s spans and crc onto *seg*; a clean segment keeps only the crc."""
    if tagged.get("pii"):
        seg["pii"] = list(tagged["pii"])
    else:
        seg.pop("pii", None)
    # Kept on clean segments too, so a later correction can requeue them.
    if tagged.get("pii_crc") is not None:
        seg["pii_crc"] = tagged["pii_crc"]
    else:
        seg.pop("pii_crc", None)


# ---------------------------------------------------------------------------
# Read-time helpers (pure)
# ---------------------------------------------------------------------------


def _anchor(text: str, spans: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Re-find each span's surface after the text changed; lost ones drop."""
    out: list[dict[str, Any]] = []
    cursor = 0
    for span in sorted(spans, key=lambda s: s["start"]):
        surface = str(span.get("text") or "")
        if not surface:
            continue
        found = _find_word(text, surface, cursor)
        if found < 0:
            continue
        out.append({**span, "start": found, "end": found + len(surface)})
        cursor = found + len(surface)
    return out


def _find_word(text: str, surface: str, start: int) -> int:
    """First match of *surface* not glued to a longer word; -1 when none."""
    found = text.find(surface, start)
    while found >= 0:
        end = found + len(surface)
        glued_left = (
            found > 0 and _is_word_char(surface[0]) and _is_word_char(text[found - 1])
        )
        glued_right = (
            end < len(text) and _is_word_char(surface[-1]) and _is_word_char(text[end])
        )
        if not (glued_left or glued_right):
            return found
        found = text.find(surface, found + 1)
    return -1


def entry_spans(
    segments: list[Any],
    texts: list[str],
    excluded: list[dict[str, Any]] | None = None,
    terms: Iterable[str] = (),
) -> list[list[dict[str, Any]]]:
    """Numbered spans per segment against *texts*, the text readers show.

    *excluded* is the entry's restore list (``[{label, key}]``); a matching
    span stays in the list flagged ``excluded`` so readers can offer to redact
    it again, and every renderer skips it. *terms* are the study's manual
    redaction terms, matched here as ``TERM_LABEL`` spans.
    """
    keys = {(e.get("label"), e.get("key")) for e in excluded or []}
    pattern = term_pattern(terms)
    per_segment: list[list[dict[str, Any]]] = []
    for seg, text in zip(segments, texts, strict=True):
        stored = list(seg.get("pii") or [])
        if not stored:
            spans = []
        elif seg.get("pii_crc") == text_crc(text):
            spans = [dict(s) for s in stored]
        else:
            spans = _anchor(text, stored)
        if pattern is not None:
            spans = _with_terms(text, spans, pattern, keys)
        for span in spans:
            if (span["label"], surface_key(str(span.get("text") or ""))) in keys:
                span["excluded"] = True
        per_segment.append(spans)
    return number_spans(per_segment, baked_counters(texts))


def term_pattern(terms: Iterable[str]) -> re.Pattern[str] | None:
    """Whole-word, case-insensitive matcher for manual terms; None when empty."""
    keys = {surface_key(term) for term in terms} - {""}
    if not keys:
        return None
    return _surface_pattern(tuple(sorted(keys, key=lambda k: (-len(k), k))))


def _with_terms(
    text: str,
    spans: list[dict[str, Any]],
    pattern: re.Pattern[str],
    excluded: set[tuple[Any, Any]],
) -> list[dict[str, Any]]:
    """*spans* merged with the term matches in *text*; a term beats a restored span."""
    manual: list[dict[str, Any]] = [
        {
            "label": TERM_LABEL,
            "start": m.start(),
            "end": m.end(),
            "score": 1.0,
            "text": m.group(0),
            "manual": True,
        }
        for m in pattern.finditer(text)
    ]
    if not manual:
        return spans
    live = [m for m in manual if (TERM_LABEL, surface_key(m["text"])) not in excluded]
    kept = [
        s
        for s in spans
        if (s["label"], surface_key(str(s.get("text") or ""))) not in excluded
        or not any(s["start"] < m["end"] and m["start"] < s["end"] for m in live)
    ]
    merged = _merge_spans(kept + manual)
    for span in merged:
        span["text"] = text[span["start"] : span["end"]]
    return merged


def surface_key(surface: str) -> str:
    """Case- and punctuation-insensitive identity of a detected surface."""
    # lower(), not casefold(): ß → ss would stop the regex matching the text.
    folded = unicodedata.normalize("NFKC", surface).lower()
    return " ".join(folded.strip(_TRIM).split())


def number_spans(
    per_segment: list[list[dict[str, Any]]], counters: dict[str, int] | None = None
) -> list[list[dict[str, Any]]]:
    """Assign ``[LABEL_N]`` placeholders; the same surface keeps its number.

    *counters* holds the highest number already taken per label, so live
    placeholders never reuse one a permanent redaction wrote into the text.
    """
    counters = dict(counters or {})
    seen: dict[tuple[str, str], str] = {}
    for spans in per_segment:
        for span in sorted(spans, key=lambda s: s["start"]):
            key = (span["label"], surface_key(str(span.get("text") or "")))
            placeholder = seen.get(key)
            if placeholder is None:
                counters[span["label"]] = counters.get(span["label"], 0) + 1
                placeholder = f"[{span['label']}_{counters[span['label']]}]"
                seen[key] = placeholder
            span["placeholder"] = placeholder
    return per_segment


def entry_wanted(entry: dict[str, Any]) -> bool:
    """Per-participant choice when set, else ``config.TRANSCRIBE_REDACT``."""
    block = entry.get("redaction")
    if isinstance(block, dict) and "enabled" in block:
        return bool(block["enabled"])
    return bool(config.TRANSCRIBE_REDACT)


def is_checked(segments: list[Any]) -> bool:
    """True while every segment carries the crc a pass leaves, hits or not."""
    return bool(segments) and all("pii_crc" in s for s in segments)


def entry_applied(
    entry: dict[str, Any], segments: list[Any], terms: Iterable[str] = ()
) -> bool:
    """True when the entry wants redaction and has stored spans or study terms."""
    if not entry_wanted(entry):
        return False
    return any(s.get("pii") for s in segments) or term_pattern(terms) is not None


def entry_view(
    entry: dict[str, Any],
    segments: list[Any],
    texts: list[str],
    terms: Iterable[str] = (),
) -> list[list[dict[str, Any]]] | None:
    """``entry_spans`` over *texts* when redaction applies to the entry; else None."""
    if not entry_applied(entry, segments, terms):
        return None
    excluded = (entry.get("redaction") or {}).get("excluded")
    return entry_spans(segments, texts, excluded, terms)


def entry_texts(
    entry: dict[str, Any], texts: list[str], terms: Iterable[str] = ()
) -> list[str]:
    """*texts* for the entry's segments with placeholders when redaction applies."""
    view = entry_view(entry, list(entry.get("segments") or []), texts, terms)
    if view is None:
        return texts
    return [render_text(t, s) for t, s in zip(texts, view, strict=True)]


def entry_segments(
    entry: dict[str, Any], corrected: list[Any], terms: Iterable[str] = ()
) -> list[Any]:
    """*corrected* with placeholders baked into the text when redaction applies."""
    raw_texts = [seg["text"] for seg in corrected]
    texts = entry_texts(entry, raw_texts, terms)
    if texts == raw_texts:
        return corrected
    # Word timings and span offsets describe the raw text; drop them with it.
    return [
        {
            k: v
            for k, v in {**seg, "text": text}.items()
            if k not in ("words", "pii", "pii_crc")
        }
        for seg, text in zip(corrected, texts, strict=True)
    ]


def render_text(text: str, spans: list[dict[str, Any]]) -> str:
    """Replace each span with its placeholder, right to left; restored ones stay."""
    out = text
    for span in sorted(spans, key=lambda s: s["start"], reverse=True):
        if span.get("excluded"):
            continue
        start, end = int(span["start"]), int(span["end"])
        if 0 <= start < end <= len(out):
            out = out[:start] + str(span.get("placeholder") or "[PII]") + out[end:]
    return out


def surface_placeholders(per_segment: list[list[dict[str, Any]]]) -> dict[str, str]:
    """Placeholder per applied surface key, plus each word of a multi-word name."""
    found: dict[str, str] = {}
    words: dict[str, str] = {}
    restored: set[str] = set()
    for spans in per_segment:
        for span in spans:
            key = surface_key(str(span.get("text") or ""))
            if not key:
                continue
            if span.get("excluded"):
                restored.add(key)
                continue
            placeholder = str(span.get("placeholder") or "[PII]")
            found.setdefault(key, placeholder)
            # "Ms. Svensson" in agent prose still hides "Anna Svensson".
            if span.get("label") in NAME_LABELS:
                for word in key.split():
                    word = word.strip(_TRIM)
                    if len(word) > 1:
                        words.setdefault(word, placeholder)
    words = {w: p for w, p in words.items() if w not in restored}
    return {**words, **found}


@functools.lru_cache(maxsize=32)
def _surface_pattern(keys: tuple[str, ...]) -> re.Pattern[str]:
    alternatives = "|".join(r"\s+".join(map(re.escape, k.split())) for k in keys)
    return re.compile(rf"(?<!\w)(?:{alternatives})(?!\w)", re.IGNORECASE)


def scrub_text(text: str, placeholders: dict[str, str]) -> str:
    """Replace known surfaces in free text, such as agent output."""
    if not text or not placeholders:
        return text
    keys = tuple(sorted(placeholders, key=len, reverse=True))
    return _surface_pattern(keys).sub(
        lambda m: placeholders.get(surface_key(m.group(0)), "[PII]"), text
    )


def scrub_value(value: Any, placeholders: dict[str, str]) -> Any:
    """scrub_text over every string inside a JSON-like value."""
    if isinstance(value, str):
        return scrub_text(value, placeholders)
    if isinstance(value, list):
        return [scrub_value(v, placeholders) for v in value]
    if isinstance(value, dict):
        return {k: scrub_value(v, placeholders) for k, v in value.items()}
    return value


# ---------------------------------------------------------------------------
# Permanent redaction (pure)
# ---------------------------------------------------------------------------


def has_placeholder(text: str) -> bool:
    """True when *text* holds a ``[LABEL_N]`` placeholder."""
    return _BAKED.search(text) is not None


def baked_counters(texts: Iterable[str]) -> dict[str, int]:
    """Highest ``[LABEL_N]`` number already written into *texts*, per label."""
    counters: dict[str, int] = {}
    for text in texts:
        if "[" not in text:
            continue
        for label, number in _BAKED.findall(text):
            counters[label] = max(counters.get(label, 0), int(number))
    return counters


def permanent_item(
    label: str, placeholder: str, surfaces: Iterable[str]
) -> dict[str, Any]:
    """One surface to rewrite: its placeholder and the text forms that match it."""
    forms = {" ".join(s.split()) for s in surfaces} - {""}
    if label in NAME_LABELS:
        # "Ms. Svensson" elsewhere still hides "Anna Svensson".
        for form in list(forms):
            words = [w.strip(_TRIM) for w in form.split()]
            if len(words) > 1:
                forms.update(w for w in words if len(w) > 1)
    return {
        "label": label,
        "placeholder": placeholder,
        "forms": sorted(forms),
        "manual": label == TERM_LABEL,
    }


def permanent_sub(
    items: Iterable[dict[str, Any]],
) -> tuple[re.Pattern[str], Callable[[re.Match[str]], str]] | None:
    """``(pattern, replace)`` rewriting *items* in any text; None when empty.

    A manual term matches whole-word and case-insensitively. A detected item
    matches only the forms that were tagged, case-sensitively, so a tagged
    "Will" leaves every "will" alone.
    """
    exact: dict[str, str] = {}
    folded: dict[str, str] = {}
    for item in items:
        for form in item["forms"]:
            if item["manual"]:
                folded.setdefault(surface_key(form), item["placeholder"])
            else:
                exact.setdefault(form, item["placeholder"])
    folded.pop("", None)
    if not exact and not folded:
        return None

    def source(text: str) -> str:
        return r"\s+".join(map(re.escape, text.split()))

    alternatives = [(k, f"(?i:{source(k)})") for k in folded]
    alternatives += [(k, source(k)) for k in exact]
    alternatives.sort(key=lambda a: (-len(a[0]), a[1]))
    pattern = re.compile(
        r"(?<!\w)(?:" + "|".join(src for _, src in alternatives) + r")(?!\w)"
    )

    def replace(match: re.Match[str]) -> str:
        hit = match.group(0)
        return (
            exact.get(" ".join(hit.split()))
            or folded.get(surface_key(hit))
            or f"[{TERM_LABEL}]"
        )

    return pattern, replace


# Who made a record stays readable even when their name is redacted in the study.
_AUTHORSHIP_KEYS = frozenset({"author", "created_by"})


def scrub_in_place(value: Any, sub: Callable[[str], str]) -> int:
    """Run *sub* over every string value inside a JSON-like *value*; count changes.

    Authorship keys are left alone: a moderator who is named on tape and also
    works in the study keeps their name on what they made.
    """
    changed = 0
    stack = [value]
    while stack:
        node = stack.pop()
        if isinstance(node, dict):
            children: Iterable[tuple[Any, Any]] = list(node.items())
        elif isinstance(node, list):
            children = list(enumerate(node))
        else:
            continue
        for key, child in children:
            if key in _AUTHORSHIP_KEYS:
                continue
            if isinstance(child, str):
                new = sub(child)
                if new != child:
                    node[key] = new
                    changed += 1
            else:
                stack.append(child)
    return changed


def bake_segment(seg: dict[str, Any], sub: Callable[[str], str]) -> bool:
    """Rewrite one stored segment's text with *sub*; True when it changed."""
    text = str(seg.get("text") or "")
    new = sub(text)
    if new == text:
        return False
    seg["text"] = new
    # Word timings describe the old text.
    seg.pop("words", None)
    return True


def rebase_spans(
    seg: dict[str, Any], shown: str, dropped: set[tuple[str, str]]
) -> None:
    """Keep a scanned segment's spans valid for *shown*, minus the *dropped* items."""
    if "pii_crc" not in seg:
        return
    kept = [
        s
        for s in seg.get("pii") or []
        if (s["label"], surface_key(str(s.get("text") or ""))) not in dropped
    ]
    if seg["pii_crc"] != text_crc(shown):
        kept = _anchor(shown, kept)
    tag_segment(seg, {"pii": kept, "pii_crc": text_crc(shown)})


def _scrub_json_token(token: str, sub: Callable[[str], str]) -> str:
    """*token* (one JSON string literal) with *sub* applied to its decoded value."""
    try:
        value = json.loads(token)
    except ValueError:
        return token
    new = sub(value)
    return token if new == value else json.dumps(new, ensure_ascii=False)


def scrub_files(
    root: Path, sub: Callable[[str], str], skip: Path
) -> tuple[list[str], list[str]]:
    """Rewrite generated text files under *root*, except *skip*.

    Returns ``(changed, named)`` as paths relative to *root*; *named* are files
    whose own name matches, which stay as they are for the caller to report.
    """
    changed: list[str] = []
    named: list[str] = []
    for path in sorted(root.rglob("*")):
        if path == skip or not path.is_file():
            continue
        rel = str(path.relative_to(root))
        if sub(path.name) != path.name:
            named.append(rel)
        suffix = path.suffix.lower()
        if suffix not in _TEXT_SUFFIXES:
            continue
        try:
            text = path.read_text(encoding="utf-8")
        except (OSError, UnicodeDecodeError):
            continue
        new = sub(text)
        # JSON escapes (unicode, newline, tab) hide names from a plain text pass.
        if suffix in (".json", ".html") and "\\" in new:
            new = _JSON_STRING.sub(lambda m: _scrub_json_token(m.group(0), sub), new)
        if new == text:
            continue
        tmp = path.with_name(path.name + ".tmp")
        tmp.write_text(new, encoding="utf-8")
        os.replace(tmp, path)
        changed.append(rel)
    return changed, named


def forget_surfaces() -> None:
    """Drop cached matchers, which hold surfaces a permanent redaction removed."""
    _surface_pattern.cache_clear()


def utf16_spans(text: str, spans: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Spans with UTF-16 unit offsets, the units JavaScript slices by."""

    def units(index: int) -> int:
        return len(text[:index].encode("utf-16-le")) // 2

    return [
        {**span, "start": units(int(span["start"])), "end": units(int(span["end"]))}
        for span in spans
    ]


def strip_entry(segments: list[Any]) -> None:
    """Drop every stored span; used when a participant turns redaction off."""
    for seg in segments:
        seg.pop("pii", None)
        seg.pop("pii_crc", None)
