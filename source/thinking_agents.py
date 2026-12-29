"""Thinking-agent registry for clipgen.

A "thinking agent" is a small, self-contained unit of local-LLM-powered reasoning
over a transcript: summary generation, citation linking, friction detection,
and mini-report writing.

Owns the ``Agent`` shape (prompt building, model selection, response parsing,
dependency metadata, manifest field) and the ``AGENTS`` registry, ordered so
dependencies precede dependents: ``summary``, ``citations``, ``friction``, and
``report`` — a per-participant mini-report over the summary, sheet observations
and transcript marks, the latter two arriving via the ``configure()`` injection
seam. ``report`` is disabled by default, so it only runs when triggered manually.

Owns neither HTTP transport (``llm_client.generate()``) nor orchestration
(``transcripts_server._run_agent_chain()``). Adding an agent means writing a
``run`` callable, defining an ``Agent`` dict, and appending it to ``AGENTS``.
"""

from __future__ import annotations

import bisect
import json
import math
import re
import threading
from collections.abc import Callable
from datetime import UTC, datetime
from typing import Any, TypedDict, cast

import config
import friction
import llm_client
import redact
import speakers
import utils


# ---------------------------------------------------------------------------
# Agent shape
# ---------------------------------------------------------------------------


class Agent(TypedDict):
    """Describes one thinking-agent pass over a transcript.

    Keys:
      key:                Stable identifier (e.g. "summary", "citations").
      model_config_key:   Name of the ``config`` attribute (str) holding the
                          Model value (HF ref or stem) this agent runs against. Read by
                          the orchestrator for cancel-after-stop unload
                          scheduling so future agents that use a different
                          model unload the right one.
      manifest_field:     Where the result lands in
                          ``source_transcripts[participant][manifest_field]``.
      depends_on:         Other agent keys whose ``manifest_field`` must be
                          present on the transcript entry before this agent
                          can run. Also used to skip Pass 2 when Pass 1 failed.
      on_upstream_change: How this agent's result reacts when an upstream
                          dependency is regenerated: ``"clear"`` drops the
                          field (the default), ``"stale"`` keeps it but flags
                          it for a prompted re-run (only the friction shape
                          carries a ``stale`` flag today). Read generically by
                          the regenerate route's dependent-invalidation.
      run:                Callable invoked inside the daemon thread. Receives
                          the transcript entry (the ``source_transcripts[pid]``
                          dict), an optional ``threading.Event`` that, when
                          set, signals the agent to abort its in-flight model
                          call, and an optional ``on_token`` callback for
                          streaming partial text (the summary and report
                          agents use it — structured agents ignore it).
                          Returns the value
                          to store under ``manifest_field``, or ``None`` to skip
                          storage. Typed loosely (``Callable[..., Any]``) so the
                          orchestrator's 3-arg call and 2-arg test calls both
                          typecheck.
    """

    key: str
    model_config_key: str
    manifest_field: str
    depends_on: list[str]
    on_upstream_change: str
    run: Callable[..., Any]


# ---------------------------------------------------------------------------
# Shared response helpers
# ---------------------------------------------------------------------------

_THINK_RE = re.compile(r"<think>[\s\S]*?</think>\s*", re.DOTALL)


def _strip_think(text: str) -> str:
    """Remove <think>...</think> reasoning blocks a model may emit despite thinking being disabled.

    Reasoning models sometimes emit chain-of-thought scaffolding even when asked
    not to; stripping it is response parsing, so every agent cleans its own raw
    completion here rather than relying on the transport layer.
    """
    return _THINK_RE.sub("", text).strip()


def _with_note(prompt: str) -> str:
    """*prompt*, headed by the placeholder rule when its text holds any."""
    if not redact.has_placeholder(prompt):
        return prompt
    return f"{config.LLM_PLACEHOLDER_NOTE}\n\n{prompt}"


# ---------------------------------------------------------------------------
# Summary agent (Pass 1)
# ---------------------------------------------------------------------------

_MIN_TEXT_LENGTH = 50  # skip summarization for very short transcripts


def _scaled(chars: int, model: str) -> int:
    """*chars*, sized for the smallest window, grown to *model*'s window."""
    return chars * llm_client.context_tokens(model) // llm_client.MIN_CONTEXT


def _summary_chars(model: str) -> int:
    """Transcript characters a summary prompt can hold in *model*'s window."""
    tokens = llm_client.context_tokens(model) - llm_client.CONTEXT_RESERVE
    return tokens * llm_client.CHARS_PER_TOKEN


def _truncate_middle(text: str, limit: int) -> str:
    """Keep the first and last ``limit // 2`` characters of *text* if it
    exceeds *limit*, separated by a ``[...]`` marker."""
    if len(text) <= limit:
        return text
    half = limit // 2
    return text[:half] + "\n[...]\n" + text[-half:]


def summarize_transcript(
    segments: list[dict[str, Any]],
    *,
    model: str | None = None,
    cancel_event: threading.Event | None = None,
    on_token: Callable[[str], None] | None = None,
    speaker_labels: dict[str, str] | None = None,
) -> str | None:
    """Summarize transcript segments into a paragraph + bullet points.

    Uses ``config.LLM_SUMMARY_MODEL`` unless an explicit model override is
    provided. If *cancel_event* is set during the model call, the request is
    aborted and ``None`` is returned. When *on_token* is provided it is invoked
    with each streamed piece so callers can surface the summary as it forms.

    Thinking is disabled (llm_client passes ``enable_thinking: false`` to the
    chat template): a reasoning model would otherwise spend its first chunk of
    time in a silent think phase that emits no text — dead air with nothing to
    stream, and pure added latency for a task that doesn't need reasoning.
    Speaker-labelled segments go in one ``Name: text`` line each.
    """
    text = _transcript_text(segments, speaker_labels)
    if len(text) < _MIN_TEXT_LENGTH:
        return None

    if model is None:
        model = config.LLM_SUMMARY_MODEL

    text = _truncate_middle(text, _summary_chars(model))

    utils.verbose_print(
        f"Summarizing transcript ({len(segments)} segments, "
        f"{len(text)} chars) with model {model}"
    )
    prompt = config.LLM_SUMMARY_PROMPT.format(text=text)
    result = llm_client.generate(
        _with_note(prompt),
        model=model,
        cancel_event=cancel_event,
        on_token=on_token,
    )
    if result:
        result = _strip_think(result)
    if not result:
        return None
    utils.verbose_print(f"Summary generated ({len(result)} chars)")
    return result


def _run_summary(
    entry: dict[str, Any],
    cancel_event: threading.Event | None,
    on_token: Callable[[str], None] | None = None,
) -> str | None:
    segments = entry.get("segments") or []
    return summarize_transcript(
        segments,
        cancel_event=cancel_event,
        on_token=on_token,
        speaker_labels=_speaker_labels(entry),
    )


def _speaker_labels(entry: dict[str, Any]) -> dict[str, str] | None:
    block = entry.get("speakers") or {}
    return block.get("labels") if block.get("enabled") else None


def _transcript_text(
    segments: list[dict[str, Any]], speaker_labels: dict[str, str] | None
) -> str:
    """Plain prose, or one ``Name: text`` line per segment once speakers exist."""
    if not any(seg.get("speaker") for seg in segments):
        return " ".join(seg.get("text", "").strip() for seg in segments).strip()
    lines = []
    for seg in segments:
        text = seg.get("text", "").strip()
        if not text:
            continue
        speaker = seg.get("speaker")
        if speaker:
            name = speakers.speaker_display_name(speaker, speaker_labels)
            text = f"{name}: {text}"
        lines.append(text)
    return "\n".join(lines).strip()


# ---------------------------------------------------------------------------
# Citation agent (Pass 2)
# ---------------------------------------------------------------------------

_MAX_REFS_PER_CLAIM = 4  # hard cap enforced during parsing
_MAX_CITATION_TRANSCRIPT_CHARS = 12000  # at the smallest window; grows with it

_CITATION_LINE_RE = re.compile(r"^(\d+)\s*:\s*(.+)$", re.MULTILINE)
_TIMESTAMP_RE = re.compile(r"(\d{1,2}:\d{2}(?::\d{2})?)")


def _split_summary_sentences(summary: str) -> list[str]:
    """Split summary into individual claims (paragraph sentences + bullets)."""
    sentences: list[str] = []
    for line in summary.split("\n"):
        line = line.strip()
        if not line:
            continue
        if line.startswith(("- ", "* ")):
            sentences.append(line[2:].strip())
            continue
        parts = re.split(r"(?<=[.!?])\s+", line)
        for part in parts:
            part = part.strip()
            if part:
                sentences.append(part)
    return sentences


def _format_segment_chunk(
    segments: list[dict[str, Any]], speaker_labels: dict[str, str] | None = None
) -> str:
    """Format a chunk of segments as ``[M:SS] text`` lines for the prompt."""
    lines: list[str] = []
    for seg in segments:
        start = seg.get("start", 0)
        ts = utils.seconds_to_timestamp(int(start))
        text = seg.get("text", "").strip()
        if not text:
            continue
        speaker = seg.get("speaker")
        if speaker:
            text = f"{speakers.speaker_display_name(speaker, speaker_labels)}: {text}"
        lines.append(f"[{ts}] {text}")
    return "\n".join(lines)


def _find_closest_segment(
    target_seconds: float,
    sorted_starts: list[float],
    sorted_indices: list[int],
    tolerance: float = 5.0,
) -> int | None:
    """Find the original segment index whose start time is closest to *target_seconds*.

    *sorted_starts* must be ascending; *sorted_indices* maps each sorted position
    back to the segment's original index. The closest element in a sorted array
    is always a neighbour of the bisect insertion point, so only two candidates
    are checked. Returns None if the closest segment is more than *tolerance*
    seconds away.
    """
    if not sorted_starts:
        return None
    pos = bisect.bisect_left(sorted_starts, target_seconds)
    best_pos: int | None = None
    best_dist = math.inf
    for candidate in (pos - 1, pos):
        if 0 <= candidate < len(sorted_starts):
            dist = abs(sorted_starts[candidate] - target_seconds)
            if dist < best_dist:
                best_dist = dist
                best_pos = candidate
    if best_pos is None or best_dist > tolerance:
        return None
    return sorted_indices[best_pos]


def _parse_citation_response(
    response: str,
    segments: list[dict[str, Any]],
) -> dict[int, list[dict[str, Any]]]:
    """Parse model output into ``{claim_index: [ref_dicts]}``."""
    sorted_pairs = sorted(
        (seg.get("start", 0.0), idx) for idx, seg in enumerate(segments)
    )
    sorted_starts = [start for start, _ in sorted_pairs]
    sorted_indices = [idx for _, idx in sorted_pairs]
    result: dict[int, list[dict[str, Any]]] = {}
    for match in _CITATION_LINE_RE.finditer(response):
        claim_num = int(match.group(1))
        if claim_num < 1:
            continue
        claim_idx = claim_num - 1
        body = match.group(2).strip()
        if body.upper() == "NONE":
            continue
        refs: list[dict[str, Any]] = []
        for ts_match in _TIMESTAMP_RE.finditer(body):
            ts_seconds = utils.timestamp_to_seconds(ts_match.group(1))
            if ts_seconds is None:
                continue
            best_idx = _find_closest_segment(ts_seconds, sorted_starts, sorted_indices)
            if best_idx is not None:
                seg = segments[best_idx]
                refs.append(
                    {
                        "start": seg.get("start", 0.0),
                        "end": seg.get("end", 0.0),
                        "segment_index": best_idx,
                    }
                )
        if refs:
            result[claim_idx] = refs
    return result


def find_citations(
    summary: str,
    segments: list[dict[str, Any]],
    *,
    model: str | None = None,
    cancel_event: threading.Event | None = None,
    speaker_labels: dict[str, str] | None = None,
) -> list[dict[str, Any]] | None:
    """Find supporting transcript segments for each summary sentence.

    Sends the full transcript (truncated if very long) in a single model call
    to avoid multi-chunk latency. Uses ``config.LLM_SUMMARY_MODEL`` unless an
    explicit *model* override is provided. If *cancel_event* is set during the
    model call, the request is aborted and ``None`` is returned. Returns an
    ordered list of ``{"sentence", "refs": [...]}`` dicts — one entry per claim,
    with an empty ``refs`` for claims the model found no support for — or
    ``None`` if inputs are empty, the run was cancelled, or the model call
    itself failed.
    """
    sentences = _split_summary_sentences(summary)
    if not sentences or not segments:
        return None

    if model is None:
        model = config.LLM_SUMMARY_MODEL

    claims_text = "\n".join(f"{i + 1}. {s}" for i, s in enumerate(sentences))
    transcript_text = _truncate_middle(
        _format_segment_chunk(segments, speaker_labels),
        _scaled(_MAX_CITATION_TRANSCRIPT_CHARS, model),
    )

    utils.verbose_print(
        f"Finding citations for {len(sentences)} claims "
        f"({len(transcript_text)} chars transcript) with model {model}"
    )

    prompt = config.LLM_CITATIONS_PROMPT.format(
        claims=claims_text, transcript=transcript_text
    )
    response = llm_client.generate(
        _with_note(prompt),
        model=model,
        system=config.LLM_CITATIONS_SYSTEM,
        cancel_event=cancel_event,
    )

    if not response:
        # Model call failed; empty refs would look like success. Caller retries.
        utils.warning_print("Citations: no response from the model")
        return None

    stripped = _strip_think(response)
    if not _CITATION_LINE_RE.search(stripped):
        # Zero "N: ts" lines is a parse failure, not "no sources"; NONE still commits.
        utils.warning_print("Citations: response did not match the expected format")
        return None
    parsed = _parse_citation_response(stripped, segments)

    citations: list[dict[str, Any]] = []
    for i, sentence in enumerate(sentences):
        refs = sorted(parsed.get(i, []), key=lambda r: r["start"])
        # Two cited timestamps may resolve to one segment; dedupe to protect the ref budget.
        seen_segments: set[int] = set()
        deduped: list[dict[str, Any]] = []
        for ref in refs:
            if ref["segment_index"] in seen_segments:
                continue
            seen_segments.add(ref["segment_index"])
            deduped.append(ref)
        citations.append({"sentence": sentence, "refs": deduped[:_MAX_REFS_PER_CLAIM]})

    total_refs = sum(len(c["refs"]) for c in citations)
    utils.verbose_print(
        f"Citations complete: {total_refs} total refs across {len(citations)} claims"
    )
    return citations


def _run_citations(
    entry: dict[str, Any],
    cancel_event: threading.Event | None,
    on_token: Callable[[str], None] | None = None,
) -> list[dict[str, Any]] | None:
    # on_token is ignored: citations parse from the complete response only.
    summary = entry.get("summary") or ""
    segments = entry.get("segments") or []
    return find_citations(
        summary,
        segments,
        cancel_event=cancel_event,
        speaker_labels=_speaker_labels(entry),
    )


# ---------------------------------------------------------------------------
# Friction agent (Pass 3)
# ---------------------------------------------------------------------------

_MAX_FRICTION_SUMMARY_CHARS = 2000  # summary fed to friction, at the smallest window


def _extract_json_objects(text: str) -> list[dict[str, Any]]:
    """Decode every top-level ``{...}`` chunk in *text*, skipping broken ones.

    The salvage path for a model that emits an array with one malformed entry:
    scanning brace-balanced spans recovers the entries that *are* valid instead
    of losing the whole response to a single stray character. Braces inside
    strings are ignored so a rationale containing one can't unbalance the scan.
    """
    decoder = json.JSONDecoder()
    objects: list[dict[str, Any]] = []
    depth = 0
    start = -1
    in_string = False
    escaped = False
    for i, ch in enumerate(text):
        if in_string:
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_string = False
            continue
        if ch == '"':
            in_string = True
        elif ch == "{":
            if depth == 0:
                start = i
            depth += 1
        elif ch == "}" and depth > 0:
            depth -= 1
            if depth == 0 and start >= 0:
                try:
                    data, _ = decoder.raw_decode(text[start : i + 1])
                    if isinstance(data, dict):
                        objects.append(cast(dict[str, Any], data))
                except json.JSONDecodeError:
                    pass
                start = -1
    return objects


def _extract_json_array(text: str) -> list[dict[str, Any]]:
    """Best-effort extraction of a model response's JSON array of objects.

    Qwen sometimes wraps JSON in prose, ``<think>`` blocks, or markdown fences
    despite "JSON only" instructions. Strips think-blocks, tries a fenced block,
    then scans for a ``[`` that ``raw_decode`` parses into a list.

    Only arrays *of objects* count. The callers all want a list of moment dicts,
    and a malformed outer array otherwise makes the scan settle on the first
    inner array it can decode — a ``segment_ids`` value — which parses cleanly
    into a list of strings and silently yields zero moments. When no array
    survives, fall back to salvaging individual objects so one stray character
    costs one entry rather than the whole response.
    """
    if not text:
        return []
    cleaned = _strip_think(text)

    def _is_object_array(data: Any) -> bool:
        return isinstance(data, list) and all(isinstance(x, dict) for x in data)

    # Only a non-empty object array wins; `[]` is the fallback when nothing better appears.
    saw_empty_array = False

    fence = re.search(r"```(?:json)?\s*(\[.*?\])\s*```", cleaned, re.DOTALL)
    if fence:
        try:
            data = json.loads(fence.group(1))
            if _is_object_array(data):
                if data:
                    return data
                saw_empty_array = True
        except json.JSONDecodeError:
            pass

    decoder = json.JSONDecoder()
    start = cleaned.find("[")
    while start != -1:
        try:
            data, _ = decoder.raw_decode(cleaned[start:])
            if _is_object_array(data):
                if data:
                    return data
                saw_empty_array = True
        except json.JSONDecodeError:
            pass
        start = cleaned.find("[", start + 1)

    if saw_empty_array:
        # The model answered with an empty array; salvaging prose objects would fabricate entries.
        return []
    return _extract_json_objects(cleaned)


def _format_friction_candidates(
    segments: list[dict[str, Any]], candidates: list[dict[str, Any]]
) -> str:
    """Render candidates plus ±1 context segment as ``[id] (M:SS) text`` lines.

    Context segments are merged into a single ordered, de-duplicated block so
    adjacent candidates don't repeat lines.
    """
    # Match friction.score_segments' id scheme: str(index) for id-less segments (Workflows path).
    id_to_idx = {(seg.get("id") or str(i)): i for i, seg in enumerate(segments)}
    include: set[int] = set()
    for cand in candidates:
        idx = id_to_idx.get(cand.get("id"))
        if idx is None:
            continue
        for j in (idx - 1, idx, idx + 1):
            if 0 <= j < len(segments):
                include.add(j)

    lines: list[str] = []
    for j in sorted(include):
        seg = segments[j]
        text = (seg.get("text") or "").strip()
        if not text:
            continue
        ts = utils.seconds_to_timestamp(int(seg.get("start", 0)))
        sid = seg.get("id") or str(j)
        lines.append(f"[{sid}] ({ts}) {text}")
    return "\n".join(lines)


def _parse_friction_response(response: str) -> list[dict[str, Any]]:
    """Parse the model's JSON array into normalized moment dicts.

    Defensive: tolerates wrapping prose and extra fields, coerces a single
    ``segment_ids`` string into a list, normalizes the category key, and clamps
    score to [0, 1]. Drops entries without usable segment IDs.
    """
    moments: list[dict[str, Any]] = []
    for item in _extract_json_array(response):
        seg_ids = item.get("segment_ids")
        if isinstance(seg_ids, str):
            seg_ids = [seg_ids]
        if not isinstance(seg_ids, list):
            continue
        seg_ids = [str(s) for s in seg_ids if s]
        if not seg_ids:
            continue
        category = (
            str(item.get("category", ""))
            .strip()
            .lower()
            .replace("-", "_")
            .replace(" ", "_")
        )
        try:
            score = float(item.get("score", 0.0))
        except (TypeError, ValueError):
            score = 0.0
        moments.append(
            {
                "segment_ids": seg_ids,
                "category": category,
                "rationale": str(item.get("rationale", "")).strip(),
                "score": round(max(0.0, min(1.0, score)), 4),
            }
        )
    return moments


def friction_model() -> str:
    """Resolve the model the friction agent should use.

    Blank ``LLM_FRICTION_MODEL`` follows the summary model; set it to pin another.
    """
    return config.LLM_FRICTION_MODEL or config.LLM_SUMMARY_MODEL


def find_friction_moments(
    summary: str,
    segments: list[dict[str, Any]],
    candidates: list[dict[str, Any]],
    *,
    model: str | None = None,
    cancel_event: threading.Event | None = None,
) -> list[dict[str, Any]] | None:
    """Refine programmatic candidates into a short list of friction moments.

    Sends the session summary plus candidate segments (with context) to the LLM
    and parses the JSON response. Returns:
      - a list of moments (possibly empty) when the model responded — empty means
        it ran but found nothing,
      - ``[]`` when there are no candidates to send,
      - ``None`` when no model call was made or it failed (unavailable / wrong
        model / cancelled / candidates that couldn't be rendered), so the
        caller can distinguish "no moments" from "didn't run".
    """
    if not candidates:
        return []
    if model is None:
        model = friction_model()

    block = _format_friction_candidates(segments, candidates)
    if not block:
        # Candidates rendered nothing, so no model call was made: "didn't run", not "found nothing".
        utils.warning_print("Friction: no candidate segments could be rendered")
        return None

    prompt = config.LLM_FRICTION_PROMPT.format(
        summary=_truncate_middle(summary, _scaled(_MAX_FRICTION_SUMMARY_CHARS, model)),
        segments=block,
        limit=config.FRICTION_MOMENT_LIMIT,
    )
    utils.verbose_print(
        f"Detecting friction over {len(candidates)} candidate segments "
        f"with model {model}"
    )
    response = llm_client.generate(
        _with_note(prompt),
        model=model,
        system=config.LLM_FRICTION_SYSTEM,
        cancel_event=cancel_event,
    )
    if not response:
        utils.warning_print(
            f"Friction moment detection failed (no response from model {model})"
        )
        return None

    # Drop hallucinated segment ids; an unsourced moment cannot be seeked to or quoted.
    valid_ids = {(seg.get("id") or str(i)) for i, seg in enumerate(segments)}
    moments: list[dict[str, Any]] = []
    for moment in _parse_friction_response(response):
        kept = [sid for sid in moment["segment_ids"] if sid in valid_ids]
        if not kept:
            continue
        moment["segment_ids"] = kept
        moments.append(moment)
    if not moments:
        utils.warning_print("Friction analysis returned no sourced moments")
    return moments[: config.FRICTION_MOMENT_LIMIT]


def _run_friction(
    entry: dict[str, Any],
    cancel_event: threading.Event | None,
    on_token: Callable[[str], None] | None = None,
) -> dict[str, Any] | None:
    """Assemble the complete friction result: programmatic scores + LLM moments.

    Returns the full dict stored under ``source_transcripts[pid].friction`` (the
    orchestrator assigns it wholesale — no partial writes), or ``None`` when
    there is no transcript/summary or the run was cancelled. *on_token* is
    accepted for uniform dispatch but ignored — friction parses a JSON array
    from the complete response.
    """
    segments = entry.get("segments") or []
    summary = entry.get("summary") or ""
    if not segments or not summary:
        return None

    model = friction_model()
    scored = friction.score_segments(segments)
    stats = friction.compute_stats(scored, friction.segments_duration(segments))
    candidates = friction.select_candidates(scored, config.FRICTION_CANDIDATE_LIMIT)

    if cancel_event is not None and cancel_event.is_set():
        return None

    moments = find_friction_moments(
        summary, segments, candidates, model=model, cancel_event=cancel_event
    )

    if cancel_event is not None and cancel_event.is_set():
        return None

    # None means the LLM call failed; keep programmatic scores, record the failure.
    llm_ok = moments is not None

    return {
        "segments": scored,
        "moments": moments or [],
        "stats": stats,
        "computed_at": datetime.now(UTC).isoformat(),
        "model": model,
        "llm_ok": llm_ok,
        "stale": False,
    }


# ---------------------------------------------------------------------------
# Report agent (Pass 4) — per-participant mini-report
# ---------------------------------------------------------------------------

# Report sources at the smallest window; each grows with the model's window.
_MAX_REPORT_SUMMARY_CHARS = 2000
_MAX_REPORT_OBSERVATIONS_CHARS = 4000
_MAX_REPORT_MARKS_CHARS = 6000
_REPORT_EMPTY_SECTION = "(none recorded)"

# Injected by configure(): importing server.py or transcripts_server here would cycle.
_observation_rows_getter: Any = None
_participant_marks_getter: Any = None


def configure(
    observation_rows_getter: Any = None,
    participant_marks_getter: Any = None,
) -> None:
    """Wire process-state providers into the report agent (called by server.py).

    *observation_rows_getter*: ``() -> list[dict]`` of per-(sheet row ×
    participant) records carrying at least ``participant``, ``text``,
    ``category``, and ``severity`` (server.py's ``_sheet_observation_rows``).
    *participant_marks_getter*: ``(pid) -> list[dict]`` of resolved marks
    carrying ``start``, ``category``, ``label``, and ``text``
    (``transcripts_server.marks_for_participant`` — it takes the transcripts
    manifest lock internally, which is safe here because the orchestrator
    invokes ``run`` outside that lock).
    """
    global _observation_rows_getter, _participant_marks_getter
    _observation_rows_getter = observation_rows_getter
    _participant_marks_getter = participant_marks_getter


def report_source_lines(participant: str) -> tuple[list[str], list[str]]:
    """Formatted observation + mark lines for *participant* via the configured getters.

    The seam ``configure()`` wires in server.py; ``--analyze`` wires saved marks
    only. An unwired list comes back empty and the report covers the rest.
    Shared by ``_run_report`` and the Workflows report node.
    """
    # A raising getter (network hiccup) costs its section, not the whole report.
    obs_rows: list[dict[str, Any]] = []
    if _observation_rows_getter:
        try:
            obs_rows = _observation_rows_getter()
        except Exception as exc:
            utils.warning_print(f"Report: sheet observations unavailable: {exc}")
    marks: list[dict[str, Any]] = []
    if _participant_marks_getter and participant:
        try:
            marks = _participant_marks_getter(participant)
        except Exception as exc:
            utils.warning_print(f"Report: transcript marks unavailable: {exc}")
    return (
        _format_report_observations(obs_rows, participant),
        _format_report_marks(marks),
    )


def report_model() -> str:
    """Resolve the model the report agent should use.

    Blank ``LLM_REPORT_MODEL`` means "follow the summary model", matching
    the friction agent's inherit behavior.
    """
    return config.LLM_REPORT_MODEL or config.LLM_SUMMARY_MODEL


def _format_report_observations(
    rows: list[dict[str, Any]], participant: str
) -> list[str]:
    """Format *participant*'s sheet observations as ``- [M:SS] text (category, severity)`` lines.

    The leading timestamp (the cell's first parsed start time) is what lets the
    model cite video times the Reports tab can then link to generated clips;
    text-only cells get no bracket. Deduplicates on observation text: the
    getter emits one record per (row × cell), so a participant listed twice on
    a row would otherwise repeat the same note.
    """
    lines: list[str] = []
    seen: set[str] = set()
    for rec in rows:
        if rec.get("participant") != participant:
            continue
        text = str(rec.get("text") or "").strip()
        if not text or text in seen:
            continue
        seen.add(text)
        category = str(rec.get("category") or "").strip() or "uncategorized"
        severity = str(rec.get("severity") or "").strip()
        qualifier = f"({category}, {severity})" if severity else f"({category})"
        spans = rec.get("spans") or []
        stamp = f"[{utils.seconds_to_timestamp(int(spans[0][0]))}] " if spans else ""
        lines.append(f"- {stamp}{text} {qualifier}")
    return lines


def _format_report_marks(marks: list[dict[str, Any]]) -> list[str]:
    """Format resolved marks as ``[M:SS] (Label) text`` lines.

    Prefers the mark's own label (e.g. "Friction · frustration") over the
    category bucket's display label; skips marks with no resolved text.
    """
    lines: list[str] = []
    for mark in marks:
        text = str(mark.get("text") or "").strip()
        if not text:
            continue
        try:
            start = int(float(mark.get("start", 0)))
        except (TypeError, ValueError):
            start = 0
        category = str(mark.get("category") or "")
        label = (
            str(mark.get("label") or "").strip()
            or config.MARK_CATEGORIES.get(category, {}).get("label")
            or "Mark"
        )
        lines.append(f"[{utils.seconds_to_timestamp(start)}] ({label}) {text}")
    return lines


def build_report(
    summary: str,
    observations_text: str,
    marks_text: str,
    *,
    participant: str,
    model: str | None = None,
    cancel_event: threading.Event | None = None,
    on_token: Callable[[str], None] | None = None,
) -> str | None:
    """Generate the mini-report text from the three formatted sources.

    Empty sources are sent as a "(none recorded)" placeholder rather than
    omitted, so the prompt's structure is stable and the model is told
    explicitly that a source has no data. Streams tokens through *on_token*
    (surfaced as ``partial`` by the generic agent GET). Returns the cleaned
    report text, or ``None`` when the model call failed.
    """
    if model is None:
        model = report_model()
    prompt = config.LLM_REPORT_PROMPT.format(
        participant=participant or "unknown",
        summary=_truncate_middle(summary, _scaled(_MAX_REPORT_SUMMARY_CHARS, model))
        or _REPORT_EMPTY_SECTION,
        observations=_truncate_middle(
            observations_text, _scaled(_MAX_REPORT_OBSERVATIONS_CHARS, model)
        )
        or _REPORT_EMPTY_SECTION,
        bookmarks=_truncate_middle(marks_text, _scaled(_MAX_REPORT_MARKS_CHARS, model))
        or _REPORT_EMPTY_SECTION,
    )
    utils.verbose_print(f"Generating mini-report for {participant} with model {model}")
    response = llm_client.generate(
        _with_note(prompt),
        model=model,
        system=config.LLM_REPORT_SYSTEM,
        cancel_event=cancel_event,
        on_token=on_token,
    )
    if not response:
        utils.warning_print(
            f"Mini-report generation failed (no response from model {model})"
        )
        return None
    return _strip_think(response)


def _run_report(
    entry: dict[str, Any],
    cancel_event: threading.Event | None,
    on_token: Callable[[str], None] | None = None,
) -> dict[str, Any] | None:
    """Assemble the mini-report from summary + sheet observations + marks.

    Returns the dict stored under ``source_transcripts[pid].report``, or
    ``None`` when there is no summary yet or the model call failed/was
    cancelled. ``entry["participant"]`` is injected by the orchestrator's
    snapshot (manifest entries do not carry their own id).
    """
    summary = entry.get("summary") or ""
    if not summary:
        return None
    participant = str(entry.get("participant") or "")

    observation_lines, mark_lines = report_source_lines(participant)
    # The lines come redacted; a mark's own label may still hold a hidden name.
    mark_lines = redact.scrub_value(mark_lines, entry.get("hidden") or {})

    if cancel_event is not None and cancel_event.is_set():
        return None

    model = report_model()
    text = build_report(
        summary,
        "\n".join(observation_lines),
        "\n".join(mark_lines),
        participant=participant,
        model=model,
        cancel_event=cancel_event,
        on_token=on_token,
    )
    if not text:
        return None

    return {
        "text": text,
        "model": model,
        "generated_at": datetime.now(UTC).isoformat(),
        "sources": {
            "observations": len(observation_lines),
            "bookmarks": len(mark_lines),
        },
    }


# ---------------------------------------------------------------------------
# Analyses an outside agent wrote
# ---------------------------------------------------------------------------

_SUBMITTED_TEXT_LIMIT = 20000


def submitted_result(
    kind: str, entry: dict[str, Any], payload: dict[str, Any], model: str
) -> Any:
    """An outside agent's analysis, in the shape this module's own pass stores.

    *entry* is the orchestrator's snapshot: corrected segments with ids, plus
    ``participant``. *payload* carries ``text`` (summary, report),
    ``citations`` (``[{claim, segment_ids}]``, claims numbered from 1 as
    ``_split_summary_sentences`` splits the summary) or ``moments``
    (``[{segment_ids, category, rationale, score}]``). Raises ``ValueError``
    naming what is wrong.
    """
    segments = entry.get("segments") or []
    index_of = {seg.get("id"): i for i, seg in enumerate(segments)}

    def lines(where: str, ids: Any) -> list[str]:
        """Known, de-duplicated segment ids; ValueError on a stranger."""
        wanted = list(dict.fromkeys(str(i) for i in ids or []))
        unknown = [i for i in wanted if i not in index_of]
        if unknown:
            raise ValueError(f"{where}: no such transcript lines: {unknown[:5]}")
        if not wanted:
            raise ValueError(f"{where} needs segment_ids")
        return wanted

    if kind in ("summary", "report"):
        text = str(payload.get("text") or "").strip()
        if not text:
            raise ValueError(f"A {kind} needs text")
        if len(text) > _SUBMITTED_TEXT_LIMIT:
            raise ValueError(f"The text is over {_SUBMITTED_TEXT_LIMIT} characters")
        if kind == "summary":
            return text
        observation_lines, mark_lines = report_source_lines(
            str(entry.get("participant") or "")
        )
        return {
            "text": text,
            "model": model,
            "generated_at": datetime.now(UTC).isoformat(),
            "sources": {
                "observations": len(observation_lines),
                "bookmarks": len(mark_lines),
            },
        }
    if kind == "citations":
        sentences = _split_summary_sentences(entry.get("summary") or "")
        refs_by_claim: dict[int, list[dict[str, Any]]] = {}
        for item in payload.get("citations") or []:
            claim = int(item.get("claim") or 0)
            if not 1 <= claim <= len(sentences):
                raise ValueError(
                    f"citations: claim {claim} is outside 1..{len(sentences)}"
                )
            refs = [
                {
                    "start": segments[index_of[sid]].get("start", 0.0),
                    "end": segments[index_of[sid]].get("end", 0.0),
                    "segment_index": index_of[sid],
                }
                for sid in lines(f"citations (claim {claim})", item.get("segment_ids"))
            ]
            refs.sort(key=lambda ref: ref["start"])
            refs_by_claim[claim - 1] = refs[:_MAX_REFS_PER_CLAIM]
        if not refs_by_claim:
            raise ValueError("citations needs at least one claim")
        return [
            {"sentence": sentence, "refs": refs_by_claim.get(i, [])}
            for i, sentence in enumerate(sentences)
        ]
    if kind == "friction":
        if not isinstance(payload.get("moments"), list):
            raise ValueError("friction needs moments (an empty list means none found)")
        moments: list[dict[str, Any]] = []
        for n, item in enumerate(payload["moments"], start=1):
            category = str(item.get("category") or "")
            if category not in config.FRICTION_CATEGORIES:
                raise ValueError(
                    f"moments[{n}].category must be one of "
                    f"{sorted(config.FRICTION_CATEGORIES)}"
                )
            score = float(item.get("score") or 0.0)
            moments.append(
                {
                    "segment_ids": lines(f"moments[{n}]", item.get("segment_ids")),
                    "category": category,
                    "rationale": str(item.get("rationale") or "").strip(),
                    "score": round(max(0.0, min(1.0, score)), 4),
                }
            )
        # The phrase scores stay the app's own; only the moments are the agent's.
        scored = friction.score_segments(segments)
        return {
            "segments": scored,
            "moments": moments[: config.FRICTION_MOMENT_LIMIT],
            "stats": friction.compute_stats(
                scored, friction.segments_duration(segments)
            ),
            "computed_at": datetime.now(UTC).isoformat(),
            "model": model,
            "llm_ok": True,
            "stale": False,
        }
    raise ValueError(f"Unknown analysis kind '{kind}'")


# ---------------------------------------------------------------------------
# Registry
# ---------------------------------------------------------------------------

# Dependents come after their dependencies; the orchestrator iterates in list order.
AGENTS: list[Agent] = [
    Agent(
        key="summary",
        model_config_key="LLM_SUMMARY_MODEL",
        manifest_field="summary",
        depends_on=[],
        on_upstream_change="clear",
        run=_run_summary,
    ),
    Agent(
        key="citations",
        model_config_key="LLM_SUMMARY_MODEL",
        manifest_field="citations",
        depends_on=["summary"],
        on_upstream_change="clear",
        run=_run_citations,
    ),
    Agent(
        key="friction",
        model_config_key="LLM_FRICTION_MODEL",
        manifest_field="friction",
        depends_on=["summary"],
        on_upstream_change="stale",
        run=_run_friction,
    ),
    Agent(
        key="report",
        model_config_key="LLM_REPORT_MODEL",
        manifest_field="report",
        depends_on=["summary"],
        on_upstream_change="clear",
        run=_run_report,
    ),
]


def get_agent(key: str) -> Agent | None:
    """Look up an agent by key, or None if unknown."""
    for agent in AGENTS:
        if agent["key"] == key:
            return agent
    return None


def resolve_model(agent: Agent) -> str:
    """Return the model value *agent* runs against.

    Reads the config attribute named by ``model_config_key``; a blank value
    means "inherit the summary model" (friction's default).
    """
    model = getattr(config, agent["model_config_key"], None)
    if not model:
        model = config.LLM_SUMMARY_MODEL
    return model
