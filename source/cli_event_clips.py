"""Event-clip CLI modes: --ss-clips / --transcript-clips / --transcript-mark.

Carved out of cli.py; the mode table there points at these callables. Heavy
modules (screenspace, pipeline) are imported inside the functions so --help
stays fast.
"""

from __future__ import annotations

import argparse
import hashlib
from collections.abc import Callable
from pathlib import Path
from typing import Any

import config
import files
import manifest as manifest_io
import redact
import transcripts
import utils
import viewer
from utils import ClipRecord


_SS_CLIPS_CELL_COL = 1  # synthetic cell column for --ss-clips artifacts
_TRANSCRIPT_CLIPS_CELL_COL = 2  # synthetic cell column for --transcript-clips


def _participant_filter(args: Any) -> set[str] | None:
    """The ``--participants`` IDs, normalized; None means every participant."""
    ids = utils.split_selector_tokens(getattr(args, "participants", None) or "")
    return {utils.normalize_participant_id(pid) for pid in ids} or None


def _split_csv_set(value: str | None) -> set[str] | None:
    """Parse a comma-separated CLI value into a set of trimmed non-empty tokens.

    Returns None when the option was not supplied (so callers can distinguish
    "no filter" from "filter rejecting everything").
    """
    if value is None:
        return None
    items = {tok.strip() for tok in value.split(",")}
    items.discard("")
    return items if items else None


def _filter_screenspace_events(
    events: list[dict[str, Any]],
    *,
    detectors: set[str] | None,
    regions: set[str] | None,
    participants: set[str] | None,
    min_confidence: float | None,
    event_type_substr: str | None,
) -> list[dict[str, Any]]:
    """Apply CLI filters to Screenspace events; always drops excluded=True."""
    needle = event_type_substr.lower() if event_type_substr else None
    out: list[dict[str, Any]] = []
    for ev in events:
        if ev.get("excluded"):
            continue
        if detectors and ev.get("detector") not in detectors:
            continue
        if regions and ev.get("region") not in regions:
            continue
        if participants and ev.get("participant") not in participants:
            continue
        if min_confidence is not None:
            try:
                conf = float(ev.get("confidence", 0.0))
            except (TypeError, ValueError):
                conf = 0.0
            if conf < min_confidence:
                continue
        if needle is not None:
            label = str(ev.get("event_type", "")).lower()
            if needle not in label:
                continue
        out.append(ev)
    return out


def _filter_transcript_segments(
    manifest: dict[str, Any],
    *,
    participants: set[str] | None,
    mark_categories: set[str] | None,
    text_substr: str | None,
) -> list[tuple[str, dict[str, Any], list[dict[str, Any]]]]:
    """Return (participant_id, segment, attached_marks) tuples after filtering.

    When ``mark_categories`` is non-empty, only segments referenced by at least
    one matching mark are kept; the matching marks come along for clip metadata.
    Otherwise ``attached_marks`` is empty.
    """
    needle = text_substr.lower() if text_substr else None
    marks = manifest.get("marks") or []
    marks_by_segment: dict[str, list[dict[str, Any]]] = {}
    for mark in marks:
        if mark_categories and mark.get("category") not in mark_categories:
            continue
        seg_id = mark.get("segment_id")
        if not seg_id:
            continue
        marks_by_segment.setdefault(seg_id, []).append(mark)

    rows: list[tuple[str, dict[str, Any], list[dict[str, Any]]]] = []
    sources = manifest.get("source_transcripts") or {}
    corrections = manifest.get("corrections") or []
    for pid, entry in sources.items():
        if participants and pid not in participants:
            continue
        raw_segments = entry.get("segments") or []
        # Match and label on the text the Transcripts UI shows: corrected, redacted.
        corrected = transcripts.apply_corrections(raw_segments, corrections)
        texts = redact.entry_texts(
            entry,
            [seg["text"] for seg in corrected],
            manifest.get("redact_terms") or [],
        )
        for idx, (raw, text) in enumerate(zip(raw_segments, texts, strict=True)):
            seg_id = raw.get("id") or f"{pid}:{idx}"
            attached = marks_by_segment.get(seg_id, [])
            if mark_categories and not attached:
                continue
            if needle is not None and needle not in text.lower():
                continue
            row = {k: v for k, v in raw.items() if k not in ("words", "pii", "pii_crc")}
            row["text"] = text
            rows.append((pid, row, attached))
    return rows


def _cluster_groups(
    keyed_spans: list[tuple[Any, tuple[float, float], int]],
    *,
    gap: float,
    pad_pre: float,
    pad_post: float,
    max_duration: float,
) -> list[tuple[Any, tuple[float, float], list[int]]]:
    """Group items by ``key`` first, then run utils.cluster_spans within each group.

    Returns a list of (group_key, (cluster_start, cluster_end), member_indices),
    where ``member_indices`` index into the original ``keyed_spans`` list (not the
    per-group sublist) — so callers can look up the contributing items directly.
    """
    by_key: dict[Any, list[tuple[tuple[float, float], int]]] = {}
    for key, span, orig_idx in keyed_spans:
        by_key.setdefault(key, []).append((span, orig_idx))

    out: list[tuple[Any, tuple[float, float], list[int]]] = []
    for key, items in by_key.items():
        spans = [span for span, _ in items]
        local_to_orig = [orig for _, orig in items]
        clusters = utils.cluster_spans(
            spans,
            gap_seconds=gap,
            pad_pre=pad_pre,
            pad_post=pad_post,
            max_duration=max_duration,
        )
        for cs, ce, local_members in clusters:
            members = [local_to_orig[i] for i in local_members]
            out.append((key, (cs, ce), members))
    return out


def _build_clusters_from_ss_events(
    events: list[dict[str, Any]],
    *,
    gap: float,
    pad_pre: float,
    pad_post: float,
    max_duration: float,
) -> list[dict[str, Any]]:
    """Group SS events by (participant, source_video, detector) then cluster.

    Returns a list of cluster dicts: ``{participant, source_video, detector,
    region, start, end, regions, event_types, member_event_ids}``.
    """
    keyed: list[tuple[Any, tuple[float, float], int]] = []
    for idx, ev in enumerate(events):
        try:
            t_in = float(ev.get("time_in", 0.0))
            t_out = float(ev.get("time_out", t_in))
        except (TypeError, ValueError):
            continue
        t_out = max(t_out, t_in)
        key = (
            ev.get("participant", ""),
            ev.get("source_video", ""),
            ev.get("detector", ""),
        )
        keyed.append((key, (t_in, t_out), idx))

    clusters_raw = _cluster_groups(
        keyed,
        gap=gap,
        pad_pre=pad_pre,
        pad_post=pad_post,
        max_duration=max_duration,
    )

    out: list[dict[str, Any]] = []
    for key, (cs, ce), members in clusters_raw:
        participant, source_video, detector = key
        regions = sorted(
            {events[m].get("region", "") for m in members if events[m].get("region")}
        )
        event_types = sorted(
            {
                str(events[m].get("event_type", ""))
                for m in members
                if events[m].get("event_type")
            }
        )
        out.append(
            {
                "participant": participant,
                "source_video": source_video,
                "detector": detector,
                "region": regions[0] if len(regions) == 1 else "",
                "regions": regions,
                "event_types": event_types,
                "start": cs,
                "end": ce,
                "member_event_ids": [events[m].get("id", "") for m in members],
            }
        )
    out.sort(
        key=lambda c: (c["participant"], c["source_video"], c["detector"], c["start"])
    )
    return out


def _build_clusters_from_transcript_segments(
    rows: list[tuple[str, dict[str, Any], list[dict[str, Any]]]],
    transcripts_manifest: dict[str, Any],
    *,
    gap: float,
    pad_pre: float,
    pad_post: float,
    max_duration: float,
) -> list[dict[str, Any]]:
    """Group filtered (pid, segment, marks) by participant; cluster on segment spans.

    Returns a list of cluster dicts: ``{participant, source_video, start, end,
    text, mark_categories, member_segment_ids}``.
    """
    keyed: list[tuple[Any, tuple[float, float], int]] = []
    for idx, (pid, seg, _marks) in enumerate(rows):
        try:
            s = float(seg.get("start", 0.0))
            e = float(seg.get("end", s))
        except (TypeError, ValueError):
            continue
        e = max(e, s)
        keyed.append((pid, (s, e), idx))

    clusters_raw = _cluster_groups(
        keyed,
        gap=gap,
        pad_pre=pad_pre,
        pad_post=pad_post,
        max_duration=max_duration,
    )

    sources = transcripts_manifest.get("source_transcripts") or {}
    out: list[dict[str, Any]] = []
    for key, (cs, ce), members in clusters_raw:
        participant = key
        text = " ".join(
            str(rows[m][1].get("text", "")).strip() for m in members
        ).strip()
        mark_cats = sorted(
            {
                str(mark.get("category", ""))
                for m in members
                for mark in rows[m][2]
                if mark.get("category")
            }
        )
        seg_ids = [rows[m][1].get("id") for m in members if rows[m][1].get("id")]
        source_file = ""
        entry = sources.get(participant) or {}
        if isinstance(entry, dict):
            source_file = str(entry.get("source_file", "") or "")
        # Multi-part entries join full paths with " + "; keep every part's name.
        source_video = " + ".join(Path(p).name for p in source_file.split(" + "))
        out.append(
            {
                "participant": participant,
                "source_video": source_video,
                "start": cs,
                "end": ce,
                "text": text,
                "mark_categories": mark_cats,
                "member_segment_ids": seg_ids,
            }
        )
    out.sort(key=lambda c: (c["participant"], c["start"]))
    return out


def _truncate_for_filename(text: str, *, limit: int = 60) -> str:
    """Trim a text snippet for use in a clip description (filename-safe upstream)."""
    text = " ".join(text.split())
    if len(text) <= limit:
        return text
    return files.safe_truncate(text, limit).rstrip() + "…"


def _cut_clusters(
    clusters: list[dict[str, Any]],
    label_fn: Callable[[dict[str, Any]], tuple[str, str]],
    *,
    cell_col: int,
    mode: str,
    summary: str,
) -> None:
    """Cut one clip per cluster, append to the manifest, and print the tally."""
    import pipeline

    clips_list: list[ClipRecord] = []
    last_study = ""
    for cluster in clusters:
        source_video = cluster.get("source_video") or ""
        first_part = source_video.split(" + ")[0]
        parsed = utils.parse_source_video_name(first_part) if first_part else None
        study = parsed[0] if parsed else ""
        desc, category = label_fn(cluster)
        clips_list.extend(
            files.build_clip_records(
                participant=cluster.get("participant") or "",
                source_filename=source_video,
                time_ranges=[(cluster["start"], cluster["end"])],
                description=desc,
                category=category,
                study=study,
                cell_col=cell_col,
                # Stable per cluster, so a re-run upserts and other filters coexist.
                cell_row_base=int(
                    hashlib.md5(
                        f"{cluster.get('participant')}|{source_video}|"
                        f"{cluster['start']}|{cluster['end']}".encode()
                    ).hexdigest()[:8],
                    16,
                ),
            )
        )
        last_study = study or last_study

    count, artifacts = pipeline.process_clips(
        clips_list, output_format="clip", include_severity=False
    )
    if artifacts:
        viewer.save_manifest(
            artifacts,
            study=last_study,
            participant="",
            worksheet_title="",
            is_excel=False,
            mode=mode,
        )
    utils.info_print(
        f"Generated {count} clip(s) from {summary} in {len(clusters)} cluster(s)."
    )


def _run_ss_clips(args: argparse.Namespace) -> None:
    """Cut clips from existing Screenspace events and append to the manifest."""
    import screenspace

    manifest = screenspace.load_screenspace_manifest()
    raw_events = list(manifest.get("events") or [])
    if not raw_events:
        utils.warning_print(
            "No Screenspace events found.",
            [
                (
                    "Run --open screenspace or --ss-task to generate events first, "
                    "or check your input/output directory."
                )
            ],
        )
        return

    filtered = _filter_screenspace_events(
        raw_events,
        detectors=_split_csv_set(args.ss_clips_detector),
        regions=_split_csv_set(args.ss_clips_region),
        participants=_participant_filter(args),
        min_confidence=args.ss_clips_min_confidence,
        event_type_substr=args.ss_clips_event_type,
    )
    if not filtered:
        utils.warning_print("No Screenspace events match the given filters.")
        return

    # Multi-part events carry global times: cut them against every part.
    task_parts = {
        t.get("id"): t.get("video_paths") or [] for t in manifest.get("tasks") or []
    }
    for i, ev in enumerate(filtered):
        paths = task_parts.get(ev.get("task_id")) or []
        if len(paths) >= 2:
            joined = " + ".join(Path(p).name for p in paths)
            filtered[i] = {**ev, "source_video": joined}

    clusters = _build_clusters_from_ss_events(
        filtered,
        gap=args.cluster_gap,
        pad_pre=args.pad[0],
        pad_post=args.pad[1],
        max_duration=args.max_clip_duration,
    )
    if not clusters:
        utils.warning_print("No clusters produced from filtered events.")
        return

    def label(cluster: dict[str, Any]) -> tuple[str, str]:
        detector = cluster.get("detector") or ""
        desc = " ".join(p for p in (detector, cluster.get("region") or "") if p)
        category = f"screenspace-{detector}" if detector else "screenspace"
        return desc.strip() or "event", category

    _cut_clusters(
        clusters,
        label,
        cell_col=_SS_CLIPS_CELL_COL,
        mode="ss-clips",
        summary=f"{len(filtered)} event(s)",
    )


def _run_transcript_clips(args: argparse.Namespace) -> None:
    """Cut clips from transcript segments/marks and append to the manifest."""
    manifest = transcripts.load_transcripts_manifest()
    if not manifest.get("source_transcripts"):
        utils.warning_print(
            "No transcripts found.",
            [
                (
                    "Run --transcribe (with a clip mode) or --transcribe-sources / --open transcripts "
                    "to generate transcripts first."
                )
            ],
        )
        return

    rows = _filter_transcript_segments(
        manifest,
        participants=_participant_filter(args),
        mark_categories=_split_csv_set(args.transcript_clips_mark),
        text_substr=args.transcript_clips_text,
    )
    if not rows:
        utils.warning_print("No transcript segments match the given filters.")
        return

    clusters = _build_clusters_from_transcript_segments(
        rows,
        manifest,
        gap=args.cluster_gap,
        pad_pre=args.pad[0],
        pad_post=args.pad[1],
        max_duration=args.max_clip_duration,
    )
    if not clusters:
        utils.warning_print("No clusters produced from filtered segments.")
        return

    mark_filter = _split_csv_set(args.transcript_clips_mark)

    def label(cluster: dict[str, Any]) -> tuple[str, str]:
        text = cluster.get("text") or ""
        desc = _truncate_for_filename(text) if text else "transcript"
        if mark_filter and cluster.get("mark_categories"):
            return desc, f"mark-{cluster['mark_categories'][0]}"
        return desc, "transcript"

    _cut_clusters(
        clusters,
        label,
        cell_col=_TRANSCRIPT_CLIPS_CELL_COL,
        mode="transcript-clips",
        summary=f"{len(rows)} segment(s)",
    )


def _post_marks_to_running_server(
    segment_ids: list[str],
    category: str,
    label: str | None,
) -> str:
    """POST marks to the running server that has this output directory open.

    Returns ``"posted"``, ``"unreachable"`` (no such server), or ``"rejected"``
    (the server answered but refused). The app shows posted marks at once, and
    keeps them beside marks someone makes there at the same time.
    """
    import json
    import urllib.error
    import urllib.request

    import agent_client

    # The record holds the real port; a busy default port moves the server.
    record = agent_client.find_server(str(utils.get_effective_output_dir()))
    if record is None:
        return "unreachable"
    # A server bound to one interface listens only there, as agent_client knows.
    host = record.get("host") or "127.0.0.1"
    url = f"http://{host}:{record['port']}/transcripts/api/marks"
    payload = json.dumps(
        {"segment_ids": segment_ids, "category": category, "label": label}
    ).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=2.0) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError:
        return "rejected"
    except (urllib.error.URLError, OSError, ValueError):
        return "unreachable"
    if isinstance(data, dict) and data.get("ok"):
        return "posted"
    return "rejected"


def _saved_mark_categories() -> dict[str, dict[str, str]]:
    """The mark categories saved in Settings, else the built-in ones."""
    import start_settings

    saved = start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME, default={})
    cleaned = utils.coerce_mark_categories(saved.get("MARK_CATEGORIES"))
    return config.MARK_CATEGORIES if cleaned is None else cleaned


def _run_transcript_mark(args: argparse.Namespace) -> None:
    """Batch-mark transcript segments whose text contains a search term.

    Mirrors the Transcripts UI's "Mark all results" action: case-insensitive
    substring match against the shown text (corrected, redacted when on), upsert into the manifest's
    ``marks`` array (no duplicates per segment). When the Transcripts server is
    running locally, POST through its API so its in-memory state stays in sync;
    otherwise write the manifest directly.
    """
    term = (args.transcript_mark or "").strip()
    if not term:
        utils.error_print("--transcript-mark requires a non-empty TERM.")
        return

    category = (args.transcript_mark_category or "").strip()
    categories = _saved_mark_categories()
    if category not in categories:
        valid = ", ".join(sorted(categories.keys()))
        utils.error_print(
            "--transcript-mark-category is required and must be a known category.",
            [f"Valid categories: {valid}"],
        )
        return

    label = args.transcript_mark_label
    participants_filter = _participant_filter(args)

    manifest = transcripts.load_transcripts_manifest()

    if not manifest["source_transcripts"]:
        utils.warning_print(
            "No transcripts found.",
            [
                (
                    "Run --transcribe (with a clip mode) or --transcribe-sources / --open transcripts "
                    "to generate transcripts first."
                )
            ],
        )
        return

    rows = _filter_transcript_segments(
        manifest,
        participants=participants_filter,
        mark_categories=None,
        text_substr=term,
    )
    matching_seg_ids = [(pid, row["id"]) for pid, row, _ in rows if row.get("id")]

    if not matching_seg_ids:
        utils.warning_print(f"No transcript segments contain {term!r}.")
        return

    seg_id_list = [sid for _, sid in matching_seg_ids]
    touched_participants = {pid for pid, _ in matching_seg_ids}
    total = len(seg_id_list)

    outcome = _post_marks_to_running_server(seg_id_list, category, label)
    if outcome == "posted":
        utils.info_print(
            f"Marked {total} segment(s) across {len(touched_participants)} participant(s) "
            f"via running Transcripts server."
        )
        return
    if outcome == "rejected":
        utils.error_print("The running Transcripts server rejected the marks.")
        return

    # Reread: another process may have saved since the search.
    with manifest_io.exclusive():
        manifest = transcripts.load_transcripts_manifest()
        marks: list[dict[str, Any]] = list(manifest.get("marks") or [])
        _, created = transcripts.upsert_marks(marks, seg_id_list, category, label)
        transcripts.save_transcripts_manifest(
            manifest["source_transcripts"], manifest.get("corrections", []), marks=marks
        )
    updated = total - created
    utils.info_print(
        f"Marked {total} segment(s) across {len(touched_participants)} participant(s) "
        f"(created {created}, updated {updated})."
    )
