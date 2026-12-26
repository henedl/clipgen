"""Timeline and gallery viewer generation, manifest persistence.

Both viewers inject ``window.CLIPGEN_DATA`` into their HTML template, replacing
``<!-- CLIPGEN_DATA_HERE -->``.

Timeline (--viewer / interactive 'viewer'), from viewer.html::

    { meta: {study, participant, generatedAt, clipgenVersion, repoUrl, mode,
      sourceSpreadsheet, sourceFileType, filmstripEnabled},
      artifacts: [{id, type, file, start, end, study, participant, category,
      description, cellRow, cellCol, cellA1, annotations, sourceVideo}],
      timeline: {duration, startOffset} }

Artifact ``type`` is clip / screen / gif / reel (timeline events) or the
non-timeline "attachment" types timelapse / heatmap / export, which carry
start/end 0 — the viewer JS branches on type and gives those their own panel.

Gallery (--gallery), from gallery.html::

    { meta: {sourceVideo, generatedAt, clipgenVersion, repoUrl, mode, format,
      interval, videoDuration},
      artifacts: [{file, timestamp, timestamp_formatted, type, duration}] }

Gallery artifacts are NOT written to the manifest by default.

The manifest helpers merge new artifacts/reels into the manifest's clips section,
deduplicating by id (newer wins), for --regenerate and standalone --viewer.
"""

import base64
import functools
import json
import re
import threading
from datetime import UTC, datetime
from pathlib import Path
from typing import Any


import config
import files
import manifest as manifest_io
import utils

# Mutable lists of records collected during an interactive session.
INTERACTIVE_ARTIFACTS: list[dict[str, Any]] = []
INTERACTIVE_REELS: list[dict[str, Any]] = []


def _export_config() -> dict[str, Any]:
    """Frontend config for exported viewers.

    Exported HTML always runs the default keymap (a standalone file has no
    settings UI to inspect or fix a surprising binding), so the user's
    hotkey overrides are stripped from the embedded payload.
    """
    cfg = utils.get_frontend_config()
    cfg.pop("hotkeyOverrides", None)
    # Exports have no report sink, so never profile.
    cfg.pop("profiling", None)
    return cfg


def _resolve_segment_source_fields(
    clip: utils.ClipRecord,
    base_video: str,
    start_str: str,
    end_str: str,
    *,
    allow_split: bool,
) -> dict[str, Any]:
    """Resolve the source-video fields for one persisted segment record.

    ``sourceVideo`` is always a **basename** (matching ``pipeline.cut_global_range``);
    regeneration resolves it against the input dir via ``resolve_input_path``.
    Single-video (no ``source_timeline``): ``sourceVideo`` is *base_video*'s
    basename and the local times equal the global times. Multi-video: the global
    ``[start, end]`` is mapped onto ``clip['source_timeline']`` into the owning
    sub-video plus local offsets. When *allow_split* is True (video clips) and the
    range straddles a recording boundary, a ``parts`` list describes each piece so
    it can be re-cut and stitched; ``sourceVideo``/``localStart``/``localEnd``
    carry the first piece. When *allow_split* is False (screenshots/GIFs/
    transcripts) a single frame's position maps by start only — never split.

    ``start``/``end`` (global seconds) stay on the record for the timeline
    viewer; these fields drive regeneration, which re-cuts from ``sourceVideo``.
    """
    global_start = utils.timestamp_to_seconds(start_str) or 0.0
    global_end = utils.timestamp_to_seconds(end_str) or 0.0
    fallback: dict[str, Any] = {
        "sourceVideo": Path(base_video).name,
        "localStart": global_start,
        "localEnd": global_end,
    }
    timeline = clip.get("source_timeline")
    if not timeline or len(timeline) < 2:
        return fallback

    if allow_split:
        pieces = utils.map_global_range_to_segments(timeline, global_start, global_end)
        if pieces:
            parts = [
                {
                    "sourceVideo": Path(timeline[index][0]).name,
                    "localStart": local_start,
                    "localEnd": local_end,
                }
                for index, local_start, local_end in pieces
            ]
            first = parts[0]
            fields: dict[str, Any] = {
                "sourceVideo": first["sourceVideo"],
                "localStart": first["localStart"],
                "localEnd": first["localEnd"],
            }
            if len(parts) > 1:
                fields["parts"] = parts
            return fields
        return fallback

    mapped = utils.map_global_to_segment(timeline, global_start)
    if mapped is None:
        return fallback
    index, local_start = mapped
    seg_duration = timeline[index][1]
    local_end = min(float(seg_duration), local_start + (global_end - global_start))
    return {
        "sourceVideo": Path(timeline[index][0]).name,
        "localStart": local_start,
        "localEnd": local_end,
    }


def _clip_metadata_fields(
    clip: utils.ClipRecord,
    base_video: str,
    start_str: str,
    end_str: str,
    *,
    allow_split: bool = False,
) -> dict[str, Any]:
    """Extract the shared per-segment metadata that every persisted record needs.

    Used by both ``build_artifact_record`` (manifest artifacts) and
    ``build_reel_component`` (reel-component records). The two shapes only differ
    by file-specific fields (id/file/type/thumbnail), so the body of every
    persisted record flows from one place.

    ``start``/``end`` are GLOBAL seconds (the timeline viewer positions artifacts
    by them). ``sourceVideo``/``localStart``/``localEnd`` (and ``parts`` for a
    boundary-spanning clip) describe where the segment was actually cut from and
    drive regeneration — see :func:`_resolve_segment_source_fields`.
    """
    cell = clip.get("cell")
    cell_row = getattr(cell, "row", None)
    cell_col = getattr(cell, "col", None)
    fields: dict[str, Any] = {
        "start": utils.timestamp_to_seconds(start_str),
        "end": utils.timestamp_to_seconds(end_str),
        "study": clip.get("study", ""),
        "participant": clip.get("participant", ""),
        "category": clip.get("category", ""),
        "severity": clip.get("severity", ""),
        # Regeneration draws the card from this, so keep the card's own text.
        "description": clip.get("card_text") or clip.get("desc", ""),
        "cellRow": cell_row,
        "cellCol": cell_col,
        "cellA1": utils.safe_cell_a1(cell_row, cell_col),
        "annotations": list(clip.get("cell_annotations", [])),
    }
    fields.update(
        _resolve_segment_source_fields(
            clip, base_video, start_str, end_str, allow_split=allow_split
        )
    )
    return fields


def build_artifact_record(
    clip: utils.ClipRecord,
    base_video: str,
    out_path: str,
    start_str: str,
    end_str: str,
    *,
    artifact_type: str,
    seg_idx: int,
) -> dict[str, Any]:
    """Build one artifact dict; its id needs a unique cell (row, col).

    Synthetic records get negative rows from ``files.build_clip_records``.
    """
    cell = clip.get("cell")
    cell_row = getattr(cell, "row", None)
    cell_col = getattr(cell, "col", None)
    if cell_row is None or cell_col is None:
        raise ValueError(
            "build_artifact_record requires a cell with row and col; "
            "synthetic records must use a unique (row, col) pair — see "
            "files.build_clip_records for the negative-row convention."
        )
    # A cell's clip, screenshot and GIF must not share an id.
    type_suffix = "" if artifact_type == "clip" else f"-{artifact_type}"
    return {
        "id": f"a{cell_row}c{cell_col}s{seg_idx}{type_suffix}",
        "type": artifact_type,
        "file": Path(out_path).name,
        "thumbnail": "",
        # Only video clips may span a recording boundary; screenshots and GIFs map
        # by start.
        **_clip_metadata_fields(
            clip, base_video, start_str, end_str, allow_split=(artifact_type == "clip")
        ),
    }


def build_reel_component(
    clip: utils.ClipRecord,
    base_video: str,
    start_str: str,
    end_str: str,
) -> dict[str, Any]:
    """Build one reel-component dict from a clip record + one segment.

    Reel components describe an input segment used to assemble a reel — they
    share the artifact record's per-segment metadata shape but omit the
    file/id/type fields (the rendered output is the reel itself, not the
    component). Stored in the ``components`` list of a reel manifest entry.
    """
    return _clip_metadata_fields(clip, base_video, start_str, end_str, allow_split=True)


def build_artifact_records_for_clip(
    clip: utils.ClipRecord,
    base_video: str,
    segment_details: list[tuple[str, int]],
    output_format: str,
    *,
    titlecards: bool = False,
    titlecard_duration: int = 0,
    titlecard_image: str = "",
    endcard_image: str = "",
) -> list[dict[str, Any]]:
    """Build artifact metadata records from a processed clip's successful outputs.

    Args:
        clip: Prepared clip dict with 'times', 'category', 'study', etc.
        base_video: Source video filename
        segment_details: List of (output_path, time_index) pairs.
            ``time_index`` is the index into ``clip['times']`` for this segment.
        output_format: 'clip', 'screen', or 'gif'
        titlecards: Whether titlecards were applied (recorded on clip artifacts
            only; lets the Studio skip logic and manifest regeneration detect a
            mismatch with the requested titlecard setting).
        titlecard_duration: Titlecard duration in seconds (clip artifacts only).
        titlecard_image: Selected titlecard background id (clip artifacts only).
        endcard_image: Selected endcard background id (clip artifacts only).

    Returns:
        List of artifact dicts ready for JSON serialization
    """
    artifact_type = (
        output_format if output_format in ("clip", "screen", "gif") else "clip"
    )
    times = clip.get("times", [])
    records = [
        build_artifact_record(
            clip,
            base_video,
            out_path,
            times[time_idx][0],
            times[time_idx][1],
            artifact_type=artifact_type,
            seg_idx=time_idx,
        )
        for out_path, time_idx in segment_details
    ]
    trimmed_from = clip.get("trimmed_from") or []
    for record, (_, time_idx) in zip(records, segment_details, strict=True):
        if time_idx < len(trimmed_from) and trimmed_from[time_idx]:
            record["trimmedFrom"] = trimmed_from[time_idx]
    if artifact_type == "clip":
        for record in records:
            record["titlecards"] = titlecards
            record["titlecardDuration"] = titlecard_duration
            record["titlecardImage"] = titlecard_image
            record["endcardImage"] = endcard_image
    return records


def finalize_timeline_data(
    artifacts: list[dict[str, Any]],
    *,
    reels: list[dict[str, Any]] | None = None,
    study: str = "",
    participant: str = "",
    worksheet_title: str = "",
    is_excel: bool = False,
    mode: str = "",
    screenspace_events: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Construct the full window.CLIPGEN_DATA structure for the timeline viewer."""
    max_time = 0.0
    for a in artifacts:
        end = a.get("end") or a.get("start") or 0
        if end and end > max_time:
            max_time = float(end)

    duration = max_time * 1.05 if max_time > 0 else 0.0

    data: dict[str, Any] = {
        "meta": {
            "study": study,
            "participant": participant,
            "generatedAt": datetime.now(UTC).isoformat(),
            "clipgenVersion": utils.get_version(),
            "repoUrl": config.REPO_URL,
            "mode": mode,
            "sourceSpreadsheet": worksheet_title,
            "sourceFileType": "excel" if is_excel else "google",
            "filmstripEnabled": config.FILMSTRIP_ENABLED,
        },
        "config": _export_config(),
        "artifacts": artifacts,
        "timeline": {
            "duration": duration,
            "startOffset": 0.0,
        },
    }
    if reels:
        data["reels"] = reels
    if screenspace_events:
        data["meta"]["screenspaceEnabled"] = True
        data["screenspaceEvents"] = screenspace_events
    return data


# One-entry cache keyed on (output dir, mtime_ns); exports call this repeatedly.
_SS_EVENTS_CACHE_LOCK = threading.Lock()
_ss_events_cache: dict[str, Any] = {
    "path": None,
    "mtime_ns": None,
    "events": [],
}


def _reset_screenspace_events_cache() -> None:
    """Drop the in-memory screenspace-events cache. Intended for test fixtures."""
    with _SS_EVENTS_CACHE_LOCK:
        _ss_events_cache["path"] = None
        _ss_events_cache["mtime_ns"] = None
        _ss_events_cache["events"] = []


def load_screenspace_events_for_viewer() -> list[dict[str, Any]]:
    """Load non-excluded events from screenspace manifest for viewer export.

    Memoizes the transformed event list keyed on the manifest's path + mtime_ns
    so repeated viewer exports share a single read/parse until the file changes.
    """
    import screenspace

    path_str = str(utils.get_effective_output_dir())
    mtime_ns: int | None = manifest_io.manifest_mtime() or None

    with _SS_EVENTS_CACHE_LOCK:
        if (
            mtime_ns is not None
            and _ss_events_cache["path"] == path_str
            and _ss_events_cache["mtime_ns"] == mtime_ns
        ):
            return list(_ss_events_cache["events"])

    manifest = screenspace.load_screenspace_manifest()
    events = [
        {
            "id": e.get("id", ""),
            "type": e.get("detector", ""),
            "eventType": e.get("event_type", ""),
            "participant": e.get("participant", ""),
            "timeIn": utils.sanitize_floats(e.get("time_in", 0.0)),
            "timeOut": utils.sanitize_floats(e.get("time_out", 0.0)),
            "confidence": utils.sanitize_floats(e.get("confidence", 0.0)),
            "region": e.get("region", ""),
            "navigational": bool(e.get("navigational", False)),
            "metadata": utils.sanitize_floats(e.get("metadata", {})),
        }
        for e in manifest.get("events", [])
        if not e.get("excluded")
    ]

    with _SS_EVENTS_CACHE_LOCK:
        _ss_events_cache["path"] = path_str
        _ss_events_cache["mtime_ns"] = mtime_ns
        _ss_events_cache["events"] = events

    return list(events)


_CLIPGEN_DATA_PLACEHOLDER = "<!-- CLIPGEN_DATA_HERE -->"


@functools.cache
def _read_bundled_asset(path_str: str) -> str:
    """Read a bundled asset file as text, cached for the process lifetime.

    Bundled CSS/JS/HTML templates never change at runtime, so repeated viewer
    exports share a single read instead of re-hitting disk each time.
    """
    return Path(path_str).read_text(encoding="utf-8")


def _generate_viewer_html(
    data: dict[str, Any],
    *,
    template_name: str,
    js_name: str,
    css_name: str,
    output_basename: str,
    viewer_label: str,
) -> Path | None:
    """Build a self-contained HTML viewer by inlining JS/CSS and injecting data.

    Shared implementation for timeline and gallery viewer generation.
    Returns the path to the generated HTML, or None on failure.
    """
    assets_base = utils.get_bundled_assets_root()
    assets_dir = assets_base / "assets" / "web"
    template_path = assets_dir / template_name
    js_path = assets_dir / js_name
    css_path = assets_dir / css_name

    for required in (template_path, js_path, css_path):
        if not required.is_file():
            utils.warning_print(
                f"{viewer_label} asset not found: {required}",
                [f"{viewer_label} HTML will not be generated."],
            )
            return None

    try:
        template_html = _read_bundled_asset(str(template_path))
    except OSError as e:
        utils.warning_print(f"Could not read {viewer_label.lower()} template: {e}")
        return None

    try:
        css_text = _read_bundled_asset(str(css_path))
        js_text = _read_bundled_asset(str(js_path))
    except OSError as e:
        utils.warning_print(f"Could not read {viewer_label.lower()} assets: {e}")
        return None

    def _optional_asset(name: str) -> str | None:
        path = assets_dir / name
        if not path.is_file():
            return None
        try:
            return _read_bundled_asset(str(path))
        except OSError:
            return None

    # Prepend tokens, then the shared export shell, ahead of page CSS.
    for name in ("export-chrome.css", "tokens.css"):
        text = _optional_asset(name)
        if text is not None:
            css_text = text + "\n" + css_text

    # Prepend order keeps JS as utils -> card-scrubber -> motion -> hotkeys -> page.
    for name in (
        "hotkeys.css",
        "hotkeys.js",
        "motion.js",
        "card-scrubber.css",
        "card-scrubber.js",
    ):
        is_css = name.endswith(".css")
        tag = (
            f'<link rel="stylesheet" href="{name}">'
            if is_css
            else f'<script src="{name}" defer></script>'
        )
        if tag not in template_html:
            continue
        text = _optional_asset(name)
        if text is not None and is_css:
            css_text = css_text + "\n" + text
        elif text is not None:
            js_text = text + "\n" + js_text
        template_html = template_html.replace(tag, "")

    # Prepend shared utilities so standalone viewers have them
    utils_js = _optional_asset("utils.js")
    if utils_js is not None:
        js_text = utils_js + "\n" + js_text

    # Inline CSS
    css_link_tag = f'<link rel="stylesheet" href="{css_name}">'
    inline_css_block = f"<style>\n{css_text}\n</style>"
    if css_link_tag in template_html:
        template_html = template_html.replace(css_link_tag, inline_css_block)
    elif "</head>" in template_html:
        template_html = template_html.replace("</head>", f"{inline_css_block}\n</head>")

    # Remove utils.js script tag (content already prepended to main JS)
    utils_js_tag = '<script src="utils.js" defer></script>\n  '
    template_html = template_html.replace(utils_js_tag, "")

    # Strip data-dev-only links so they never ship in exports.
    template_html = re.sub(
        r"<link\b[^>]*\bdata-dev-only\b[^>]*/?>\s*",
        "",
        template_html,
        flags=re.IGNORECASE,
    )

    # Inline JS
    js_script_tag = f'<script src="{js_name}" defer></script>'
    inline_js_block = f"<script defer>\n{js_text}\n</script>"
    if js_script_tag in template_html:
        template_html = template_html.replace(js_script_tag, inline_js_block)
    elif "</body>" in template_html:
        template_html = template_html.replace("</body>", f"{inline_js_block}\n</body>")

    data_json = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    # Escape </script>, <!--, and U+2028/U+2029 as \uXXXX; JSON.parse still round-trips.
    data_json = (
        data_json.replace("<", "\\u003c")
        .replace(">", "\\u003e")
        .replace("&", "\\u0026")
        .replace(" ", "\\u2028")
        .replace(" ", "\\u2029")
    )
    script_block = f"<script>window.CLIPGEN_DATA={data_json};</script>"

    if _CLIPGEN_DATA_PLACEHOLDER in template_html:
        output_html = template_html.replace(_CLIPGEN_DATA_PLACEHOLDER, script_block)
    else:
        output_html = template_html.replace("</body>", f"{script_block}\n</body>")

    out_name = files.get_unique_filename(output_basename, file_format=".html")
    out_path = Path(out_name)

    try:
        out_path.write_text(output_html, encoding="utf-8")
    except OSError as e:
        utils.warning_print(f"Could not write {viewer_label.lower()} HTML: {e}")
        return None

    return out_path


def generate_timeline_viewer(
    data: dict[str, Any],
    *,
    output_basename: str = "clips_viewer.html",
    template_name: str = "viewer.html",
) -> Path | None:
    """Create a per-run timeline viewer HTML file with inlined JS/CSS."""
    return _generate_viewer_html(
        data,
        template_name=template_name,
        js_name="viewer.js",
        css_name="viewer.css",
        output_basename=output_basename,
        viewer_label="Timeline viewer",
    )


def finalize_gallery_data(
    artifacts: list[dict[str, Any]],
    *,
    source_video: str = "",
    video_duration: int = 0,
    output_format: str = "screen",
    interval: int = 10,
    bundle: bool = False,
) -> dict[str, Any]:
    """Construct the window.CLIPGEN_DATA structure for the gallery viewer."""
    if bundle:
        ext_mime_map = {
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".gif": "image/gif",
            ".webp": "image/webp",
            ".webm": "video/webm",
        }
        output_dir = Path(utils.get_effective_output_dir())
        for a in artifacts:
            file_path = output_dir / a["file"]
            if not file_path.is_file():
                utils.warning_print(
                    f"Bundle: file not found, skipping embed: {a['file']}"
                )
                continue
            mime = ext_mime_map.get(file_path.suffix.lower(), "image/png")
            try:
                raw = file_path.read_bytes()
                encoded = base64.b64encode(raw).decode("ascii")
                a["data"] = f"data:{mime};base64,{encoded}"
            except OSError as e:
                utils.warning_print(f"Bundle: could not read {a['file']}: {e}")

    return {
        "meta": {
            "sourceVideo": source_video,
            "generatedAt": datetime.now(UTC).isoformat(),
            "clipgenVersion": utils.get_version(),
            "repoUrl": config.REPO_URL,
            "mode": "gallery",
            "format": output_format,
            "interval": interval,
            "videoDuration": video_duration,
            "bundled": bundle,
        },
        "config": _export_config(),
        "artifacts": artifacts,
    }


def generate_gallery_viewer(
    data: dict[str, Any],
    *,
    output_basename: str = "gallery_viewer.html",
) -> Path | None:
    """Create a gallery viewer HTML file with inlined JS/CSS."""
    return _generate_viewer_html(
        data,
        template_name="gallery.html",
        js_name="gallery.js",
        css_name="gallery.css",
        output_basename=output_basename,
        viewer_label="Gallery viewer",
    )


# Serializes save_manifest()'s load-merge-write cycle across concurrent Studio completions.
_MANIFEST_WRITE_LOCK = threading.Lock()


def load_manifest_both() -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Load artifact and reel records from the manifest's ``clips`` section.

    Returns (artifacts, reels). Both default to [] on missing/corrupt file.
    """
    data = manifest_io.load_manifest_section("clips", default={})
    if not isinstance(data, dict):
        return [], []
    return data.get("artifacts", []), data.get("reels", [])


def load_manifest_artifacts() -> list[dict[str, Any]]:
    """Load artifact records from the manifest file, or return [] if unavailable."""
    artifacts, _ = load_manifest_both()
    return artifacts


def flag_dismissed(
    artifacts: list[dict[str, Any]],
    cells: set[tuple[str, int]],
    dismissed: bool = True,
) -> int:
    """Set or drop ``dismissed`` on the artifacts of *cells* (participant, row).

    Returns how many records changed.
    """
    changed = 0
    for a in artifacts:
        if bool(a.get("dismissed")) == dismissed:
            continue
        if (a.get("participant"), a.get("cellRow")) in cells:
            if dismissed:
                a["dismissed"] = True
            else:
                del a["dismissed"]
            changed += 1
    return changed


def dismiss_artifacts(cells: set[tuple[str, int]], dismissed: bool = True) -> int:
    """Flag the manifest artifacts of *cells* ``dismissed``, or clear the flag.

    Studio re-queues generated cells on load and skips dismissed ones, so a
    cell removed from the queue stays out. A regenerated artifact replaces its
    record, which drops the flag. Returns how many records changed.
    """
    with _MANIFEST_WRITE_LOCK:
        data = manifest_io.load_manifest_section("clips", default={})
        if not isinstance(data, dict):
            return 0
        changed = flag_dismissed(data.get("artifacts", []), cells, dismissed)
        if changed:
            manifest_io.save_manifest_section("clips", data)
    return changed


def save_manifest(
    new_artifacts: list[dict[str, Any]],
    *,
    new_reels: list[dict[str, Any]] | None = None,
    removed_ids: set[str] | None = None,
    study: str = "",
    participant: str = "",
    worksheet_title: str = "",
    is_excel: bool = False,
    mode: str = "",
) -> Path | None:
    """Merge new artifacts and reels into the manifest file and write it back.

    Deduplicates by ``id``; newer entries win. On-disk artifacts and reels
    whose id is in *removed_ids* are dropped before the merge.
    Returns the manifest path on success, or None on failure.
    """
    removed = removed_ids or set()
    # Hold the lock across load-merge-write, or a concurrent writer drops this one's records.
    with _MANIFEST_WRITE_LOCK:
        existing, existing_reels = load_manifest_both()
        merged = {a["id"]: a for a in existing if a["id"] not in removed}
        for a in new_artifacts:
            # Newest last: Studio restores a cell's times from its latest record.
            merged.pop(a["id"], None)
            merged[a["id"]] = a
        all_artifacts = list(merged.values())

        reel_merged = {r["id"]: r for r in existing_reels if r["id"] not in removed}
        for r in new_reels or []:
            reel_merged[r["id"]] = r
        all_reels = list(reel_merged.values())

        data = finalize_timeline_data(
            all_artifacts,
            reels=all_reels or None,
            study=study,
            participant=participant,
            worksheet_title=worksheet_title,
            is_excel=is_excel,
            mode=mode,
        )

        return manifest_io.save_manifest_section("clips", data)
