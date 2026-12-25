"""File and filename operations for clipgen."""

import glob
import os
import re
import threading
import unicodedata
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import collab
import config
import utils
from utils import ClipRecord

# Per-template high-water counter: a batch of reservations shouldn't re-probe 0,1,2,… each call.
_unique_high_water: dict[tuple[str, str, str], int] = {}
_unique_high_water_lock = threading.Lock()


def safe_truncate(text: str, max_chars: int) -> str:
    """Truncate to ``max_chars`` UTF-8 bytes, then drop trailing combining marks.

    Filesystems cap names in bytes, so multi-byte scripts back off further.

    Plain ``text[:n]`` can split a grapheme cluster (e.g. emoji + skin-tone
    modifier, or letter + combining accent), leaving an orphan combining
    character. Drop those at the truncation boundary so the visible glyph
    survives intact.
    """
    if max_chars <= 0:
        return ""
    truncated = text[:max_chars]
    while truncated and len(truncated.encode("utf-8")) > max_chars:
        truncated = truncated[:-1]
    # Trim trailing combining marks / joiners that would render orphaned.
    while truncated and (
        unicodedata.category(truncated[-1]) in ("Mn", "Mc", "Me")
        or truncated[-1] in ("‍", "️")
    ):
        truncated = truncated[:-1]
    return truncated


def get_unique_filename(filename: str, file_format: str | None = None) -> str:
    """Atomically reserve a unique output path, as an empty placeholder file.

    The placeholder is what makes this atomic: parallel clip / reel / gallery
    workers each get a distinct path even when their filename templates collide.
    Whoever fills the artifact overwrites it; a caller that aborts before writing
    real content must remove it with ``release_reservation()``.

    Appends '-1', '-2', … when the name is taken, and truncates over-long names.
    *file_format* defaults to ``config.FILEFORMAT``.
    """
    file_extension = file_format or config.FILEFORMAT
    resolved = Path(utils.resolve_output_path(filename))
    directory = resolved.parent
    name = resolved.name
    # Strip extension to get base name
    base = name.removesuffix(file_extension)
    max_base = config.MAX_FILENAME_LENGTH - len(file_extension)
    base = safe_truncate(base, max_base)

    def _candidate(counter: int) -> Path:
        if counter == 0:
            return directory / (base + file_extension)
        suffix = f"-{counter}"
        truncated_base = safe_truncate(base, max_base - len(suffix))
        return directory / (truncated_base + suffix + file_extension)

    key = (str(directory), base, file_extension)
    with _unique_high_water_lock:
        counter = _unique_high_water.get(key, 0)

    def _record_high_water(used: int) -> None:
        with _unique_high_water_lock:
            _unique_high_water[key] = max(_unique_high_water.get(key, 0), used + 1)

    while True:
        candidate = _candidate(counter)
        try:
            fd = os.open(candidate, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o644)
        except FileExistsError:
            counter += 1
            continue
        except OSError:
            # Reservation impossible (unwritable dir, long name); fall back to non-atomic uniqueness.
            while candidate.is_file():
                counter += 1
                candidate = _candidate(counter)
            _record_high_water(counter)
            return str(candidate)
        else:
            os.close(fd)
            _record_high_water(counter)
            return str(candidate)


def release_reservation(path: str | os.PathLike[str] | None) -> None:
    """Remove an unused placeholder reserved by ``get_unique_filename()``.

    Safe to call when *path* is missing or ``None``; used by callers that abort
    before writing real content so empty placeholders are not left on disk.
    """
    if not path:
        return
    try:
        Path(path).unlink(missing_ok=True)
    except OSError:
        pass


def default_reel_filename(study: str, kind: str, participant: str = "") -> str:
    """Build ``{study}_{participant}_{kind}.mp4``; a chronologic reel without participant drops study."""
    if kind == "chronologic" and not participant:
        study = ""
    return "_".join(p for p in (study, participant, kind) if p) + config.FILEFORMAT


def _apply_default_extension(name: str) -> str:
    """Return *name* unchanged if it has an extension, else append FILEFORMAT."""
    return name if Path(name).suffix else name + config.FILEFORMAT


def get_source_video_filenames(
    study: str, participant: str, override: str | None = None
) -> list[str]:
    """Resolve the ordered list of expected source video filenames for a clip.

    Supports multiple source videos per participant that form one continuous
    concatenated timeline (e.g. a recording that broke off, or a diary study).

    - With an *override* (the spreadsheet ``Filename`` row): split on ``+`` so a
      cell like ``"morning.mp4 + afternoon.mp4"`` yields two files in order. Each
      part follows the same default-extension rule (:func:`_apply_default_extension`).
      Empty parts are dropped. Order is authoritative (concatenation order).
    - Without an override: returns the single plain name built from
      ``config.SOURCE_FILENAME_PATTERN`` (default ``{study}_{participant}.mp4``).
      On-disk numbered-suffix auto-detection (``study_P01-1.mp4`` ...) is
      resolved later by the pipeline against the input directory via
      :func:`discover_numbered_source_videos`.

    Always returns at least one entry.
    """
    if override is not None:
        override = override.strip()
    if override:
        parts = [p.strip() for p in override.split("+")]
        names = [_apply_default_extension(p) for p in parts if p]
        if names:
            return names
    return [utils.format_source_video_stem(study, participant) + config.FILEFORMAT]


def resolve_source_video_paths(
    study: str, participant: str, override: str | None, input_dir: Path
) -> list[Path]:
    """Resolve a participant's ordered source-video paths without fuzzy matching.

    Resolution order (same policy as the pipeline's interactive resolver, minus
    the fuzzy-match prompt — for non-interactive callers like the studio server
    and the ``--transcribe`` CLI):

    - *override* present (the spreadsheet ``Filename`` row) → its plus-separated
      parts, resolved in order. A part may name another folder; while sharing,
      only the input folder and the shared folders count.
    - else the plain patterned name (``config.SOURCE_FILENAME_PATTERN``, default
      ``{study}_{participant}.mp4``) when it exists on disk.
    - else on-disk numbered parts (``study_P01-1.mp4`` ...) when any exist.
    - else the (missing) plain path, so callers can report it via ``is_file()``.

    Always returns at least one path.
    """
    names = get_source_video_filenames(study, participant, override)

    base = Path(os.path.normpath(input_dir))

    def _against_input_dir(name: str) -> Path:
        if not collab.active():
            return input_dir / name
        # Guests can play what this returns, so stay in the input or shared folders.
        path = Path(os.path.normpath(base / name))
        # The host's sheet may name a shared folder another way, so resolve first.
        if path.is_relative_to(base) or collab.path_is_shared(os.path.realpath(path)):
            return path
        return base / Path(name).name

    if override:
        return [_against_input_dir(n) for n in names]
    plain = _against_input_dir(names[0])
    if plain.is_file():
        return [plain]
    numbered = discover_numbered_source_videos(input_dir, study, participant)
    if numbered:
        return numbered
    return [plain]


def discover_numbered_source_videos(
    input_dir: Path, study: str, participant: str
) -> list[Path]:
    """Return numbered source-video parts for a participant, ordered by part number.

    Globs *input_dir* for the patterned stem plus a ``-N`` suffix
    (``config.SOURCE_FILENAME_PATTERN``, e.g. ``study_P01-1.mp4``) and sorts
    the hits by the integer N (so ``-2`` precedes ``-10``). Used only when no
    spreadsheet override is set and the plain patterned file is absent.
    Returns [] when no numbered parts exist.

    The parts must form a gapless ``1..N`` sequence: concatenating non-contiguous
    parts back-to-back would map global timestamps into the wrong sub-video. When
    a gap is found, a warning is emitted and [] is returned (treated as no valid
    multi-part sequence) rather than building a silently-wrong timeline.
    """
    prefix = utils.format_source_video_stem(study, participant)
    suffix_re = re.compile(rf"-(\d+){re.escape(config.FILEFORMAT)}$", re.IGNORECASE)
    matches: list[tuple[int, Path]] = []
    # glob.escape: a study name may contain [ ], which Path.glob reads as a character class.
    for p in input_dir.glob(f"{glob.escape(prefix + '-')}*{config.FILEFORMAT}"):
        m = suffix_re.search(p.name)
        if m:
            matches.append((int(m.group(1)), p))
    matches.sort(key=lambda item: item[0])
    indices = [n for n, _ in matches]
    if indices and not utils.numbered_parts_are_contiguous(indices):
        utils.warning_print(
            f"Numbered source videos for '{prefix}' are non-contiguous "
            f"(found parts {indices}); expected 1..N with no gaps.",
            [
                (
                    "Ignoring the numbered sequence; rename the parts to a gapless "
                    "1..N sequence to enable concatenation."
                ),
            ],
        )
        return []
    return [p for _, p in matches]


def _browser_seekable(video_paths: list[str]) -> bool | None:
    """Can a browser seek every one of this participant's source files?

    ``False`` as soon as any part is a fragmented MP4 — a participant whose
    second part is unseekable is just as broken as one whose first part is.
    ``None`` means "unknown" (non-MP4 container, missing file) and the UI must
    say nothing; see :func:`video.probe_container_seekability`.
    """
    import video  # lazy: video imports files, so this cannot be a top-level import

    saw_unknown = False
    for path in video_paths:
        probed = video.probe_container_seekability(path)
        if probed is None:
            saw_unknown = True
        elif not probed["browser_seekable"]:
            return False
    return None if saw_unknown else True


def resolve_participant_videos(sheet_context: Any = None) -> list[dict[str, Any]]:
    """Return every participant the tools should list — sheet columns, then disk.

    Neither source alone is the truth, so this is their union:

    - The sheet's participant columns, resolved override-aware through
      :func:`resolve_source_video_paths`. A column whose file is missing stays in
      the list with ``has_video: False`` so the gap is visible rather than silent.
    - Every participant :func:`utils.discover_participant_videos` finds on disk
      that the sheet does not mention, carrying its own discovered paths verbatim.
      Discovery accepts any ``*_P<x>`` / ``*_G<x>`` name regardless of study
      prefix, so ``study_P13.mp4`` must NOT be re-resolved against the sheet's
      study name — that would invent a ``clipgen-test_P13.mp4`` that is not there.
    - Every participant with a user filename override
      (``config.FILENAME_OVERRIDES``) that neither of the above produced. An
      override names a file discovery cannot pattern-match, so without this a
      mind-map participant pointed at ``recording 3.mp4`` would stay invisible.

    Sheet order first, then disk-only ids sorted, then override-only ids sorted;
    deduped by id, sheet winning. ``sheet_context=None`` makes this a plain scan
    with every entry ``in_sheet: False``.

    The input directory is derived here rather than passed in — handing the sheet
    half a different directory than ``discover_participant_videos`` (which always
    derives its own) would be a silent-mismatch bug.

    Returns:
        ``[{"id", "video_paths", "has_video", "in_sheet", "browser_seekable"}]``,
        freshly built. Never the memoized dicts ``discover_participant_videos``
        returns — those are shared with the Workflows blueprint and must not be
        stamped on.
    """
    import spreadsheet  # lazy: files.py is CLI-hot; spreadsheet pulls in google_api

    study = ""
    sheet_ids: list[str] = []
    overrides: dict[str, str | None] = {}
    if sheet_context is not None:
        study = getattr(sheet_context, "study_name", "")
        sheet_ids = spreadsheet.get_participant_list(
            sheet_context.header_row,
            sheet_context.id_cell,
            sheet_context.num_participants,
        )
        overrides = spreadsheet.participant_filename_overrides(sheet_context)

    input_dir = Path(utils.get_effective_input_dir())
    entries: list[dict[str, Any]] = []
    seen: set[str] = set()

    def _entry(pid: str, paths: list, in_sheet: bool, has_video: bool | None = None):
        path_strs = [str(p) for p in paths]
        if has_video is None:
            has_video = Path(path_strs[0]).is_file()
        entries.append(
            {
                "id": pid,
                "video_paths": path_strs,
                "has_video": has_video,
                "in_sheet": in_sheet,
                "browser_seekable": _browser_seekable(path_strs),
            }
        )

    for pid in sheet_ids:
        if pid in seen:  # a sheet with a duplicated column header
            continue
        seen.add(pid)
        _entry(
            pid,
            resolve_source_video_paths(study, pid, overrides.get(pid), input_dir),
            True,
        )
    for found in utils.discover_participant_videos():  # already sorted by id
        if found["id"] in seen:
            continue
        seen.add(found["id"])
        user_override = config.FILENAME_OVERRIDES.get(found["id"])
        if user_override:
            # The user pointed at a specific file; a name match is not it.
            paths = resolve_source_video_paths(
                "", found["id"], user_override, input_dir
            )
            _entry(found["id"], paths, False)
        else:
            # Copied by _entry: the source list is memoized.
            _entry(found["id"], found["video_paths"], False, found["has_video"])
    for pid in sorted(config.FILENAME_OVERRIDES):
        if pid in seen:
            continue
        override = config.FILENAME_OVERRIDES[pid]
        if not override:
            continue
        # study is irrelevant here: resolve_source_video_paths ignores it when
        # an override is present.
        _entry(pid, resolve_source_video_paths("", pid, override, input_dir), False)
    return entries


def derive_sheet_meta(worksheet: Any) -> dict[str, str] | None:
    """Return ``{type, id_or_path, label, worksheet}`` identifying *worksheet*.

    This triple keys the per-source filename overrides in ``start.json`` and
    the Start overlay's recent-projects entries. Shared by the server (picker
    display, override seeding) and the CLI launch path, so both derive the
    same identity for the same worksheet.
    """
    if worksheet is None:
        return None
    import excel_io

    if isinstance(worksheet, excel_io.ExcelSheetAdapter):
        path = getattr(worksheet, "_workbook_path", "") or ""
        if not path:
            return None
        return {
            "type": "excel",
            "id_or_path": path,
            "label": Path(path).name,
            "worksheet": getattr(worksheet, "title", ""),
        }
    # gspread Worksheet: the parent spreadsheet title is both identifier and label.
    parent = getattr(worksheet, "spreadsheet", None)
    title = getattr(parent, "title", "") if parent is not None else ""
    if not title:
        return None
    return {
        "type": "google",
        "id_or_path": title,
        "label": title,
        "worksheet": getattr(worksheet, "title", ""),
    }


def find_participant_record(
    sheet_context: Any, participant_id: str
) -> dict[str, Any] | None:
    """First :func:`resolve_participant_videos` record matching *participant_id*.

    A fresh resolve on every call — for routes that must see the live input
    directory (e.g. after ``POST /api/dirs``) rather than a blueprint's
    ``_participants`` cache.
    """
    for participant in resolve_participant_videos(sheet_context):
        if participant["id"] == participant_id:
            return participant
    return None


def prepare_clip(clip: ClipRecord) -> ClipRecord:
    """Parse timestamps and sanitize description/category for filename use.

    Mutates the input clip dict: adds 'times' (list of (start, end) timestamp pairs)
    and overwrites 'desc' and 'category' with sanitized values.

    Expected input keys: 'cell', 'desc', 'category', 'study', 'participant'.

    Args:
        clip: Clip record dict containing 'cell', 'desc', 'category', 'study', 'participant'

    Returns:
        The same dict with 'times' added and sanitized 'desc' and 'category'
    """
    utils.debug_print(f"{clip=}")

    # Pre-parsed fast path: synthetic clips arrive with times resolved.
    if clip.get("times"):
        clip["cell_annotations"] = list(clip.get("cell_annotations") or [])
        clip["segment_annotations"] = dict(clip.get("segment_annotations") or {})
    else:
        utils.debug_print(
            f"prepare_clip() received clip with cell contents {clip['cell'].value}"
        )
        utils.debug_print("Will attempt to split the cell contents")

        cell_ref = utils.safe_cell_a1(clip["cell"].row, clip["cell"].col)

        cleaned_cell_value, segment_annotations, cell_annotations = (
            utils.parse_cell_annotations(clip["cell"].value)
        )
        clip["cell_annotations"] = sorted(cell_annotations)
        clip["segment_annotations"] = {
            key: sorted(indexes) for key, indexes in segment_annotations.items()
        }
        clip["times"] = utils.parse_timestamps(
            cleaned_cell_value,
            cell_ref=cell_ref,
            clock=bool(clip.get("timestamp_baseline")),
        )
        # Select before the baseline conversion: it drops pairs and shifts indexes.
        selected_segment_indexes = clip.get("selected_segment_indexes")
        if selected_segment_indexes is not None:
            selected_set = set(selected_segment_indexes)
            clip["times"] = [
                pair
                for index, pair in enumerate(clip["times"])
                if index in selected_set
            ]
        timestamp_baseline = clip.get("timestamp_baseline")
        if timestamp_baseline:
            clip["times"] = utils.convert_clock_pairs_to_relative(
                clip["times"], timestamp_baseline, cell_ref=cell_ref
            )
        utils.debug_print(f"{clip['times']=}")

        # Warn if no valid timestamps were parsed, except cells with only ignored tokens (e.g. "x").
        if not clip["times"] and utils.has_non_ignored_timestamp_content(  # noqa: SIM102 - the comment below belongs to the inner branch
            cleaned_cell_value
        ):
            # Only show this detailed per-cell warning at verbose verbosity.
            if getattr(config, "VERBOSITY", config.STANDARD) >= config.VERBOSE:
                utils.warning_print(
                    f"No valid timestamps found in cell {cell_ref}",
                    [
                        f"Cell contents: '{clip['cell'].value}'",
                        f"Participant: {clip['participant']}, Description: {(clip.get('desc') or '')[:50]}...",
                    ],
                )

    # Strip bracketed prefix, sanitize for filename. `.get`: desc/category may be absent.
    raw_desc = clip.get("desc") or ""
    cleaned_desc = re.sub(r"^\s*(\[[^\]]*\]\s*)+", "", raw_desc).strip()
    clip["desc"] = utils.sanitize_filename(cleaned_desc)
    utils.debug_print(f"{clip['desc']=}")

    # Sanitize category (handle missing/None/empty)
    if clip.get("category"):
        clip["category"] = utils.sanitize_filename(clip["category"])
    else:
        clip["category"] = "uncategorized"
    utils.debug_print(f"{clip['category']=}")
    utils.debug_print(f"{clip=}")
    return clip


_WORKFLOW_CELL_COL = 3  # synthetic cell column for Workflows clip artifacts
# Distinct column: 1 = --ss-clips, 2 = --transcript-clips, so ids can't collide.


def build_clip_records(
    *,
    participant: str,
    source_filename: str,
    time_ranges: list[tuple[float, float]],
    description: str,
    category: str = "workflow",
    study: str = "",
    severity: str = "",
    cell_col: int = _WORKFLOW_CELL_COL,
    cell_row_base: int = 0,
    cluster_gap: float | None = None,
    pad_pre: float = 0.0,
    pad_post: float = 0.0,
    max_duration: float | None = None,
) -> list[ClipRecord]:
    """Build sheet-free ClipRecords from explicit ``(start, end)`` second ranges.

    Pre-fills ``times`` (H:MM:SS) on synthetic cells so ``pipeline.process_clips``
    runs without a live spreadsheet — those records hit the fast path in
    :func:`prepare_clip`. This is the public, sheet-free clip-record entry point
    shared by the Workflows ``make_clips`` node, its typed-port adapters, and the
    CLI ``--ss-clips`` / ``--transcript-clips`` paths.

    Args:
        source_filename: Source video basename, or a ``" + "``-joined list of
            parts for a multi-video participant (resolved by
            ``pipeline._check_source_video``).
        cell_col: Synthetic cell column for artifact-id namespacing.
        cell_row_base: Added to each record's synthetic (negative) cell row so
            callers can keep ids unique/stable across batches.
        cluster_gap: When set, merge ranges closer than this many seconds via
            :func:`utils.cluster_spans` first; *pad_pre* / *pad_post* /
            *max_duration* are forwarded to it and ignored otherwise.

    Returns:
        ClipRecords ready for ``pipeline.process_clips`` / ``process_reel``, but
        not yet prepared — those call :func:`prepare_clip`.
    """
    if cluster_gap is not None:
        clustered = utils.cluster_spans(
            list(time_ranges),
            gap_seconds=cluster_gap,
            pad_pre=pad_pre,
            pad_post=pad_post,
            max_duration=max_duration or 0.0,
        )
        ranges = [(cs, ce) for cs, ce, _members in clustered]
    else:
        ranges = list(time_ranges)

    records: list[ClipRecord] = []
    for idx, (start_s, end_s) in enumerate(ranges):
        # Negative rows never collide with real sheet cells.
        cell = SimpleNamespace(value="", row=-(cell_row_base + idx + 1), col=cell_col)
        start_ts = utils.seconds_to_timestamp(int(start_s), force_hours=True)
        end_ts = utils.seconds_to_timestamp(
            max(int(end_s), int(start_s) + 1), force_hours=True
        )
        records.append(
            {
                "cell": cell,
                "desc": description,
                "study": study,
                "participant": participant,
                "category": category,
                "severity": severity,
                "times": [(start_ts, end_ts)],
                "source_filename": source_filename,
                "cell_annotations": [],
                "segment_annotations": {},
            }
        )
    return records


def discover_clips() -> list[str]:
    """Find generated clips in the effective output directory.

    Scans for FILEFORMAT files and excludes source videos — anything matching
    the configured ``SOURCE_FILENAME_PATTERN`` (study_P01.mp4, study_G02-2.mp4,
    etc.), via :func:`utils.compile_source_video_regex`.

    Returns:
        Sorted list of clip filenames (relative to the output directory)
    """
    base_dir = utils.get_effective_output_dir()
    source_re = utils.compile_source_video_regex()
    return sorted(
        p.name
        for p in base_dir.iterdir()
        if p.name.endswith(config.FILEFORMAT) and not source_re.fullmatch(p.name)
    )
