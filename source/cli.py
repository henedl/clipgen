"""CLI entry point and argument parsing for clipgen.

Handles command-line argument parsing, CLI mode detection, setup,
and CLI-specific dispatch. The main() function is the program entry point,
called from clipgen.py's __main__ guard.
"""

import argparse
import io
import os
import sys
from collections.abc import Callable, Collection
from datetime import UTC, datetime
from pathlib import Path
from typing import Any, NamedTuple

import app
import cli_event_clips
import cli_screenspace
import config
import files
import interactive
import profiling
import redact
import spreadsheet
import transcripts
import utils
import video
import viewer
from cli_args import parse_arguments
from utils import ClipRecord


# ---- CLI data structures ----


class CliModeArgs(NamedTuple):
    line_numbers: list[int] | None
    range_start: int | None
    range_end: int | None
    cell_specs: list[tuple[str, int]] | None


# ---- Argument parsing ----


def parse_cli_mode_args(args: Any) -> CliModeArgs:
    """Parse CLI arguments for line, range, and cell modes.

    Args:
        args: Parsed command-line arguments

    Returns:
        Parsed mode argument values as CliModeArgs
    """
    cli_line_numbers = None
    cli_range_start = None
    cli_range_end = None
    cli_cell_specs = None

    if args.lines:
        try:
            # Support both + and , as separators
            cli_line_numbers = [
                int(num) for num in utils.split_selector_tokens(args.lines)
            ]
        except ValueError:
            utils.error_print(
                f'Invalid line numbers "{args.lines}". Use format: 1+4+5 or 1,4,5'
            )
            sys.exit(1)

    if args.range:
        try:
            parts = args.range.split("-")
            if len(parts) != 2:
                raise ValueError("Range must have exactly two parts")
            cli_range_start = int(parts[0].strip())
            cli_range_end = int(parts[1].strip())
            if cli_range_start > cli_range_end:
                utils.error_print(
                    f"Range start ({cli_range_start}) must be less than or equal to end ({cli_range_end})"
                )
                sys.exit(1)
        except ValueError:
            utils.error_print(f'Invalid range "{args.range}". Use format: 1-10')
            sys.exit(1)

    if args.cell:
        try:
            cli_cell_specs = spreadsheet.parse_cell_specifications(args.cell)
        except ValueError as e:
            utils.error_print(f"Invalid cell specification: {e}")
            sys.exit(1)

    return CliModeArgs(cli_line_numbers, cli_range_start, cli_range_end, cli_cell_specs)


# ---- Setup utilities ----


def setup_encoding() -> None:
    """Ensure UTF-8 encoding for stdout/stderr to handle unicode properly."""
    encoding = sys.stdout.encoding
    if not encoding or encoding.lower() != "utf-8":
        sys.stdout = io.TextIOWrapper(
            sys.stdout.buffer, encoding="utf-8", errors="replace"
        )
        sys.stderr = io.TextIOWrapper(
            sys.stderr.buffer, encoding="utf-8", errors="replace"
        )


def get_runtime_working_dir() -> str:
    """Return the runtime working directory.

    Source runs use the repo root — the directory holding ``clipgen.py``, one
    level above this module's ``source/`` — because that is the directory the
    user is working in. ``main`` chdirs here, so it decides where
    ``credentials.json`` is looked up, where ``.xlsx`` files are discovered, and
    what the default output directory is.

    Frozen builds use the directory the user sees the application in, so "put
    credentials.json next to the app" means what it says:

    * macOS ``.app`` — the folder *containing* the bundle. ``sys.executable``
      points inside ``Contents/MacOS``, which is invisible in Finder and part of
      the code signature, so writing there would both hide files from the user
      and invalidate the signature.
    * a one-dir build (Windows/Linux) — the folder containing the payload
      directory. One-dir puts ``clipgen.exe`` *inside* ``clipgen/`` alongside
      ``lib/``; the folder the user actually dragged out of the zip is its
      parent, so that is where they will drop ``credentials.json``.
    * a one-dir *installer* copy — Inno Setup lands that same layout at
      ``%LOCALAPPDATA%\\Programs\\clipgen``. Walking up one more level would
      put cwd in ``Programs`` itself, so stay in ``{app}``. Detected by an
      ``unins000.exe`` sibling (Inno's uninstaller) or a parent named
      ``Programs``.
    * anything else — the executable's own directory.
    """
    if not getattr(sys, "frozen", False):
        return str(Path(__file__).resolve().parent.parent)

    kind, root = utils.frozen_layout()
    if kind == "mac-app":
        return str(root.parent)
    if kind == "one-dir":
        # Portable zip: parent of the exe dir. Inno install: stay in {app}, not Programs.
        if (root / "unins000.exe").is_file() or root.parent.name.lower() == "programs":
            return str(root)
        return str(root.parent)
    return str(root)


# ---- Google authentication ----

CREDENTIALS_FILENAME = "credentials.json"


def credentials_search_paths() -> list[Path]:
    """Return the locations searched for ``credentials.json``, in priority order.

    1. The working directory — for a frozen bundle that means *beside the app*,
       which is where users are told to drop the file.
    2. gspread's own config dir (``~/.config/gspread``), where many existing
       installs already keep it.
    3. clipgen's per-user config dir, alongside ``start.json``.
    """
    paths = [Path.cwd() / CREDENTIALS_FILENAME]
    try:
        from gspread.auth import DEFAULT_CONFIG_DIR

        paths.append(Path(DEFAULT_CONFIG_DIR) / CREDENTIALS_FILENAME)
    except ImportError:
        pass
    import start_settings

    paths.append(start_settings.config_dir() / CREDENTIALS_FILENAME)
    return paths


def resolve_credentials_path() -> Path | None:
    """Return the first existing ``credentials.json``, or None if there is none."""
    for candidate in credentials_search_paths():
        if candidate.is_file():
            return candidate
    return None


def _cached_token_path() -> Path | None:
    """Return the cached gspread token path if it exists.

    gspread always writes the token to an absolute path under its own config
    dir (clipgen never overrides ``authorized_user_filename``), so this is the
    single place it can be.
    """
    try:
        from gspread.auth import DEFAULT_AUTHORIZED_USER_FILENAME
    except ImportError:
        return None
    token = Path(DEFAULT_AUTHORIZED_USER_FILENAME)
    return token if token.is_file() else None


def _try_silent_google_auth() -> Any | None:
    """Reuse a cached gspread token without ever launching the OAuth flow.

    Returns a gspread client when the cached ``authorized_user.json`` exists and
    loads; otherwise returns ``None`` without printing or prompting. Used by the
    frozen-binary launch path so a previously-authenticated user is not forced
    through "Connect Google" on every double-click — but a fresh install lands
    silently on the Start overlay's Connect CTA rather than blocking on an
    interactive flow.

    The gate is the *token*, not ``credentials.json``: gspread only reads the
    credentials file when no cached token exists, so requiring both would push
    users with a perfectly good token back through the connect flow purely
    because their credentials file lives somewhere else.
    """
    try:
        import gspread
    except ImportError:
        return None
    if _cached_token_path() is None:
        return None
    credentials = resolve_credentials_path()
    try:
        if credentials is None:
            return gspread.oauth()
        return gspread.oauth(credentials_filename=str(credentials))
    except Exception:
        return None


def authenticate_google() -> Any | None:
    """Authenticate with Google Sheets API.

    Returns:
        Google client connection object on success, or None if authentication
        failed. Callers are responsible for deciding whether to fall back to a
        local Excel file or exit.
    """
    import gspread

    credentials = resolve_credentials_path()
    try:
        utils.debug_print("Attempting login...")
        if credentials is None:
            # No file anywhere: gspread's own error names its default path.
            gspread_client = gspread.oauth()
        else:
            utils.debug_print(f"Using credentials at {credentials}")
            gspread_client = gspread.oauth(credentials_filename=str(credentials))
        utils.debug_print("Login successful!")
        return gspread_client
    # ValueError covers json.JSONDecodeError from a malformed credentials.json; the
    # hint below addresses it.
    except (
        gspread.exceptions.GSpreadException,
        FileNotFoundError,
        OSError,
        ValueError,
    ) as e:
        searched = [f"  - {p}" for p in credentials_search_paths()]
        utils.error_print(
            "Could not authenticate with Google.",
            [
                f"Error details: {e}",
                "",
                "Searched for credentials.json in:",
                *searched,
                "",
                "Troubleshooting steps:",
                "  1. Put 'credentials.json' in one of the locations above",
                "  2. Verify the credentials file is valid JSON",
                "  3. Check that the service account has access to Google Sheets API",
                "  4. For OAuth flow, delete any existing token files and re-authenticate",
            ],
        )
        return None


# ---- Worksheet selection ----


def _is_excel_spreadsheet_arg(spreadsheet_arg: str | None) -> bool:
    """Return True if the -s argument points to a local Excel file."""
    if not spreadsheet_arg:
        return False
    raw = spreadsheet_arg.strip().lower()
    return raw == config.COMMAND_EXCEL or raw.endswith(".xlsx")


def _single_xlsx_fallback_path(reason: str) -> str | None:
    """Path of the sole .xlsx in the working directory, or None.

    CLI mode can't prompt, so when Google Sheets is unavailable and exactly
    one local Excel file is present, fall back to it (with a notice) instead
    of dead-ending. Ambiguous directories (zero or several .xlsx) return None
    and leave the caller's error path in charge.
    """
    import excel_io

    paths = excel_io.list_excel_in_cwd()
    if len(paths) != 1:
        return None
    utils.info_print(
        f"{reason}; falling back to local Excel file {Path(paths[0]).name}. "
        "Pass -s to choose a source explicitly."
    )
    return paths[0]


def select_worksheet(gspread_client: Any, args: Any, cli_mode: bool) -> Any:
    """Select worksheet based on command-line arguments or interactive selection.

    Args:
        gspread_client: Google client connection
        args: Parsed command-line arguments
        cli_mode: Whether running in CLI mode

    Returns:
        Worksheet object
    """
    import excel_io
    import google_api

    _doc_list_cache: list[list[str]] = []

    def get_doc_list() -> list[str]:
        # Rate-limited Drive listing: fetch once, and only when a path needs it.
        if not _doc_list_cache:
            _doc_list_cache.append(google_api.get_all_spreadsheets(gspread_client))
        return _doc_list_cache[0]

    worksheet = None
    if args.spreadsheet:
        # CLI-specified spreadsheet
        raw = args.spreadsheet.strip()
        raw_lower = raw.lower()
        if raw_lower == config.COMMAND_EXCEL:
            # -s excel: use single .xlsx in cwd, else error
            paths = excel_io.list_excel_in_cwd()
            if not paths:
                utils.error_print(
                    "No .xlsx files found in the current directory.",
                    [
                        "Place an Excel file (.xlsx) in the working directory or use -s path/to/file.xlsx"
                    ],
                )
                sys.exit(1)
            if len(paths) > 1:
                utils.error_print(
                    f"Multiple .xlsx files found ({len(paths)}). Specify one with -s path/to/file.xlsx",
                    [Path(p).name for p in paths],
                )
                sys.exit(1)
            worksheet = excel_io.open_excel_workbook(paths[0])
            if not worksheet:
                sys.exit(1)
        elif raw_lower.endswith(".xlsx"):
            # -s path/to/file.xlsx
            path = str(Path.cwd() / raw) if not Path(raw).is_absolute() else raw
            worksheet = excel_io.open_excel_workbook(path)
            if not worksheet:
                utils.error_print(f'Could not open Excel file "{args.spreadsheet}"')
                sys.exit(1)
        elif args.spreadsheet.startswith(config.COMMAND_HTTP_PREFIX):
            worksheet = app.open_spreadsheet_by_url(gspread_client, args.spreadsheet)
        elif args.spreadsheet.isdigit():
            worksheet = app.open_spreadsheet_by_index(
                gspread_client, get_doc_list(), int(args.spreadsheet)
            )
        else:
            worksheet = app.open_spreadsheet_by_name(
                gspread_client, get_doc_list(), args.spreadsheet
            )

        if not worksheet:
            utils.error_print(
                f'Could not find or open spreadsheet "{args.spreadsheet}"'
            )
            sys.exit(1)
    else:
        # Auto-connect if working directory name matches a spreadsheet
        cwd_name = Path.cwd().name
        worksheet = app.open_spreadsheet_by_name(
            gspread_client,
            get_doc_list(),
            cwd_name,
            prompt_prefix=(
                "Tried matching current working directory to existing spreadsheets, "
                "but no exact match. \n\nDid you mean"
            ),
        )
        if worksheet:
            utils.standard_print(
                f"Auto-connecting to spreadsheet: {worksheet.spreadsheet.title}"
            )
        elif cli_mode:
            # CLI mode requires a spreadsheet - can't prompt interactively
            fallback = _single_xlsx_fallback_path(
                "No spreadsheet found matching working directory name"
            )
            if fallback:
                worksheet = excel_io.open_excel_workbook(fallback)
            if not worksheet:
                utils.error_print(
                    "No spreadsheet found matching working directory name.",
                    [
                        "Use -s to specify a spreadsheet name, URL, or index.",
                        "Or use -s excel / -s path/to/file.xlsx for a local Excel file.",
                    ],
                )
                sys.exit(1)
        else:
            worksheet = app.select_spreadsheet(gspread_client, get_doc_list())

    if worksheet and config.DEBUGGING:
        config.debug_ic(worksheet.title)
    if app._is_excel_worksheet(worksheet):
        utils.standard_print("Using local Excel file.")
    else:
        utils.standard_print("Connected to Google Drive!")
    return worksheet


# ---- CLI clip generation ----


def _generate_cli_clips(
    worksheet: Any,
    args: Any,
    cli_mode_args: CliModeArgs,
) -> list[ClipRecord]:
    """Resolve CLI arguments into a list of clip records."""
    mixed_selectors = getattr(args, "mixed", None)
    output_format = "screen" if args.screen else "gif" if args.gif else "clip"

    selection_mode_set = bool(
        any(getattr(args, a, None) for a in _SELECTION_ATTRS) or args.highlights
    )

    cli_categories = list(
        dict.fromkeys(
            utils.split_selector_tokens(getattr(args, "category", None) or "")
        )
    )
    severities = (
        utils.normalize_severity(t)
        for t in utils.split_selector_tokens(getattr(args, "severity", None) or "")
    )
    cli_severities = list(dict.fromkeys(s for s in severities if s))

    cli_annotation_ids = None
    if isinstance(args.keyword, str):
        cli_annotation_ids = [
            t.lower().lstrip("!") for t in utils.split_selector_tokens(args.keyword)
        ] or None

    # Apply custom highlights duration if specified (e.g. -H 120)
    if args.highlights and args.highlights != "highlights":
        try:
            duration = int(args.highlights)
        except ValueError:
            duration = 0
        if duration > 0:
            config.HIGHLIGHTS_REEL_DURATION_SECONDS = duration
        else:
            utils.warning_print(
                f"Invalid highlights duration '{args.highlights}', using default ({config.HIGHLIGHTS_REEL_DURATION_SECONDS}s)."
            )

    mode_dispatch: list[tuple] = [
        (
            args.batch or (output_format != "clip" and not selection_mode_set),
            "batch",
            {},
        ),
        (args.lines, "line", {"line_numbers": cli_mode_args.line_numbers}),
        (
            args.range,
            "range",
            {
                "range_start": cli_mode_args.range_start,
                "range_end": cli_mode_args.range_end,
            },
        ),
        (args.category, "category", {"categories": cli_categories}),
        (args.cell, "cell", {"cell_specs": cli_mode_args.cell_specs}),
        (args.participant, "participant", {"participant_id": args.participant}),
        (args.keyword, "keyword", {"annotation_ids": cli_annotation_ids}),
        (args.severity, "severity", {"severities": cli_severities}),
        (mixed_selectors, "reel", {"reel_input": mixed_selectors}),
        (args.reel, "reel", {"reel_input": args.reel}),
        (args.chronologic, "reel", {"reel_input": f"chronologic, {args.chronologic}"}),
        (args.highlights, "reel", {"reel_input": "highlights, batch"}),
    ]

    for condition, mode, kwargs in mode_dispatch:
        if condition:
            return spreadsheet.generate_list(worksheet, mode, **kwargs)
    return []


def _resolve_reel_output_file(args: Any, clips_list: list[ClipRecord]) -> str | None:
    """Reserve the default filename for chronologic or highlights reels."""
    study_name = clips_list[0].get("study", "").strip() if clips_list else ""
    if args.chronologic:
        participant_id = utils.normalize_participant_id(args.chronologic)
        name = files.default_reel_filename(study_name, "chronologic", participant_id)
    elif args.highlights:
        name = files.default_reel_filename(study_name, "highlights")
    else:
        return None
    return files.get_unique_filename(name)


# ---- CLI mode runner ----


def _run_gallery_cli(args: argparse.Namespace) -> None:
    """Generate interval captures from a video and build a gallery viewer (no spreadsheet needed)."""
    gallery_arg = getattr(args, "gallery", "")
    input_dir = utils.get_effective_input_dir()

    if gallery_arg:
        video_path = Path(gallery_arg)
        if not video_path.is_absolute():
            video_path = input_dir / video_path
    else:
        videos = sorted(
            p for p in input_dir.glob(f"*{config.FILEFORMAT}") if p.is_file()
        )
        if not videos:
            utils.error_print(
                f"No {config.FILEFORMAT} files found in {input_dir}.",
                [
                    "Specify a video file: --gallery path/to/video.mp4",
                    "Or place a video file in the input directory.",
                ],
            )
            return
        video_path = videos[0]
        utils.info_print(f"Using video: {video_path.name}")

    if not video_path.is_file():
        utils.error_print(f"Video file not found: '{video_path}'")
        return

    output_format = "gif" if getattr(args, "gif", False) else "screen"
    # Mirrors the interactive gallery guard; a bare ``or`` would pass a negative
    # through.
    interval = getattr(args, "interval", None)
    if interval is None or interval <= 0:
        interval = config.GALLERY_INTERVAL_SECONDS
    app._build_gallery(
        video_path,
        output_format,
        interval,
        config.GALLERY_GIF_DURATION_SECONDS,
        bundle=config.GALLERY_BUNDLE_ENABLED,
    )


def _run_pre_transcribe(worksheet: Any, args: Any) -> None:
    """Pre-transcribe source videos for specified participants."""
    ctx = spreadsheet.build_sheet_context(worksheet)
    if ctx is None:
        utils.error_print("Cannot build sheet context.")
        sys.exit(1)

    available = spreadsheet.get_participant_list(
        ctx.header_row, ctx.id_cell, ctx.num_participants
    )

    target_ids = _select_transcript_targets(
        getattr(args, "pre_transcribe", []), available, "not found in spreadsheet."
    )

    if not target_ids:
        utils.error_print("No valid participants to transcribe.")
        return

    manifest = transcripts.load_transcripts_manifest()
    source_transcripts = manifest["source_transcripts"]
    corrections = manifest["corrections"]
    context_keywords = transcripts.get_corrections_keywords(corrections) or None
    known_terms = transcripts.get_known_terms(manifest) or None

    skipped = 0
    transcribed = 0
    overrides = spreadsheet.participant_filename_overrides(ctx)

    for pid in target_ids:
        if source_transcripts.get(pid, {}).get("segments"):
            utils.info_print(f"Skipping {pid}: already transcribed.")
            skipped += 1
            continue

        source_paths = files.resolve_source_video_paths(
            ctx.study_name, pid, overrides.get(pid), utils.get_effective_input_dir()
        )
        missing = [p for p in source_paths if not p.is_file()]
        if missing:
            utils.error_print(
                f"Source video not found for {pid}: "
                + ", ".join(str(p) for p in missing)
            )
            continue

        names = ", ".join(p.name for p in source_paths)
        utils.info_print(f"Transcribing {pid}: {names}...")
        if len(source_paths) == 1:
            # Single-video fast path: transcribe directly, no duration probe.
            result = transcripts.transcribe_video(
                str(source_paths[0]),
                context_keywords=context_keywords,
                known_terms=known_terms,
            )
        else:
            # Multi-video: shift each part's times by its cumulative start onto the
            # global timeline.
            timeline = video.build_source_timeline([str(p) for p in source_paths])
            result = (
                None
                if timeline is None
                else transcripts.transcribe_timeline(
                    timeline,
                    context_keywords=context_keywords,
                    known_terms=known_terms,
                )
            )
        if result is None:
            utils.error_print(f"Transcription failed for {pid}.")
            continue

        previous = source_transcripts.get(pid) or {}
        source_transcripts[pid] = {
            "segments": [
                {"start": s["start"], "end": s["end"], "text": s["text"]}
                for s in result["segments"]
            ],
            "language": result["language"],
            "model": result["model"],
            "source_file": result["source_file"],
            "transcribed_at": datetime.now(UTC).isoformat(),
        }
        if "redaction" in previous:
            source_transcripts[pid]["redaction"] = previous["redaction"]
        if redact.entry_wanted(source_transcripts[pid]):
            _redact_fresh_entry(source_transcripts[pid], corrections)
        if config.TRANSCRIBE_SPEAKERS:
            block = transcripts.label_speakers(
                [str(p) for p in source_paths],
                source_transcripts[pid]["segments"],
                None,
            )
            if block:
                source_transcripts[pid]["speakers"] = block
        transcribed += 1

        transcripts.save_transcripts_manifest(source_transcripts, corrections)
        utils.info_print(f"  {pid}: {len(result['segments'])} segments stored.")

    utils.info_print(
        f"Pre-transcription complete: {transcribed} transcribed, {skipped} skipped."
    )


def _redact_fresh_entry(entry: dict[str, Any], corrections: list[Any]) -> None:
    """Tag PII on the corrected text, as the server's redact pass does."""
    raw = entry["segments"]
    shown = [dict(s) for s in transcripts.apply_corrections(raw, corrections)]
    if not transcripts.redact_entry(shown):
        return
    for seg, tagged in zip(raw, shown, strict=True):
        redact.tag_segment(seg, tagged)
    entry["redaction"] = redact.on_block(entry)


# ---- Thinking-agent CLI ----


def _select_transcript_targets(
    requested: list[str] | None,
    available: Collection[str],
    reason: str = "has no transcript; skipping.",
) -> list[str]:
    """Resolve requested IDs against *available*; empty means all, unknown IDs warn."""
    if not requested:
        return list(available)
    targets: list[str] = []
    for raw_id in requested:
        pid = utils.normalize_participant_id(raw_id)
        if pid in available:
            targets.append(pid)
        else:
            utils.warning_print(
                f"Participant {raw_id!r} {reason} "
                f"Available: {', '.join(sorted(available))}"
            )
    return targets


class _AgentPass(NamedTuple):
    """CLI wording for one thinking-agent pass; the registry supplies the rest."""

    key: str  # thinking_agents.AGENTS key
    args_attr: str  # argparse attribute holding the participant list
    no_targets: str
    start: str  # "{pid}" template
    not_produced: str  # "{pid}" template
    tally: str  # "{done}" / "{skipped}" template
    report: Callable[[str, Any], None]  # per-participant success line


# Flag that produces each agent's manifest field, for the prerequisite hint.
_AGENT_FLAGS = {
    "summary": "--summarize",
    "citations": "--citations",
    "friction": "--friction",
}


def _report_summary(pid: str, result: Any) -> None:
    utils.info_print(f"  {pid}: summary stored ({len(result)} chars).")


def _report_citations(pid: str, result: Any) -> None:
    total_refs = sum(len(c.get("refs") or []) for c in result)
    utils.info_print(f"  {pid}: {len(result)} claim(s), {total_refs} ref(s) stored.")


def _report_friction(pid: str, result: Any) -> None:
    moment_count = len(result.get("moments") or [])
    if result.get("llm_ok"):
        utils.info_print(f"  {pid}: {moment_count} friction moment(s) stored.")
    else:
        utils.warning_print(
            f"  {pid}: programmatic scores stored, but LLM moment detection "
            "failed (AI server unavailable?)."
        )


_SUMMARY_PASS = _AgentPass(
    key="summary",
    args_attr="summarize",
    no_targets="No transcribed participants to summarize.",
    start="Summarizing {pid}...",
    not_produced="{pid}: summary not produced (transcript too short or AI server unavailable).",
    tally="Summary complete: {done} summarized, {skipped} skipped.",
    report=_report_summary,
)
_CITATIONS_PASS = _AgentPass(
    key="citations",
    args_attr="citations",
    no_targets="No transcribed participants for citation generation.",
    start="Finding citations for {pid}...",
    not_produced="{pid}: no citations produced (AI server unavailable or empty summary).",
    tally="Citations complete: {done} processed, {skipped} skipped.",
    report=_report_citations,
)
_FRICTION_PASS = _AgentPass(
    key="friction",
    args_attr="friction",
    no_targets="No transcribed participants for friction analysis.",
    start="Scoring friction for {pid}...",
    not_produced="{pid}: friction not produced (missing transcript or summary).",
    tally="Friction complete: {done} processed, {skipped} skipped.",
    report=_report_friction,
)


def _run_thinking_agent(args: argparse.Namespace, spec: _AgentPass) -> None:
    """Run one registry agent over the selected transcripts, storing its field."""
    import thinking_agents

    agent = thinking_agents.get_agent(spec.key)
    assert agent is not None  # registered in thinking_agents.AGENTS
    field = agent["manifest_field"]

    manifest = transcripts.load_transcripts_manifest()
    source_transcripts = manifest["source_transcripts"]
    corrections = manifest["corrections"]
    marks = manifest.get("marks")

    targets = _select_transcript_targets(
        getattr(args, spec.args_attr), source_transcripts
    )
    if not targets:
        utils.error_print(spec.no_targets)
        return

    done = 0
    skipped = 0
    for pid in targets:
        entry = source_transcripts.get(pid)
        if not entry:
            utils.warning_print(f"{pid}: no transcript entry; skipping.")
            skipped += 1
            continue
        missing = next((dep for dep in agent["depends_on"] if not entry.get(dep)), None)
        if missing:
            utils.warning_print(
                f"{pid}: no {missing} yet; run {_AGENT_FLAGS[missing]} first."
            )
            skipped += 1
            continue
        if entry.get(field) and not getattr(args, "overwrite", False):
            utils.info_print(
                f"{pid}: {field} already present; skip (--overwrite to replace)."
            )
            skipped += 1
            continue
        utils.info_print(spec.start.format(pid=pid))
        result = agent["run"](entry, None)
        if not result:
            utils.warning_print(spec.not_produced.format(pid=pid))
            skipped += 1
            continue
        entry[field] = result
        transcripts.save_transcripts_manifest(source_transcripts, corrections, marks)
        spec.report(pid, result)
        done += 1

    utils.info_print(spec.tally.format(done=done, skipped=skipped))


def _run_summarize(args: argparse.Namespace) -> None:
    _run_thinking_agent(args, _SUMMARY_PASS)


def _run_citations(args: argparse.Namespace) -> None:
    _run_thinking_agent(args, _CITATIONS_PASS)


def _run_friction_agent(args: argparse.Namespace) -> None:
    _run_thinking_agent(args, _FRICTION_PASS)


def _run_timeline_viewer_mode(worksheet: Any, args: Any) -> None:
    """Export all clips via batch mode and generate a per-participant timeline viewer."""
    clips_list = spreadsheet.generate_list(worksheet, "batch")
    outputs_generated, artifacts = app.process_clips(clips_list, output_format="clip")

    if not config.REENCODING:
        app._print_reencoding_warning(utils.verbose_print)
    app._print_completion_message(outputs_generated, "clip", is_reel=False)

    if not artifacts:
        utils.warning_print("No artifacts were generated; skipping timeline viewer.")
        sys.exit(1)

    app._build_timeline_viewer(worksheet, artifacts)

    manifest_path = viewer.save_manifest(
        artifacts,
        study=artifacts[0].get("study", ""),
        worksheet_title=getattr(worksheet, "title", ""),
        is_excel=app._is_excel_worksheet(worksheet),
        mode="timeline-viewer",
    )
    if manifest_path:
        utils.info_print(f"Manifest updated: {manifest_path}")


def run_cli_mode(worksheet: Any, args: Any, cli_mode_args: CliModeArgs) -> None:
    """Execute CLI mode - run once and exit.

    Args:
        worksheet: Selected worksheet
        args: Parsed command-line arguments
        cli_mode_args: Parsed line/range/cell arguments
    """
    output_format = "screen" if args.screen else "gif" if args.gif else "clip"
    mixed_selectors = getattr(args, "mixed", None)

    if (args.reel or args.chronologic or args.highlights) and output_format != "clip":
        utils.error_print(
            "Reel/chronologic/highlights mode cannot be combined with --screen or --gif.",
            [
                "Use reel/chronologic/highlights mode for a single .mp4 output, or use screen/gif with batch/line/range/category/cell/participant/keyword selection."
            ],
        )
        sys.exit(1)

    if mixed_selectors:
        parsed_mixed = spreadsheet.parse_reel_input(mixed_selectors)
        if parsed_mixed.get("chronologic"):
            utils.error_print(
                "Chronologic selector is not supported in mixed mode.",
                [
                    "Use -T PARTICIPANT for a chronological reel,",
                    "or use -R with chronologic selectors to create a single reel video.",
                ],
            )
            sys.exit(1)

    clips_list = _generate_cli_clips(worksheet, args, cli_mode_args)

    is_reel = bool(args.reel or args.chronologic or args.highlights)
    artifacts: list = []
    reel_records: list = []

    if is_reel:
        reel_output_file = _resolve_reel_output_file(args, clips_list)
        outputs_generated, reel_records = app.process_reel(
            clips_list,
            output_file=reel_output_file,
        )
    else:
        outputs_generated, artifacts = app.process_clips(
            clips_list,
            output_format=output_format,
            include_severity=bool(args.severity),
        )

    if not config.REENCODING:
        app._print_reencoding_warning(utils.verbose_print)
    app._print_completion_message(
        outputs_generated,
        output_format,
        is_reel=is_reel,
    )

    ws_title = getattr(worksheet, "title", "")
    is_excel = app._is_excel_worksheet(worksheet)
    effective_mode = output_format if output_format != "clip" else "batch"

    if artifacts or reel_records:
        primary = artifacts[0] if artifacts else reel_records[0]
        study = primary.get("study", "")
        participant = primary.get("participant", "")

        if getattr(args, "viewer", False):
            ss_events = viewer.load_screenspace_events_for_viewer()
            data = viewer.finalize_timeline_data(
                artifacts,
                reels=reel_records or None,
                study=study,
                participant=participant,
                worksheet_title=ws_title,
                is_excel=is_excel,
                mode="reel" if is_reel and not artifacts else effective_mode,
                screenspace_events=ss_events or None,
            )
            viewer_path = viewer.generate_timeline_viewer(data)
            if viewer_path:
                utils.info_print(f"Timeline viewer created: {viewer_path}")

        manifest_path = viewer.save_manifest(
            artifacts,
            new_reels=reel_records or None,
            study=study,
            participant=participant,
            worksheet_title=ws_title,
            is_excel=is_excel,
            mode="reel" if is_reel and not artifacts else effective_mode,
        )
        if manifest_path:
            utils.info_print(f"Manifest updated: {manifest_path}")

    # Nothing produced is a failed run, so scripts and agents can tell.
    if outputs_generated == 0:
        sys.exit(1)


# ---- Main entry point ----


# Clip-selection flags, shared by _generate_cli_clips, _BASE_SELECTOR_ATTRS, and
# main()'s cli_mode detection.
_SELECTION_ATTRS = (
    "batch",
    "lines",
    "range",
    "category",
    "cell",
    "participant",
    "keyword",
    "severity",
    "mixed",
    "reel",
    "chronologic",
)

_BASE_SELECTOR_ATTRS = _SELECTION_ATTRS + ("screen", "gif", "viewer", "regenerate")
# Headless CLI modes additionally conflict with --highlights.
_CLI_SELECTOR_ATTRS = _BASE_SELECTOR_ATTRS + ("highlights",)
# Flags a served web page accepts, named in its conflict hint.
_WEB_PAGE_FLAGS = "-s, -i/-o, -v, --desktop, --browser, --serve, --port, --host"


class _ModeSpec(NamedTuple):
    """Declarative description of one exclusive mode for conflict validation.

    Every standalone mode is mutually exclusive with every other standalone
    mode; that all-pairs rule is derived in _validate_mode_conflicts, not
    hand-listed per spec.
    """

    key: str  # attribute on args (also returned in result dict)
    error: str
    hint: str
    is_value: bool = (
        False  # flag carries a value: active when not None, else when truthy
    )
    selector_attrs: tuple[str, ...] = _CLI_SELECTOR_ATTRS
    implies_cli_mode: bool = True  # headless CLI mode (vs. web/standalone dispatch)
    dispatch: Callable[[Any], None] | None = None  # spreadsheet-free runner, if any

    def active(self, args: Any) -> bool:
        value = getattr(args, self.key, None)
        return value is not None if self.is_value else bool(value)


_EXCLUSIVE_MODES: tuple[_ModeSpec, ...] = (
    _ModeSpec(
        key="timeline_viewer",
        error="--timeline-viewer cannot be combined with mode, format, or --viewer/--regenerate flags.",
        hint="Allowed with --timeline-viewer: -s, -i/-o, -v.",
        selector_attrs=_BASE_SELECTOR_ATTRS,
    ),
    _ModeSpec(
        key="studio",
        error="--studio cannot be combined with mode, format, or --viewer/--regenerate flags.",
        hint=f"Allowed with --studio: {_WEB_PAGE_FLAGS}.",
        selector_attrs=_BASE_SELECTOR_ATTRS,
        implies_cli_mode=False,
    ),
    _ModeSpec(
        key="screenspace",
        error="--screenspace cannot be combined with mode, format, or --viewer/--regenerate/--studio flags.",
        hint=f"Allowed with --screenspace: {_WEB_PAGE_FLAGS}.",
        selector_attrs=_BASE_SELECTOR_ATTRS,
        implies_cli_mode=False,
    ),
    _ModeSpec(
        key="transcripts",
        error="--transcripts cannot be combined with mode, format, or --viewer/--regenerate/--studio/--screenspace flags.",
        hint=f"Allowed with --transcripts: {_WEB_PAGE_FLAGS}.",
        selector_attrs=_BASE_SELECTOR_ATTRS,
        implies_cli_mode=False,
    ),
    _ModeSpec(
        key="workflows",
        error="--workflows cannot be combined with mode, format, or other web/CLI mode flags.",
        hint=f"Allowed with --workflows: {_WEB_PAGE_FLAGS}.",
        selector_attrs=_BASE_SELECTOR_ATTRS,
        implies_cli_mode=False,
    ),
    _ModeSpec(
        key="composer",
        error="--composer cannot be combined with mode, format, or other web/CLI mode flags.",
        hint=f"Allowed with --composer: {_WEB_PAGE_FLAGS}.",
        selector_attrs=_BASE_SELECTOR_ATTRS,
        implies_cli_mode=False,
    ),
    _ModeSpec(
        key="overview",
        error="--overview cannot be combined with mode, format, or other web/CLI mode flags.",
        hint=f"Allowed with --overview: {_WEB_PAGE_FLAGS}.",
        selector_attrs=_BASE_SELECTOR_ATTRS,
        implies_cli_mode=False,
    ),
    _ModeSpec(
        key="gallery",
        # `gallery` carries an optional VIDEO arg, so presence means active.
        error="--gallery cannot be combined with selection modes, --viewer, --regenerate, --studio, or --timeline-viewer.",
        hint="Only --gif, --interval, --set, -i/-o (directories), and -v (verbose) may be used alongside --gallery.",
        # Gallery permits --screen and --gif as output-format toggles.
        selector_attrs=tuple(
            a for a in _BASE_SELECTOR_ATTRS if a not in ("screen", "gif")
        ),
        is_value=True,
        implies_cli_mode=False,
    ),
    _ModeSpec(
        key="pre_transcribe",
        error="--pre-transcribe cannot be combined with mode, format, or --studio/--screenspace/--transcripts flags.",
        hint="Only -s (spreadsheet), -i/-o (directories), and -v (verbose) may be used alongside --pre-transcribe.",
        # pre-transcribe additionally conflicts with --highlights.
        is_value=True,
    ),
    _ModeSpec(
        key="export",
        error="--export cannot be combined with mode, format, or other standalone flags.",
        hint="Use --export with -i/-o (directories) and -v (verbose) only.",
    ),
    _ModeSpec(
        key="ss_task",
        error="--ss-task cannot be combined with mode, format, or other standalone flags.",
        hint="Use --ss-task with -i/-o (directories) and -v (verbose) only.",
        is_value=True,
        dispatch=cli_screenspace._run_ss_task,
    ),
    _ModeSpec(
        key="ss_run_task",
        error="--ss-run-task cannot be combined with mode, format, or other standalone flags.",
        hint="Use --ss-run-task with -i/-o (directories) and -v (verbose) only.",
        is_value=True,
        dispatch=cli_screenspace._run_ss_rerun_task,
    ),
    _ModeSpec(
        key="ss_list_regions",
        error="--ss-list-regions cannot be combined with other modes.",
        hint="Use --ss-list-regions on its own (with -i/-o for directories).",
        dispatch=cli_screenspace._run_ss_list_regions,
    ),
    _ModeSpec(
        key="ss_list_stashes",
        error="--ss-list-stashes cannot be combined with other modes.",
        hint="Use --ss-list-stashes on its own (with -i/-o for directories).",
        dispatch=cli_screenspace._run_ss_list_stashes,
    ),
    _ModeSpec(
        key="ss_list_tasks",
        error="--ss-list-tasks cannot be combined with other modes.",
        hint="Use --ss-list-tasks on its own (with -i/-o for directories).",
        is_value=True,
        dispatch=cli_screenspace._run_ss_list_tasks,
    ),
    _ModeSpec(
        key="summarize",
        error="--summarize cannot be combined with mode, format, or other standalone flags.",
        hint="Use --summarize with -i/-o (directories), -v (verbose), and --set.",
        is_value=True,
        dispatch=_run_summarize,
    ),
    _ModeSpec(
        key="citations",
        error="--citations cannot be combined with mode, format, or other standalone flags.",
        hint="Use --citations with -i/-o (directories), -v (verbose), and --set.",
        is_value=True,
        dispatch=_run_citations,
    ),
    _ModeSpec(
        key="friction",
        error="--friction cannot be combined with mode, format, or other standalone flags.",
        hint="Use --friction with -i/-o (directories), -v (verbose), and --set.",
        is_value=True,
        dispatch=_run_friction_agent,
    ),
    _ModeSpec(
        key="ss_clips",
        error="--ss-clips cannot be combined with mode, format, or other standalone flags.",
        hint=(
            "Use --ss-clips with -i/-o (directories), -v (verbose), "
            "--cluster-gap / --clip-pre / --clip-post / --max-clip-duration, "
            "and --ss-clips-* filters."
        ),
        dispatch=cli_event_clips._run_ss_clips,
    ),
    _ModeSpec(
        key="transcript_clips",
        error="--transcript-clips cannot be combined with mode, format, or other standalone flags.",
        hint=(
            "Use --transcript-clips with -i/-o (directories), -v (verbose), "
            "--cluster-gap / --clip-pre / --clip-post / --max-clip-duration, "
            "and --transcript-clips-* filters."
        ),
        dispatch=cli_event_clips._run_transcript_clips,
    ),
    _ModeSpec(
        key="transcript_mark",
        error="--transcript-mark cannot be combined with mode, format, or other standalone flags.",
        hint=(
            "Use --transcript-mark with -i/-o (directories), -v (verbose), "
            "--transcript-mark-category, and optional "
            "--transcript-mark-participant / --transcript-mark-label."
        ),
        is_value=True,
        dispatch=cli_event_clips._run_transcript_mark,
    ),
    _ModeSpec(
        key="regenerate",
        error="--regenerate cannot be combined with mode, format, or other standalone flags.",
        hint="Use --regenerate with -i/-o (directories) and -v (verbose) only.",
        # Exclude self from selector_attrs to avoid a false self-conflict.
        selector_attrs=tuple(a for a in _BASE_SELECTOR_ATTRS if a != "regenerate")
        + ("highlights",),
        implies_cli_mode=False,
    ),
)


def _validate_mode_conflicts(args: Any) -> dict[str, Any]:
    """Validate mutually exclusive mode flags and exit on conflict.

    Returns a dict keyed by mode name. Boolean for each mode plus
    ``"gallery_arg"`` (the optional VIDEO argument from --gallery).
    """
    active = {spec.key: spec.active(args) for spec in _EXCLUSIVE_MODES}
    for spec in _EXCLUSIVE_MODES:
        if not active[spec.key]:
            continue
        conflicts = [getattr(args, attr, None) for attr in spec.selector_attrs]
        # Every standalone mode is mutually exclusive with every other one.
        conflicts.extend(v for k, v in active.items() if k != spec.key)
        if any(conflicts):
            utils.error_print(spec.error, [spec.hint])
            sys.exit(1)
    agent_modes = (active[key] for key in ("summarize", "citations", "friction"))
    if getattr(args, "overwrite", False) and not any(agent_modes):
        utils.error_print("--overwrite needs --summarize, --citations or --friction.")
        sys.exit(1)

    result: dict[str, Any] = dict(active)
    result["gallery_arg"] = getattr(args, "gallery", None)
    return result


# (argparse attribute, switch kind, flag) for modes a switch blocks outright.
_AI_GATED_FLAGS = (
    ("pre_transcribe", "transcription", "--pre-transcribe"),
    ("summarize", "ai", "--summarize"),
    ("citations", "ai", "--citations"),
    ("friction", "ai", "--friction"),
)


def _apply_ai_switches(args: Any) -> None:
    """Load the AI switches from ``studio_settings.json`` and refuse blocked modes.

    CLI runs read only these and mark categories from that file; switches hold everywhere.
    """
    import start_settings

    saved = start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME, default={})
    for name in ("AI_ENABLED", "AI_TRANSCRIPTION_ENABLED"):
        if name in saved and name not in config.CLI_PINNED:
            setattr(config, name, utils.coerce_bool(saved[name]))
    for attr, kind, flag in _AI_GATED_FLAGS:
        # A bare flag parses to [], so test presence, not truth.
        given = getattr(args, attr, None) not in (None, False)
        if given and utils.ai_blocked(kind):
            utils.error_print(f"{flag}: {utils.ai_off_message(kind)}")
            sys.exit(1)


def _apply_share_settings(args: Any) -> None:
    """Pick the address the server binds, before any socket exists.

    ``--host`` wins; a network address also turns collaboration on for the run.
    Otherwise the saved switch decides, read here because the server loads
    ``studio_settings.json`` only after it is listening.
    """
    import collab
    import start_settings

    host = (getattr(args, "host", None) or "").strip()
    if host:
        config.BIND_HOST = host
        if not collab.is_loopback(host):
            config.COLLAB_FORCED = True
        return
    if "COLLAB_ENABLED" in config.CLI_PINNED:
        enabled = bool(config.COLLAB_ENABLED)
    else:
        saved = start_settings.load_config_json(
            config.STUDIO_SETTINGS_FILENAME, default={}
        )
        enabled = utils.coerce_bool(saved.get("COLLAB_ENABLED", False))
    if enabled:
        config.BIND_HOST = "0.0.0.0"


def _pin_setting(name: str, value: Any) -> None:
    """Set a studio setting from a flag; saved settings cannot replace it this run."""
    config.CLI_PINNED.setdefault(name, getattr(config, name))
    setattr(config, name, value)


# Shapes a single command-line value cannot express; Settings edits them.
_SET_REFUSED_TYPES = ("hotkeys", "folder_list", "mark_categories")
# Words for the card pickers' sentinel ids.
_CARD_WORDS = {
    "default": "",
    "color": config.CARD_IMAGE_COLOR,
    "none": config.CARD_IMAGE_NONE,
}


def _settable_names() -> list[str]:
    """Settings ``--set`` accepts, in the order Settings lists them."""
    studio = [
        name
        for name, meta in config.STUDIO_SETTINGS.items()
        if meta.get("type") not in (*_SET_REFUSED_TYPES, "hidden")
    ]
    return studio + list(config.CLI_SETTING_DESCRIPTIONS)


def _print_settings_help() -> None:
    """List every ``--set`` key with its current value."""
    for name in _settable_names():
        meta = config.STUDIO_SETTINGS.get(name) or {}
        description = meta.get("description") or config.CLI_SETTING_DESCRIPTIONS[name]
        utils.info_print(f"{name} = {getattr(config, name)!r}\n    {description}")


def _apply_set_pair(pair: str) -> None:
    """Pin one ``--set KEY=VALUE`` for this run; exit on a bad key or value."""
    key, sep, raw = pair.partition("=")
    name = key.strip().upper()
    if name == "HELP" and not sep:
        _print_settings_help()
        sys.exit(0)
    if not sep or not name:
        utils.error_print(f"--set needs KEY=VALUE, got {pair!r}.")
        sys.exit(2)
    meta = config.STUDIO_SETTINGS.get(name)
    if meta is None and name not in config.CLI_SETTING_DESCRIPTIONS:
        utils.error_print(f"Unknown setting {name}.", ["Try --set help."])
        sys.exit(2)
    meta = meta or {}
    if meta.get("type") in _SET_REFUSED_TYPES:
        utils.error_print(f"Change {name} in Settings.")
        sys.exit(2)
    if meta.get("type") == "card_picker":
        value = _CARD_WORDS.get(raw.strip().lower(), raw.strip())
        _pin_setting(name, value)
        return
    ok, value, error = utils.coerce_setting(name, raw, getattr(config, name), meta)
    if not ok:
        utils.error_print(error or f"Invalid {name}: {raw!r}.")
        sys.exit(2)
    _pin_setting(name, value)


def _apply_config_overrides(args: Any, cli_mode: bool) -> CliModeArgs:
    """Apply per-run config overrides from CLI args.

    Returns parsed CLI mode arguments.
    """
    if cli_mode:
        config.VERBOSITY = config.VERBOSE if args.verbose else config.QUIET
    else:
        config.VERBOSITY = config.VERBOSE if args.verbose else config.STANDARD

    if getattr(args, "profile", False):
        profiling.enable()
    if getattr(args, "profile_deep", None):
        config.PROFILE_DEEP = args.profile_deep
        profiling.enable()
    if getattr(args, "profile_output", None):
        config.PROFILE_OUTPUT = args.profile_output
        profiling.enable()
    if getattr(args, "profile_sample", None):
        profiling.sample_start(args.profile_sample)

    # Absolute before main() changes directory: relative paths mean the caller's cwd.
    if getattr(args, "input", None) is not None:
        config.INPUT_DIR = os.path.abspath(args.input)
    if getattr(args, "output", None) is not None:
        config.OUTPUT_DIR = os.path.abspath(args.output)
    sheet_arg = getattr(args, "spreadsheet", None) or ""
    if _is_excel_spreadsheet_arg(sheet_arg) and os.path.isfile(sheet_arg):
        args.spreadsheet = os.path.abspath(sheet_arg)
    if getattr(args, "serve", False):
        config.AGENT_ACCESS_FORCED = True
    if getattr(args, "transcribe", False):
        _pin_setting("TRANSCRIBE_ENABLED", True)
    for pair in getattr(args, "set_pairs", None) or []:
        _apply_set_pair(pair)

    return parse_cli_mode_args(args)


def _maybe_apply_persisted_dirs(args: Any) -> None:
    """Apply last-used input/output dirs from start_settings when CLI didn't set them.

    Only used by the web-frontend dispatch path. Skips silently if persistence
    is disabled or the saved paths no longer exist.
    """
    import start_settings

    settings = start_settings.load_start_settings()
    if not settings.get("persist_enabled"):
        return
    if getattr(args, "input", None) is None:
        last_input = settings.get("last_input") or ""
        if last_input and Path(last_input).is_dir():
            config.INPUT_DIR = last_input
    if getattr(args, "output", None) is None:
        last_output = settings.get("last_output") or ""
        if last_output and Path(last_output).is_dir():
            config.OUTPUT_DIR = last_output


# Ordered so the first match wins, matching the mutually-exclusive frontend
# flags validated by _validate_mode_conflicts.
_WEB_MODES = (
    "studio",
    "screenspace",
    "transcripts",
    "workflows",
    "composer",
    "overview",
)


def _resolve_web_mode(args: Any) -> str | None:
    """Return the web frontend requested by *args*, or None if none was."""
    for mode in _WEB_MODES:
        if getattr(args, mode, False):
            return mode
    return None


def _use_desktop_window(args: Any) -> bool:
    """Decide whether a web frontend opens in a native window or the browser.

    ``--browser`` always wins. Otherwise a window is used when asked for with
    ``--desktop``, or when a frozen bundle was launched with no arguments at all
    — a Finder/Explorer double-click. Every other invocation, including every
    explicit CLI run of a frozen binary, keeps the browser behaviour.
    """
    if getattr(args, "browser", False) or getattr(args, "serve", False):
        return False
    if getattr(args, "desktop", False):
        return True
    return bool(getattr(sys, "frozen", False)) and not sys.argv[1:]


def _make_worksheet_factory(args: Any) -> Any:
    """Deferred `-s` worksheet opener for window-first desktop launches.

    Returns ``factory(client) -> (worksheet, notice)``, run on the server's
    boot-build thread. That thread operates under ``NO_INPUT_MODE`` with no
    console, so everything the console path handles interactively degrades to
    a ``notice`` dict (``message`` + ``source_type``) — the boot continues
    sheetless and the Start overlay shows the message as the recovery surface,
    landed on the failed source's tab.
    """
    sheet_arg = getattr(args, "spreadsheet", None)
    source_type = "excel" if _is_excel_spreadsheet_arg(sheet_arg) else "google"

    def factory(client: Any) -> tuple[Any, dict[str, str] | None]:
        if source_type == "google" and client is None:
            # No cached token; a background thread must never start browser OAuth.
            message = (
                f"Google sign-in is needed to open '{sheet_arg}' — connect "
                "below, then pick it again."
            )
            return None, {"message": message, "source_type": source_type}
        try:
            return select_worksheet(client, args, cli_mode=False), None
        except BaseException as exc:
            # BaseException on purpose: select_worksheet's sys.exit must not kill the
            # boot build.
            utils.warning_print(f"Could not open spreadsheet '{sheet_arg}': {exc}")
            message = f"Could not open spreadsheet '{sheet_arg}' — pick a source below."
            return None, {"message": message, "source_type": source_type}

    return factory


def _launch_web_frontend(
    args: Any,
    default_page: str,
    worksheet: Any = None,
    gspread_client: Any = None,
    gspread_client_factory: Any = None,
    worksheet_factory: Any = None,
) -> None:
    """Serve *default_page*, in a desktop window or the default browser.

    Single funnel for all seven launch sites so the window-vs-browser decision
    lives in exactly one place. *gspread_client* is a client the caller already
    authenticated (console `-s` path); *gspread_client_factory* defers that work
    to the server's boot-build thread instead, and *worksheet_factory* defers
    the `-s` worksheet open the same way.
    """
    kw: dict[str, Any] = {
        "worksheet": worksheet,
        "default_page": default_page,
        "gspread_client": gspread_client,
        "gspread_client_factory": gspread_client_factory,
        "worksheet_factory": worksheet_factory,
    }
    if _use_desktop_window(args):
        import desktop

        desktop.launch(**kw)
        return

    import server

    until = None
    if getattr(args, "mcp", False):
        import agent_client

        def until(live: Any) -> None:
            # Hosting --mcp: the server lives as long as the client's pipe.
            agent_client.serve_stdio(
                live.port, live.token, sys.stdin.buffer, args.mcp_stdout
            )

    server.start_combined_server(
        **kw,
        port=getattr(args, "port", None),
        open_browser=not getattr(args, "serve", False),
        until=until,
    )


def _dispatch_agent_client(args: Any) -> None:
    """Run ``--agent`` and an attaching ``--mcp`` before any startup output.

    Both talk to a server that is already running, so the banner, the directory
    checks and the ffmpeg probe would only be noise. An ``--mcp`` with no server
    to attach to returns: main() then hosts one headless.
    """
    call = getattr(args, "agent", None)
    if not call and not getattr(args, "mcp", False):
        return
    import agent_client

    out = agent_client.claim_stdout()
    output_dir = getattr(args, "output", None)
    if call:
        sys.exit(agent_client.run_call(call, output_dir, args.agent_name, out))

    server, code, problem = agent_client.pick_server(output_dir)
    if server is not None:
        agent_client.serve_stdio(server["port"], server["token"], sys.stdin.buffer, out)
        sys.exit(0)
    if code != agent_client.EXIT_NO_SERVER:
        # Never host beside a live server: two writers on one output dir.
        utils.error_print(problem["error"], [problem.get("hint", "")])
        sys.exit(code)
    args.serve = True
    args.mcp_stdout = out


def _load_manifest_or_exit() -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Load manifest artifacts and reels, exiting when both are empty."""
    artifacts, reels = viewer.load_manifest_both()
    if not artifacts and not reels:
        utils.error_print(
            "No manifest found or manifest is empty.",
            [f"Run a clip generation mode first to create {config.MANIFEST_FILENAME}."],
        )
        sys.exit(1)
    return artifacts, reels


def _dispatch_standalone_mode(
    args: Any,
    cli_mode: bool,
    gallery_arg: Any,
) -> bool:
    """Handle standalone modes that don't need a spreadsheet.

    Returns True if a standalone mode was dispatched (caller should exit).
    """
    # Standalone viewer: regenerate viewer from saved manifest
    if getattr(args, "viewer", False) and not cli_mode:
        existing_artifacts, existing_reels = _load_manifest_or_exit()
        primary = existing_artifacts[0] if existing_artifacts else existing_reels[0]
        study = primary.get("study", "")
        participant = primary.get("participant", "")
        ss_events = viewer.load_screenspace_events_for_viewer()
        data = viewer.finalize_timeline_data(
            existing_artifacts,
            reels=existing_reels or None,
            study=study,
            participant=participant,
            mode="manifest",
            screenspace_events=ss_events or None,
        )
        viewer_path = viewer.generate_timeline_viewer(data)
        if viewer_path:
            utils.info_print(f"Timeline viewer created from manifest: {viewer_path}")
        return True

    # Standalone analysis-data export
    if getattr(args, "export", False):
        import data_export

        sys.exit(data_export.run_cli_export())

    # Spreadsheet-free CLI runners declare themselves on _EXCLUSIVE_MODES.
    for spec in _EXCLUSIVE_MODES:
        if spec.dispatch is not None and spec.active(args):
            spec.dispatch(args)
            return True

    # Standalone web frontend, no spreadsheet; the Start overlay picks one in-app.
    web_mode = _resolve_web_mode(args)
    if web_mode is not None and not args.spreadsheet:
        profiling.mark("startup.web_dispatch")
        _maybe_apply_persisted_dirs(args)
        # Reuse the cached Google token; the factory defers gspread's slow import to
        # the boot thread.
        _launch_web_frontend(
            args,
            web_mode,
            worksheet=None,
            gspread_client_factory=_try_silent_google_auth,
        )
        return True

    # Standalone gallery
    if gallery_arg is not None:
        _run_gallery_cli(args)
        return True

    # Standalone regenerate from manifest
    if getattr(args, "regenerate", False) and not cli_mode:
        existing_artifacts, existing_reels = _load_manifest_or_exit()
        media_count = sum(
            1 for a in existing_artifacts if a.get("type") != "transcript"
        )
        reel_count = len(existing_reels)
        total = media_count + reel_count
        utils.info_print(
            f"Found {media_count} media artifact(s) and {reel_count} reel(s) in manifest. Regenerating..."
        )
        regenerated = app.regenerate_from_manifest(
            existing_artifacts, reels=existing_reels
        )
        utils.info_print(f"Regenerated {regenerated} of {total} item(s).")
        return True

    return False


def main() -> None:
    """Main entry point for clipgen."""
    setup_encoding()

    args = parse_arguments()
    profiling.mark("startup.args_parsed")
    _dispatch_agent_client(args)

    # Frozen bundle with no args (Finder/Explorer double-click) lands in Studio.
    if getattr(sys, "frozen", False) and not sys.argv[1:]:
        args.studio = True

    # --desktop / --browser / --serve name a surface, not a frontend; default to Studio.
    surface_only = any(
        getattr(args, flag, False) for flag in ("desktop", "browser", "serve")
    )
    if surface_only and _resolve_web_mode(args) is None:
        args.studio = True

    utils.NO_INPUT_MODE = bool(getattr(args, "no_input", False))

    # A windowed launch has no console; set this before anything can abort startup.
    utils.GUI_LAUNCH = _use_desktop_window(args) and _resolve_web_mode(args) is not None
    # Bundled ffmpeg/ffprobe must beat system copies; Homebrew (appended next) is
    # the fallback. Run before shutil.which.
    utils.prepend_bundled_bin_to_path()
    # Finder gives GUI processes a bare PATH without Homebrew, hiding ffmpeg.
    utils.augment_path_for_gui_launch()
    # Frozen Python has no CA store; HTTPS needs certifi's.
    utils.use_bundled_certs()

    if config.DEBUGGING:
        config.debug_ic(args)

    # Validate mutually exclusive mode flags
    modes = _validate_mode_conflicts(args)
    timeline_viewer = modes["timeline_viewer"]
    gallery_arg = modes["gallery_arg"]
    pre_transcribe_mode = modes["pre_transcribe"]

    # Headless modes set cli_mode via _ModeSpec.implies_cli_mode; web frontends,
    # gallery, and regenerate do not.
    cli_mode = (
        any(getattr(args, a, None) for a in _SELECTION_ATTRS)
        or args.highlights
        or args.screen
        or args.gif
        or any(modes[s.key] for s in _EXCLUSIVE_MODES if s.implies_cli_mode)
    )

    cli_mode_args = _apply_config_overrides(args, cli_mode)
    _apply_ai_switches(args)
    _apply_share_settings(args)

    # Change working directory to runtime location (script/executable)
    os.chdir(get_runtime_working_dir())
    utils.standard_print(
        "-------------------------------------------------------------------------------"
    )
    utils.standard_print(
        f"Welcome to clipgen v{utils.get_version()}\nWorking directory: {os.getcwd()}\nPlace video files and the credentials.json file in this directory."
    )
    utils.debug_print(
        "Debug mode is ON. Several limitations apply and more things will be printed."
    )

    # Sanity-check input/output directories before proceeding
    utils.validate_runtime_directories()

    if getattr(args, "settings", False):
        if args.no_input:
            utils.error_print(
                "--settings requires interactive input and cannot be combined with --no-input."
            )
            sys.exit(1)
        # Reopen the grid after each change; empty input exits.
        while interactive.set_program_settings():
            pass

    if not video.check_ffmpeg_tools_available():
        sys.exit(1)

    webp_formats = [
        name
        for name, value in (
            ("SCREENSHOT_FORMAT", config.SCREENSHOT_FORMAT),
            ("GIF_FORMAT", config.GIF_FORMAT),
        )
        if value.lower() == ".webp"
    ]
    if webp_formats and not video.check_webp_support():
        utils.fatal_startup_error(
            "WebP output is configured but ffmpeg lacks libwebp support.",
            [
                f"Affected config: {', '.join(webp_formats)}",
                "Install an ffmpeg build with libwebp, or change the format(s) back to .png/.jpg/.gif in config.py.",
            ],
        )
        sys.exit(1)

    if config.GIF_FORMAT.lower() == ".webm" and not video.check_vp9_support():
        utils.fatal_startup_error(
            "WebM output is configured but ffmpeg lacks libvpx-vp9 support.",
            [
                "Affected config: GIF_FORMAT",
                "Install an ffmpeg build with libvpx, or change GIF_FORMAT back to .gif/.webp in config.py.",
            ],
        )
        sys.exit(1)

    if config.TITLECARDS_ENABLED and not video.check_drawtext_support():
        utils.error_print(
            "Titlecards are enabled but ffmpeg lacks the drawtext filter.",
            [
                "drawtext requires libfreetype (often missing from Homebrew's default ffmpeg 8.x build).",
                "Install an ffmpeg build with libfreetype to restore titlecards.",
                "Disabling titlecards for this run.",
            ],
        )
        config.TITLECARDS_ENABLED = False

    profiling.mark("startup.ffmpeg_checks")
    if _dispatch_standalone_mode(args, cli_mode, gallery_arg):
        sys.exit(0)

    # Desktop -s launch has no console: defer auth and worksheet selection to the
    # boot thread.
    web_mode = _resolve_web_mode(args)
    serve = getattr(args, "serve", False)
    if web_mode is not None and (serve or _use_desktop_window(args)):
        profiling.mark("startup.web_dispatch")
        # A headless serve has nobody to prompt; a sheetless one opens no sheet.
        sheetless = serve and not getattr(args, "spreadsheet", None)
        _launch_web_frontend(
            args,
            web_mode,
            worksheet=None,
            gspread_client_factory=_try_silent_google_auth,
            worksheet_factory=None if sheetless else _make_worksheet_factory(args),
        )
        sys.exit(0)

    # Google auth once per run; skipped for Excel. select_worksheet fetches the
    # Drive listing lazily.
    gspread_client = None
    if not _is_excel_spreadsheet_arg(getattr(args, "spreadsheet", None)):
        gspread_client = authenticate_google()
        if gspread_client is None:  # noqa: SIM102 - the comment below belongs to the inner branch
            # Auth failed and no interactive recovery: try a sole local .xlsx, else
            # exit.
            if cli_mode or getattr(args, "spreadsheet", None):
                fallback = None
                if cli_mode and not getattr(args, "spreadsheet", None):
                    fallback = _single_xlsx_fallback_path(
                        "Google authentication failed"
                    )
                if fallback:
                    # select_worksheet routes .xlsx args through excel_io
                    # without touching the (absent) gspread client.
                    args.spreadsheet = fallback
                else:
                    utils.fatal_startup_error(
                        "Google authentication failed.",
                        [
                            "Use -s path/to/file.xlsx to work with a local Excel file instead.",
                        ],
                    )
                    sys.exit(1)
            # Interactive mode: the loop below prompts for an Excel file instead.

    # Outer loop so 'top' can return to spreadsheet selection
    while True:
        try:
            if gspread_client is None and not getattr(args, "spreadsheet", None):
                import excel_io

                worksheet = excel_io.prompt_for_excel_fallback()
                if worksheet is None:
                    sys.exit(0)
                utils.standard_print("Using local Excel file.")
            else:
                worksheet = select_worksheet(gspread_client, args, cli_mode)

            # Filename overrides pick the source file per participant; web launches
            # seed them in server._seed_filename_overrides.
            meta = files.derive_sheet_meta(worksheet)
            if meta is not None:
                import start_settings

                config.FILENAME_OVERRIDES = start_settings.filename_overrides(
                    meta["type"], meta["id_or_path"], meta.get("worksheet", "")
                )

            web_mode = _resolve_web_mode(args)
            if web_mode is not None:
                _launch_web_frontend(
                    args,
                    web_mode,
                    worksheet=worksheet,
                    gspread_client=gspread_client,
                )
                sys.exit(0)

            if pre_transcribe_mode:
                _run_pre_transcribe(worksheet, args)
                sys.exit(0)

            # Execute based on mode
            if timeline_viewer:
                _run_timeline_viewer_mode(worksheet, args)
            elif cli_mode:
                run_cli_mode(worksheet, args, cli_mode_args)
            else:
                app.run_interactive_mode(worksheet, gspread_client=gspread_client)
            break
        except utils.TopToSpreadsheet:
            # User requested to go back to spreadsheet selection; restart loop.
            continue
        except utils.QuitProgram:
            # Keyword-aware input requested exit; helper already printed context message.
            sys.exit(0)
