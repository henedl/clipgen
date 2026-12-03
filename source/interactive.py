"""Interactive prompt helpers for clipgen.

All user-facing interactive prompts (line selection, range selection, cell
selection, participant selection, category selection, batch/keyword confirmation,
browse mode, and the settings grid) live here. Generation functions in
spreadsheet.py are kept pure: they take resolved parameters and return clip
records, never prompting the user.

Each prompt function takes a SheetContext for data preview and returns the
resolved parameters (or None if the user cancels / enters invalid input and
the caller should re-prompt or abort).
"""

import shutil
import sys
import webbrowser
from collections.abc import Callable
from typing import Any

import config
import spreadsheet
import utils
from spreadsheet import SheetContext


# ---- Prompt helpers ----


def prompt_batch_confirm(ctx: SheetContext) -> bool:
    """Show clip count and confirm batch mode. Returns True to proceed."""
    clips = spreadsheet.generate_batch_timestamps(ctx)
    # Same rows the batch reads: no Filename or Baseline row.
    num_data_rows = sum(1 for _ in spreadsheet._data_rows(ctx))
    msg = f"\nThis will generate {len(clips)} clips (from {num_data_rows} data rows and {ctx.num_participants} participant column(s)). Proceed? [y/n]\n>> "
    yn = utils.read_user_input(msg)
    return yn.strip().lower() == "y"


def _confirm_items(
    items: list[str], confirm_label: str, confirm_display: Callable[[str], str]
) -> bool:
    """List *items* under *confirm_label* and ask for a yes/no confirmation."""
    utils.info_print(confirm_label)
    for item in items:
        utils.info_print(f"  - {confirm_display(item)}")
    yn = utils.read_user_input("\nIs this correct? [y/n]\n>> ")
    return yn.strip().lower() == "y"


def prompt_multi_selection(
    items: list[str],
    *,
    header: str,
    prompt_text: str,
    confirm_label: str,
    no_match_msg: str,
    display_item: Callable[[int, str], None] | None = None,
    confirm_display: Callable[[str], str] = lambda x: x,
    normalize_token: Callable[[str], str] = str.lower,
    fuzzy_match: Callable[[str, list[str]], str | None] | None = None,
) -> list[str]:
    """Generic multi-selection prompt: display items, accept indices or text, confirm.

    *display_item(index, item)* prints one item (default: ``"  {i}. {item}"``).
    *confirm_display(item)* formats an item for the confirmation list.
    *normalize_token* is applied to both user input and items for comparison.
    *fuzzy_match(token, items)* is an optional fallback when exact match fails.
    """
    utils.info_print(header)
    for i, item in enumerate(items, 1):
        if display_item is not None:
            display_item(i, item)
        else:
            utils.info_print(f"  {i}. {item}")

    while True:
        selection = utils.read_user_input(f"\n{prompt_text}\n>> ")
        if selection.lower() == "all":
            return items

        try:
            indices = [int(x.strip()) for x in selection.split(",")]
            selected: list[str] = []
            invalid_indices: list[int] = []
            for idx in indices:
                if 1 <= idx <= len(items):
                    if items[idx - 1] not in selected:
                        selected.append(items[idx - 1])
                else:
                    invalid_indices.append(idx)
            if invalid_indices:
                utils.info_print(
                    f"  Invalid index(es): {', '.join(str(i) for i in invalid_indices)}"
                )
            if selected:
                if _confirm_items(selected, confirm_label, confirm_display):
                    return selected
            else:
                utils.info_print("No valid selections. Please try again.")
        except ValueError:
            tokens = [t.strip() for t in selection.split(",") if t.strip()]
            matched: list[str] = []
            unmatched: list[str] = []
            for token in tokens:
                normalized = normalize_token(token)
                exact = next(
                    (it for it in items if normalize_token(it) == normalized),
                    None,
                )
                if exact:
                    if exact not in matched:
                        matched.append(exact)
                    continue
                if fuzzy_match is not None:
                    suggestion = fuzzy_match(token, items)
                    if suggestion is not None:
                        if suggestion not in matched:
                            matched.append(suggestion)
                        continue
                unmatched.append(token)
            if unmatched:
                utils.info_print(f"Could not match: {', '.join(unmatched)}")
            if matched:
                if _confirm_items(matched, confirm_label, confirm_display):
                    return matched
            else:
                utils.info_print(no_match_msg)


def prompt_category_selection(ctx: SheetContext) -> list[str] | None:
    """Show categories, prompt for selection, return selected names or None."""
    all_categories = spreadsheet.collect_categories(ctx)
    if not all_categories:
        utils.info_print("No categories found in the spreadsheet.")
        return None
    return prompt_multi_selection(
        all_categories,
        header="Available categories:",
        prompt_text='Enter category numbers (comma-separated, e.g., "1,3,5") or "all":',
        confirm_label="Selected categories:",
        no_match_msg="No valid categories matched. Enter numbers (e.g. 1,3,5) or category names.",
        fuzzy_match=utils.suggest_close_match,
    )


def prompt_severity_selection(ctx: SheetContext) -> list[str] | None:
    """Show severities sorted most severe first, prompt for selection, return selected or None."""
    all_severities, severity_counts = spreadsheet.collect_severities(ctx)
    if not all_severities:
        utils.info_print("No severity values found in the spreadsheet.")
        return None

    def _display_severity(index: int, sev: str) -> None:
        count = severity_counts.get(sev, 0)
        count_label = "1 row" if count == 1 else f"{count} rows"
        display = f"{utils.format_severity_display(sev)} \u2014 {count_label}"
        style = utils.get_severity_style(sev)
        if utils._use_rich() and utils.console is not None and style:
            utils.console.print(f"  {index}. [{style}]{display}[/{style}]")
        else:
            utils.info_print(f"  {index}. {display}")

    return prompt_multi_selection(
        all_severities,
        header="Available severity levels (most severe first):",
        prompt_text='Enter severity numbers (comma-separated, e.g., "1,2") or "all":',
        confirm_label="Selected severities:",
        no_match_msg="No valid severities matched. Enter numbers or severity names.",
        display_item=_display_severity,
        confirm_display=utils.format_severity_display,
        normalize_token=lambda t: utils.normalize_severity(t).lower(),
    )


def prompt_line_selection(ctx: SheetContext) -> list[int] | None:
    """Prompt for line numbers, validate bounds, show descriptions, confirm.

    Returns validated line numbers list, or None if user cancels.
    """
    while True:
        try:
            line_input = utils.read_user_input(
                "\nWhich issue(s)? Enter row number(s), comma-separated for multiple.\n>> "
            )
            parsed_numbers = [int(num.strip()) for num in line_input.split(",")]
        except ValueError:
            utils.info_print(
                "Try again. Enter row numbers as integers, separated by commas."
            )
            continue
        utils.info_print("Selected issues:")
        valid_lines = []
        for line_num in parsed_numbers:
            if line_num < 1 or line_num > len(ctx.sheet_data):
                utils.info_print(f"  Line {line_num}: [INVALID - out of range]")
            elif (
                ctx.filename_row_idx is not None
                and line_num - 1 == ctx.filename_row_idx
            ):
                utils.info_print(
                    f"  Line {line_num}: [RESERVED - filename overrides row]"
                )
            else:
                desc = ctx.sheet_data[line_num - 1][ctx.observation_cell.col - 1]
                utils.info_print(f"  Line {line_num}: {desc}")
                valid_lines.append(line_num)
        if not valid_lines:
            utils.info_print("No valid lines selected. Please try again.")
            continue
        utils.info_print("")
        yn = utils.read_user_input("Are these the correct issues? [y/n]\n>> ")
        if yn.strip().lower() == "y":
            return valid_lines


def prompt_range_selection(ctx: SheetContext) -> tuple[int, int] | None:
    """Prompt for start/end row, validate, confirm. Returns (start, end) or None."""
    max_row = len(ctx.sheet_data)
    while True:
        try:
            start_line_str = utils.read_user_input(
                "\nWhich starting line (row number only)?\n>> "
            )
            end_line_str = utils.read_user_input(
                "\nWhich ending line (row number only)?\n>> "
            )
            start_line = int(start_line_str)
            end_line = int(end_line_str)
        except ValueError:
            utils.info_print("Invalid input. Please enter row numbers as integers.")
            continue
        if spreadsheet._validate_row_range(start_line, end_line, max_row) is None:
            continue
        utils.info_print(
            f"Lines selected: {ctx.sheet_data[start_line - 1][ctx.observation_cell.col - 1]} to {ctx.sheet_data[end_line - 1][ctx.observation_cell.col - 1]}"
        )
        yn = utils.read_user_input("Is this correct? [y/n]\n>> ")
        if yn.strip().lower() == "y":
            return (start_line, end_line)


def prompt_cell_selection(ctx: SheetContext) -> list[tuple[str, int]] | None:
    """Prompt for cell specs (e.g. P01.11), validate, preview, confirm.

    Returns list of (participant_id, row_number) tuples, or None if user cancels.
    """
    while True:
        try:
            cell_input = utils.read_user_input(
                "\nEnter cell specification(s) (e.g., P01.11 or P01.11 + P03.11):\n>> "
            )
            if not cell_input.strip():
                utils.info_print("Please enter at least one cell specification.")
                continue
            try:
                parsed_specs = spreadsheet.parse_cell_specifications(cell_input)
            except ValueError as e:
                utils.info_print(f"Invalid format: {e}")
                utils.info_print("Expected format: P01.11 or P01.11 + P03.11")
                continue
            utils.info_print("Selected cells:")
            valid_specs = []
            for participant_id, row_number in parsed_specs:
                col_idx = spreadsheet.find_participant_column(
                    ctx.header_row, ctx.id_cell, participant_id
                )
                if col_idx is None:
                    utils.info_print(
                        f"  {participant_id}.{row_number}: [INVALID - participant not found]"
                    )
                elif row_number < 1 or row_number > len(ctx.sheet_data):
                    utils.info_print(
                        f"  {participant_id}.{row_number}: [INVALID - row out of range]"
                    )
                else:
                    row_idx = row_number - 1
                    cell_value = ""
                    if col_idx < len(ctx.sheet_data[row_idx]):
                        cell_value = ctx.sheet_data[row_idx][col_idx]
                    desc = ""
                    desc_col = ctx.observation_cell.col - 1
                    if desc_col >= 0 and desc_col < len(ctx.sheet_data[row_idx]):
                        desc = ctx.sheet_data[row_idx][desc_col]
                    if cell_value and cell_value.strip():
                        display_value = cell_value.replace("\n", " ")
                        desc_preview = (
                            desc[: config.DESCRIPTION_PREVIEW_LENGTH] if desc else "N/A"
                        )
                        utils.info_print(
                            f"  {participant_id}.{row_number}: {display_value} (row: {desc_preview})"
                        )
                    else:
                        utils.info_print(f"  {participant_id}.{row_number}: [EMPTY]")
                    valid_specs.append((participant_id, row_number))
            if not valid_specs:
                utils.info_print("No valid cells found. Please try again.")
                continue
            utils.info_print("")
            yn = utils.read_user_input("Are these the correct cells? [y/n]\n>> ")
            if yn.strip().lower() == "y":
                return valid_specs
        except KeyboardInterrupt:
            utils.info_print("Cancelled by user.")
            return None


def prompt_participant_selection(ctx: SheetContext) -> list[str] | None:
    """Show available participants, prompt for selection, validate, confirm.

    Returns list of participant IDs, or None if no participants found.
    """
    available_list = spreadsheet.get_participant_list(
        ctx.header_row, ctx.id_cell, ctx.num_participants
    )
    if not available_list:
        utils.info_print("No participants found in the spreadsheet.")
        return None
    utils.info_print("Available participants:")
    for i, pid in enumerate(available_list, 1):
        utils.info_print(f"  {i}. {pid}")
    while True:
        selection = utils.read_user_input(
            "\nEnter participant number(s) or ID(s), separated by + or , (e.g., 1, 3 or P01, P03):\n>> "
        ).strip()
        if not selection:
            utils.info_print("Please enter one or more participant numbers or IDs.")
            continue
        tokens = utils.split_selector_tokens(selection)
        if not tokens:
            utils.info_print(
                "No valid participant(s) entered. Use + or , as separator."
            )
            continue
        chosen_ids = []
        invalid_tokens = []
        for token in tokens:
            pid = spreadsheet.resolve_participant_token(ctx, available_list, token)
            if pid is None:
                invalid_tokens.append(token)
            else:
                chosen_ids.append(pid)
        if invalid_tokens:
            still_invalid = []
            for token in invalid_tokens:
                suggestion = utils.suggest_close_match(token, available_list)
                if suggestion is not None:
                    chosen_ids.append(suggestion)
                else:
                    still_invalid.append(token)
            if still_invalid:
                utils.info_print(
                    f"Not found: {', '.join(still_invalid)}. Available: {', '.join(available_list)}"
                )
                continue
        unique_ids = list(dict.fromkeys(chosen_ids))
        utils.info_print(f"Selected participant(s): {', '.join(unique_ids)}")
        yn = utils.read_user_input(
            "Generate all clips for these participants? [y/n]\n>> "
        )
        if yn.strip().lower() == "y":
            return unique_ids


def prompt_keyword_selection(ctx: SheetContext) -> list[str] | None:
    """Show annotation types found in the sheet, prompt for selection, return selected or None."""
    all_annotations, annotation_counts = spreadsheet.collect_annotations(ctx)
    if not all_annotations:
        utils.info_print("No annotation-marked timestamps found in the spreadsheet.")
        return None
    if len(all_annotations) == 1:
        aid = all_annotations[0]
        count = annotation_counts.get(aid, 0)
        count_label = "1 cell" if count == 1 else f"{count} cells"
        yn = utils.read_user_input(
            f"\nKeyword mode: found annotation '!{aid}' ({count_label}). Proceed? [y/n]\n>> "
        )
        if yn.strip().lower() == "y":
            return [aid]
        return None

    def _display_annotation(index: int, aid: str) -> None:
        count = annotation_counts.get(aid, 0)
        count_label = "1 cell" if count == 1 else f"{count} cells"
        utils.info_print(f"  {index}. !{aid} \u2014 {count_label}")

    return prompt_multi_selection(
        all_annotations,
        header="Available annotation types:",
        prompt_text='Enter annotation numbers (comma-separated, e.g., "1,2") or "all":',
        confirm_label="Selected annotations:",
        no_match_msg="No valid annotations matched. Enter numbers or annotation names.",
        display_item=_display_annotation,
        confirm_display=lambda aid: f"!{aid}",
        normalize_token=lambda t: t.strip().lower().lstrip("!"),
    )


# ---- Settings grid ----


def set_program_settings() -> bool:
    """Interactive settings screen with grid display and type-safe value changes.

    Returns:
        True if a setting was changed, False otherwise.
    """
    descriptions = {
        name: meta["description"] for name, meta in config.STUDIO_SETTINGS.items()
    } | config.CLI_SETTING_DESCRIPTIONS
    settings_list = list(descriptions)

    if utils._use_rich() and utils.console is not None:
        from rich.table import Table

        table = Table(
            show_header=True,
            header_style="bold cyan",
            border_style="dim",
            expand=False,
        )
        table.add_column("#", justify="right", style="bold", width=3)
        table.add_column("Setting", style="yellow", min_width=12)
        table.add_column("Value", style="green", min_width=6)
        table.add_column("Description", max_width=60, overflow="fold")
        for i, name in enumerate(settings_list, 1):
            table.add_row(
                str(i),
                name,
                str(getattr(config, name, "?")),
                descriptions[name],
            )
        utils.console.print(table)
    else:
        for i, name in enumerate(settings_list, 1):
            val = getattr(config, name, "?")
            utils.info_print(
                f"  {i:>2}. {name:<30} = {val!s:<10}  {descriptions[name]}"
            )

    choice = utils.read_user_input(
        "\nSetting to change (number or name, or empty to go back):\n>> "
    )
    if not choice:
        return False

    setting_name = None
    if choice.isdigit():
        idx = int(choice) - 1
        if 0 <= idx < len(settings_list):
            setting_name = settings_list[idx]
    else:
        upper = choice.strip().upper()
        if upper in descriptions:
            setting_name = upper

    if setting_name is None:
        utils.error_print(f"Unknown setting: '{choice}'")
        return False

    current_value = getattr(config, setting_name)
    utils.info_print(f"  Current value: {current_value!r}")
    utils.info_print(f"  {descriptions[setting_name]}")

    new_raw = utils.read_user_input("\nNew value (empty to cancel):\n>> ")
    if not new_raw:
        return False

    current_type = type(current_value)
    try:
        if current_type is bool:
            converted = utils.coerce_bool(new_raw)
        elif current_type is int:
            converted = int(new_raw)
        elif current_type is float:
            converted = float(new_raw)
        else:
            converted = new_raw
    except (ValueError, TypeError):
        utils.error_print(f"Invalid value '{new_raw}' for type {current_type.__name__}")
        return False

    # Prompts are .format()-ed at agent runtime; validate here or the KeyError
    # surfaces mid-run.
    meta = config.STUDIO_SETTINGS.get(setting_name) or {}
    if meta.get("type") == "prompt":
        prompt_err = utils.validate_prompt(
            str(converted), meta.get("placeholders") or []
        )
        if prompt_err is not None:
            utils.error_print(f"Invalid prompt: {prompt_err}")
            return False
    # Same for the filename template: unvalidated, it surfaces as a broken
    # participant list.
    if setting_name == "SOURCE_FILENAME_PATTERN":
        converted = str(converted).strip()
        pattern_err = utils.validate_source_filename_pattern(converted)
        if pattern_err is not None:
            utils.error_print(f"Invalid pattern: {pattern_err}")
            return False

    setattr(config, setting_name, converted)
    utils.info_print(f"  '{setting_name}' set to {converted!r}")
    return True


# ---- Browse mode ----


_NOOP = "\x00_noop"


def _read_browse_key() -> str:
    """Read an arrow key instantly, or a typed line for text commands."""
    prompt = "⌕ "

    if not sys.stdin.isatty():
        return utils.read_user_input(prompt)

    sys.stdout.write(prompt)
    sys.stdout.flush()

    import termios
    import tty

    fd = sys.stdin.fileno()
    old_settings = termios.tcgetattr(fd)
    try:
        tty.setraw(fd)
        ch = sys.stdin.read(1)

        if ch == "\x1b":
            seq = sys.stdin.read(2)
            sys.stdout.write("\r\n")
            if len(seq) == 2 and seq[0] == "[":
                if seq[1] == "A":
                    return "up"
                if seq[1] == "B":
                    return "down"
            return _NOOP

        if ch in ("\r", "\n"):
            sys.stdout.write("\r\n")
            return ""

        if ch == "\x03":
            sys.stdout.write("\r\n")
            raise KeyboardInterrupt

        if ch == "\x04":
            sys.stdout.write("\r\n")
            raise EOFError

    finally:
        termios.tcsetattr(fd, termios.TCSADRAIN, old_settings)

    # Printable character: echo it and read the rest as a normal line
    sys.stdout.write(ch)
    sys.stdout.flush()
    rest = input()
    full_line = ch + rest

    value = full_line.strip()
    if not value:
        return value
    utils.check_navigation_keywords(value)
    return value


def browse_spreadsheet(sheet: Any, *, process_fn=None) -> None:
    """Interactive browse mode for viewing spreadsheet rows line by line.

    Allows users to navigate through the spreadsheet to inspect issues
    before generating clips. Shows row number, category, description,
    and participant/group timestamps for each row.

    When process_fn is provided, users can generate clips/screenshots/GIFs
    directly from browse by typing selectors (line numbers, ranges, cells,
    participants, quoted categories).

    Args:
        sheet: Worksheet object (gspread or Excel adapter).
        process_fn: Optional callback (clips_list, output_format) -> (outputs_generated, artifacts).
    """

    # Build the context once; display and generate share it.
    ctx = (
        utils.run_with_spinner(
            "Loading spreadsheet...", lambda: spreadsheet.build_sheet_context(sheet)
        )
        if utils.use_progress()
        else spreadsheet.build_sheet_context(sheet)
    )
    if ctx is None:
        return

    id_cell = ctx.id_cell
    observation_cell = ctx.observation_cell
    category_cell = ctx.category_cell
    sheet_data = ctx.sheet_data
    header_row = ctx.header_row
    num_participants = ctx.num_participants

    # Row indices are 0-based into sheet_data; data starts below the Observation header.
    first_data_row = observation_cell.row
    last_data_row = len(sheet_data) - 1
    total_data_rows = last_data_row - first_data_row + 1

    current_row = first_data_row
    output_format = "clip"

    # Participant column headers for display (id_cell.col is 1-based)
    participant_headers = []
    for col_idx in range(id_cell.col, id_cell.col + num_participants):
        if col_idx < len(header_row):
            participant_headers.append(header_row[col_idx])

    utils.print_mode_heading("Browse mode", "mode.browse")
    utils.info_print(
        f"Total data rows: {total_data_rows} (rows {first_data_row + 1} to {last_data_row + 1})"
    )
    utils.info_print(f"Participants: {', '.join(participant_headers)}")

    def display_rows(start_row, num_rows):
        """Display num_rows starting from start_row (0-indexed into sheet_data)."""
        category_col = category_cell.col - 1
        desc_col = observation_cell.col - 1

        rows_data: list[utils.BrowseRow] = []
        for i in range(num_rows):
            row_idx = start_row + i
            if row_idx > last_data_row:
                break

            row_data = sheet_data[row_idx]
            row_num = row_idx + 1

            category = row_data[category_col] if category_col < len(row_data) else ""
            description = row_data[desc_col] if desc_col < len(row_data) else ""

            timestamps = {}
            for j, participant_id in enumerate(participant_headers):
                col_idx = id_cell.col + j
                if col_idx < len(row_data):
                    timestamp_value = row_data[col_idx]
                    if timestamp_value and timestamp_value.strip():
                        timestamps[participant_id] = timestamp_value.replace(
                            "\n", ", "
                        ).replace("\r", "")

            rows_data.append(
                {
                    "row_num": row_num,
                    "category": category or "(empty)",
                    "description": description or "(empty)",
                    "timestamps": timestamps,
                }
            )

        if utils._use_rich():
            table = utils.create_browse_table(rows_data, participant_headers)
            if table and utils.console is not None:
                utils.console.print(table)
        else:
            output = utils.format_browse_rows_plain(rows_data, participant_headers)
            print(output)

        displayed_end = min(start_row + num_rows, last_data_row + 1)
        utils.info_print(
            f"Showing rows {start_row + 1}-{displayed_end} of {last_data_row + 1}"
        )

    def _print_search_bar_top():
        w = max(40, min(shutil.get_terminal_size().columns - 2, 80))
        control_label = "\u2191/\u2193 or Enter to navigate, pageup/pu, pagedown/pd, jump/j <row>, open/o, quit/q \u2014 or type to search"
        if process_fn is not None:
            format_indicator = output_format.upper()
            generate_label = (
                f'Generate: lines, ranges, P01.11, P01, "Category"'
                f" | Format: screen, gif, clip  [{format_indicator}]"
            )
            control_label = f"{control_label}\n{generate_label}"
        label = " Search or command "
        bar = "\u2500" * (w - 2 - len(label))
        top = f"{control_label}\n\n\u2500{label}{bar}\u2500"
        if utils._use_rich() and utils.console is not None:
            utils.console.print(f"[dim]{top}[/dim]")
        else:
            print(top)

    def _search_rows(query, *, fuzzy=False):
        query_lower = query.lower()
        matches = []
        cat_col = category_cell.col - 1
        desc_col_idx = observation_cell.col - 1

        if fuzzy:
            from difflib import SequenceMatcher

            query_words = query_lower.split()

        for row_idx in range(first_data_row, last_data_row + 1):
            row_data = sheet_data[row_idx]
            desc = row_data[desc_col_idx] if desc_col_idx < len(row_data) else ""
            cat = row_data[cat_col] if cat_col < len(row_data) else ""

            if not fuzzy:
                if query_lower in desc.lower():
                    matches.append(row_idx)
                    continue
                if query_lower in cat.lower():
                    matches.append(row_idx)
                    continue
                for j in range(num_participants):
                    col_idx = id_cell.col + j
                    if col_idx < len(row_data):
                        cell_val = row_data[col_idx]
                        if cell_val and query_lower in cell_val.lower():
                            matches.append(row_idx)
                            break
            else:
                text_words = (desc + " " + cat).lower().split()
                if text_words and all(
                    any(
                        SequenceMatcher(None, qw, tw).ratio() >= 0.75
                        for tw in text_words
                    )
                    for qw in query_words
                ):
                    matches.append(row_idx)

        return matches

    # Initial display
    display_rows(current_row, config.BROWSE_LINES_TO_DISPLAY)

    def _handle_navigation(cmd: str, cur: int) -> tuple[bool, int]:
        """Handle navigation commands: up/down/page/jump/open/format switch.

        Returns (handled, new_current_row).
        """
        nonlocal output_format
        if cmd in ("up", "u"):
            if cur > first_data_row:
                cur = max(first_data_row, cur - config.BROWSE_LINES_TO_SCROLL)
                display_rows(cur, config.BROWSE_LINES_TO_DISPLAY)
            else:
                utils.info_print("Already at the first row.")
            return True, cur
        if cmd in ("down", "d", ""):
            if cur < last_data_row:
                cur = min(last_data_row, cur + config.BROWSE_LINES_TO_SCROLL)
                display_rows(cur, config.BROWSE_LINES_TO_DISPLAY)
            else:
                utils.info_print("Already at the last row.")
            return True, cur
        if cmd in ("pageup", "pu"):
            new_row = max(first_data_row, cur - config.BROWSE_LINES_TO_DISPLAY)
            if new_row != cur:
                cur = new_row
                display_rows(cur, config.BROWSE_LINES_TO_DISPLAY)
            else:
                utils.info_print("Already at the first row.")
            return True, cur
        if cmd in ("pagedown", "pd"):
            new_row = min(last_data_row, cur + config.BROWSE_LINES_TO_DISPLAY)
            if new_row != cur:
                cur = new_row
                display_rows(cur, config.BROWSE_LINES_TO_DISPLAY)
            else:
                utils.info_print("Already at the last row.")
            return True, cur
        if cmd.startswith(("jump ", "j ")):
            try:
                parts = cmd.split()
                if len(parts) >= 2:
                    target_row = int(parts[1]) - 1
                    if target_row < first_data_row:
                        utils.info_print(
                            f"Row number must be at least {first_data_row + 1}."
                        )
                    elif target_row > last_data_row:
                        utils.info_print(
                            f"Row number must be at most {last_data_row + 1}."
                        )
                    else:
                        cur = target_row
                        display_rows(cur, config.BROWSE_LINES_TO_DISPLAY)
                else:
                    utils.info_print("Usage: jump <row_number> or j <row_number>")
            except ValueError:
                utils.info_print(
                    "Invalid row number. Usage: jump <row_number> or j <row_number>"
                )
            return True, cur
        if cmd in ("open", "o"):
            spreadsheet_url = getattr(getattr(sheet, "spreadsheet", None), "url", None)
            if not spreadsheet_url:
                utils.info_print(
                    "Opening in browser is not available for local Excel files."
                )
            else:
                try:
                    utils.info_print(
                        f"Opening spreadsheet in browser: {sheet.spreadsheet.title}"
                    )
                    webbrowser.open(spreadsheet_url)
                    utils.info_print("Spreadsheet opened in your default browser.")
                except OSError as e:
                    utils.error_print("Could not open browser.", [f"Error: {e}"])
            return True, cur
        if cmd in ("screen", "sc"):
            output_format = "screen"
            utils.info_print("Switched to screenshot mode.")
            return True, cur
        if cmd == "gif":
            output_format = "gif"
            utils.info_print("Switched to GIF mode.")
            return True, cur
        if cmd == "clip":
            output_format = "clip"
            utils.info_print("Switched to clip mode.")
            return True, cur
        return False, cur

    def _handle_selector_or_search(raw: str, cmd: str, cur: int) -> int:
        """Try selector-based generation, then fall back to search.

        Returns new current_row.
        """
        if process_fn is not None:
            parsed = spreadsheet.parse_reel_input(raw)
            selectors = spreadsheet.clip_selector_names(parsed)
            # "password" parses as a participant; no such column means search.
            if selectors == ["participants"] and not any(
                spreadsheet.find_participant_column(header_row, id_cell, pid)
                is not None
                for pid in parsed["participants"]
            ):
                selectors = []
            if selectors:
                if parsed.get("chronologic"):
                    utils.info_print(
                        "Chronologic selector is not supported in browse mode."
                    )
                else:
                    clips = spreadsheet.generate_list(
                        sheet, "reel", ctx=ctx, reel_input=raw
                    )
                    if clips:
                        format_label = {
                            "clip": "clip(s)",
                            "screen": "screenshot(s)",
                            "gif": "GIF(s)",
                        }.get(output_format, "file(s)")
                        utils.info_print(f"Generating {len(clips)} {format_label}...")
                        outputs_generated, _ = process_fn(clips, output_format)
                        utils.info_print(
                            f"Done! Generated {outputs_generated} {format_label}."
                        )
                    else:
                        utils.info_print("No clips found for the given selectors.")
                return cur

        # Treat unrecognized input as a search query
        matches = _search_rows(cmd)
        if not matches:
            matches = _search_rows(cmd, fuzzy=True)
            if matches:
                utils.info_print(
                    f"No exact matches for '{cmd}'. Showing approximate matches:"
                )
        if matches:
            match_row_nums = [str(m + 1) for m in matches]
            if len(match_row_nums) > 20:
                shown = ", ".join(match_row_nums[:20])
                extra = len(match_row_nums) - 20
                utils.info_print(
                    f"Found {len(matches)} matching row(s): {shown} \u2026 and {extra} more"
                )
            else:
                utils.info_print(
                    f"Found {len(matches)} matching row(s): {', '.join(match_row_nums)}"
                )
            cur = matches[0]
            display_rows(cur, config.BROWSE_LINES_TO_DISPLAY)
        else:
            utils.info_print(f"No rows matching '{cmd}'.")
        return cur

    # Navigation loop
    while True:
        print()  # blank line before search bar
        _print_search_bar_top()
        raw_input = _read_browse_key().strip()
        user_input = raw_input.lower()

        if user_input == _NOOP:
            continue
        if user_input in ("quit", "q"):
            utils.info_print("Exiting browse mode.")
            break

        handled, current_row = _handle_navigation(user_input, current_row)
        if handled:
            continue

        current_row = _handle_selector_or_search(raw_input, user_input, current_row)
