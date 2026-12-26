"""Interactive prompt helpers for clipgen.

All user-facing interactive prompts (line selection, range selection, cell
selection, participant selection, category selection, batch/keyword confirmation,
and the settings grid) live here. Generation functions in
spreadsheet.py are kept pure: they take resolved parameters and return clip
records, never prompting the user.

Each prompt function takes a SheetContext for data preview and returns the
resolved parameters (or None if the user cancels / enters invalid input and
the caller should re-prompt or abort).
"""

from collections.abc import Callable

import config
import settings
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
        if utils.use_styling() and style:
            utils.style_print(f"  {index}. {display}", style)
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

    if utils.use_styling():
        utils.print_table(
            [
                {"name": "#", "justify": "right", "style": "bold", "width": 3},
                {"name": "Setting", "style": "yellow", "min_width": 12},
                {"name": "Value", "style": "green", "min_width": 6},
                {"name": "Description", "max_width": 60, "overflow": "fold"},
            ],
            [
                [str(i), name, str(getattr(config, name, "?")), descriptions[name]]
                for i, name in enumerate(settings_list, 1)
            ],
            striped=False,
        )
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

    ok, converted, error = settings.parse_text(setting_name, new_raw)
    if not ok:
        utils.error_print(str(error))
        return False

    # Pinned like a flag, so a Studio launch this run keeps it over saved settings.
    settings.pin(setting_name, converted)
    utils.info_print(f"  '{setting_name}' set to {converted!r}")
    return True
