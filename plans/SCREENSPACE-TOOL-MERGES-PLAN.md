# Screenspace tool merges

**Status:** Proposed, for discussion. Nothing here is built.

Screenspace shows 14 tool tabs (13 tools plus Multitool). Several pairs share one engine and differ in a single scoring step. Merging them into tools with a mode parameter would cut the tab count while keeping what each tool does today.

## Candidates

Ranked by overlap against risk.

| # | Merge → new tool | Evidence of overlap | New or changed params | Risk |
|---|---|---|---|---|
| 1 | **Text + Numbers → Text** | Both run `_run_ocr_scan` (`screenspace_scans.py`). `_cached_ocr` already shares readings between them (`screenspace_tools.py`). Identical `_OCR_PARAMS`, 2 s default interval and consecutive buffer. Only the scorer differs (`_score_text_readings` vs `_score_numbers_readings`). | `match: "words" \| "number"`. Number mode shows operator, target, range and whole-numbers-only. | Low. Nothing is lost. |
| 2 | **Template + Shape → Image** | Same reference capture row (`renderRefCaptureRow`), same `_box_match_callback`, same `_MATCH_RANGE_PARAMS`, full-frame search scoped by the region window, same heatmap path in the worker. | `match_by: "pixels" \| "outline"`. The threshold default follows the mode (0.70 / 0.55). Pixels keeps one scale; Outline keeps the scale ladder. `template_image` / `shape_image` become `reference_image`. Two heatmap settings become one. | Low to medium. |
| 3 | **Similarity + Scene → Screen** | Both compare the region against captured reference frames. Similarity uses one reference and SSIM behind a pHash prefilter; Scene uses N named references and an HSV fingerprint. | A reference list of 1..N (a name is optional for one reference) and `strictness: "exact"` (SSIM) or `"loose"` (fingerprint). Results become `{timestamp, scene_name, score}` for both. Similarity also starts honouring shaped regions; today it is in `SCREENSPACE_MASK_FALLBACK_TOOLS`. | Medium. SSIM cost grows with N references, and Similarity's score-sorted output becomes time-ordered. |
| 4 | **Change + Flow + Inactivity → Activity** | All three compare a frame with the one before it (`needs_prev_frame`; `screenspace_server.py` lists them together). Inactivity's help text calls it the opposite of Change. | `measure: "pixels" \| "motion"` and `fire_when: "changes" \| "still"` with `min_duration`. Stillness would use the chosen measure (changed share below X % for at least N s) instead of raw pHash bits, which gives a readable unit and respects shaped regions. | Medium to high. Stillness results shift and the default needs retuning on real recordings. |
| — | **Boundary** | Uses Scene's fingerprint and already groups periods into "Scene A/B", but it is full-frame, scan-only, navigational and has its own top-nav quick action. | None. It keeps its own tab, labelled "Screen changes". | — |

Not merged:

- **Color** already has two modes (average and presence).
- **Attention** is a full-frame saliency model with heatmap output; nothing else overlaps.
- **Timelapse** makes a media file, not events. It could later move out of the tool list into a region or results action.
- **Multitool** chains the others.

## Outcome

14 tabs become 9: Multitool, Color, Text, Image, Screen, Activity, Screen changes, Attention, Timelapse. Multitool steps keep working because each merged tool's `check_frame` dispatches on its mode.

## Per-merge checklist

Each merge is one commit. The new `AnalysisTool` dispatches to the existing `scan_*` functions, which stay standalone so test monkeypatches still apply. Then follow [agents/skills/new-screenspace-tool/SKILL.md](../agents/skills/new-screenspace-tool/SKILL.md) and update every parallel registry:

- Python: `_extract_confidence`, `_EVENT_METADATA_KEYS`, `describe_task`, `_DISPATCHABLE_SCAN_FNS`, the `SCREENSPACE_GENERATE_*_HEATMAP` toggles, `SCREENSPACE_MASK_FALLBACK_TOOLS`, the worker and server type lists, `screenspace_preview.py`, `cli_args.py` / `cli_screenspace.py`, `workflows_catalog.py` / `workflows.py`, and `viewer.py` colours and icons.
- Frontend: `tokens.css` task colours, `CAL_AXIS`, `readoutPairs`, the results, timeline and tasks branches, `TOOL_CATEGORIES`, `TOOL_INFO`, icons, the multitool step renderers, and the `utils.js` type list.
- Tests for each mode against the old tool's behaviour.

## Open questions

1. **Stillness metric.** Re-basing Inactivity on the changed-pixel share needs a default tuned against old Inactivity output on real recordings.
2. **Similarity ordering.** Similarity returns results sorted by score. Does anything rely on that, or is time order fine?
3. **Old tasks.** Under the no-compatibility rule, tasks saved with a removed type (`numbers`, `shape`, `similarity`, `flow`, `inactivity`) drop out of existing `clipgen.json` files. Is that acceptable, or should the merges wait for a natural reset point?
4. **Order.** Text and Image are low risk and could ship first. Screen and Activity could follow once the questions above are settled.
