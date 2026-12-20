# clipgen-screenspace — Screenspace analysis workflow

## Launch the UI

```
uv run clipgen.py --open screenspace -i INPUT_DIR -o OUTPUT_DIR
```

UI available at `http://127.0.0.1:8089/screenspace/`

## Headless CLI analysis

Run analysis tasks without the UI:

```
uv run clipgen.py --ss-task TYPE PARTICIPANT [REGION] [options] -i INPUT_DIR -o OUTPUT_DIR
```

REGION is optional: omit it (or pass `full_frame`) to scan the whole frame. Pass `-i`/`-o` as
absolute paths; relative ones resolve against the repo root.

### Available task types

| Type | What it measures |
|------|-----------------|
| `color` | Presence/prevalence of a target color |
| `change` | Frame-to-frame pixel change (motion) |
| `similarity` | Visual similarity to a reference frame |
| `text` | OCR: detect or match text in region |
| `numbers` | Extract numeric values from region |
| `timelapse` | Generate a timelapse of the region |
| `template` | Match a template image within region |
| `shape` | Match a reference shape across scales |
| `flow` | Optical flow / movement direction |
| `inactivity` | Detect periods of no change |
| `scene` | Classify frames by similarity to one or more reference scenes |
| `attention` | Full-frame attention peaks and shifts |
| `multitool` | Chain several tools (temporal AND/NOT with offset windows), re-run only, see below |

### Tool-specific parameters

- **color**: `--ss-target-color "#RRGGBB" --ss-tolerance H,S,V` (both required); `--ss-color-mode presence --ss-min-area PERCENT` matches the color anywhere in the region
- **change**, **inactivity**: `--ss-threshold FLOAT` (required)
- **flow**: `--ss-threshold FLOAT` (required; the magnitude threshold)
- **similarity**: `--ss-reference-timestamp SECONDS --ss-threshold FLOAT` (both required)
- **text**: `--ss-text "needle"` (required), optional `--ss-fuzzy-threshold FLOAT`
- **numbers**: `--ss-operator eq|gt|lt|gte|lte --ss-target-value N`, or `--ss-operator range --ss-range-min N --ss-range-max N`
- **template**: `--ss-reference-timestamp SECONDS --ss-threshold FLOAT` (both required); the reference is cropped from the region at that time
- **shape**: `--ss-reference-timestamp SECONDS` (required), optional `--ss-threshold`, `--ss-scale-min/-max/-steps`, `--ss-scale-y-min/-max/-steps`
- **template**, **shape**: `--ss-min-matches N --ss-max-matches N` keep only frames whose match count is in range (max `0` = no limit)
- **timelapse**: `--ss-speedup FACTOR` (required), optional `--ss-output-format mp4|gif`
- **attention**: optional `--ss-threshold FLOAT` (shift distance)
- **any tool**: `--ss-interval SECONDS`, `--ss-span START-END` (seconds or M:SS; either side may be blank, and an open start needs `=`: `--ss-span=-1:30`), `--ss-event-label STR`
- **scene**: `--ss-scene-ref NAME:TIMESTAMP[:THRESHOLD]` (repeatable; TIMESTAMP in seconds, NAME has no `:`). Each reference frame is cropped from the region at TIMESTAMP. Optional per-scene THRESHOLD overrides `--ss-threshold`.

```
uv run clipgen.py --ss-task scene P01 myregion \
    --ss-scene-ref menu:12.5 --ss-scene-ref game:30:0.8 -i INPUT -o OUTPUT
```

### Re-run a saved task (multitool, scene, any type)

Multitool chains and complex scene setups are easiest to build in the `--open screenspace`
UI. Once saved to the manifest, re-run any task headlessly by id. Reference frames are
re-extracted from the source video:

```
uv run clipgen.py --ss-list tasks -i INPUT -o OUTPUT      # find the task id
uv run clipgen.py --ss-run-task ss_abcd1234 -i INPUT -o OUTPUT
```

Re-run creates a fresh task run (new id; the original is preserved). The one case that
can't be re-run is a step built from an **uploaded** template image (no timestamp was
saved to re-extract from). The CLI reports this and exits.

### List operations

```
uv run clipgen.py --ss-list regions -i INPUT_DIR           # show defined regions
uv run clipgen.py --ss-list tasks -i INPUT_DIR             # all tasks
uv run clipgen.py --ss-list tasks:completed -i INPUT_DIR   # filter by status
uv run clipgen.py --ss-list stashes -i INPUT_DIR           # saved region stashes
```

## Cut clips from events

Turn the events you generated above into video clips, no UI required:

```
uv run clipgen.py --ss-clips [filters] [--cluster-gap N] [--pad N[,N]] -i INPUT_DIR -o OUTPUT_DIR
```

Filters (all optional, comma-separated where listed):
- `--ss-clips-detector change,color` — restrict to specific tool types
- `--ss-clips-region dialog,header` — restrict to specific regions
- `--participants P01,P02` — restrict to specific participants
- `--ss-clips-min-confidence 0.8` — drop low-confidence events
- `--ss-clips-event-type "login"` — case-insensitive substring on `event_type`

Clustering & padding (defaults shown):
- `--cluster-gap 5.0` — merge events within N seconds into one clip; `0` = one clip per event
- `--pad 5` — pad each cluster's start and end by 5 seconds; `--pad 2,8` pads 2 before, 8 after
- `--max-clip-duration 0` — when `>0`, split clusters longer than N seconds

Examples:

```
# Cluster all change events into clips with default 5s gap and 5s pad
uv run clipgen.py --ss-clips --ss-clips-detector change -i INPUT -o OUTPUT

# One clip per event, no clustering
uv run clipgen.py --ss-clips --ss-clips-detector change --cluster-gap 0 -i INPUT -o OUTPUT

# High-confidence dialog events for one participant
uv run clipgen.py --ss-clips --ss-clips-region dialog --participants P01 \
    --ss-clips-min-confidence 0.8 -i INPUT -o OUTPUT
```

Generated clips are appended to the `clips` section of `clipgen.json` (synthetic artifact ids using negative cell rows so they never collide with spreadsheet-derived clips). Reruns with the same filters update existing entries idempotently.

## Export results

```
uv run clipgen.py --export -i INPUT_DIR -o OUTPUT_DIR
```

Writes `clipgen_export_<surface>.json` and `.csv` to the output directory, one pair per surface with records: `screenspace_events`, `screenspace_pins`, `transcripts`, `friction_moments`, `friction_segments`. Excluded events are left out.

## Notes

- A named REGION must already exist, as an active region or inside a stash; the CLI cannot create or edit regions
- The CLI prints a result count only. Read events from `clipgen.json` (`screenspace.events`) or `--export`
- Every run appends events and none are removed. Give each attempt its own `--ss-event-label` and filter on it (`--ss-clips-event-type`) or on `task_id`
- Do not run `--ss-task` against an output directory a running server has open: the server overwrites the CLI's manifest write. Scan through the server instead: [agent](../agent/SKILL.md) (`start_scan`)
- Task statuses: `queued`, `running`, `completed`, `failed`, `cancelled`, `paused`
- Results are persisted in the `screenspace` section of `clipgen.json` in the output directory
