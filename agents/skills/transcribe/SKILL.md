# clipgen-transcribe — Transcription and thinking agent workflow

## Step 1: Transcribe source videos

```
uv run clipgen.py --transcribe-sources [--participants P01,P03] -i INPUT_DIR -o OUTPUT_DIR
```

Omit `--participants` to transcribe all participants. Needs a spreadsheet (`-s`), which supplies the participant list. Transcripts are stored in the `transcripts` section of `clipgen.json`; no transcript files are written.

Options go through `--set KEY=VALUE` (repeatable; `--set help` lists every key):
- `--set TRANSCRIBE_MODEL=tiny|base|small|medium|large-v3` (default: `base`)
- `--set TRANSCRIBE_VAD_THRESHOLD=0` — disable Silero VAD (**on by default**, threshold `0.2`; VAD skips long silence on recordings that are mostly quiet, which is the common UX-research case)
- `--set TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD=SEC` — enable hallucination silence skip when SEC > 0 (enables word timestamps; slower)
- `--set TRANSCRIBE_SPEAKERS=4` — label each line by detected speaker, telling apart up to 4 (2–8; `0` is off; bundled WeSpeaker model, no download)

Transcription quality knobs (`TRANSCRIBE_BEAM_SIZE`, `TRANSCRIBE_VAD_THRESHOLD` (`0` = off) + its recall-safe tuning `TRANSCRIBE_VAD_SPEECH_PAD_MS`/`TRANSCRIBE_VAD_MIN_SILENCE_MS`, no-speech / log-probability / compression-ratio thresholds, hallucination silence threshold, condition-on-previous-text) live in `config.py` and are exposed in Studio under **Transcription → Transcription quality**. If VAD ever drops real words, lower `TRANSCRIBE_VAD_THRESHOLD` (e.g. `0.1`, above `0`, which turns VAD off) or raise `TRANSCRIBE_VAD_SPEECH_PAD_MS` rather than turning VAD off. Set `TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD` to `0` to disable silence-based hallucination skip. `TRANSCRIBE_CPU_THREADS` (Studio: **Transcription**) sets CTranslate2 CPU threads; `0` = auto (performance cores on Apple Silicon, else all cores). `TRANSCRIBE_PARALLEL_JOBS` sets how many participants the Transcripts worker runs at once; `0` = auto. `TRANSCRIBE_DEVICE` `auto` runs Whisper on the Mac GPU (CTranslate2's Metal backend) on Apple Silicon, falling back to the CPU if it fails to load. Lines that Whisper ends mid-sentence are merged with the next and re-split at sentence ends (`transcripts._line_mender`).

Speakers: `TRANSCRIBE_SPEAKERS` (Studio: **Transcription → Speakers → Label speakers**: Off, or Up to 2–8) sets the default and the speaker cap; each participant pill's **Speakers** switch overrides it and persists on the manifest entry. Switching it on for an already-transcribed participant runs the pass without re-transcribing; the **Speakers** agent row re-runs it (new cluster ids are matched onto the old ones, so renames and per-line fixes survive); switching it off strips every label. Click a chip to rename ("Moderator"; the arrow restores the default) or to move that one line to another speaker (or a new one); names flow into `.md`/`.srt` prefixes, `<v>` VTT voice tags, the summary/citations prompts, search results, and `--export`. The Workflows **Transcribe** node has a matching `speakers` param (default / on / off).

Redact: `TRANSCRIBE_REDACT` (Studio: **Transcription → Redaction**, off by default) sets the default; the **Redact** tab (beside Summary and Friction) switches it per participant and persists on the manifest entry; the tab lists every placeholder with its label, surface, count and lowest confidence; a click jumps to the line and the undo arrow restores that surface everywhere (redact it again from the same row). Clicking a chip in the transcript opens the tab. The pass needs the Redact model (Desert Ant Labs, ~25 MB), downloadable from the tab or the settings group; until then the switch is disabled and `PUT api/redact/<pid>` answers 409 `model_missing`. Detected names, contacts, addresses and ids show as `[GIVEN_NAME_1]`-style chips in the page (hover for label and confidence), and the placeholders flow into VTT/SRT/Markdown, search, marks, `--export`, and the summary/citations/friction/report prompts. The text itself is never rewritten: switching off restores it. While redaction is on, text the pass has not checked is never written: clips and reels are cut without it, `--export` and the viewer leave it out, and transcribing refuses when the model is missing or AI is off. A Workflows node fails instead. Command-line runs follow the saved setting; `--set TRANSCRIBE_REDACT=false` turns it off for one run. `TRANSCRIBE_REDACT_MIN_SCORE` is the confidence floor; `TRANSCRIBE_REDACT_ORG` also tags organisation names. Editing a line while redaction is on is refused (turn it off first).

## Step 2: Generate clips with transcripts

Add `--transcribe [md|srt|vtt]` to any generation command. Each clip gets a transcript file beside it in that format (default `md`; Settings calls it **Clip transcripts**):

```
uv run clipgen.py -b --transcribe -s "Study" -i INPUT_DIR -o OUTPUT_DIR
```

## Step 3: Launch transcript workspace

```
uv run clipgen.py --open transcripts -i INPUT_DIR -o OUTPUT_DIR
```

UI at `http://127.0.0.1:8089/transcripts/`

## Step 4: Run thinking agents (requires the local AI server)

`--analyze KINDS` runs the agents named, in dependency order, over every transcribed
participant or the `--participants` list. Kinds: `summary` (paragraph + bullets),
`citations` and `friction` (both need a summary) and `report` (summary only on the CLI,
since sheet observations reach it through the server):
```
uv run clipgen.py --analyze summary,citations [--participants P01,P03] -i INPUT_DIR -o OUTPUT_DIR
```

To use a specific AI model: `--set LLM_SUMMARY_MODEL=MODEL` (a Hugging Face `user/repo:QUANT` ref or a
GGUF stem). Settings → Models lists downloaded models beside `llm_client.SUGGESTED_MODELS`;
drag one onto the Summary, Friction or Report tile (or click a tile, then a model). The Friction and Report tiles follow Summary and sit under **Advanced** until one gets its own model. An
undownloaded pick starts its download, and the Transcripts gate fetches one on first use.

Friction detection (depends on `summary`; surfaces moments of likely interest):
- A deterministic scorer (`friction.py`) flags hesitation / confusion / frustration /
  surprise / self-correction / help-seeking per segment; a local LLM then refines the
  top candidates into ~5 "moments".
- Off by default. Add `friction` to `LLM_AUTO_RUN` to run it after each summary
  (Settings → **Summaries → Automatic runs**). Friction uses the same
  model as summaries/citations (`LLM_SUMMARY_MODEL`); set `LLM_FRICTION_MODEL` (the
  Friction tile in Settings → Models) only to pin friction to a different model
  (blank = follow the summary model).
- Run it headlessly with `uv run clipgen.py --analyze friction -i INPUT_DIR -o OUTPUT_DIR`
  (existing results are kept unless `--overwrite` is passed; `--no-input` never replaces them), or from the **Transcripts UI**: the **Friction tab** is a control surface over the
  transcript below it — an `Off / Highlight / Isolate` mode switch, a score histogram whose
  marker is the threshold, category chips, "Mark all matching", and a jump strip of the LLM
  moments (whose rationales render as inline callouts under the segments they quote).
  Highlight tints matching segments and draws the timeline density band; Isolate hides
  everything else. Run/re-run/stop also live in the participant pill dropdown.
- Results persist to the `transcripts` section of `clipgen.json` under each participant's `friction` field
  and flow into `--export` (`clipgen_export_friction_moments.*` / `_friction_segments.*`).

## Step 5: Cut clips from transcript segments or marks

Turn transcript segments into video clips, no UI required:

```
uv run clipgen.py --transcript-clips [filters] [--cluster-gap N] [--pad N[,N]] -i INPUT_DIR -o OUTPUT_DIR
```

Filters (all optional, comma-separated where listed):
- `--participants P01,P02` — restrict to specific participants
- `--transcript-clips-mark insight,action` — only segments tagged with these mark categories (set via the Transcripts UI)
- `--transcript-clips-text "checkout"` — case-insensitive substring on segment text

Clustering & padding (defaults shown): same as `--ss-clips`:
`--cluster-gap 5.0`, `--pad 5`, `--max-clip-duration 0`.

Examples:

```
# Clips for every segment marked as an "insight"
uv run clipgen.py --transcript-clips --transcript-clips-mark insight -i INPUT -o OUTPUT

# Text-search clips
uv run clipgen.py --transcript-clips --transcript-clips-text "checkout flow" -i INPUT -o OUTPUT

# One clip per segment, no clustering
uv run clipgen.py --transcript-clips --participants P01 --cluster-gap 0 -i INPUT -o OUTPUT
```

When a mark filter is set, the clip's category is `mark-{category}`; otherwise `transcript`. Clips are appended to the `clips` section of `clipgen.json`.

## Step 6: Batch-mark segments by text term

Mark every transcript segment whose text contains a term, same effect as the Transcripts UI's search box + "Mark all results" button, but headless:

```
uv run clipgen.py --transcript-mark TERM --transcript-mark-category CAT [filters] -i INPUT_DIR -o OUTPUT_DIR
```

Required:
- `--transcript-mark "checkout flow"` — word or phrase to find (quote multi-word terms). Case-insensitive substring match against corrected segment text.
- `--transcript-mark-category insight` — a category key from Settings → Transcription → Marks, custom ones included. The built-in keys are `pain_point`, `delight`, `quote`, `insight`, `task`, `bookmark` and `friction`; an unknown key prints the valid list.

Optional:
- `--participants P01,P02` — restrict to specific participants. Omit to mark across all transcripts.
- `--transcript-mark-label "follow up"` — label written onto every created/updated mark.

Existing marks on matching segments are updated in place (category and, if given, label). Non-matching segments' marks are untouched. The created marks live in the `transcripts` section of `clipgen.json` and are immediately consumable by `--transcript-clips --transcript-clips-mark CAT`.

Example:

```
# Mark every "checkout" mention as an insight, then cut clips for them
uv run clipgen.py --transcript-mark checkout --transcript-mark-category insight -i IN -o OUT
uv run clipgen.py --transcript-clips --transcript-clips-mark insight -i IN -o OUT
```

## Notes

- `config.DEBUGGING = True` returns stub transcripts without loading the Whisper model, useful for development
- Thinking agent results are stored in the `transcripts` section of `clipgen.json` under each participant's entry
- Agents run in dependency order: both `citations` and `friction` depend on `summary` being populated first (friction runs after summary even when citations is disabled)
- With redaction on, the automatic chain starts after that participant's Redact pass. A failed or stopped pass starts no summary, and running one by hand is refused until Redact has checked the transcript. The agents then read the redacted text, so results hold placeholders until run again
- `llama-server` must be installed (brew or bundled); clipgen auto-starts it on demand
