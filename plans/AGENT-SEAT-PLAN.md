# Agent seat: let agents drive clipgen like a researcher does

> **2026-12-20:** the single 8192-token window is gone. Each model now gets its own `ctx-size` through the router's preset INI (`llm_client.planned_context`: 2B 16k; 4B, 9B and Gemma 32k, stepped down to fit the machine; 8192 for hand-added models), and the loop's budgets scale with it (`agent_loop.budgets`). The 8192 figures below record what was built and measured at the time; the schema tests still require the core tool set to fit 8192.

## Context

Target scenario: an agent runs a Screenspace visual query, inspects a frame, refines params or region, reruns, then supports the finding with transcript quotes and sheet observations for the same time range, and leaves marks and clips.

Today this half-works, and only for an agent that reads the source first:

- **HTTP**: the loop works against a running server, but there is no param schema, no API index, no headless launch (`webbrowser.open` at `server.py:5240` is unconditional), and the sheet route returns raw cell strings.
- **CLI**: `--ss-task` runs scans, but nothing prints JSON, exit codes are mostly 0, regions/readouts/transcript search/sheet rows are unreachable, and a CLI write to a live server's output dir is overwritten by the server's next persist.
- **In-app**: every thinking agent is one prompt and one parse. `llm_client.generate` sends no `tools`.
- **Joins**: visual hit ↔ transcript line ↔ sheet row exists only in browser JS (`transcripts.js:177-319`, `overview-convergence.js:182`).
- **Provenance**: no record says who created a task, region, mark or clip.

Outcome: one tool registry inside the server process, reached three ways by external agents (HTTP, CLI JSON, MCP stdio) and later by an in-app loop on the local model. Agent-made records are tagged and visible.

## Decisions (maintainer, 2026-12-15)

| Question | Pick |
| --- | --- |
| Seats | Both; external first, in-app on the same registry |
| Transports | Self-describing HTTP, `--agent` CLI client, `--mcp` stdio adapter |
| Where tools run | Inside the server process, calling the functions the routes call. The blueprints hold in-memory manifests, so no second writer process |
| No server running | `--agent` exits 3 with a JSON hint. `--mcp` attaches to a live server for the project, else hosts one in-process. No auto-spawn |
| MCP library | Hand-rolled stdio JSON-RPC (`initialize`, `ping`, `tools/list`, `tools/call`). The `mcp` SDK would add pydantic-core, anyio, httpx, starlette to the frozen bundle |
| Launch | `--serve` (headless, defaults to Studio) and `--port` (fails if busy) |
| Discovery | Each server writes `<config_dir>/servers/<port>.json` `{pid, port, started_at, token?}`; liveness and dirs come from `GET /api/status` |
| Consent and auth | `AGENT_ACCESS_ENABLED` setting, implied on by `--serve`/`--mcp`. On creates a bearer token in the server record; `/agent/api/*` requires it |
| Actor tag | `created_by: "agent:<name>"`; absent means human. Name from MCP `clientInfo.name` or `X-Clipgen-Actor`, sanitized |
| Write parity | Agents create everything a human can. They never overwrite or delete a record they did not create (marks and regions upsert by key today, so a collision returns `skipped`). Event exclusion is reversible and allowed |
| Param schema | JSON-Schema properties on each `AnalysisTool`, defaults resolved from `config` at serve time. `_SS_DETECTOR_SPECS` stays separate (layering forbids the import); a parity test links them |
| Evidence join | Python, built on the existing reference parsers. Applies convergence offsets; returns native times |
| Privacy | Transcript tools return `redact.entry_texts` output only, never `words`, plus `redacted: bool` per participant. Consent copy states that frames, OCR text and sheet text leave unredacted |
| Activity feed | In-memory ring plus cursor poll, only when access is on. No SSE |
| In-app UI | Overview "Investigate" tab |
| Local model | `start_server` passes `--jinja` and a per-model `ctx-size` preset (8192 at the time; see the note above); `llm_client.chat` handles `delta.tool_calls` |

## Status

| Phase | Status |
| --- | --- |
| P0. Baseline-correct sheet times, skill doc fixes | Done |
| P1. Screenspace param schema | Done |
| P2. Read-only agent surface, `--serve` | Done |
| P3. Write tools and provenance | Done |
| P4. `--agent` CLI and `--mcp` | Done |
| P4b. Agent-written analyses | Done |
| P5. Visibility and consent UI | Done |
| P6. Tool calling in `llm_client` | Done |
| P7. In-app loop and investigations | Done |
| P8. Overview "Investigate" tab | Done |
| P9. Vision for the local model | Done |
| P10. Agents make artifacts; Investigate shows them | Done |
| P11. Local model reads stored analyses; Stop cancels its scans | Done |
| P12. Tool parity: `list_findings`, local cancel and exclude, exclude filters | Done |
| P13. One transcript setting; agent transcriptions get a Redact pass | Done |
| P14. Leaner loop context: short schemas, column results, batched drops, tools by window, `run_analysis` | Done |

### Changed while building

- P14, accuracy: `tests/perf/investigate_bench.py`, ten questions three times each, before → after on the pinned b10588: 9B at 32k 27 → 27 of 30, 2B at 16k 22 → 20, 2B capped to 8k 24 → 22. The 2B's two weakest questions over eight runs each: who had coupon trouble 5 → 4 (16k) and 2 → 2 (8k), cut a clip 2 → 1 and 1 → 0. New-tool questions (read a transcript in order, write an analysis, recall a finding; three runs each): 9B 9 of 9; 2B at 16k 2, 3 and 3; 2B at 8k 0, 3 and 0. At 8k the 2B stops after the first transcript page, and it makes up an earlier decision instead of saying it can't read one; a sterner note and a note beside the question changed nothing. Naming the new tools in `LLM_INVESTIGATE_SYSTEM` cost the 2B correct answers, so the prompt stayed as it was. Twelve large steps on the 9B read 61,000 prompt tokens in 208 s instead of 143,000 in 509 s; after `run_analysis` the loop's prompt was still cached. Schemas with their template: 2932 → 2233 tokens at 8k and 2297 at 16k and 32k, with vision. Not checked: the 4B (not installed), Gemma, Windows.
- P14, `run_analysis` in the loop: `kind` is optional now. Without it one call writes whichever of summary, citations and friction are missing, plus the report with `report: true`, as separate passes in dependency order (one combined pass made the 2B miss every friction problem). The orchestrator keeps who asked for what (`note_asked`); the chain treats asked passes as enabled, also where an outside agent's work stops the automatic ones, and joins a summary already running. Only empty fields are filled, and a result someone saves while a pass runs stands. A pass a person restarts becomes theirs, so Stop leaves it; one waiting on a summary that is replaced runs on the new one. An unchecked transcript is refused up front while the redaction setting is on. `cancel: true` stops the caller's own passes. `get_analysis` adds `queued` and `failed`. The loop is offered `participant` and `report` only; the turn waits as it does for a transcription, reads `written` / `not_written`, and Stop cancels what it asked for. With a `kind` nothing changed for outside agents.
- P14, tools by window: a `loop` block names the smallest window that gets the tool, checked against the same `llm_client.context_tokens` value that sets the budgets (`loop_offer` returns both). Every window: the earlier tools plus `get_transcript` and `run_analysis`. From 16k: `list_findings`. Never: `save_analysis`, `save_finding`, `make_clips`, `make_reel` (`finish`'s `make` cuts). At 8k the prompt says earlier findings can't be read there; calling a withheld tool answers that it needs a model with a larger window, and `make_clips` / `make_reel` point to `finish`.
- P14, prompt cache: Qwen can rewind its cache only to saved points, so any change to an earlier message costs a full re-read. `_compact` now waits until the history budget is exceeded, then drops old results down to half of it at once; frames go in batches too. Every request of a turn lists the same tools: on the last step, or after a prose answer, anything but `finish` is refused with "Only finish is left", and the last step gets one more try. Those requests set `tool_choice: required` (`chat(must_call=True)`), which bars a second prose answer without changing the prompt: 26 tokens read, checked on b10588.
- P14, results: `agent_view.render` turns a result into columns and rows for the loop only: values every row shares are said once, totals and paging come first, and a result too long loses whole rows from its longest table, with `not_shown` naming how many and from which second (a transcript page recomputes `next_offset`). `get_project` lists detectors before participants and drops the folder paths; `get_analysis` puts each claim's line ids beside it, so asking for citations or the summary brings both. The loop asks for up to 500 rows and lets the view cut. Qwen spends one token per digit, so `agent_view.cost` counts a digit as three characters, for results and history alike; with that, every result measured 2.4 to 4.2 characters a token and each extra token of window now buys 2.2 characters of history instead of 1.4. Tokens saved on a made-up study: events 66%, transcript lines 41%, search hits 51%, a 15-participant project 80%, an analysis 51%. It runs after redaction and only rearranges. Outside agents get the handler's result as before.
- P14, schemas: a registry tool the loop may use carries a `loop` block (smallest `window`, short `description`, the `params` offered with their text, fixed `args`, `vision`). `agent_loop.local_tool` cuts the schema to type, enum, items, properties and required; `call_tool` still checks the full one, and outside agents see no change. `agent_tools.loop_offer(model)` is the one place that decides a model's tools, for the route, the budget test and the bench. Schemas with `get_frame`: 10144 → 6961 characters. The block names a `window` only above 8k, and the catalog's `tier` was removed later.
- P13: `allow_unredacted` is gone; `REQUIRE_REDACTION_FOR_AGENTS` (Settings → General → Agents, "Agents read only redacted transcripts", on, host-only) alone decides, for the loop and outside agents alike, and an agent passing the flag gets `bad_args`. A transcript counts as checked only once the Redact pass ran (`pii_crc`); study terms still hide words but no longer unlock every transcript. A refusal says `redacting` while a pass is live, else `unredacted` with the cause (model missing, AI off). `get_project` adds `redacting` and `readable` per transcript. A transcription an agent started gets a Redact pass at merge while the setting is on (`transcripts_server._agent_transcribed`), unless the participant's switch is off, AI is off or the model is missing; `start_transcription`'s hint says which. The pass turns the participant's switch on, as any Redact run does. Off: placeholders for stored detections and terms still apply. Streaming partial segments was skipped: they carry no lasting ids, corrections or spans, and a second text path is where a leak would come from. `start_transcription` is core again: the first cut left it out, and a researcher's "Transcribe P03 and make a clip" then ended in "the researcher needs to transcribe". The turn now waits after it (`agent_loop._await_transcripts`, up to an hour, Stop ends the wait and leaves the transcription running) until each transcript is readable, the transcription failed, or Redact cannot check it; `get_project` adds `transcribing` so the wait can tell. The merge's pending-pass set counts as `redacting`, so the wait does not stop between the merge and the queued pass. Core schemas: 9321 characters, 10144 with `get_frame` (about 8072 of 8192 tokens). The Investigate tab says "Waiting for the transcript…" meanwhile.
- P12: `start_transcription` left core to pay for `cancel_scan` and `exclude_events`; the loop's offers also drop `allow_unredacted` (`agent_loop.local_tool`), since a small model retried with it straight after the redaction refusal. Core schemas: 8821 → 8899 characters, 9644 → 9722 with `get_frame`. `exclude_events` and the bulk exclude route select by ids, scan, participant and time range through `screenspace_server.select_event_ids`. `LLM_INVESTIGATE_SYSTEM` names the two new tools and drops `start_transcription`.
- P9: vision is an opt-in file per model. The three Qwen catalog models carry a `projector` (`mmproj-F16.gguf`, 637 to 876 MB) that Settings → Models downloads into the config dir's `projectors/`; `llm_client.start_server` writes `llama-presets.ini` with one `[stem]` section per installed projector (`mmproj`, `image-max-tokens = 400`) and passes `--models-preset`, and a changed preset restarts our router on the next request. The flat models dir is unchanged. `LLM_VISION_ENABLED` (Settings → Models) turns it all off: no frames are sent and no projector loads, and a settings reset leaves it off. A model that can see is offered the registry's `get_frame` without `width`; the loop sends every frame 768 px wide as one user message after the step's tool results, two frames a step, two kept in the conversation, each charged 1400 characters of the history budget. `get_frame` takes `rect` to zoom, for outside agents too, and the frame route takes `rect=x,y,w,h`. `LLM_INVESTIGATE_VISION` is the prompt line a seeing model gets. Investigate lists the frames a turn looked at; hover shows one, a click pins it, and a pinned zoom shows where it sits. The loop now hands handlers a copy of the arguments: `read_frame` and `start_scan` load reference images into theirs, which made the running turn unserializable.
  Smoke, on Homebrew llama.cpp build 12359 (commit b1b770d90): a preset section named like a models-dir model merges into it (each id listed once, `/props` reports vision and 8192), and a path with a space parses; the pinned b10588 was read in source only (`common/preset.cpp`, `server-models.cpp`). A 16:9 frame costs about 150 tokens at 512 px, 340 at 768, 580 at 1024, 885 at 1280 and 2045 at 1920; the cap holds a 1080p or a portrait frame near 400. Both Qwen sizes read subtitles at 768 px; a small watermark was misread in the whole frame and read correctly in a crop. An image part works in a `tool` message and in a `user` message; the loop uses the `user` form. A model without a projector answers 500, "image input is not supported". The tool schemas with `get_frame` are about 9650 characters, near 2700 tokens. Whole loop on a fixture study plus one real 1080p recording, Qwen 3.5 9B: a scene description from one frame in 28 s (50 s and text only without the projector), a zoomed watermark read in 12 s, a digit read and then confirmed with its own region and the numbers detector in 42 s. Qwen 3.5 2B is offered `get_frame` and never calls it. Not checked: the pinned binary, Windows, Gemma's projector, Safari and the desktop app.
- P11: `get_analysis` joined the core tier (about 200 schema tokens) and takes an optional `kind`, so a result the loop clips can be narrowed; friction moments now carry `start` / `end` seconds from their lines, so any agent can cite them. `LLM_INVESTIGATE_SYSTEM` tells the model to read it before searching. Stop on an investigation cancels the scans that turn started, each a `cancel_scan` step; scans that already ended are skipped, and a finished turn leaves its scans running. A test keeps the core schemas under 9000 characters. Not watched with a real local model.
- P10: `make_reel` (extended) builds a reel from spans through `server.make_segment_reel`, which holds Studio's reel slot, so Studio's progress and Cancel see an agent's build; `api_reel_direct` and the tool share `build_segment_reel`. The local model does not get the cut tools (token budget): `finish` takes `make: [clip|screen|gif|reel]` and the loop cuts the evidence moments through `call_tool` as `agent:local`, each cut a step; a moment with no end gets 10 s. A failed cut leaves the answer standing. Turns and `save_finding` carry `artifacts: [{id, type}]`; unknown ids are refused. The tab resolves ids through `../studio/api/manifest` and shows a "removed" chip for a deleted one. Checked in Chromium on fixture media, both themes; not watched with a real local model.
- P8: the tab is a question box, a Stop button while a run is live, and a card per investigation: answer, evidence chips that open the participant's transcript (there is no time deep link, so they open the participant only), a collapsible list of tool calls with failures marked, and the model or outside agent that made it. Findings saved with `save_finding` show in the same list with the agent badge. The UI fixture seeds two records so the smoke photographs the tab. The live flow was driven in Chromium with a scripted loop; it was not watched in a browser with a real model, which the P7 smoke covered over the API.
- P7: the manual smoke passed on the three local models at hand, against a fixture study and a real `--serve` process: Qwen 3.5 9B (transcript question in 29 s with model load, an unanswerable one, and a visual one that read frames and ran two color scans in 141 s), Qwen 3.5 2B and Gemma 4 E2B (transcript and unanswerable questions; visual questions not tried on the small ones). The smoke found three things, all fixed: the tool schemas alone cost about 1800 tokens, so the history budget counts the whole serialized conversation and a reported overflow is retried once with older results dropped; long floats in results are rounded; and a prose answer gets one nudge to call `finish`. The loop ends with a loop-local `finish(answer, evidence)` tool, so evidence is `{participant, start, end, note}`, not record ids. `save_region` joined the core tools, since the local model could not scan part of the screen without it. The page routes are on the Overview blueprint (`/overview/api/investigations`), not `agent_server`, because the pages hold no agent token. A running investigation is memory-only and stored when it ends; a stopped one is kept only if it called a tool. Its writes carry `agent:local`. One investigation runs at a time.
- P6: checked against a live router (llama.cpp build 12359, newer than the bundle's pin b10588): the Qwen 3.5 2B model round-trips a tool call in about two seconds, router children inherit `--ctx-size`, and without the flag each child takes the model's own 262144-token window. `--jinja` is already the default on that build and is passed anyway for the pinned one. `chat()` returns each call's `arguments` parsed, or `None` when the model's JSON is not an object, so the loop can tell the model. The test fixture `tests/fixtures/llm_tool_calls.sse` is a recorded stream with two parallel calls. Not checked: the pinned b10588 binary, and memory at 8192 on the 9B model.
- P5: the setting and the flag are separate. `AGENT_ACCESS_ENABLED` is the saved switch; `--serve` / `--mcp` set `AGENT_ACCESS_FORCED` for the run and never write the setting, so a headless run cannot leave access on for the desktop app, and the card shows the switch locked on during such a run. The token follows the switch (`agent_server.sync_access`): off forgets it, on mints a new one. The pages carry no token, so the chip polls a root route, `GET /api/agent/status`, which also serves the MCP command the Settings card shows; `/agent/api/activity` stays for agents. The chip lists the last twelve calls and marks failures; calls made before the page opened are history and trigger no refresh. Screenspace refetches regions and tasks, Transcripts refetches marks and analyses for the open participant. Toggling reloads the page, as the AI switches do. Unknown-tool calls are not recorded in the feed.
- P4b (added after P4): an outside agent can do the thinking agents' work. `get_transcript` reads the whole transcript in pages, `get_analysis` returns what is stored with numbered claims, and `save_analysis` stores a summary, citations, friction moments or a report in the local pass's shape. No AI switch gates it: nothing runs a model. The maker sits in `agent_analyses` on the transcript entry. The automatic chain skips a participant that holds an agent-written analysis; a manual run still works, and a local commit or a person's edit takes the result back. An agent replaces only its own. Privacy: all agent transcript reads (also `find_evidence` and `search_transcript` from P2) now use a strict view that applies every stored detection and study term even where the participant's redaction switch is off, and `get_transcript` refuses a transcript no pass or term has screened unless the call passes `allow_unredacted`. An agent's text keeps its placeholders if redaction is later turned off. The P5 consent copy must cover whole-transcript reads.
- P4: `--agent TOOL [JSON]` takes the tool name and one JSON argument; `tools` lists the catalog and `-` reads stdin. `--agent-name` (default `cli`) is the actor. Without `-o` both flags use the only live server and refuse to guess between several. A warm `--agent` call takes about 70 ms, so the CLI is a usable transport. `--mcp` always proxies over HTTP, also to the server it hosts, so there is one code path; the hosted server stops when the client closes the pipe. A booting server's 503 is waited out for up to 90 s. Tool errors come back as `isError` results, an unknown tool as JSON-RPC `-32602`. Tools carry `annotations.readOnlyHint`. The scenario test now hosts through `--mcp`, drives the loop over its pipes and calls `--agent` from a second process; SIGTERM on a plain `--serve` is covered by a unit test and was checked by hand. Not done here: a real external agent connected by hand, and `--mcp` from a frozen bundle.
- P3: the badge sits on Screenspace task cards and region chips, the transcript line's gutter, Studio intake cards (when any event or mark in the cluster is the agent's) and Overview clip tiles. Events have no row list of their own, and a mark made while a transcript still streams is not badged. `save_region` takes a `participant`, whose video size the region records. A person saving over an agent's region takes it over; the agent may not replace it again. `add_marks` refuses unknown line ids and categories and sets no severity. `cancel_scan` only stops the caller's own scans. `make_clips` returns absolute paths and accepts `event_ids` / `mark_ids`; marked lines make it a transcript clip. Write handlers return `writes`, which `call_tool` moves into the activity entry. The scenario test runs `clipgen.py --serve` as a subprocess over its own generated project (the `tests/ui` builders, loaded by path) and reaches it over HTTP.
- P2: `get_scan` moved to P3 beside `start_scan`. Errors carry `reason` (`bad_args`, `unknown_tool`, `tool_failed`, `refused`, `unauthorized`, `agent_access_off`, `http_error`), since `err()` already uses `code` for the HTTP status. `read_frame` checks parameter names and types and drops `required`, so an agent can read a frame before it has a target. `agent_client.py` arrived early with `find_server` only; the marks client is its first caller and no longer falls back to port 8089, so marks never post to a server that has another project open. A record whose port refuses connections is deleted on lookup. `--serve` without `-s` opens no sheet (nobody is there to pick one), and a headless server shuts down cleanly on SIGTERM. `-i`, `-o` and an `.xlsx` `-s` resolve against the caller's cwd for every mode.
- P1: every tool but multitool is described, including template, shape, scene and timelapse (reference frames by `reference_timestamp`; uploads stay UI-only). Sentinel parameters declare `exclusiveMinimum: 0`, since a `0` silently means "use the setting". Bounds resolve through `minimum_setting` / `maximum_setting` as well as `default_setting`.
- P0: `utils.cell_time_spans` returns no spans for a column whose baseline is unreadable, without the per-cell warning `convert_clock_pairs_to_relative` prints. The observation row drops `timestamps` and `seconds` for `row` and `spans`.

## Coverage gaps

Major actions a researcher can take that agents cannot, as of P12. "Local" is the Investigate model, which sees the tools whose `loop` block fits its window (P14). Close a gap by adding a tool (and a row change here), or record why it stays closed. Reasons cite this plan's cut list ([Tool set](#tool-set-v1)), the Decisions table's rule that agents never overwrite or delete what they did not make, `server._HOST_ONLY_PATH`, or the AI switches.

| Action | Outside agents | Local model | Reason it is missing |
|---|---|---|---|
| Read stored analyses (`get_analysis`) | yes | yes (P11) | — |
| Read transcript pages | yes | yes (P14) | — |
| Save summary, citations, friction, report | yes | no | It would only copy what `run_analysis` writes |
| Grab a frame as an image, zoomed or whole | yes | yes, with vision added (P9) | — |
| Cancel its own scan | yes | yes | — |
| Exclude events, by ids, scan, participant or time range | yes | yes | — |
| Transcribe a participant (`start_transcription`) | yes | yes (P13) | — |
| Run summary, citations, friction, report (`run_analysis`) | yes | yes (P14); it cannot replace a stored one | — |
| Cut clips, screenshots, GIFs | yes | yes, through `finish` (P10) | — |
| Build a reel from spans | yes (P10) | yes, through `finish` (P10) | — |
| Clips, reels, highlights reel, viewer, gallery from sheet cells | no | no | Spreadsheet work cut from v1 |
| Pause, resume or reorder the scan queue | no | no | None recorded |
| Delete regions, marks or tasks; edit someone else's mark | no | no | Never overwrite or delete what you did not make |
| Pins, calibrate, multitool scans | no | no | Cut from v1 |
| Transcript corrections, known terms, dictionary | no | no | Corrections cut from v1 |
| Speaker labels: run, force a line, rename | no | no | None recorded |
| Run PII detection, add redaction terms, restore a detection | no | no | None recorded; tools tell the agent to ask the researcher |
| Permanent redaction | no | no | None recorded; irreversible, needs a typed confirmation |
| Embed subtitles, normalize audio | no | no | None recorded |
| Composer cuts, trims, annotations, annotated exports | plain stills and clips only, via `make_clips` | no | None recorded |
| Workflows: blueprints, runs, batches, triggers | no | no | Workflows cut from v1 |
| Studio, region and reel stashes | no | no | Stashes cut from v1 |
| Comments: post, reply, resolve | no | no | None recorded; comments are the people's channel |
| Write convergence offsets | no (read through `find_evidence`) | no | None recorded |
| Data export bundle | no | no | None recorded |
| Settings, folders, spreadsheet, model downloads, updates | no | no | Never exposed; host-only routes |
| Read the Investigate tab | yes (`list_findings`) | from a 16k window (P14); below that, the thread's own history | — |
| Start, stop or delete an investigation | no (`save_finding` only) | n/a | The pages hold no agent token |

## Tool set (v1)

Core, the tools every local model sees:

- `get_project`: participants, durations, transcript and redaction state, region names, detector names
- `describe_detector`: one detector's param schema
- `read_frame`: score one frame with tool, params and region or rect; returns `{status, score, passed, detail, facts}`
- `start_scan`, `get_scan` (`wait_seconds` ≤ 25)
- `find_evidence(participant, start, end, kinds?, limit?)`: events, transcript segments, marks and sheet rows overlapping the window
- `search_transcript` (participant filter, context lines)
- `get_analysis` (P11): stored summary, citations, friction moments, report
- `start_transcription` (P13): the loop waits for the transcript
- `get_transcript` (P14): the lines in order, in pages
- `run_analysis` (P14): the missing analyses; the loop waits for them
- `add_marks`, `save_region`
- `cancel_scan` (its own scans), `exclude_events` (by ids, scan, participant, time range)

No tool takes a consent flag: whether unchecked text leaves is the researcher's setting (P13), so a refusal ends in `finish`.

Extended, for outside agents: `get_frame` (MCP image content, or a JPEG path for CLI/HTTP; `rect` zooms; also offered to a local model that can see, P9), `save_analysis`, `make_clips`, `make_reel`, `save_finding` (P7) and `list_findings`, which reads the Investigate tab back (also offered to a local model with 16k or more, P14).

Cut from v1: preview panels, pins and calibrate, multitool (`start_scan` refuses a detector without a schema), workflows, stashes, corrections, deletes. Transcription and thinking agents came later (`start_transcription`, `run_analysis`). Dirs, spreadsheet and settings switching are never exposed. What is still missing: [Coverage gaps](#coverage-gaps).

## Phases (one PR each, in order)

### P0 — `fix:` baseline-correct sheet times, skill doc fixes

- `spreadsheet.participant_baseline(ctx, col_idx)`, extracted from `spreadsheet.py:609-616` and `server.py:870-875`.
- `utils.cell_time_spans(value, baseline)` over `parse_cell_annotations`, `parse_timestamps`, `convert_clock_pairs_to_relative` (`utils.py:1504`, `1711`).
- Callers: `server._sheet_observation_rows` (`server.py:702`), `screenspace_server.api_participant_issues` (`:391`). Row shape becomes `{participant, row, category, severity, text, spans}`; update the reader at `thinking_agents.py:805`.
- Fix `agents/skills/screenspace/SKILL.md` and `transcribe/SKILL.md` (`--ss-ranges`, `--ss-rerun`, export filenames, the `.md` claim, the `--transcribe-sources` sheet requirement).
- Tests: baseline, blank and invalid-baseline columns in `test_studio_api.py`, `test_screenspace_api.py`, `test_thinking_agents.py`.

### P1 — `feat:` Screenspace param schema

- `screenspace_tools.py`: `param_schema` and `internal_params` ClassVars per tool; a shared block for `interval`, `start_seconds`, `end_seconds`, `event_label`, `scan_mode`; `default_setting` names resolved in `tool_catalog()` (`:1396`), served by `GET /screenspace/api/tools`.
- `scan_defaults` hold sentinels (`fuzzy_threshold: 0` means "use config"), so tests check against `_coerce_task_params` (`screenspace_server.py:1951`), never against `scan_defaults` values.
- Tests: every `scan_defaults` key is in the schema or `internal_params`; schema defaults survive coercion; out-of-range values are rejected or clamped; each `_build_ss_scan_params` output key (`workflows.py:597`) is declared.
- Add a schema step to `agents/skills/new-screenspace-tool/SKILL.md`.

### P2 — `feat:` read-only agent surface, `--serve`

- New `agent_tools.py`: `TOOLS`, `list_tools(tier)`, `check_args(schema, args)` (rejects unknown keys), `call_tool(name, args, actor)`. Tool shape `{name, description, params, handler, writes, tier}`. AI gates already fire inside the reused functions.
- New `agent_server.py`: `GET /agent/api/tools`, `POST /agent/api/call/<name>`, `GET /agent/api/activity?since=`. Envelope `{ok, result}` or `{ok: false, error, code}`; an app-level handler returns JSON 404/405/500 under the prefix.
- Extractions, each with its route as second caller: `read_frame` (over `_scoring_request` `:666`, `_score_timeline_frame` `:739`), `frame_jpeg` (from `api_video_frame` `:1027`), `transcripts_server.search_segments` (from `api_search` `:2621`), `transcripts_server.segments_between`, `overview.lane_offsets` (over `_clean_convergence_offsets`, `overview.py:26`).
- `find_evidence` handler: events via `_events_payload` (`screenspace_server.py:2265`), segments via `segments_between` + `redact.entry_texts`, marks via `marks_for_participant` (`transcripts_server.py:2471`), sheet rows via the P0 row shape.
- `start_settings`: `save_server_record`, `load_server_records`, `remove_server_record` (mode 0600), called from `serve_combined_app` (`server.py:4990`) and its stop path.
- `start_combined_server` (`server.py:5208`) gains `open_browser`; `cli_args.py` gains `--serve`, `--port`. Resolve `-i/-o/-s` against the invocation cwd before the chdir at `cli.py:1562`.
- Point `cli_event_clips._post_marks_to_running_server` at the server record (fixes the hardcoded-port miss after a port fallback).
- Register both modules in `pyproject.toml` py-modules and `_TREE_LAYERS` (`tests/test_import_layering.py:89`).
- Tests: `tests/test_agent_tools.py` (catalog validity, arg errors, redaction, baseline spans, offsets), token and JSON-404 cases, `--serve`/`--port` smoke in `test_cli_modes.py`, an AI-off case in `test_ai_switch.py`.

### P3 — `feat:` write tools and provenance

- `created_by` parameter on `screenspace_server.enqueue_task` (extracted from `api_tasks_create` `:2083`), `save_region` (from `api_regions_create` `:1579`), `transcripts_server.add_marks` (from `api_marks_add` `:2551`) and `transcripts.upsert_marks` (`:1336`). `create_event` (`screenspace_manifest.py:379`) inherits from its task.
- `server.cut_intake_items(items, fmt, created_by)` over `_mark_intake_active` (`:437`), `_generate_intake_clips` (`:1138`), `_extend_generated_artifacts` (`:346`), `_save_manifest_quiet` (`:911`).
- Skip rules: `add_marks` skips segments marked by someone else; `save_region` refuses a name it does not own.
- Activity entries gain `writes: [{kind, id, participant}]`.
- Badge: `agentBadge(createdBy)` in `utils.js` beside `XREF_BADGES`, using `octicon/agent-16.svg` as a mask span. Render on task rows, event rows, region cards, mark chips, artifact cards. Tokens only, no stripe. Tooltip names the outside agent, since "agent" already means thinking agents in the UI.
- Tests: tag present on each record type and after a manifest reload; skip and refusal cases; frontend source tests for the badge. Run `/ui-check` and look at the screenshots.

### P4 — `feat:` `--agent` CLI and `--mcp`

- New `agent_client.py` (stdlib only): `find_server(output_dir)`, `run_call(args)`, `serve_stdio()`.
- Dispatch both right after `parse_arguments()` in `cli.main()`, before the banner, input-dir check and ffmpeg check. Hosting `--mcp` continues into the deferred web-launch path with a new branch in `_launch_web_frontend` (`cli.py:1382`).
- stdout hygiene: duplicate fd 1 for JSON, then `os.dup2(2, 1)`, so Rich, stray prints and native libraries land on stderr (pattern of `utils.suppress_native_stderr`).
- Exit codes: 0 ok, 1 tool error, 2 usage, 3 no server, 4 refused (a live server on the same output dir without a token).
- Docs: new `agents/skills/agent/SKILL.md`, README setup lines (MCP config snippet), index entry in `agents/skills/README.md`. Steer agents off `--ss-task` while a server runs.
- Tests: smoke per flag; a subprocess MCP test (initialize, `tools/list`, one call) asserting stdout is pure JSON-RPC.

### P5 — `feat:` visibility and consent UI

- `AGENT_ACCESS_ENABLED` in Settings → General with consent copy and the MCP command; toggling rewrites the server record. A settings reset leaves it alone, like the AI group.
- `render_index_html` (`server_utils.py:791`) writes `html[data-agent-access]`. `topnav.js` gains an activity chip that polls `../agent/api/activity` only when the attribute is set; add the path to `_QUIET_POLL_PATHS` (`server.py:4818`).
- Regions and Transcripts marks refresh when the activity cursor reports a write of their kind.

### P6 — `feat:` tool calling in `llm_client`

- `chat(messages, tools=None, …)` returning `{content, tool_calls}`; `_do_generate` accumulates `delta.tool_calls` by index and accepts an empty-content tool turn (`:960` fails it today); `generate` (`:1027`) wraps the shared request.
- `start_server` (`:695`) adds `--jinja` and `--ctx-size 8192`.
- Tests replay recorded SSE fixtures in `test_llm_client.py`.

### P7 — `feat:` in-app loop and investigations

- New `agent_loop.py`: `run_investigation(question, tools, call_tool, cancel_event)` with a step cap, clipped tool results and history compaction. Sees core tools only; gated by `ai_blocked("ai")`.
- New `investigations` manifest section: `{items: [{id, question, created_by, status, model, steps, answer, evidence: [{kind, id, participant, start, end}]}]}`. Add it to the section list in `AGENTS.md`.
- Routes on `agent_server`: start, stop, list (`require_ai("ai")`). `save_finding` lets external agents write the same record.
- Gate the merge on a manual smoke per suggested model; expect weak tool use below 4B.

### P8 — `feat:` Overview "Investigate" tab

- New `overview-investigate.js` satellite: question box with `data-ai="ai"`, step list, evidence links through `#P07`-style hashes. Polls only while a run is live. Update the satellite inventory in `agents/ARCHITECTURE.md` and the wiring test.

### P9 — `feat:` vision for the local model (done; what was built is under "Changed while building")

**Why.** The local model in Overview → Investigate cannot see the video. It only gets what detectors report: a mean color, OCR lines, a change score. Outside agents already receive frames as images (`get_frame` over MCP, `agent_client._mcp_tool_result`), so this phase is for the local model only.

**What it enables in Investigate.**

- Questions that need looking: "What screen is P03 on when they say they are lost?", "Does an error dialog appear after the upload?"
- The model picks a region and target itself from a frame, then scans, with no region drawn by the researcher first.
- The model checks its own scan hits and drops false positives before it answers.
- Answers about things no detector describes: layout, which page is open.

**Verify first, before writing code.** P6 and P7 were both shaped by what a live router did, not by what the docs suggested. Repeat that here (recipe under "How P6 and P7 were smoked").

1. Which catalog models (`llm_client.SUGGESTED_MODELS`) have a projector file ("mmproj") published beside their GGUF. Not checked.
2. How the router loads a projector per model. `llama-server --help` on build 12359 lists `--mmproj FILE`, `--mmproj-auto` (default on, described for `-hf` use) and `--models-preset PATH` (an INI of per-model presets). clipgen starts the router with `--models-dir` only (`llm_client.start_server`), so the candidates are a preset file, or a projector named so the router finds it beside the model. Neither is tested.
3. Whether the bundle's pin (b10588, `build/fetch_binaries.py`) behaves like the Homebrew build used so far. `libmtmd` already ships in the bundle (`fetch_binaries.py`, the `libmtmd` / `mtmd.dll` entries).
4. What one image costs in tokens at the size sent, and whether a small model can read UI text at that size. The window is 8192 tokens (`llm_client._CTX_SIZE`); the tool schemas already take about 1800.

**Build, once the above is known.**

- **Projector download.** Opt-in, into the config dir, following the Redact pattern (`redact.download`, the `api/models/redact/download[-status]` routes in `transcripts_server.py`, and the memory rule that models are opt-in downloads). Gate with `utils.ai_blocked("ai")` at the lowest layer and add the construction site to `tests/test_ai_switch.py`. `GET /api/models` should say per model whether it can see and whether its projector is installed, so the Models page (`settings-modal.js`, the `model_slot` tiles) can show it.
- **Transport.** `llm_client.chat` already passes `messages` through unchanged, so an image is a content part in the OpenAI shape (`{"type": "image_url", "image_url": {"url": "data:image/jpeg;base64,…"}}`). Confirm the shape against the live server and record a stream as a fixture, as `tests/fixtures/llm_tool_calls.sse` was.
- **Loop.** In `agent_loop.py`: when the active model can see, offer `get_frame` (extended tier today, so add it for the local loop only, or make the tier decision explicit), and attach the JPEG to the tool result the model reads. `_clip` and `_compact` size the conversation in characters; an image needs its own budget (cap images kept in history at one or two, drop older ones first, send a small width such as 512). Decide whether `_CTX_SIZE` must grow, and re-run the summary and report agents if it does.
- **Prompt.** `config.LLM_INVESTIGATE_SYSTEM` gains one line on when to look at a frame. Keep it short; small models follow short prompts better.
- **UI.** The Investigate card's tool-call list (`overview-investigate.js`, `stepList`) can show a thumbnail for a `get_frame` step through the existing `/screenspace/api/video-frame` route. Optional.
- **Tests.** Scripted-model tests in `tests/test_agent_loop.py` for the image path and its budget; a `tests/test_llm_client.py` case replaying the recorded stream; the AI-switch guard; `/ui-check` if the card changes.

**Done when.** A real investigation on a fixture study answers a question that only a frame can answer (for example, which color bar is leftmost in the `testsrc` video), on at least one catalog model, and the same question fails cleanly on a model without a projector.

**Risks.** No catalog model may have a usable projector; small vision models may be too weak on UI text to be worth shipping; images may not fit beside the tool schemas in 8192 tokens; the pinned llama.cpp may differ from the tested build.

### How P6 and P7 were smoked

`llama-server` (Homebrew, build 12359) and GGUFs were already on the maintainer's machine under `~/.config/clipgen/models`; nothing was downloaded. Never download a model or binary without asking.

- Wire format and flags: start a throwaway router on a spare port (`llama-server --models-dir ~/.config/clipgen/models --port 8997 --no-webui --models-max 2 --jinja --ctx-size 8192`), `curl` `/v1/chat/completions` with `"stream": true`, and read `/props?model=<id>` for the effective context size. Kill it afterwards.
- Whole loop: build a fixture study with the `tests/ui/_ui_fixtures.py` builders (loaded by path, as `tests/test_agent_e2e.py` does), seed a transcript in `clipgen.json`, start `clipgen.py --serve` with `HOME` pointing at a scratch dir whose `.config/clipgen/models` is a symlink to the real models dir, set `LLM_INVESTIGATE_MODEL` in that dir's `studio_settings.json`, then `POST /overview/api/investigations` and poll the list. Stop the server with SIGTERM; it takes the router down with it.

### Open items from P0–P8

Not verified anywhere in this work:

- Safari and the desktop app (WKWebView). Every visual check ran in headless Chromium: the agent badge, the activity chip, the Agent access card, the Investigate tab.
- A real outside agent connected over MCP by hand. MCP was driven with scripted JSON-RPC only.
- `--mcp` and `--agent` from a frozen bundle.
- The pinned llama.cpp b10588 with `--jinja`, `--ctx-size` and tool calling.
- The summary and report agents on real data under the new 8192-token window (it was the model's own maximum before).
- Visual investigations on Gemma 4 E2B. Qwen 3.5 2B was tried in P9 and does not look at frames.
- The Copy button on the MCP command, and the pages refreshing live when an agent writes.

Known limits, by design for now:

- Evidence chips open the participant's transcript at the moment (`#P07&t=83`, added with the collaboration work).
- An agent-written summary keeps its placeholders if redaction is later turned off.
- Older CLI writers (`--ss-task`) still overwrite a running server's manifest; the agent skill steers agents to `start_scan`.

Every `feat:` phase bumps `build/VERSION`; none touches `CHANGELOG.md`. Each phase runs `/check` before commit.

## Verification

Scenario test, added in P3 as `tests/test_agent_e2e.py` against the `tests/ui` fixture (two 20 s testsrc videos, seeded sheet, transcript, events), one module-scoped server, tuned with `/test-perf`:

1. `get_project` lists P01 and P02.
2. `describe_detector color`, then `read_frame P01 t=2` on a rect; set `target_color` from `facts.mean`, tighten tolerance, reread until `passed`.
3. `save_region agent-toolbar`, `start_scan`, `get_scan wait_seconds=20`: completed with at least one event.
4. `find_evidence P01 0..6` returns the seeded event, the matching transcript segment and the sheet row.
5. A window over a redacted segment returns the placeholder and never the name.
6. `add_marks` on that segment, then `make_clips` for P01 1–5 s.
7. `clipgen.json` shows `created_by` on the task, events, region, mark and artifact; the clip file exists.

Rerun the same script through `--agent` and through MCP stdio in P4. In P4 also connect a real external agent over MCP to a `--serve` instance on real media (read-only copy under the main checkout) and run the scenario by hand. P3, P5 and P8 run `/ui-check`; the human checks badge legibility and the activity chip in Safari.

## Risks

- **llama.cpp at pin b10588**: tool calling, whether router children inherit `--ctx-size`, and memory at 8192 on the 9B model are unverified. Check before P6.
- **Small-model tool use** may be too weak for the loop; P7 ships only if the manual smoke passes.
- **`--agent` latency**: each call pays the CLI import cost. If slow, MCP is the main transport and the CLI is the fallback.
- **Privacy**: agents read only Redact-checked transcripts unless the researcher turns that off (P13). Frames, on-screen text and sheet text still leave unredacted; the consent copy says so.
- **Old CLI writers** (`--ss-task`) still clobber a running server's manifest. Out of scope; the new skill steers agents away.
