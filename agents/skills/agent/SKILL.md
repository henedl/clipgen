# clipgen-agent — Drive clipgen as an AI agent

An agent can do what a researcher does in the app: tune a Screenspace query on a frame,
scan a video, pull the transcript lines and sheet observations for the same moment, mark
lines, and cut clips. It works through one set of tools, reached over MCP or the CLI.

## Start

Agent access is off by default. `--serve` and `--mcp` turn it on for that run. A person
using the app turns it on in Settings → General → Agent access, which also shows the MCP
command for the open project; `--mcp` and `--agent` then attach to the running app.

```bash
uv run clipgen.py --serve -i INPUT_DIR -o OUTPUT_DIR [-s SHEET]   # headless, keeps running
```

`-s` takes a local `.xlsx` path or a Google Sheet name. Without it there are no sheet
observations. The pages are still served, so a person can watch at the printed URL.

## MCP

```json
{
  "mcpServers": {
    "clipgen": {
      "command": "uv",
      "args": ["run", "--project", "/path/to/clipgen", "/path/to/clipgen/clipgen.py",
               "--mcp", "-i", "/path/to/videos", "-o", "/path/to/output"]
    }
  }
}
```

Claude Code takes the same command on one line (`claude mcp remove clipgen` undoes it):

```bash
claude mcp add clipgen -- uv run --project /path/to/clipgen /path/to/clipgen/clipgen.py \
  --mcp -i /path/to/videos -o /path/to/output
```

Use absolute paths: the client starts the server from its own working directory. Add
`-s SHEET` for sheet observations.

`--mcp` attaches to the server that has `-o` open. With none running it hosts one for as
long as the client keeps the pipe open. It will not host beside a server that runs without
agent access; turn the switch on in its Settings, or restart it with `--serve`.

While access is on, the app's top bar shows an agent button listing recent tool calls, and
its pages refresh when an agent adds a region, scan, mark or summary.

## CLI

```bash
uv run clipgen.py --agent tools -o OUTPUT_DIR
uv run clipgen.py --agent get_project -o OUTPUT_DIR
uv run clipgen.py --agent find_evidence '{"participant": "P01", "start": 30, "end": 45}' -o OUTPUT_DIR
echo '{"detector": "color"}' | uv run clipgen.py --agent describe_detector - -o OUTPUT_DIR
```

One JSON object on stdout, nothing else. `-o` may be left out when one server is running.
`--agent-name NAME` sets the name written on what the call creates (default `cli`).

| Exit | Meaning |
|------|---------|
| 0 | Done; `{"ok": true, "result": …}` |
| 1 | The tool refused or failed; read `error` and `reason` |
| 2 | Bad usage: invalid JSON, or several servers and no `-o` |
| 3 | No server for that output folder; start one with `--serve` |
| 4 | The server runs without agent access; turn it on in Settings, or restart with `--serve` |

## The loop

1. `get_project` — participants, video lengths, transcript state, regions, detectors.
2. `describe_detector` — the parameters one detector takes.
3. `read_frame` — score one frame. It needs no target: read first, then aim at what it
   measured (`facts`), and reread until `passed`.
4. `save_region` if the query needs a named region, then `start_scan` and
   `get_scan` with `wait_seconds` (up to 25; call again while it runs).
   `cancel_scan` stops a scan you started that is going wrong.
5. `find_evidence` — events, transcript lines, marks and sheet observations for one
   time window. `search_transcript` finds a phrase. Both name participants with no
   transcript under `untranscribed`; `start_transcription` queues them (minutes per
   video). Read a transcript once `get_project` shows its `transcript.readable` true.
   While the researcher requires redaction, the Redact pass runs after an agent's
   transcription and `redacting` is true until it ends; the reply's `hint` says when
   Redact cannot run (model not downloaded, AI off).
6. `add_marks` on the lines that support the finding; `make_clips` to cut it into
   clips, screenshots or GIFs, `make_reel` to join spans into one reel.
   `exclude_events` hides false positives: name event ids, a scan's `task_id` or a
   participant, and narrow with `start` / `end`. `excluded: false` restores them.

All times are video seconds. `get_frame` returns a JPEG path (an image over MCP); pass `rect` (frame fractions) to zoom into part of it.

## Summaries without a local model

An agent can write the analyses the app's local model would, so that model never starts:

1. `get_transcript` — the lines in order, in pages (`next_offset`).
2. `save_analysis` with `kind: "summary"` and `text`: a short paragraph, then `- ` bullets.
   The reply numbers the summary's claims.
3. Optional, each needs the summary first: `kind: "citations"` (`[{claim, segment_ids}]`),
   `kind: "friction"` (`moments`, each with `segment_ids`, a `category` and a `rationale`),
   `kind: "report"` (`text`, Markdown).

To have the app's local model write them instead, call `run_analysis` with only the
participant: it writes whichever of summary, citations and friction are missing, one after
another, and the report too with `report: true`. It never replaces a stored result this way,
and refuses a transcript you could not read. With a `kind` it runs that one pass (all but
summary need a summary first) and leaves a stored result alone unless you pass `regenerate`.
Both run in the background; `cancel: true` stops the passes you asked for.

`get_analysis` returns what is stored, who made each part, what is still being written
(`running`, then `queued`) and why a pass wrote nothing (`failed`). Pass `model` to `save_analysis` so the app can show which model wrote
it. After an agent has written for a participant, the app's own chain leaves that
participant alone; the researcher can still run any pass by hand.

## Findings

`save_finding` records a question, your answer and the moments that support it
(`evidence`: participant, start, end, note) in the app's Overview → Investigate tab, next to
the investigations the app's own local model runs. Pass the ids `make_clips` and `make_reel`
returned as `artifacts`; the tab shows them under the answer and plays them.

`list_findings` reads the tab back, newest first, in pages (`next_offset`): every thread's
questions, answers, evidence and maker, including the local model's, and under `running`
the investigation still going.

## Rules

- What an agent creates carries `created_by: "agent:<name>"` and shows a badge in the app.
- An agent never replaces a region or mark a person made, and cancels only its own scans.
  `add_marks` reports such lines under `skipped`; `save_region` refuses the name.
- Transcript text reaches an agent with every known detection and study term as a
  placeholder (`[GIVEN_NAME_1]`), even where the researcher chose to see names. The same
  goes for speaker names and mark labels. Keep the placeholders in what you write. Frames,
  on-screen text and sheet text are not redacted.
- The researcher decides in Settings → General whether agents may read a transcript the
  Redact pass has not checked: **Agents read only redacted transcripts** (on by default).
  While it is on, or redaction is on for the participant, `get_transcript`, `find_evidence`, `search_transcript` and
  `get_analysis` refuse such a transcript (`reason: "redacting"` while the pass runs,
  `"unredacted"` otherwise; a study-wide search lists them under `unchecked`). Study terms
  hide their words but do not count as a check. No argument gets past the refusal: tell
  the researcher and do not retry.
- An agent replaces only analyses it wrote itself. A researcher's edit or Regenerate makes
  the result theirs.
- Do not run `--ss-task` against an output folder a server has open. The server holds the
  manifest in memory and overwrites the CLI's write. Use `start_scan`.

## Raw HTTP

`GET /agent/api/tools`, `POST /agent/api/call/<tool>` (JSON body = arguments),
`GET /agent/api/activity?since=N`. Send `Authorization: Bearer <token>`; the token is in
`<config dir>/servers/<port>.json` (`~/.config/clipgen/` on macOS and Linux). Prefer MCP or
`--agent`, which find the port and token themselves.
