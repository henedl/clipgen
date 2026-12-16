# clipgen-agent — Drive clipgen as an AI agent

An agent can do what a researcher does in the app: tune a Screenspace query on a frame,
scan a video, pull the transcript lines and sheet observations for the same moment, mark
lines, and cut clips. It works through one set of tools, reached over MCP or the CLI.

## Start

Agent access is off by default. `--serve` and `--mcp` turn it on for that run.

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
agent access; restart that one with `--serve`.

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
| 4 | The server runs without agent access; restart it with `--serve` |

## The loop

1. `get_project` — participants, video lengths, transcript state, regions, detectors.
2. `describe_detector` — the parameters one detector takes.
3. `read_frame` — score one frame. It needs no target: read first, then aim at what it
   measured (`facts`), and reread until `passed`.
4. `save_region` if the query needs a named region, then `start_scan` and
   `get_scan` with `wait_seconds` (up to 25; call again while it runs).
5. `find_evidence` — events, transcript lines, marks and sheet observations for one
   time window. `search_transcript` finds a phrase.
6. `add_marks` on the lines that support the finding; `make_clips` to cut it.
   `exclude_events` hides false positives.

All times are video seconds. `get_frame` returns a JPEG path (an image over MCP).

## Rules

- What an agent creates carries `created_by: "agent:<name>"` and shows a badge in the app.
- An agent never replaces a region or mark a person made, and cancels only its own scans.
  `add_marks` reports such lines under `skipped`; `save_region` refuses the name.
- Transcript text comes as the app shows it: with redaction on, names are placeholders.
  Frames, on-screen text and sheet text are not redacted.
- Do not run `--ss-task` against an output folder a server has open. The server holds the
  manifest in memory and overwrites the CLI's write. Use `start_scan`.

## Raw HTTP

`GET /agent/api/tools`, `POST /agent/api/call/<tool>` (JSON body = arguments),
`GET /agent/api/activity?since=N`. Send `Authorization: Bearer <token>`; the token is in
`<config dir>/servers/<port>.json` (`~/.config/clipgen/` on macOS and Linux). Prefer MCP or
`--agent`, which find the port and token themselves.
