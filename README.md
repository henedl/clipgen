# clipgen

clipgen turns user research recordings into video clips, screenshots, GIFs, and highlight reels, driven by the timestamps in your research notes (a Google Sheet, a local Excel file, or MindNode mind map). Around that core it bundles tools for clip building, visual analysis, transcription, freeform cutting, automation, and study-level overviews.

clipgen is built for UX researchers — especially games user researchers running playtests — who want to conduct quick analysis and artifact generation. Everything runs locally.

## Quick start

### Features

- **Studio** — generate clips, screenshots, and GIFs, and build reels from structured data.
- **Screenspace** — visual analysis of recordings: detect change, text, motion, and more.
- **Transcripts** — local transcription, with optional AI summaries.
- **Composer** — quickly cut and annotate moments that aren't in your structured data.
- **Workflows** — chain the tools above into automated pipelines on a node canvas.
- **Overview** — study-level views: a shared participant timeline, aggregate stats, and per-participant reports.

### Desktop app

Download builds from the [Releases page](https://github.com/henedl/clipgen/releases) and follow the bundled `INSTALL.txt`. After that the desktop app checks for newer releases on launch and updates itself in place from the Start panel's About tab (toggle in Settings → General → Updates).

The macOS build is unsigned, so Gatekeeper blocks the first launch: right-click the app and choose **Open** once, or run `xattr -dr com.apple.quarantine clipgen.app`. Double-clicking the app opens clipgen in its own desktop window; the same binary is also the full CLI when given arguments.

### From source

1. Download or clone the repository.
2. Install [uv](https://docs.astral.sh/uv/) and run `uv sync`.
3. Install ffmpeg (and, for the AI features, llama.cpp): either manually or by `scripts/install-deps.sh` (macOS/Linux) or `scripts/install-deps.bat` (Windows).
4. Run `uv run clipgen.py`.

### Your videos

Name recordings `{study}_{participant}.mp4` (e.g. `mystudy_P01.mp4`) and direct clipgen towards them. If a session spans several files, add a numbered suffix (`mystudy_P01-1.mp4`, `mystudy_P01-2.mp4`, ...) to have clipgen treat them as a continuous recording.

### Google Sheets (optional)

Reading a Google Sheet needs Google auth: follow [gspread's setup guide](https://docs.gspread.org/en/latest/oauth2.html) and save the client file as `credentials.json` next to the app (alternately in `~/.config/gspread/`, or in clipgen's config dir `~/.config/clipgen/`; `%LOCALAPPDATA%\clipgen\` on Windows). Local Excel files need no credentials, and Screenspace, Transcripts, Composer, and Workflows need no spreadsheet at all.

#### The spreadsheet

clipgen expects a particular layout — make a copy of the [reference spreadsheet](https://docs.google.com/spreadsheets/d/1O51wnzRrYyz63tT6qy1HlJyVzdh9RT3t6QL5NohrcPc/edit?usp=sharing) to start. Timestamps in a cell are separated by `+`, `,`, or `;`; ranges use `-` (e.g. `1:23-1:45`).

Two optional rows: a `Baseline time` row converts clock timestamps (e.g. `09:12:00`) to relative offsets per participant, and a `Filename` row overrides the source video per participant (plus split videos).

### Local AI (optional)

Transcript summaries and Overview reports run on a local LLM via [llama.cpp](https://github.com/ggml-org/llama.cpp)'s `llama-server`. Models download on first use, with your confirmation, and models you already have installed are reused automatically. Settings → Models lists a few suggested models and sets which one each task uses. Transcription itself does not need the AI server.

Overview → Investigate lets you ask the local model a question about the study ("Who had trouble finding export, and what did they say?"). It searches transcripts, your observations and the video with tools and answers with the moments that support it. Larger models do this more reliably.

Two switches in Settings → General turn models off. **AI features** covers summaries, citations, friction moments, reports, speaker labels, personal-data detection and Screenspace Text / Numbers. **Transcription** covers Whisper. Off stops the work, blocks the model downloads and greys the controls; existing results stay readable. Each switch can also remove its downloaded models. The Start panel asks once on first run.

### AI agents (optional)

An outside AI agent can work in a study the way you do: tune a Screenspace query, scan, read the transcript and your observations for the same moment, mark lines and cut clips. Connect one over MCP:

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

In Claude Code, the same thing is one command: `claude mcp add clipgen -- uv run --project /path/to/clipgen /path/to/clipgen/clipgen.py --mcp -i /path/to/videos -o /path/to/output`. Use absolute paths, and add `-s` with your sheet to include your observations.

An agent can also write the summary, citations, friction moments and report itself, so no local model has to run.

Agent access is off until you turn it on in Settings → General, which also shows the command for the project you have open, or start clipgen with `--mcp` or `--serve`. While it is on, the top bar lists what agents did. What an agent creates is marked with its name, and it cannot replace your regions, marks or summaries. An agent reads video frames, on-screen text, sheet text and transcripts. Transcripts reach it with every detected name and redaction term hidden, and it must ask you before reading one that redaction has never checked. Frames and sheet text are sent as they are. [agents/skills/agent/SKILL.md](agents/skills/agent/SKILL.md) has the tool loop and the `--agent` command for scripts.

## Command line

Launch with no flags for the interactive prompt, or script it:

```shell
uv run clipgen.py -H                       # Highlight reel of the most severe issues
uv run clipgen.py -b                       # Batch: every clip in the study
uv run clipgen.py --gif -C "Onboarding"    # GIFs for one category
```

Selection modes: batch (`-b`), line (`-l`), range (`-r`), category (`-C`), cell (`-c`), participant (`-p`), keyword (`-k`), severity (`-S`). Outputs: clips (default), `--screen`, `--gif`. Reels: custom (`-R`), chronological (`-T`), highlights (`-H`). `--gallery VIDEO` builds a browsable interval-screenshot gallery. Run `uv run clipgen.py --help` for the full reference.

## Building from source

To build locally with PyInstaller:

```shell
uv sync --extra build               # PyInstaller, pinned in pyproject.toml
uv run build/fetch_binaries.py      # pinned ffmpeg/ffprobe/llama-server + OCR models (SHA256-verified)
uv run --no-sync pyinstaller --clean --noconfirm build/clipgen.spec
```

## Third-party attribution

clipgen's source is MIT licensed. The desktop builds bundle third-party software under MIT, BSD, Apache-2.0, HPND, MPL-2.0, LGPL, SIL OFL, and GPL terms. Full notices are in [build/THIRD-PARTY-LICENSES](build/THIRD-PARTY-LICENSES).

Icons are [Heroicons](https://heroicons.com) and GitHub's [Octicons](https://primer.style/octicons/), both MIT-licensed.

## AI disclosure

The author used an LLM coding agent for assistance in writing parts of this program. If you want to avoid software connected to LLMs; I get it. All code in this repository prior to 2026 was written by a human, if you would like to fork the project.
