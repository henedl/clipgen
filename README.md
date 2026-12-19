<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/logos/lockup-horizontal-light.svg">
  <img src="assets/logos/lockup-horizontal-dark.svg" alt="clipgen" height="40">
</picture>

clipgen turns user research recordings into clips, screenshots, GIFs and highlight reels, using the timestamps in your notes (a Google Sheet, an Excel file or a MindNode mind map). It also transcribes and analyses the recordings. It is built for UX and games user researchers, and everything runs on your computer.

![Studio, with a study sheet and queued clips](docs/readme/studio.webp)

## Tools

- **Studio** makes clips, screenshots, GIFs and reels from your notes.
- **Screenspace** finds on-screen changes, text, motion and more in the video.
- **Transcripts** transcribes sessions locally, with optional AI summaries.
- **Composer** cuts and annotates moments your notes don't cover.
- **Workflows** chains the tools into automated pipelines.
- **Overview** shows the whole study: a shared timeline, stats and per-participant reports.

## Install

**Desktop app.** Download a build from the [Releases page](https://github.com/henedl/clipgen/releases) and follow the bundled `INSTALL.txt`. The app updates itself from the Start panel's About tab. The macOS build is unsigned, so right-click the app and choose **Open** the first time.

**From source.**

1. Clone the repository.
2. Install [uv](https://docs.astral.sh/uv/) and run `uv sync`.
3. Install ffmpeg, and llama.cpp for the AI features: `scripts/install-deps.sh` (macOS/Linux) or `scripts/install-deps.bat` (Windows), or install them yourself.
4. Run `uv run clipgen.py`.

## Set up a study

**Videos.** Name each recording `{study}_{participant}.mp4`, for example `mystudy_P01.mp4`. A session split across files takes a number suffix (`mystudy_P01-1.mp4`, `mystudy_P01-2.mp4`) and plays as one recording.

**Spreadsheet.** Copy the [reference spreadsheet](https://docs.google.com/spreadsheets/d/1O51wnzRrYyz63tT6qy1HlJyVzdh9RT3t6QL5NohrcPc/edit?usp=sharing). Each participant gets a column whose header starts with `P` or `G`. Separate timestamps in a cell with `+`, `,` or `;`, and write ranges as `1:23-1:45`. An optional `Baseline time` row turns clock times into offsets, and a `Filename` row points a participant at a different video.

**Google Sheets.** Follow [gspread's setup guide](https://docs.gspread.org/en/latest/oauth2.html) and save the client file as `credentials.json` next to the app or in `~/.config/clipgen/` (`%LOCALAPPDATA%\clipgen\` on Windows). Excel files need no credentials. Screenspace, Transcripts, Composer and Workflows work without a spreadsheet.

## Command line

Run `uv run clipgen.py` with no flags for the interactive prompt, or script it:

```shell
uv run clipgen.py -H                       # highlight reel of the most severe issues
uv run clipgen.py -b                       # every clip in the study
uv run clipgen.py --gif -C "Onboarding"    # GIFs for one category
```

Select clips by batch (`-b`), line (`-l`), range (`-r`), category (`-C`), cell (`-c`), participant (`-p`), keyword (`-k`) or severity (`-S`). Output clips (default), screenshots (`--screen`) or GIFs (`--gif`). Build reels with `-R`, `-T` or `-H`. `uv run clipgen.py --help` lists everything.

## Local AI

Summaries, reports and Overview's Investigate tab run on a local model through [llama.cpp](https://github.com/ggml-org/llama.cpp). Models download on first use after you confirm, and Settings → Models picks which one each task uses. Two switches in Settings → General turn AI features and transcription off; results you already have stay readable.

## AI agents

An outside agent can work in a study the way you do: scan video, read transcripts and notes, mark lines and cut clips. Connect one over MCP:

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

In Claude Code: `claude mcp add clipgen -- uv run --project /path/to/clipgen /path/to/clipgen/clipgen.py --mcp -i /path/to/videos -o /path/to/output`. Use absolute paths, and add `-s` with your sheet to include your notes.

Agent access is off until you turn it on in Settings → General or start with `--mcp` or `--serve`. Agents see transcripts with detected names hidden, but frames and sheet text as they are. They can't replace your own regions, marks or summaries. [agents/skills/agent/SKILL.md](agents/skills/agent/SKILL.md) covers the tools and privacy rules.

## Development

Build the desktop app with PyInstaller:

```shell
uv sync --extra build
uv run build/fetch_binaries.py
uv run --no-sync pyinstaller --clean --noconfirm build/clipgen.spec
```

[AGENTS.md](AGENTS.md) and [agents/ARCHITECTURE.md](agents/ARCHITECTURE.md) describe the code. Regenerate the screenshot above with `uv run --extra ui python tests/ui/readme_shot.py`.

## License

clipgen is MIT licensed. The desktop builds bundle third-party software under MIT, MIT-CMU, BSD, ISC, Apache-2.0, MPL-2.0, PSF-2.0 (the Python runtime), LGPL, SIL OFL and GPL terms, including FFmpeg 9.1 (GPL-3.0-or-later builds). Full notices are in [build/THIRD-PARTY-LICENSES](build/THIRD-PARTY-LICENSES). Models you download are not part of clipgen and keep their own licenses. Icons are [Heroicons](https://heroicons.com) and [Octicons](https://primer.style/octicons/), both MIT.

## AI disclosure

The author used an LLM coding agent to help write parts of this program. If you want to avoid software connected to LLMs, I get it. All code in this repository from before 2026 was written by a human, if you would like to fork the project.
