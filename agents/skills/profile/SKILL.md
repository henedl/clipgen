# clipgen-profile — Measure performance before optimizing

Perf fixes written from plausible models get disproved by the first real number —
desktop_chrome burned three consecutive fixes that way, and every claim in
[PERFORMANCE.md](../../PERFORMANCE.md) needed external measurement. clipgen now has an
opt-in stopwatch on both halves of the stack. Use it **before** proposing a fix and
**after** to prove it. A perf claim with no number is not reviewable.

Pick the tool by the question:

| Question | Tool |
|---|---|
| Which labelled step took the wall time? | `--profile` (the `profile \|` table) |
| Was it working or waiting? How many cores? How much memory? | `--profile`: `cpu=` per label, the `cpu` / `mem` / `os` lines |
| Which function inside one label? | `--profile-deep LABEL` |
| Where does CPU go that no label covers, on any thread? What ran at the memory peak? | `--profile-sample` |
| Did a change move a real workload? | `tests/perf/*_bench.py`, `tests/ui/ui_bench.py` |

## Step 1 — Enable

`--profile` combines with every CLI mode and web launch (like `-v`). It flips
`config.PROFILING`, prints one grep-able line per label at process exit, and is a
strict no-op when off — hot loops pay one boolean check. Unlike `DEBUGGING` it never
changes what work runs.

```
profile | scan.callback                  1.339s  n=962  avg=1.4ms
```

**`--profile-output PATH`** (implies `--profile`) also writes the report as
full-precision JSON — the form every tool below reads; the console lines are for
eyes only. Keys: `mode` (`profile`, or `deep` when `--profile-deep` is attached —
a deep run's totals carry cProfile's overhead and the benches refuse to compare
one), `window_seconds`, `labels` (`{label: {seconds, count, max, bytes,
first}}`), `startup`, `peak_rss_mb`, `resources` and `sample` (both below), `dropped_labels`
(labels refused at the 1024 cap; the console prints `labels_dropped n=K` when
non-zero), `active_spans` (work still in flight when the report was taken), and `env` — commit + dirty
state, Python, platform, chip/cores/memory, the ffmpeg version line, package
versions, and the tuning knobs from [PERFORMANCE.md](../../PERFORMANCE.md) as
`settings`. `GET /api/profile` on a live server returns the same document;
`?reset=1` snapshots and clears in one atomic step. A window is defined by
*completion*: a span that straddles the reset lands in the new window, and
`active_spans` names what crossed it. Inspecting the profile never appears in
its own `route` totals.

Label glossary — backend: `scan.decode_wait` / `scan.fast_filter` / `scan.callback.<tool>`
(the per-frame split for every Screenspace tool, plus a per-scan summary line
`profile | scan <tool> <file>:`). `scan.callback` without a suffix is only the
no-kind fallback; each `scan_*` / multitool pass sets the tool name so a
workflow of mixed detectors does not lump analysis into one bucket. Callback
flushes pass `peak=` (largest single frame). `ffmpeg.run.<kind>` (every
encode/extract subprocess, split by the caller's job: `cut`, `card`,
`concat`, `wrap` (the full-clip re-encode fallback when a body is not
copy-safe), `reel`, `screenshot`, `gif`, `compress`, `mux`, `burn`, `remux`,
`normalize`; bare `ffmpeg.run` is only the untagged fallback — a carded clip
is three subprocesses and one bucket could not say which one cost) /
`ffmpeg.bytes` and `probe.run` (duration / props / keyframe
probes — the label `_parallel_probe` was measured without). `media_cache.*`,
`video.*_cache.*`, and `screenspace.*_cache.*` (hit/miss counters; the last
covers the frame-JPEG, decoded-frame, and pin-OCR LRUs in
`screenspace_server.py`), `worker.progress_lock_wait`, `route <rule>`
(per-route totals; polls aggregate instead of spamming), `stream <rule>` and
`sse.open <rule>` (streaming responses — see below), `transcribe.*`, `sheets.*`
(Google via `_call_with_api_retry`; local `.xlsx` is `sheets.excel_load`),
`pipeline.clip` / `pipeline.pool_wall`, `ocr.slot_wait` / `ocr.reader_build`,
`heatmap.gif` / `heatmap.rolling` / `heatmap.gifs` (pair wall) /
`heatmap.grid_layers` (shared grid accumulation — see below),
`manifest.load <section>` / `manifest.save <section>` (one JSON parse or
dump+write of that `clipgen.json` section, with its size as `bytes=`) and
`manifest.save.unchanged <section>` (saves skipped as identical — a debounced
persister that mostly skips is healthy, a poll path that loads a multi-MB
section every tick is not),
`llm.generate` (one llama.cpp chat completion, recorded even when the call
fails), `titlecard.wrap` plus
`titlecard.copy` / `titlecard.reencode` counts (the concat-demuxer vs filter
fallback), `workflows.run` / `workflows.node <type>` / `workflows.batch_child` /
`workflows.batch_wall` (`WORKFLOWS_BATCH_WORKERS` effective parallelism, same
ratio as the clip pools).
Frontend (via `CLIPGEN_CONFIG.profiling`): `poll.<page>.<name>` per poller tick,
`studio.renderGrid`/`renderIntakeCards`/`renderQueue`, `transcripts.renderSegments`/`renderPartialSegments`,
`screenspace.renderResults`/`renderChunk`/`renderTimeline`, `composer.renderTimeline`,
`viewer.renderList`, `workflows.renderAllNodes`, `gallery.renderGrid`,
`overview.renderMetadata`/`computeMetadata`/`renderConvergence`/`computeConvergence`,
and a `longtask` observer for
main-thread stalls >50 ms. To add a span, follow the hooks' pattern: accumulate
into locals and flush once per scan/tick — **never** call `profiling.add` /
`performance.mark` per frame.

**Drilling into one label — `--profile-deep LABEL`.** The stopwatch names the
hot bucket but not the functions inside it, and whole-process cProfile cannot
see into worker threads (a scan's callback runs in `ScreenspaceWorker`, so
`cProfile.run("cli.main()")` shows only lock waits). `--profile-deep
scan.callback.template` (any substring of a label; implies `--profile`)
attaches a per-thread cProfile to exactly the matching spans — every
`profiling.span()` label plus the per-frame scan callback — and appends a
`profile-deep | <label>` pstats block (top functions by tottime) to the exit
report. Two rules: the stopwatch totals of a deep run include cProfile's own
overhead, so never compare them against a plain run; and match narrowly —
matching many labels at once (`--profile-deep scan`) profiles them all into
separate blocks but slows everything that matches. When a match hits both an
outer span and work nested inside it on one thread (`heatmap.gifs` wraps an
inline `heatmap.gif` encode), the outermost profiler wins and absorbs the
nested work — cProfile cannot nest, and the run must never break over it.

**CPU, memory and the OS — the `cpu` / `mem` / `os` lines.** Wall time cannot
tell a scan that pegs eight cores from one that waits on a pipe, and neither can
a label. Every report ends with three process lines, and `resources` on
`/api/profile` holds the same numbers per window:

```
profile | cpu                                29.310s  children=279.830s  wall=56.249s  cores=5.50
profile | mem                                 489.3MB  peak=489.5MB  child_peak=215.5MB
profile | os                               threads=1  wakeups=11175  disk_read=14.6MB  disk_write=23.9MB
```

- `cpu` is this process, all threads, native pools included (CTranslate2,
  onnxruntime, OpenCV). `children` is every finished ffmpeg.
  `cores` is their sum over wall time. **A scan is ffmpeg-bound: read
  `children`, not `cpu`.** Whisper is the reverse.
- `mem` is the **physical footprint**, the figure Activity Monitor shows.
  `peak_rss` drops compressed pages, so under memory pressure it shrinks as
  the process grows: the unwindowed Whisper hour read 2.55 GB there while `ps`
  saw 4.0–5.9 GB. Trust `mem peak=`; keep `peak_rss` for old baselines.
  `child_peak` is the largest single ffmpeg. macOS and Linux only.
- `os` counts wakeups (macOS) and device I/O. An idle server measured
  **0.03 s CPU and ~190 wakeups per 20 s**. A poller that never pauses shows
  up here before it shows anywhere else.

`cpu=NN%` on a label line is the share of that label's wall time its own
thread spent on-CPU (`time.thread_time`), printed from 50 ms up. `ffmpeg.run.*`
reads 1%: the thread waits on a child. `heatmap.gif` reads 94%. A route near
100% holds the GIL and stalls every other request. Labels fed by batched
flushes carry none, and the JSON says `cpu: null`, never 0.

**Unlabelled time — `--profile-sample [HZ]`.** The table only knows labelled
spans, and `--profile-deep` needs a label to attach to. `--profile-sample`
(default 100 Hz, implies `--profile`) needs neither: one thread reads every
Python thread's stack and weights each by the CPU that thread burned since the
last tick. Idle threads weigh nothing however often they are seen.

```
profile-sample | 100Hz  66.5s  ticks=6637  overruns=8  cost=1.006s  python_cpu=23.024s  native_cpu=8.926s
profile-sample | thread ThreadPoolExecutor-N_N             cpu=22.037s  samples=6752
profile-sample | own  screenspace_frames:_ffmpeg_pipe_frames               cpu=13.713s  59.6%
profile-sample | self PIL/ImageFile:_encode_tile                           cpu=0.768s  3.3%
profile-sample | mem peak=483.1MB  at=66.2s  during=heatmap.gif, heatmap.rolling, op:screenspace_task
```

- `thread` rows are CPU per Python thread, pool counters folded (`…-N_N`).
- `own` ranks the innermost **clipgen** frame: which of our functions the CPU
  goes through. Start here. `self` ranks the innermost frame of any module:
  where it was spent, usually a library.
- `native_cpu` is process CPU no Python thread accounts for: library thread
  pools. A large value means the work is already in C; Python-side changes
  will not move it.
- `mem peak … during=` names the spans and operations in flight at the
  footprint peak (sampled every 0.2 s), and each operation record gains
  `mem_peak_mb`.
- `--profile-output p.json` also writes `p.cpu.folded` and `p.wall.folded`
  (collapsed stacks; open in speedscope). `cpu` weights are CPU microseconds,
  `wall` weights are sample counts and show where threads sit while waiting.
  A live server serves them at `GET /api/profile/stacks?kind=cpu|wall`, and
  `sample` on `/api/profile` resets with the window.

Three limits. The sampler shares the GIL, so a pure-Python hot loop delays
ticks (`overruns`) and samples lean toward points that release it; the CPU
weight is the OS's number and is not affected. A cold wake costs ~0.2 ms, so
at 100 Hz the sampler is **2% of one core on an idle process** (`cost=`): read
idle CPU from a plain `--profile` run. Windows has no per-thread CPU probe, so
the tables there rank by sample count.

**Startup marks — `startup | ` lines.** Launch-to-window attribution for the
desktop/web startup path. `clipgen.py` anchors T0 before any clipgen import;
`profiling.mark()` records milestones *unconditionally* (marks land before
`--profile` is even parsed) but they are only reported under `--profile`: as a
`startup |` section at build-ready and in the exit report, and as `startup` on
`/api/profile` (like `peak_rss`, untouched by `?reset=1`). Key labels:
`startup.imports_utils_cli`, `startup.webview_start` (last main-thread stop
before the window), `startup.window_shown` (first-paint proxy),
`startup.boot_page_alive` (boot page JS executing = content painted),
`startup.silent_google_auth` / `startup.phase_*` (boot-build thread). Marks
from concurrent threads interleave chronologically, so a `+delta` spanning a
thread boundary attributes wall time, not per-thread work. To measure a frozen
launch, read `/api/profile` from the running app — the frozen bootloader
ignores `PYTHONUNBUFFERED`, so grepping a killed process's stdout loses the
buffered `startup |` lines.

Four report tokens are easy to misread (`cpu=` is covered above):

- **`bytes=`** is a payload sum, present only on labels that carry one:
  `route <rule>` (the `Content-Length` of every non-streamed response),
  `stream <rule>` (characters drained), and `manifest.*` (that section's
  JSON text). It is the second axis a poll goes wrong on — `route` time alone
  hides an endpoint that answers in 2 ms with a 2 MB body every tick. Divide
  by `n=` for the per-response size; `/api/profile` exposes it as `bytes`.
- **`max=`** is the largest single occurrence. It is absent on labels fed only by
  batched flushes, because a batch's `seconds` is a sum with no per-item max. A
  flusher that tracked its own maximum passes `add(..., peak=)` to populate it —
  `scan.callback.<tool>` and `transcribe.decode` do.
- **`first=`** is the first observation: the label's first single-occurrence
  contribution, printed only when it is at least 5 ms *and* double the average
  of the calls after it. Resetting the window clears the number, not the caches
  that made it slow, so a second window's first observation is usually warm. A route whose first call pays a lazy import or a
  cache fill (`/api/models` imports `huggingface_hub`: measured 80-120 ms
  cold, 1.5 ms warm) otherwise reads as a modest `avg` with a large `max`,
  indistinguishable from an occasional slow request. Absent on batched labels,
  which have no per-item first. `/api/profile` exposes it as `first`.
- **`peak_rss`** is process-global, monotonic and POSIX-only (omitted on Windows;
  no psutil dependency). `?reset=1` does not and cannot clear it. `RUSAGE_SELF`
  excludes ffmpeg subprocesses — for clipgen the memory that hurts (Whisper
  weights, OCR engines, decoded frames) is all in-process. It also appears on
  `/api/profile` as `peak_rss_mb`, since the knobs it exists for
  (`SCREENSPACE_OCR_READS`, `WORKFLOWS_BATCH_WORKERS`) are live-server knobs.

## Step 2 — Build a benchmark input

No repo fixture is big enough to measure. Generate one (deterministic; testsrc's
motion defeats phash-skip so every frame reaches the callback), named
`{study}_{participant}.mp4` so participant resolution works:

```bash
mkdir -p /tmp/ssbench
ffmpeg -y -f lavfi -i "testsrc=duration=120:size=1280x720:rate=30" \
    -pix_fmt yuv420p -c:v libx264 -g 30 /tmp/ssbench/bench_P01.mp4
```

Add `-f lavfi -i "sine=frequency=220:duration=120" -c:a aac -shortest` when you
need a Whisper input — the video-only file above has no audio stream and
transcription refuses it before any `transcribe.*` label is recorded.

**The UI fixture is not a benchmark.** `tests/ui/_ui_fixtures.py` builds 6 rows ×
2 participants, so `shot.py studio --perf` reports a `studio.renderGrid` of a few
milliseconds and tells you nothing about the 200×12 case
[PERFORMANCE-PLAN-2](../../../plans/archive/PERFORMANCE-PLAN-2.md) §4.1 named.
Real-sized inputs come from **`tests/perf/bench_fixtures.py`**, the one place
the benchmark geometry is written: `write_sheet(path, study=, rows=,
participants=)` (the `_ui_fixtures._make_workbook` layout — `ID` at F2 with
participant columns to its right *on row 2*, `Observation`/`Category` on row 5,
data from row 6, severities cycling so `renderGrid` paints its `.sev-*`
classes), `make_testsrc_video(path, duration=, audio=)`,
`transcripts_section({"P01": 2400})` and `screenspace_section(events=2000,
…)` for the two synthetic manifests (2000 real Whisper segments is hours of
audio), `write_manifest(out_dir, sections)`, and `sheet_rows` /
`manifest_counts` to prove what was written. `tests/ui/ui_bench.py` builds
its workloads from these; for a one-off:

```bash
uv run python -c "import sys; sys.path.insert(0,'tests/perf'); import bench_fixtures as bf, pathlib; \
  bf.write_sheet(pathlib.Path('/tmp/gridbench.xlsx'), study='gridbench', rows=200, participants=12); \
  print(bf.sheet_rows(pathlib.Path('/tmp/gridbench.xlsx')))"
```

**A 120 s fixture says nothing about a three-hour session.** Real sources are
60–180+ min OBS recordings (1080p, a keyframe every 250 frames ≈ 8.3 s) with
multi-minute clips; the short fixtures above have 1 s keyframes and clips in
the first minute. That difference changes which code path runs, not just how
long it takes: a 1 s GOP lets Screenspace decode keyframes only, an 8.3 s GOP
at the default 1.0 s interval forces a full decode. Build long media with
**`make_long_video(path, duration=, size=, rate=, gop=, audio=, content=)`**: it
encodes a ~50 s seed of whole fixed-length GOPs and stream-copies it with
`-stream_loop`, so an hour of 1080p costs ~3 s and ~50 MB. `content="screen"`
(a still frame changing every 5 s, the default) behaves like a screen
recording under phash-skip; `"testsrc"` is the constant-motion worst case.
`audio="speech"` loops a two-voice dialogue rendered with macOS `say`
(`make_speech_audio`), so VAD, Whisper and the speaker pass do real work — a
sine track is silence to VAD. `clip_cells(rows, duration=, clip_seconds=)`
writes `H:MM:SS` ranges spread across the whole file. **For ground truth, use a
real recording**: every media bench takes `--source PATH` (symlinked, never
copied; the JSON keeps only its basename, size and mtime).

**Synthetic fixtures miss what real files do.** The first real 58-minute
recording (1080p60, four B-frames per P-frame) cost 520 CPU-seconds per scan
where the 30 fps fixture had suggested 187, and that gap is where
reference-only decode came from. Real files also carry edit lists (frame 0 of
a trimmed file decodes 200 discarded frames first: 490 ms against 180 ms for a
frame at 100 s), 4K AV1, and multi-part participants. To profile a whole
project without touching it, point `-i` at the media, copy only the sheet and
`clipgen.json` somewhere disposable, and keep the browser tab from opening:

```bash
mkdir -p /tmp/proj/out && cp study.xlsx /tmp/proj/ && cp clipgen.json /tmp/proj/out/
BROWSER=/usr/bin/true uv run clipgen.py --open -s /tmp/proj/study.xlsx \
    -i /path/to/real/media -o /tmp/proj/out --no-input --profile-sample &
curl -s "http://127.0.0.1:8089/api/profile?reset=1" > /dev/null   # open a window
# ...load a page, run a job...
curl -s "http://127.0.0.1:8089/api/profile?reset=1" | python3 -m json.tool | less
```

Wait for `/studio/api/sheet` to answer 200 before the first window:
`/api/status` answers while the boot shell is still up. One window per page
load gives `resources` (CPU, footprint, wakeups), the route table with
`cpu`, and the sampler's `top_own`. That is how the Screenspace page's
twelve frame-0 preloads (3.9 s of ffmpeg, +105 MB transient) were found.

## Step 3 — Capture a baseline

Run twice; trust only what reproduces (same discipline as
[test-perf](../test-perf/SKILL.md)).

```bash
uv run clipgen.py --ss-task change P01 --ss-threshold 0.05 --ss-interval 0.1 \
    -i /tmp/ssbench -o /tmp/ssbench/out --profile 2>&1 | grep "profile |"
```

`--ss-threshold` (and the tool's other required flags) is load-bearing: without
it `change` / `similarity` / `inactivity` / `flow` / `template` refuse to
build a task, and the report is just `probe.run` — which looks like a
fast-filter skip. **For the whole-sweep comparison, don't hand-roll the
per-tool loop** — `tests/perf/scan_bench.py` owns the canonical flag set per
tool, builds the fixture on demand, wipes each tool's output dir (a cached
manifest hides the callback), and diffs runs as JSON:

```bash
uv run python tests/perf/scan_bench.py --save /tmp/base.json     # baseline
# ...make the change...
uv run python tests/perf/scan_bench.py --compare /tmp/base.json --fail-on 10
```

The fixture is rebuilt when its probed duration, size, frame rate or audio
presence differs from the bench's spec — a leftover 120 s (or 640×360)
`/tmp/ssbench/bench_P01.mp4` would otherwise ignore `--duration 15` and poison
`--compare`. The harness prints `fixture … Ns` at the start of a run.

**Reading a bench run.** Each repetition is a fresh `uv run clipgen.py`
process (the OS file cache is whatever it is — nothing here is "cold").
`--runs` defaults to 3 and every sample is kept; the table shows the
**median**, min and median absolute deviation of subprocess elapsed time (the
primary, end-to-end metric) beside the breakdown columns, and a `status` per
row: `ok`, `invalid` (a repetition exited non-zero, recorded no work, or left
its output short — any bad repetition voids the row, so a good run can never
hide a bad one), `incomparable` (the baseline did a different amount of work,
e.g. a different frame or clip count), or `regression`. Exit codes follow the
worst row: 1 regression, 2 usage, 3 invalid, 4 incomparable. `--compare`
refuses a baseline recorded on another fixture spec or workload, prints every
environment difference (chip, cores, memory, Python, ffmpeg, tuning settings —
never the commit), and needs `--allow-env-mismatch` to proceed across them.
Thresholds: `--fail-on PCT` on the median, `--fail-abs SECONDS`, and
`--fail-metric elapsed|callback|cpu` (`clip` / `whisper` in place of `callback`
for the other benches); with both thresholds set a regression must exceed
both. The `cpu` column is clipgen plus its ffmpeg children, the axis a decode
change moves when `elapsed` barely does; a baseline saved before the column
existed is `incomparable` on it. `--deep` runs are diagnostics and refuse
`--save`/`--compare`. `clip_bench`'s carded scenarios are `invalid` on an ffmpeg
without `drawtext` (clipgen disables cards for the run; the bench reports that
rather than a faster "carded" row).

Template and Shape use a seeded top-left 20%-frame region. This keeps their
reference non-degenerate while measuring bounded correlation instead of a
full-frame reference. Shape is part of the default non-OCR sweep. Drill into
its scale correlations with the same workload:

```bash
uv run python tests/perf/scan_bench.py --tools shape --deep --runs 2
```

`--tools color,text` narrows the sweep (`text` is off by default: OCR is 10×
slower and pins ~0.8 GB RSS per pooled engine — 3.3 GB at the default auto
pool of 4). For a single tool the direct CLI form is still useful (unique
`-o` dir per run):

```bash
uv run clipgen.py --ss-task color P01 --ss-target-color '#FF0000' \
    --ss-tolerance 20,30,30 --ss-interval 0.1 -i /tmp/ssbench -o /tmp/ssbench/cb-color --profile
```

**The clip pipeline has the same harness** — `tests/perf/clip_bench.py` runs
three scenarios (plain clips, carded clips, a carded reel) against a
generated video+sheet fixture and reports `pipeline.clip`, the pool
parallelism ratio, and the titlecard copy/reencode split, with the same
`--save`/`--compare`/`--runs` treatment:

```bash
uv run python tests/perf/clip_bench.py --save /tmp/clipbase.json
uv run python tests/perf/clip_bench.py --compare /tmp/clipbase.json --fail-on 10
```

`--duration` rebuilds the video *and* the sheet when the existing file's length
does not match, and timestamps stay inside that length (an MM:SS with SS > 59
is dropped at parse). Same `fixture … Ns` line as scan_bench. Two opt-in
scenarios cover the paths whose cost grows with clip length:
`clips-reencode` (`REENCODING`) and `clips-compress` (`MAX_FILESIZE_MB` = 0.1,
so every clip takes the two-pass encode). Neither setting has a CLI flag, so
`run_clipgen(overrides=)` sets `config` before `cli.main` runs.

**Transcription has one too** — `tests/perf/transcribe_bench.py` runs
`--transcribe-sources` (`whisper`, then `speakers` with `--set TRANSCRIBE_SPEAKERS=4`) on a speech
fixture and reports the profiler's own `whisper_xrt`, the PCM decode, the speaker
pass split (`speakers.decode` / `embed` / `cluster`) and `peak_rss_mb`, which
grows with the recording: the whole track is held as 16 kHz float32. The
`speakers` row needs `build/vendor/speakers/speaker_embed.onnx` (the pin in
`build/fetch_binaries.py`). **Pure steps get `tests/perf/scale_bench.py`**: no
media, synthetic N, fastest-of-3 per size, a fitted exponent and `--project N`
— it is how a cubic step shows up in seconds instead of a session that never
finishes.

**Investigate answers have one** — `tests/perf/investigate_bench.py` asks the
in-app loop ten fixed questions about a generated study with the installed
Qwen models (9B at 32k, 2B at 16k and capped to 8k) and scores each answer from
the stored record. Run it before and after changing a tool's wording, a
result's shape or `LLM_INVESTIGATE_SYSTEM`: `--save base.json`, then
`--compare base.json`. A full pass takes most of an hour on a GPU; narrow it
with `--setups` and `--questions`. It never runs in CI.

**Tiers, scaling and rates.** Every media bench has `--tier smoke` (the
default, the short regression gate; its fixture and workload meta are unchanged
so old baselines still compare) and `--tier session`: an hour of OBS-like 1080p
(`bc.SESSION_VIDEO`), the default 1.0 s scan interval, 180 s clips spread
across the file, one repetition, its own `/tmp/*-session` input dir. Explicit
flags beat the tier. Rows carry `media_s`, `xrt` (media seconds per wall
second — scanned or transcribed source, or summed clip length) and
`s_per_media_hour`. `--scale 600,1800,3600` reruns the workload at each fixture
length and fits cost against it: `slope` per media hour, `base` (start-up
overhead), and the exponent between the two longest points — `flat`
(cutting a fixed set of clips should be), `linear` (a scan), or `superlinear`
(> 1.15: investigate). It is a diagnostic: no `--save`/`--compare`. Timeouts
grow with the media (`max(1800, 3 × media)`; `--timeout` overrides), and a run
that hits one is `invalid` with the reason, never a hang. scan_bench's `path`
column says which decode ran: `full`, `ref` (reference frames only), or `key`
(keyframes only) from the `scan.decode_mode.*` count labels.

```bash
uv run python tests/perf/scan_bench.py --tier session --tools change,color
uv run python tests/perf/scan_bench.py --tier session --scale 600,1800,3600 --tools change
uv run python tests/perf/clip_bench.py --tier session --scenarios clips,reel,clips-reencode
uv run python tests/perf/clip_bench.py --source ~/rec/P07.mp4 --clip-seconds 240
uv run python tests/perf/transcribe_bench.py --tier session
uv run python tests/perf/scale_bench.py --only cluster --project 6000
```

Live server: launch with `--profile`, then `curl http://127.0.0.1:8089/api/profile`
(404 without the flag; `?reset=1` snapshots then clears atomically, bracketing
a window; the label map is under `labels`, see Step 1). The first call pays
for the `env` probes (git, `ffmpeg -version`); they are cached after that, so
later windows carry none of the profiler's own children in `child_cpu_s`.

Browser: `uv sync --extra dev --extra ui` (~1 s from cache; `/check` uninstalls the
ui extra). **The workload bench is `tests/ui/ui_bench.py`** — it builds the
real-sized fixtures, proves each page loaded all of them (a DOM count that
must equal the fixture's count before anything is timed), and times a fixed
set of interactions each on its own condition, never a sleep:

```bash
CLIPGEN_UI_CHECK=1 uv run --extra ui python tests/ui/ui_bench.py --save /tmp/ui.json
CLIPGEN_UI_CHECK=1 uv run --extra ui python tests/ui/ui_bench.py --compare /tmp/ui.json --fail-on 15
CLIPGEN_UI_CHECK=1 uv run --extra ui python tests/ui/ui_bench.py --scenarios idle --soak 60
```

| Scenario | Workload | Timed actions |
|---|---|---|
| `studio` | 200 rows × 12 participants | `filter` (severity → 50 rows), `restore` (→ 200), `queue` (ten cells → Generate enabled) |
| `transcripts` | 2400 segments (P01), 100 (P02) | `search`, `clear-search`, `switch` (→ P02's 100 rows), `restore` |
| `screenspace` | 2000 events on the fixture video | `open-results` (first chunk), `drain` (scroll the lazy list to all 2000), `filter` (confidence 0.6), `switch-pane`, `switch-back` |
| `idle` | the six pages, default fixture | a sampled soak per page, second half as a background tab |
| `composer` | a 3 h 1080p participant: 60 cuts, 40 sheet markers, 2000 events, 200 marks | `zoom-in` (to the 200× cap), `zoom-reset` |
| `studio-scrub` | the same 3 h source | `sprite-30s`/`-180s`/`-600s`, `audio-30s`/`-180s`/`-600s`: the hover-scrubber routes near the file's end, status recorded per fetch |

`--tier session` raises Transcripts to 6000 segments (three hours at the real
~2000/hour), moves Screenspace onto the 3 h video, and adds `composer` and
`studio-scrub` to the default list (they always use the long project).

The table shows subprocess-free **elapsed** (browser context open → last
condition met) as median/min/MAD plus each action's median ms; `--fail-metric
load` switches the thresholds to `domContentLoaded`. Rows, status words, exit
codes and `--compare` rules are the same as the backend benches. Every run
writes `<work>/runs/<scenario>-<n>.json` — the load capture, each action's ms
with the counts observed before and after and the server's
`/api/profile?reset=1` window for it, the workload counts asserted, page
errors, and the screenshot in `<work>/shots/` (look at it: a green run that
photographs an empty page is the failure this harness exists to catch).

For one page and a hand-rolled input, `shot.py --perf` is still the tool;
`--perf-output PATH` saves the same object the `perf-json:` line prints, plus
page errors and the screenshot path:

```bash
CLIPGEN_UI_CHECK=1 uv run --extra ui python tests/ui/shot.py studio \
    --perf --sheet /tmp/gridbench.xlsx --wait 2000 --perf-output /tmp/studio-perf.json \
    --eval "return document.querySelectorAll('#sheetGrid tbody tr').length"
```

Sanity-check the `--eval` count before trusting `perf | studio.renderGrid`. A
drifted sheet layout yields a silently small grid, not an error. A CDP metric
the build does not report prints as `perf | <name> unsupported`, never as 0;
the same goes for `longtasks` when the browser lacks the observer.

Each `--perf` run prints `perf | ` lines (CDP layout/script/heap metrics,
navigation/resource timing, the clipgenPerf measures) plus one `perf-json:`
line for parsing; the server's `profile | ` route report follows at exit.
The `perf | api <path> start= dur= bytes=` lines are the **boot waterfall**:
every API fetch in start order. Read them for the shape, not the totals — a
fetch whose `start=` equals another's `start=` + `dur=` is a serial chain
(one round trip the page waits out before issuing the next), and a `dur=`
far above the route's `avg=` in the exit report is a cold hit (see `first=`
above). The static files are deliberately left out; `resources.count` and
`resources.transferSize` cover them, and `--soak` covers what happens after.

**`--input` needs a sheet that matches it.** Participants come from the
sheet's columns first, then disk. With the 6-row UI fixture workbook still
loaded, its `P01` column resolves to the *fixture's* study name and wins over
`bench_P01.mp4` on disk (`has_video: false`), so Screenspace and Composer
never reach their ready selector and `--perf` reports a page that showed no
media. Pass a sheet whose study name matches the videos (`--sheet` with the
clip_bench workbook, or a gridbench workbook renamed to the study), or read
the Transcripts and Overview numbers, which do not need a video.
`--trace /tmp/page.trace.json` writes a Chrome trace for Perfetto — the
"open DevTools" of last resort. The headless shell's paint metrics are only
indicative; add `--full-chromium` when paint fidelity matters.

**Leaks and idle churn — `--soak SECONDS`.** Load-time numbers say nothing
about a page that merely sits open: pollers re-rendering into the DOM,
listeners re-bound per tick, payloads retained per poll. `--perf --soak 60`
samples every `--soak-interval` (5 s) for the window and prints one
trajectory per counter — `soak.Nodes` / `soak.JSEventListeners` /
`soak.JSHeapUsedSize` / `soak.Documents` / `soak.transferSize` as `first ->
last (slope/min)`, `soak.poll.<page>.<name> n=a -> b (visible …/min, hidden
…/min)`, `soak.longtasks`, and a `soak.samples` line with every reading.
`--soak-hidden` emulates a background tab for the second half (Chromium
never hides a headless page on its own), so a poller that should pause
reads as `hidden +0.0/min` and one that does not is caught. **Sustained
growth is a signal to investigate, not proof of a leak** — a toast or a
clock moves a few nodes, and the JS heap oscillates with GC; read the slope
over the whole window, never two points. The `idle` scenario of `ui_bench.py`
does this for all six pages. Read the server's exit report alongside it:
`route` lines with a large `bytes=` ÷ `n=` are the polls to slim.

```bash
CLIPGEN_UI_CHECK=1 uv run --extra ui python tests/ui/shot.py transcripts \
    --perf --soak 60 --soak-hidden --output /tmp/tsbench
```

## Step 4 — Interpret

- `scan.decode_wait` dominates → the scan is decode-bound: look at the decode
  knobs (`SCREENSPACE_DECODE_SKIP`, GOP/interval) in [PERFORMANCE.md](../../PERFORMANCE.md), not the callback.
  Check `scan.decode_mode.*` first: `full` on H.264 means the reference probe
  refused (span under 120 s, no droppable frames, or a gap over 15% of the
  interval). **A scan's wall time is the larger of ffmpeg's pipeline and the
  callbacks, not their sum**: a reader thread keeps two frames ahead, so
  ffmpeg decodes while a callback runs. `decode_wait` is the time the consumer
  sat with an empty queue. Decode-bound: a real 58-min 1080p60 `change` and
  `color` scan both take 56 s with callbacks of 16.7 s and 3.6 s, so a faster
  callback buys nothing there. Callback-bound: on the synthetic screen-content
  hour, `flow` takes 16.4 s with 13.4 s of callback.
- Measured dead ends on the decode path, so nobody repeats them: reading the
  raw-frame pipe costs 0.5 ms per 1080p frame whatever the method (`read`,
  `readinto`, reused buffer), and a `socketpair` with 7 MB buffers moved wall
  time by nothing; `-hwaccel videotoolbox` is 7x slower in wall time even with
  `select` before `hwdownload` (hardware decode is serial);
  `-skip_loop_filter` saves 20% but changes pixels; `-threads 4` doubles wall.
- `child_peak=` on the `mem` line is the largest single ffmpeg. It found the
  4K titlecard fallback: three wraps at 2.7 GB each, 40 s apiece, because
  libx264 starts 1.5 threads per core whatever else is running. A subprocess
  pool has to divide the cores itself (`video.encode_pool`, which now caps
  the pooled software encodes above 1440p).
- `scan.callback` dominates → analysis-bound: per-frame CV work is the target.
  The proven shape is redundant work across consecutive frames — frame N processed
  again at step N+1 (`blur_gray`, `flow_downscale` carries), or the same conversion
  twice in one frame (`compute_phash(gray=)`).
- `*_cache.miss` climbing on repeat requests → a cache key or invalidation bug.
- **Whisper** prints a per-run `profile | whisper <file>:` line —
  `prepare` / `decode` / `callback` plus `audio` / `file` / `vad` / `xrt`.
  `prepare` is *not* overhead: faster-whisper loads audio, extracts features and
  runs VAD + language detection eagerly inside `model.transcribe()` before
  yielding anything, so that is where the `TRANSCRIBE_VAD_*` cost lands. **The
  realtime factor divides audio by `prepare + decode`, never decode alone** —
  measured on a 30 s file, enabling VAD moved `prepare` 0.185 s → 0.641 s while
  `decode` collapsed 1.138 s → 0.000 s, so a decode-only ratio reports *infinity*
  and would endorse the knob no matter what it did. `audio` << `file` means a
  truncated or cancelled run; `vad/file` is the VAD win. A cold HF cache puts the
  model download inside `transcribe.model_load`, so a first run is orders of
  magnitude larger and is not a regression.
- `sheets.*` — the **count** is the invariant, the duration is only the symptom.
  `sheets.get_all_values n=1` per sheet load is `build_sheet_context`'s documented
  "exactly one API call"; anything higher is the redundant-fetch regression
  [PERFORMANCE.md](../../PERFORMANCE.md) opens with, and AGENTS.md warns
  rate-limiting surfaces as silently skipped timestamps rather than an error. A
  large `sheets.backoff_sleep` means throttling, not a slow sheet. A local
  `.xlsx` emits `sheets.excel_load` for the openpyxl read; the adapter's
  in-memory `get_all_values` is unlabelled (it is not an API call).
- `pipeline.clip ÷ pipeline.pool_wall` is **effective parallelism**, the number
  `CLIP_PARALLEL_WORKERS` is otherwise tuned blind against (`ffmpeg.run.*` times
  each encode but knows nothing about overlap). Both labels are shared by all five
  clip pools — CLI, reel regeneration, and Studio's three — because the knob is
  global. A ratio near 1.0 with several clips queued means the pool is serializing.
- `workflows.batch_child ÷ workflows.batch_wall` is the same ratio for
  `WORKFLOWS_BATCH_WORKERS`. `workflows.node <type>` splits a graph so a slow
  Transcribe node is not mistaken for canvas overhead (`workflows.renderAllNodes`).
- `probe.run` is probe I/O (duration / props / keyframe gap). It is *not*
  folded into `ffmpeg.run.*` — a reel-validation storm is a probe problem, and
  `_parallel_probe` cannot be proven if the label does not exist.
- `titlecard.copy` vs `titlecard.reencode` counts (not durations) tell you which
  wrap path ran; `titlecard.wrap` is the wall including card encodes. A generate
  that is all `reencode` is the concat-demuxer missing its copy-safe gate.
- `heatmap.gif` / `heatmap.rolling` is post-scan work, not `scan.callback`. A
  drop in callback with an unchanged heatmap total means the CV win did not
  touch GIF encode. The encode itself frame-differences in numpy
  (`_delta_frames`) before handing PIL palette frames with `optimize=False`;
  if `--profile-deep heatmap` ever shows `putdata` / `get_flattened_data`
  again, PIL's own per-frame delta (a Python tuple of every pixel) is back —
  it was 8-10 ms of a 1280×720 frame's ~15 ms. `heatmap.gifs` is the pair wall (same ratio as
  `pipeline.clip ÷ pipeline.pool_wall`): near 2.0 means the cumulative and
  rolling encodes overlapped; near 1.0 means they ran back-to-back.
- `heatmap.grid_layers` is the per-cell circle drawing for a grid tool
  (flow/change/attention), hoisted out of the GIF pair so the PNG and both GIFs
  share one pass instead of replaying the results four times. It is *outside*
  `heatmap.gifs`, so a grid tool's post-scan cost is `grid_layers + gifs` — read
  them together or the total looks like it halved when the work only moved.
  Expect the pair wall to sit near 2.0 once it is hoisted: what was left in the
  threads (numpy folds + PIL's encoder) parallelizes, whereas the circle loop
  it replaced measured **0.82×** — slower in two threads than in one.
- `ocr.slot_wait` is time OCR reads spent waiting for room under
  `SCREENSPACE_OCR_READS` / `SCREENSPACE_OCR_MAX_PIXELS`. Raise the pixel limit
  only when this is large *and* `peak_rss` leaves headroom. Text and Numbers
  scans read on `ocr-read` threads, so `scan.callback.text` is mostly waiting.
- `route <rule>` totals expose which endpoints actually cost; `poll.*` tick counts
  expose pollers that fail to pause when hidden (a twice-recurring bug class).
- **`route` never includes a streamed body — read `stream <rule>` for those.**
  Flask's `after_request` runs on the `Response` object before the WSGI server
  iterates the generator, so `route /studio/api/generate` reports the time to
  *build* the generator (~0.1 ms) no matter how long the clips take. Verified on
  a real one-clip run: `route` 0.000 s vs `stream` 0.077 s, with `ffmpeg.run.cut`
  0.023 s nested inside. The two are separate families on purpose — a drain's
  cost is server-side job execution, not request handling. Persistent SSE
  channels get `sse.open <rule>` as a **count only**: an `EventSource`'s lifetime
  measures how long a tab stayed open, and it auto-reconnects, so a duration
  would shrink the more broken the stream is. The bounded summary-token stream is
  the exception and *is* timed, because it ends when the run ends.
- **`stream.first <rule>` is the perceived latency of a drain** — time to the
  first chunk, which the `stream` total cannot show: a generate that streams
  its first cached clip at 10 ms and finishes at 40 s and one that sits silent
  for 20 s then floods have the same total. Optimize `stream.first` for
  time-to-first-response (see the two-pass pattern in
  [PERFORMANCE.md](../../PERFORMANCE.md)); `stream` for throughput. `bytes=` on
  `stream` is the UTF-8 size that crossed the wire. `stream.complete` /
  `stream.error` / `stream.disconnect <rule>` count how drains ended — a
  `disconnect` count climbing on a poll-driven page is a tab closing
  mid-generate, an `error` count is the route raising after its first chunk.
- `longtasks` / `cdp.LayoutCount` → render work; check DocumentFragment batching and
  rAF-throttling per [CODE-REVIEW.md](../../CODE-REVIEW.md).

**Overlapping work — `operations` in the JSON and on `/api/profile`.** The
label table sums across every job in the process; when a Studio generate and
a Screenspace scan overlap it cannot say which one a slow `ffmpeg.run.cut`
belonged to. Each job is also an operation record: clip batches (`clips` from
the CLI, `generate` / `intake` / `reel` / `regenerate` from Studio), every
`screenspace_task`, `transcribe` / `speakers` task and thinking `agent`, and
`workflow_run` / `workflow_batch` (children carry the batch as `parent`; a
scan a workflow node launches carries the run). Fields: `id` (the task or
run id — never a label), `kind`, `meta`, `queued_at` / `started_at` /
`ended_at`, `queue_wait_s` / `run_s` / `elapsed_s` (the one additive
identity), `outcome` (`completed`, `failed`, `cancelled`, `paused`,
`abandoned` for a streamed response the client dropped, or the task's own
terminal status), `work` (clips cut, results found, segments), `cpu_s` /
`child_cpu_s` / `mem_delta_mb` (process-wide readings at start and end, so
overlapping jobs each see the other's share; `mem_peak_mb` with
`--profile-sample`) and `measures` — the labels recorded by threads working for it. Measures are
**inclusive**: a `pipeline.pool_wall` contains its `pipeline.clip` seconds,
so never add them. `active` lists running jobs (read it mid-run), `recent`
the last 100 finished, `evicted` how many fell off either list. A large
`queue_wait_s` on `screenspace_task`s is `SCREENSPACE_PARALLEL_WORKERS`
saturating; a long `run_s` with small measures is time spent outside any
labelled span.

**Downloading a deep profile.** The printed top-15 is a start; the full
`cProfile` stats of a finished deep label come as a `.prof` file:
`--profile-output p.json` writes them beside it as `p.deep/<label>.prof`
(listed under `deep_files`), and on a live server `GET /api/profile/deep`
lists the labels while `GET /api/profile/deep/file?label=<label>` downloads
one (409 while a span with that label is still running — reading it would
stop the profiler). Open with `uv run python -c "import pstats;
pstats.Stats('p.deep/scan.callback.color.prof').sort_stats('cumulative').print_stats(30)"`
or `snakeviz`.

## Step 5 — Prove the fix

Same input, same command, main vs. branch, both runs reproduced. The optimized
bucket must drop; an untouched bucket (usually `decode_wait`) is your control and
must not move. Any hot-path change needs a bit-identical-output test alongside it
(exact equality, not tolerance — see `test_mean_gray_diff_equals_numpy_mean_absdiff`).
Paste the before/after `profile |` lines into the commit body and PR.
