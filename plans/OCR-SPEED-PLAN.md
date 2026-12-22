# OCR speed: tune the in-tree PP-OCR pipeline for screen regions

## Context

`source/ocr_engine.py` replaced rapidocr with a port of RapidOCR 3.9.2's pipeline at clipgen's settings. On purpose it reads the same text, scores and boxes as rapidocr did (334 images checked), so it carries rapidocr's speed too. Owning the pipeline means it can now be tuned for what Screenspace reads: small HUD and caption regions, never upside down, often one line.

Goal: faster Text and Numbers scans (and the Preview readout and calibration, which share the engine) with the same events found on real media.

## Where the time goes (measured 2026-12-22)

119 region crops from 8 real recordings (top/bottom strips, corners, a middle crop, small downscaled crops and grey crops), Apple Silicon, one engine:

| Stage | Share |
| --- | --- |
| Text detection (`Engine._detect`) | ~90% |
| Recognition (`Engine._recognize`) | ~6% |
| Upside-down check (`Engine._turn_upside_down`) | <1% |

Cause: `DET_LIMIT_SIDE = 736` with RapidOCR's `limit_type: min` scales an image *up* until its short side is 736 px. A 400×40 strip is detected at 7360×736. The median crop is detected at **17×** its own pixel count. The setting suits document photos, not screen regions.

## Candidates, largest expected gain first

| # | Change | Expected gain | Risk |
| --- | --- | --- | --- |
| 1 | Detect at a size that fits screen crops: cap the detection input near the crop's own size (after the existing 30 px minimum and padding), or switch to RapidOCR's `max` mode, which only shrinks large images | several-fold on detection, so most of the scan | Small text may be missed or boxes shift; readings change |
| 2 | Skip detection for one-line regions: run recognition on the whole crop | leaves ~6% of today's cost | Only right when the region holds one line; must be a per-task option, off by default |
| 3 | Skip the upside-down check | <1% | Screen text is never rotated 180°; synthetic rotated tests change |
| 4 | Reuse the previous frame's boxes while the region's pixels are unchanged (`screenspace_primitives._is_static_skip` already detects this) | depends on how static the HUD is | Stale boxes if the change test misses a text change |

Not worth pursuing: thread or batch tuning (sessions are already pooled per model, `SCREENSPACE_OCR_POOL_SIZE`), a second ONNX runtime, or CoreML/GPU providers (bundle size and per-platform behaviour, for a stage that #1 shrinks anyway).

## Steps

- [ ] 0. Commit a parity bench as `tests/perf/ocr_parity.py` (not in the default run): build the corpus from real recordings plus synthetic text, run the engine, dump `[(box, text, score)]` per image to JSON, and diff two dumps. The 2026-12-22 corpus and scripts lived in a workspace's `.context/tmp/ocr/` and are not kept.
- [ ] 1. Record a baseline with the current engine, plus `--profile` timings for a real Text scan and a real Numbers scan.
- [ ] 2. Implement #1 behind a module constant; compare readings and event counts against the baseline on real media. Readings may differ; judge on whether scans find the same events.
- [ ] 3. Implement #3 (one line plus test updates).
- [ ] 4. Implement #2 as a per-task parameter (one-line region), with a Screenspace param panel control and a default of off.
- [ ] 5. Decide on #4 after measuring how often regions are static in real recordings.

Each step is its own commit; one PR at the end. Update `agents/ARCHITECTURE.md` (the `ocr_engine.py` row says it matches RapidOCR exactly) and `agents/skills/bump-pins/SKILL.md` once readings no longer match.

## Verification

- Parity bench diff, reviewed by eye for every changed reading.
- `--ss-task text` / `--ss-task numbers` on real media (`--ss-span`, `--interval`), event counts and times compared with the baseline.
- `--profile` totals before and after for the same scans (back-to-back, same sitting: bench numbers drift between sittings).
- `tests/screenspace/` and `tests/test_ocr_engine.py` green.
