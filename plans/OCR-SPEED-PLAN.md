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

## Result (2026-12-22, M4 Pro)

Status: done. Three changes landed, each its own commit.

| Change | Effect |
| --- | --- |
| Detection scales the short side up to 160 px, not 736 (`DET_LIMIT_SIDE`) | 14 scan scenarios: 77.0 s to 12.7 s |
| Recognition runs one line at a time | the same scenarios: 12.5 s to 8.6 s |
| Multitool Text/Numbers steps reuse readings while their crop is static | P02, two steps, 100 s: 175 reads to 87, 8.4 s to 4.9 s, same 75 events |

Against the engine before these changes:

- Nine Text/Numbers scans on P02, P08, P12 and P17: 113.5 s to 31.5 s including decode. One finds nothing before or after. No hit lost, nine gained (eight are P12's health value, 684).
- Corpus of 334 images: 88.9 s to 32.3 s. 204 read differently, mostly split words that now read as one line, plus low-contrast lines that were missed before.
- Real losses in the corpus include a faint corner watermark (P10), `Hudson` read as `Hudnon` (P12), the `p` of `point a Marshal` (P02), the small `OF` in a logo (P04), `Loot` and `375M` on enhanced crops (P05, P12), and one tiny Korean sample. Sizes up to 400 px win back at most two strings and cost more.

Why 160: with no upscaling, small HUD crops lost 5 hits; 96 px lost 1; 128 to 320 px lost none. 160 sits inside that range.

Why recognition keeps the 320 px minimum width: dropping it saves another 15%, but icons then read as confident one-glyph text.

## Not built

- **Skipping the upside-down check**: about 4%, and rotated text would stop reading. Later replaced: the angle model turned short upright numbers over, so a low-scoring line is now read both ways instead. Accepted cost: upside-down short numbers often read confidently as other text (`86` as `98`, `50%` as `%0%`) and are never turned. On 768 synthetic images each, misreads went from 51 to 9 upright and from 243 to 385 upside down.
- **Reusing boxes on static frames**: plain scans already skip static frames (`_is_static_skip`); the Multitool change covers the rest.
- **A one-line region option**: detection is about half of what remains, so it would gain at most 2x for a new control. Revisit if scans still feel slow.

Full-frame regions gain least: at 1080p the detector already ran near native size.

## How to re-measure

`scripts/ocr_lab.py` (`score --label before`, then `score`), back-to-back in one sitting, plus real Text and Numbers scans compared hit by hit.
