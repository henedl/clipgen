# clipgen-ocr-lab — Correct text readings by hand and score OCR settings

A person corrects what clipgen read on real frames; `scripts/ocr_lab.py` then scores any mix of
Text and Numbers settings against those corrections. It is a development tool and never ships.

## Privacy: read the handover folder only

- `~/clipgen-ocr-samples` holds frames, text and answers from private recordings. **Agents never
  open it**, and never print from it in an experiment.
- `~/clipgen-ocr-handover` is for agents: `handover.md` and `images/`. It has counts for every
  answered image, and pictures with their text only for images the person ticked.
- `score` prints counts only, so an agent may run it. It also rewrites the handover folder.

## For the person

```bash
uv run python scripts/ocr_lab.py
```

The page opens in the browser. Choose a folder, tick recordings, optionally drag a box over the
part to read, and collect. Then answer with the keys shown on the page, and press **Score**.
Answers are saved one by one, so stopping and restarting is safe.

## For the agent

1. Read `~/clipgen-ocr-handover/handover.md`. "Random images" is the fairer figure: they are
   drawn by how much text they hold, while hard images are picked for weak readings.
2. Try settings. Lower-case names are Text task parameters, upper-case names are `config` settings,
   and `region` is `x,y,w,h` in percent of the frame:

   ```bash
   uv run python scripts/ocr_lab.py score --try "ocr_confidence_threshold=0.8" \
       --try "SCREENSPACE_CV_RESOLUTION_SCALE=2 ocr_preprocess=true"
   ```

3. Test a new idea by adding a function to `EXPERIMENTS` in the script. It gets clipgen's read
   function and the pixels, so it can change the picture first or filter readings after. Compare it
   with `--try "experiment=NAME"`.
4. For a change in clipgen's own code, run `score --label before`, make the change, and run `score`
   again. The table shows both.

`close` means a Text search would still find the line. `false` is a reading where there is no text.

## Without recordings

`demo --folder /tmp/ocr` builds synthetic frames with known text (macOS fonts, Korean and Chinese
included) in `/tmp/ocr-samples` and scores them. `memory` reports what each whole-frame read adds to
peak memory; [bump-pins](../bump-pins/SKILL.md) uses both.
