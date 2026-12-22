# Whisper on the Mac GPU (whisper.cpp + Metal)

Status: **closed: whisper.cpp rejected; faster-whisper runs on the Mac GPU instead.**

The switch was built and tested (kept on the `henedl/klin5-whispercpp` branch, unmerged). It was fast, but the transcripts read worse than faster-whisper's: base split think-aloud lines mid-sentence and missed words faster-whisper got (P03 "Yennefer"), and turbo above beam 2 collapsed into unpunctuated lowercase runs. A line-mending pass fixed most of the splitting, not the rest. Quality wins over speed.

What shipped instead: CTranslate2 4.9's Metal backend (`TRANSCRIBE_DEVICE` auto → `mps`, float16, CPU fallback on a failed load) plus the engine-independent line mender (`transcripts._line_mender`). On P18 (81 min; called P17 below):

| | Time | WER | Lines ending mid-sentence |
|---|---|---|---|
| faster-whisper base, CPU (before) | 112 s | 12.2% / 13.2% | 32% |
| faster-whisper base, Mac GPU + mender | 71 s | 11.6% / 12.7% | 15% |
| faster-whisper turbo, Mac GPU | 226 s | 6.3% / 7.9% | 0% (short lines: one sentence each) |

P03 base keeps its paragraph lines (7 against 8 on CPU). Float16 math changes single words: GPU base misses "Yennefer" on P03 where CPU base hears it. Windows is unchanged (CPU).

The whisper.cpp investigation below is kept for the record.

## Why

CTranslate2, the engine under faster-whisper, has no Metal backend, so on Apple Silicon transcription runs on the CPU and the GPU sits idle. A spike with whisper.cpp 1.9.5 (Homebrew bottle, Metal on) on P03 (9.5 min, 303 spoken words), with clipgen's decode settings (English, beam 2, the default prompt, 8 threads):

| Engine | Model | Wall | WER vs large-v3 reference |
|---|---|---|---|
| faster-whisper, CPU | large-v3-turbo | 26.6 s | 4.6% |
| whisper.cpp, Metal | large-v3-turbo | 8.3 s | 7.6% |
| whisper.cpp, Metal | large-v3-turbo q5_0 | 6.6 s | 13.2% (default VAD tuning) |
| faster-whisper, CPU | base | 5.6 s | 9.9% |
| whisper.cpp, Metal | base | 2.6 s | 15.5% (default VAD tuning) |

The WER gap is not settled. The reference came from faster-whisper with the same Silero VAD settings, so it shares the CPU path's segmentation. Reading the outputs side by side, whisper.cpp got lines right that the reference got wrong ("Though you could stand to improve some things" vs "Good stand to improve some things"). whisper.cpp's WER swung from 7.6% to 32% with VAD settings alone. The best run used `--vad -vt 0.05 -vsd 1000 -vp 1000 -vmsd 30`. Without VAD it loops on non-speech ("Don't let it go!" ×20).

## Long-file test (P17, 81 min of think-aloud speech, 8.5k words)

No hand-corrected reference, so each run is scored against large-v3 from both engines. The two references disagree by 8.5%, which is the noise floor. Scores use the bench's normalized WER (fillers dropped, okay/ok and gonna/going to unified).

| Run | Wall | WER vs faster-whisper large-v3 | WER vs whisper.cpp large-v3 |
|---|---|---|---|
| faster-whisper base, CPU (today's default) | 112 s | 12.2% | 13.2% |
| faster-whisper turbo, CPU | 598 s | 6.6% | 8.3% |
| whisper.cpp turbo, Metal, whole file | 129 s | 7.6% | 7.0% |
| whisper.cpp turbo, Metal, 120 s chunks + previous text as prompt | 187 s, first lines after 5 s | 7.5% | 8.1% |
| whisper.cpp turbo, Metal, 120 s chunks, no previous text | 176 s | 9.3% | 9.0% |
| whisper.cpp turbo, no carried prompt | 164 s | 8.4% | 8.6% |
| whisper.cpp large-v3, Metal, beam 5 | 321 s | 8.4% | n/a |
| faster-whisper large-v3, CPU, beam 5 | ~45 min | n/a | 8.5% |

- **Accuracy:** whisper.cpp turbo matches faster-whisper turbo (7.5 vs 7.4 average across both references) and halves base's error rate.
- **Speed:** 3.2x faster than faster-whisper turbo when streamed in chunks; about as fast as base while being far more accurate.
- **Word timing:** with DTW (`--dtw large.v3.turbo`, flash attention off, +13% time), word starts line up with speech onsets as well as faster-whisper's do: both peak at the same -100 ms shift with the same 2.5 dB loudness rise. whisper.cpp leaves token times on the VAD-shortened timeline while mapping segments back to the file, so the client must shift each segment's words; uncorrected, words drift by minutes.
- **CPU only** (`-ng`, 10-min slice): turbo at 12x realtime (50 s), beating faster-whisper turbo's ~74 s. This used Apple's Accelerate, so it says nothing about x86 Windows. That needs its own measurement.

## In-process library prototype

`whisper-server` answers one request at a time and only when it finishes, so streaming meant 2-minute chunks and parallel jobs queued. The C library has neither limit. The prototype (`.context/tmp/wcpp_ctypes.py` in the spike workspace) loads `libwhisper` 1.9.6 with `ctypes`: one model, one `whisper_state` per job, `whisper_full_with_state` per file. P17, turbo, Metal:

| | Result |
|---|---|
| Model load | 0.5 s |
| First segment | 15 s (VAD over the whole file runs first) |
| Whole file, DTW word timing | 154 s (32x realtime) |
| WER | 8.6% / 7.8% (whisper-cli with DTW: 8.7% / 8.0%) |
| Two files at once, one model | both done in 255 s, against 308 s one after the other; +500 MB |
| Stop | returns 0.18 s after the flag, keeping the segments so far |
| Word starts vs speech onsets | 3.3 dB peak rise at -100 ms (faster-whisper turbo: 2.5 dB at -100 ms) |

Findings the build must carry:

- **Segments stream** through `new_segment_callback`, but with DTW on, 1.9.6 passes a segment index as `n_new` and stops calling after the first 30 s window (`src/whisper.cpp`, the DTW block's loop bound). The prototype also flushes from `encoder_begin_callback` and keeps its own count. Patch it in our build and report it upstream.
- **Built-in VAD is unsafe with separate states**: it writes `ctx->state->vad_segments`, the shared state. The prototype runs whisper.cpp's standalone VAD API (`whisper_vad_segments_from_samples`), joins speech spans with 0.1 s gaps as whisper.cpp does, and maps segment *and* word times back with its own table. That also fixes the word-time drift.
- **Word timing needs DTW**, which needs flash attention off (+15% time). The timestamp-token method keeps flash attention on but lands far from onsets (0.45 dB rise). Reject it.
- **Set `greedy.best_of = 5`** (whisper-cli's value). The library default for beam search is -1, and leaving it cost about 1.3 WER points.
- **ctypes** mirrors `whisper_full_params` (304 bytes on arm64). A test compares the mirror to `whisper_full_default_params_by_ref` field by field at the pinned version. A native crash takes the app down, unlike a server process.

## Shape (whisper.cpp everywhere, in-process)

- `whisper_cpp.py`: the ctypes binding, model load and swap, VAD and time mapping, `transcribe(pcm, on_segment, cancel)` returning clipgen's segment shape with words.
- `transcripts.py`: `_transcribe_span` calls it. Edge snap, the window loop, multi-part timelines, manifest and worker stay. The model-status functions keep their names, so routes and pages barely change. `TRANSCRIBE_PARALLEL_JOBS` becomes states per model.
- Build: a stdlib script downloads the pinned whisper.cpp source (sha256), applies the callback patch, and builds `libwhisper` shared with Metal (macOS) or Vulkan (Windows). `build-binaries.yml` caches it on tag + flags + patch hash. PyInstaller collects the dylibs/DLLs.
- Models: GGML files as opt-in downloads into the config dir (the Redact pattern). Turbo (1.6 GB) replaces base as the default.
- Remove faster-whisper, CTranslate2, tokenizers, the PyAV stub and their spec entries.

## Cost

| | Bundle size | License |
|---|---|---|
| Removed: faster-whisper + CTranslate2 + tokenizers | -15 MB | MIT, MIT, Apache-2.0 |
| Added: libwhisper + ggml (base, cpu, metal, blas) | +7.9 MB on macOS | MIT |

The Windows Vulkan build is not measured yet. onnxruntime stays for the speaker pass and OCR. CI gains one cached cmake build per platform and a second native pin beside llama.cpp.

## Open questions

- Windows: Vulkan and CPU-only speed on x86, measured on a Windows runner.
- Glossary: whether a carried prompt biases as well as `hotwords`. Measure with a study-term fixture.
- First segment waits for VAD over the whole file (~10 s on 81 min). Running VAD per window would cut that.
