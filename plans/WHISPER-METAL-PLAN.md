# Whisper on the Mac GPU (whisper.cpp + Metal)

Status: **long-file test done (looks good), switch awaiting a go-ahead.**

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

## Before building

1. Hand-correct the P03 reference in Transcripts, and add a second real-speech file with more words (P03 has 303; one word is 0.33 points).
2. Re-run both engines against it with `tests/perf/transcribe_bench.py --reference`. Build only if whisper.cpp turbo is within 1 WER point of faster-whisper turbo.

## Shape (if it clears the bar)

- `TRANSCRIBE_ENGINE`: `auto` | `faster-whisper` | `whisper.cpp`. Auto picks whisper.cpp on Apple Silicon when its binary and model are present. Windows and Linux stay on faster-whisper.
- Binary: a pinned `whisper-server` built in CI (releases ship source only), added to `build/fetch_binaries.py` like `llama-server`. Gate it behind the transcription AI switch.
- Client: a thin HTTP client beside `llm_client.py`. `transcripts._transcribe_span` dispatches on the engine and keeps the edge snapper, window loop, cancel checks and segment shape unchanged.
- Models: GGML files as opt-in downloads into the config dir (the Redact pattern), with sizes and licenses in `WHISPER_MODELS`.

## Cost: two transcription engines

The shape above keeps faster-whisper (Windows, Linux, and the fallback) and adds whisper.cpp, so the bundle carries two engines. Measured on macOS arm64:

| | Bundle size | License |
|---|---|---|
| faster-whisper 1.2.1 | 1.5 MB | MIT |
| CTranslate2 4.7.1 (its engine) | 5.3 MB | MIT |
| tokenizers (only faster-whisper needs it) | 8.3 MB | Apache-2.0 |
| **whisper.cpp 1.9.6 `whisper-server`**, static build, Metal shaders embedded | **8.6 MB**, one file, system frameworks only | MIT (whisper.cpp and ggml) |

- **Size:** about 9 MB added to the macOS bundle. The Windows Vulkan build was not measured; llama.cpp's Vulkan build ships several DLLs, so expect more there. It can't reuse the ggml llama.cpp already ships: the two pin different ggml versions, so the static build stays separate. onnxruntime (64 MB) stays either way, since Silero VAD, the speaker pass and OCR all use it.
- **Model disk:** each engine has its own model format. A user who tries both keeps both copies, e.g. turbo at 1.6 GB (CTranslate2) plus 1.6 GB (GGML) or 0.6 GB (GGML q5_0). Downloads stay opt-in.
- **CI:** releases ship source only, so `build-binaries.yml` gains a whisper.cpp build per platform (cmake, ~2 min on macOS), a pin in `build/fetch_binaries.py` and a `pin-health` URL. It's a second native pin to bump alongside llama.cpp.
- **Licensing:** all MIT, plus Apache-2.0 for tokenizers, which is already shipped. The GGML weights are OpenAI's Whisper weights, also MIT. The license list and About page get one more MIT entry.
- **Code:** two decode paths behind one segment shape, and every transcription setting needs a mapping or a "faster-whisper only" note: hotwords, word timestamps, batching, `TRANSCRIBE_PARALLEL_JOBS`.

Alternative: **whisper.cpp everywhere** (Metal on macOS, Vulkan or CPU on Windows, like llama.cpp). That drops faster-whisper, CTranslate2 and tokenizers (~15 MB) for one engine. whisper.cpp's server already has what clipgen uses, so the work is wiring, not missing features:

- **Glossary:** `carry_initial_prompt` re-sends the prompt with every 30 s window, as faster-whisper's `hotwords` does. clipgen would put the study terms in that prompt.
- **Word timing:** `verbose_json` returns per-word `t0`/`t1`, plus `t_dtw` when the server starts with `--dtw large.v3.turbo` (one DTW preset per model). Whether it lines up as well as faster-whisper's for the karaoke highlight and edge snap is the check.
- **Cancel:** the server aborts decoding when the client closes the connection.
- **VAD:** built in, using Silero like faster-whisper, but with different defaults (see the spike).

The build is cacheable: key the CI cache on the pinned tag plus the cmake flags, as the OpenCV wheel job does. Decide between one engine and two once the accuracy check is done.

## Open questions

- Word timestamps: whisper.cpp's DTW timing vs faster-whisper's on real speech.
- Glossary: whether a carried prompt biases as well as `hotwords`. Measure with a study-term fixture.
- Two at once: `TRANSCRIBE_PARALLEL_JOBS` splits CPU threads. On the GPU a second job likely just queues.
