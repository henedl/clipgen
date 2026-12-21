# Whisper on the Mac GPU (whisper.cpp + Metal)

Status: **spike done, build not started.**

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

## Before building

1. Hand-correct the P03 reference in Transcripts, and add a second real-speech file with more words (P03 has 303; one word is 0.33 points).
2. Re-run both engines against it with `tests/perf/transcribe_bench.py --reference`. Build only if whisper.cpp turbo is within 1 WER point of faster-whisper turbo.

## Shape (if it clears the bar)

- `TRANSCRIBE_ENGINE`: `auto` | `faster-whisper` | `whisper.cpp`. Auto picks whisper.cpp on Apple Silicon when its binary and model are present. Windows and Linux stay on faster-whisper.
- Binary: a pinned `whisper-server` built in CI (releases ship source only), added to `build/fetch_binaries.py` like `llama-server`. Gate it behind the transcription AI switch.
- Client: a thin HTTP client beside `llm_client.py`. `transcripts._transcribe_span` dispatches on the engine and keeps the edge snapper, window loop, cancel checks and segment shape unchanged.
- Models: GGML files as opt-in downloads into the config dir (the Redact pattern), with sizes and licenses in `WHISPER_MODELS`.

## Open questions

- Word timestamps: whisper.cpp's DTW (`-dtw large.v3.turbo`) vs faster-whisper's. The karaoke highlight and edge snap depend on them.
- Hotwords: whisper.cpp has `--prompt` only. The study glossary would ride in the prompt, which decays over long files.
- Cancel: the server processes a whole request. Stop needs per-window requests or an abort endpoint.
- Two at once: `TRANSCRIBE_PARALLEL_JOBS` splits CPU threads. On the GPU a second job likely just queues.
