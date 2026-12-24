"""Build a very small Whisper model with random weights, for offline tests."""

import json
from pathlib import Path
from typing import Any

import numpy as np

_WIDTH = 8
_VOCAB = 51865  # the size faster-whisper reads as "multilingual"
_MELS = 80


def _tokens() -> list[str]:
    from faster_whisper.tokenizer import _LANGUAGE_CODES

    special = ["<|endoftext|>", "<|startoftranscript|>"]
    special += [f"<|{code}|>" for code in _LANGUAGE_CODES[:99]]
    special += ["<|translate|>", "<|transcribe|>", "<|startoflm|>", "<|startofprev|>"]
    special += ["<|nospeech|>", "<|notimestamps|>"]
    times = [f"<|{i * 0.02:.2f}|>" for i in range(1501)]
    words = [f"w{i}" for i in range(_VOCAB - len(special) - len(times))]
    return words + special + times


def _fill(spec: Any) -> None:
    """Give every empty weight a random array of the shape its layer needs."""
    rng = np.random.default_rng(0)

    def weights(*shape: int) -> np.ndarray:
        return rng.normal(0, 0.1, shape).astype(np.float32)

    for side in (spec.encoder, spec.decoder):
        side.layer_norm.gamma = np.ones(_WIDTH, np.float32)
        side.layer_norm.beta = np.zeros(_WIDTH, np.float32)
        for layer in side.layer:
            blocks = [layer.self_attention, layer.ffn]
            if side is spec.decoder:
                blocks.append(layer.attention)
            for block in blocks:
                block.layer_norm.gamma = np.ones(_WIDTH, np.float32)
                block.layer_norm.beta = np.zeros(_WIDTH, np.float32)
            # Self-attention packs query, key and value; cross-attention packs the last two.
            shapes = [(layer.self_attention.linear, (3, 1))]
            if side is spec.decoder:
                shapes.append((layer.attention.linear, (1, 2, 1)))
            for linears, packs in shapes:
                for linear, pack in zip(linears, packs, strict=True):
                    linear.weight = weights(pack * _WIDTH, _WIDTH)
                    linear.bias = np.zeros(pack * _WIDTH, np.float32)
            for linear in (layer.ffn.linear_0, layer.ffn.linear_1):
                linear.weight = weights(_WIDTH, _WIDTH)
                linear.bias = np.zeros(_WIDTH, np.float32)
    for conv, channels in ((spec.encoder.conv1, _MELS), (spec.encoder.conv2, _WIDTH)):
        conv.weight = weights(_WIDTH, channels, 3)
        conv.bias = np.zeros(_WIDTH, np.float32)
    spec.encoder.position_encodings.encodings = weights(1500, _WIDTH)
    spec.decoder.position_encodings.encodings = weights(448, _WIDTH)
    spec.decoder.embeddings.weight = weights(_VOCAB, _WIDTH)
    spec.decoder.projection.weight = spec.decoder.embeddings.weight


def build_tiny_whisper(folder: Path) -> None:
    """Write a loadable CTranslate2 Whisper model and its tokenizer to *folder*."""
    from ctranslate2.specs import WhisperSpec
    from tokenizers import AddedToken, Tokenizer, decoders, models

    tokens = _tokens()
    spec = WhisperSpec(1, 1, 1, 1)
    _fill(spec)
    spec.register_vocabulary(tokens)
    first = tokens.index("<|en|>")
    spec.config.suppress_ids = []
    spec.config.suppress_ids_begin = []
    spec.config.lang_ids = list(range(first, first + 99))
    spec.config.alignment_heads = [(0, 0)]
    spec.validate()
    spec.optimize(quantization="int8")
    folder.mkdir(parents=True, exist_ok=True)
    spec.save(str(folder))

    tokenizer = Tokenizer(
        models.WordLevel({t: i for i, t in enumerate(tokens)}, unk_token="w0")
    )
    tokenizer.decoder = decoders.Fuse()
    tokenizer.add_special_tokens(
        [AddedToken(t, special=True) for t in tokens if t.startswith("<|")]
    )
    tokenizer.save(str(folder / "tokenizer.json"))
    assert json.loads((folder / "config.json").read_text(encoding="utf-8"))["lang_ids"]
