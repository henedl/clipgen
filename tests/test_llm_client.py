"""Tests for the llm_client transport layer (llama-server router mode).

Agent-specific behavior (summarization, citation linking) lives in
tests/test_thinking_agents.py.
"""

import email.message
import http.client
import http.server
import json
import os
import socketserver
import subprocess
import sys
import threading
import time
import urllib.error
from email.message import Message
from contextlib import contextmanager
from pathlib import Path
from unittest.mock import MagicMock, patch

import pytest

import llm_client

# A 32 GB Apple machine: every catalog model gets its largest window.
_ROOMY = {"memory_mb": 32768, "gpu": "apple"}


@pytest.fixture(autouse=True)
def _isolated_models_dir(tmp_path, monkeypatch):
    """Point the models dir and external caches into tmp.

    Without the env overrides, is_model_installed/download_model would probe
    the host's real llama.cpp cache and HF hub via _find_external_gguf.
    """
    monkeypatch.setattr(
        llm_client.start_settings, "config_dir", lambda: tmp_path / "cfg"
    )
    monkeypatch.setattr(llm_client.hardware, "profile", lambda: dict(_ROOMY))
    # No live window unless a test sets one.
    monkeypatch.setattr(llm_client, "_router_window", lambda stem: None)
    monkeypatch.setenv("LLAMA_CACHE", str(tmp_path / "no-llama-cache"))
    monkeypatch.setenv("HF_HUB_CACHE", str(tmp_path / "no-hub"))
    monkeypatch.setenv("OLLAMA_MODELS", str(tmp_path / "no-ollama"))


def _chunk(piece: str, finish: str | None = None) -> dict:
    return {"choices": [{"delta": {"content": piece}, "finish_reason": finish}]}


def _sse_lines(*chunks: dict, done: bool = True) -> list[bytes]:
    """Encode each chunk dict as an SSE data line, plus the [DONE] marker."""
    lines = [b"data: " + json.dumps(c).encode("utf-8") + b"\n" for c in chunks]
    if done:
        lines.append(b"data: [DONE]\n")
    return lines


def _make_streaming_resp(lines: list[bytes]) -> MagicMock:
    """Build a mock response object whose readline() yields *lines* then b""."""
    queue = list(lines) + [b""]
    closed = {"flag": False}

    def _readline() -> bytes:
        if closed["flag"] or not queue:
            return b""
        return queue.pop(0)

    def _close() -> None:
        closed["flag"] = True

    resp = MagicMock()
    resp.readline.side_effect = _readline
    resp.close.side_effect = _close
    return resp


class TestSuggestedModels:
    def test_entries_are_downloadable_hf_refs(self):
        """download_model() refuses anything without a ``user/repo`` part."""
        names = [m["name"] for m in llm_client.SUGGESTED_MODELS]
        assert len(names) == len(set(names))
        for m in llm_client.SUGGESTED_MODELS:
            assert "/" in m["name"]
            assert m["size_mb"] > 0
            assert m["description"]
            assert m["label"]
            assert isinstance(m["rank"], int) and m["rank"] >= 1
            user, rest = m["name"].split("/", 1)
            repo, quant = rest.split(":", 1)
            assert llm_client.model_name(m["name"]) == f"{user}--{repo}--{quant}"

    def test_default_model_is_in_the_catalog(self):
        """The shipped default must be one the settings rows can download."""
        import config

        # Compare stems: an earlier test may leave the value in stem form.
        stems = {llm_client.model_name(m["name"]) for m in llm_client.SUGGESTED_MODELS}
        assert llm_client.model_name(config.LLM_SUMMARY_MODEL) in stems


class TestModelFit:
    """The memory-fit heuristic behind the Summaries recommendation widget."""

    _real_window = staticmethod(llm_client._router_window)

    @pytest.mark.parametrize(
        ("memory_mb", "levels"),
        [
            (8192, ["fits", "tight", "too_big", "tight"]),
            (16384, ["fits", "fits", "fits", "fits"]),
            (32768, ["fits", "fits", "fits", "fits"]),
        ],
    )
    def test_fit_levels_by_machine(self, memory_mb, levels):
        hw = {"memory_mb": memory_mb, "gpu": "apple"}
        got = [
            llm_client.model_fit(m["name"], m["size_mb"], hw)["level"]
            for m in llm_client.SUGGESTED_MODELS
        ]
        assert got == levels

    def test_unknown_memory_is_unknown(self):
        fit = llm_client.model_fit(_LARGE, 5417, {"memory_mb": 0})
        assert fit["level"] == "unknown"
        assert fit["context"] == llm_client.MIN_CONTEXT
        assert llm_client.recommend_model({"memory_mb": 0}) is None
        assert llm_client.fit_note({}) == "Could not read this machine's memory."

    def test_recommendation_picks_top_rank_that_fits(self):
        # Catalog order breaks rank ties, so Qwen 2B beats Gemma E2B.
        by_rank: dict[int, str] = {}
        for m in llm_client.SUGGESTED_MODELS:
            by_rank.setdefault(m["rank"], m["name"])
        assert (
            llm_client.recommend_model({"memory_mb": 8192, "gpu": "apple"})
            == by_rank[1]
        )
        assert (
            llm_client.recommend_model({"memory_mb": 16384, "gpu": "apple"})
            == by_rank[3]
        )

    @pytest.mark.parametrize(
        ("memory_mb", "context", "level"),
        [
            (24576, 32768, "fits"),
            (15000, 16384, "fits"),
            (14200, 8192, "fits"),
            (12000, 8192, "tight"),
        ],
    )
    def test_window_steps_down_when_memory_is_short(self, memory_mb, context, level):
        fit = llm_client.model_fit(
            _LARGE, 5417, {"memory_mb": memory_mb, "gpu": "apple"}
        )
        assert (fit["context"], fit["level"]) == (context, level)

    def test_need_counts_weights_kv_scratch_and_projector(self, monkeypatch):
        fit = llm_client.model_fit(_LARGE, 5417, _ROOMY)
        # Weights × 1.25, 512 scratch, 876 projector, 32 KB per token.
        assert fit["need_mb"] == int(5417 * 1.25 + 512 + 876 + 32 * 32768 / 1024)
        assert fit["context"] == 32768
        monkeypatch.setattr(llm_client.config, "LLM_VISION_ENABLED", False)
        assert llm_client.model_fit(_LARGE, 5417, _ROOMY)["need_mb"] == (
            fit["need_mb"] - 876
        )

    def test_no_gpu_caps_the_window(self):
        fit = llm_client.model_fit(_LARGE, 5417, {"memory_mb": 65536, "gpu": "none"})
        assert fit["context"] == 16384
        small = llm_client.model_fit(_SEEING, 1222, {"memory_mb": 65536, "gpu": "none"})
        assert small["context"] == 16384

    def test_hand_added_models_keep_the_smallest_window(self):
        fit = llm_client.model_fit("handmade", 4000, _ROOMY)
        # The guessed KV cost keeps the old 1024 MB reserve at 8192 tokens.
        assert fit["context"] == 8192
        assert fit["need_mb"] == int(4000 * 1.25 + 1024)

    def test_context_tokens_follow_this_machine(self, monkeypatch):
        assert llm_client.context_tokens(_LARGE) == 32768
        assert llm_client.context_tokens(llm_client.model_name(_LARGE)) == 32768
        assert llm_client.context_tokens(_SEEING) == 16384
        assert llm_client.context_tokens("handmade") == 8192
        assert llm_client.context_tokens("") == 8192
        monkeypatch.setattr(
            llm_client.hardware, "profile", lambda: {"memory_mb": 0, "gpu": "apple"}
        )
        assert llm_client.context_tokens(_LARGE) == 8192

    @pytest.mark.parametrize(
        ("models", "window"),
        [
            # The live router gives less than the plan: prompts follow it.
            ([{"id": "STEM", "status": {"args": ["--ctx-size", "8192"]}}], 8192),
            ([{"id": "STEM", "status": {"args": ["-c", "16384"]}}], 16384),
            # More than the plan, no flag, or 0 (the model's own maximum): the plan.
            ([{"id": "STEM", "status": {"args": ["--ctx-size", "65536"]}}], 32768),
            ([{"id": "STEM", "status": {"args": ["--jinja"]}}], 32768),
            ([{"id": "STEM", "status": {"args": ["--ctx-size", "0"]}}], 32768),
            # Not listed yet: our router restarts with the preset.
            ([{"id": "other", "status": {"args": []}}], 32768),
            # A plain llama-server lists no args: assume the smallest window.
            ([{"id": "STEM"}], 8192),
        ],
    )
    def test_context_tokens_respect_the_live_server(self, monkeypatch, models, window):
        stem = llm_client.model_name(_LARGE)
        for model in models:
            model["id"] = stem if model["id"] == "STEM" else model["id"]
        monkeypatch.setattr(llm_client, "_router_models", lambda: models)
        monkeypatch.setattr(llm_client, "_router_window", self._real_window)
        assert llm_client.context_tokens(_LARGE) == window
        # The preset and the deadline keep the plan.
        assert llm_client.planned_context(_LARGE) == 32768

    def test_deadline_grows_with_window_and_without_gpu(self, monkeypatch):
        assert llm_client._deadline_seconds("handmade") == round(600 + 8192 * 0.02)
        assert llm_client._deadline_seconds(_LARGE) == round(600 + 32768 * 0.02)
        monkeypatch.setattr(
            llm_client.hardware, "profile", lambda: {"memory_mb": 32768, "gpu": "none"}
        )
        assert llm_client._deadline_seconds(_LARGE) == round(600 + 16384 * 0.06)

    def test_no_gpu_drops_one_rank(self):
        by_rank = {m["rank"]: m["name"] for m in llm_client.SUGGESTED_MODELS}
        hw = {"memory_mb": 32768, "gpu": "none"}
        assert llm_client.recommend_model(hw) == by_rank[2]
        assert llm_client.fit_note(hw) == "No GPU detected, larger models run slowly."
        assert llm_client.fit_note({"memory_mb": 32768, "gpu": "apple"}) == ""


class TestModelLabelAndCardUrl:
    """The pickers resolve a friendly name and a source page from either form."""

    def test_catalog_ref_and_stem_both_resolve(self):
        entry = llm_client.SUGGESTED_MODELS[0]
        stem = llm_client.model_name(entry["name"])
        assert llm_client.model_label(entry["name"]) == entry["label"]
        assert llm_client.model_label(stem) == entry["label"]
        repo = entry["name"].split(":", 1)[0]
        assert (
            llm_client.model_card_url(entry["name"]) == f"https://huggingface.co/{repo}"
        )
        assert llm_client.model_card_url(stem) == f"https://huggingface.co/{repo}"

    def test_non_catalog_models_get_nothing(self):
        """A hand-dropped GGUF has no repo to name, and a guess would be wrong."""
        assert llm_client.model_label("my-model-q4") == ""
        assert llm_client.model_card_url("my-model-q4") == ""
        assert llm_client.model_card_url("acme/unknown:Q4_K_M") == ""
        assert llm_client.model_card_url("") == ""


class TestModelName:
    def test_hf_ref_maps_to_deterministic_stem(self):
        assert (
            llm_client.model_name("unsloth/Qwen3.5-9B-GGUF:Q4_K_M")
            == "unsloth--Qwen3.5-9B-GGUF--Q4_K_M"
        )

    def test_bare_stem_passes_through(self):
        assert llm_client.model_name("my-model-q4") == "my-model-q4"

    def test_gguf_suffix_is_tolerated(self):
        assert llm_client.model_name("my-model-q4.gguf") == "my-model-q4"

    def test_ref_without_quant(self):
        assert llm_client.model_name("acme/tiny") == "acme--tiny"

    def test_model_file_lands_in_models_dir(self):
        path = llm_client.model_file("acme/tiny:Q8_0")
        assert path == llm_client.models_dir() / "acme--tiny--Q8_0.gguf"


class TestIsAvailable:
    @patch("llm_client.urllib.request.urlopen")
    def test_returns_true_when_server_responds(self, mock_urlopen):
        mock_urlopen.return_value.__enter__ = MagicMock()
        mock_urlopen.return_value.__exit__ = MagicMock()
        assert llm_client.is_available() is True
        assert "/health" in mock_urlopen.call_args[0][0].full_url

    @patch("llm_client.urllib.request.urlopen")
    def test_returns_false_on_connection_error(self, mock_urlopen):
        mock_urlopen.side_effect = urllib.error.URLError("refused")
        assert llm_client.is_available() is False

    @patch("llm_client.urllib.request.urlopen")
    def test_returns_false_on_timeout(self, mock_urlopen):
        mock_urlopen.side_effect = TimeoutError()
        assert llm_client.is_available() is False


class TestListModels:
    def test_scans_gguf_files(self, tmp_path):
        directory = llm_client.models_dir()
        directory.mkdir(parents=True)
        (directory / "beta.gguf").write_bytes(b"GGUF" + b"\0" * 10)
        (directory / "alpha.gguf").write_bytes(b"GGUF")
        (directory / "notes.txt").write_text("ignored")
        models = llm_client.list_models()
        assert [m["name"] for m in models] == ["alpha", "beta"]
        assert models[1]["size_bytes"] == 14

    def test_missing_dir_returns_empty(self):
        assert llm_client.list_models() == []


class TestIsModelInstalled:
    def test_file_present(self):
        directory = llm_client.models_dir()
        directory.mkdir(parents=True)
        (directory / "acme--tiny--Q8_0.gguf").write_bytes(b"GGUF")
        assert llm_client.is_model_installed("acme/tiny:Q8_0") is True

    def test_file_absent(self):
        assert llm_client.is_model_installed("acme/tiny:Q8_0") is False

    def test_empty_model_name(self):
        assert llm_client.is_model_installed("") is False

    def test_reuses_supplied_installed_list(self):
        installed = [{"name": "acme--tiny--Q8_0", "size_bytes": 4}]
        assert llm_client.is_model_installed("acme/tiny:Q8_0", installed) is True
        assert llm_client.is_model_installed("other/x:Q4_K_M", installed) is False


class TestExternalCaches:
    """Ecosystem caches (llama.cpp, HF hub) are honored before downloading."""

    def _llama_cache(self, tmp_path, monkeypatch):
        cache = tmp_path / "llamacache"
        cache.mkdir()
        monkeypatch.setenv("LLAMA_CACHE", str(cache))
        return cache

    def _hub(self, tmp_path, monkeypatch):
        hub = tmp_path / "hub"
        hub.mkdir()
        monkeypatch.setenv("HF_HUB_CACHE", str(hub))
        return hub

    def test_hub_snapshot_match(self, tmp_path, monkeypatch):
        self._llama_cache(tmp_path, monkeypatch)
        hub = self._hub(tmp_path, monkeypatch)
        snap = hub / "models--acme--tiny" / "snapshots" / "abc123"
        snap.mkdir(parents=True)
        (snap / "tiny-Q8_0.gguf").write_bytes(b"GGUF")
        found = llm_client._find_external_gguf("acme/tiny:Q8_0")
        assert found == snap / "tiny-Q8_0.gguf"

    def test_llama_cache_mangled_name_match(self, tmp_path, monkeypatch):
        cache = self._llama_cache(tmp_path, monkeypatch)
        self._hub(tmp_path, monkeypatch)
        (cache / "unsloth_Qwen3.5-9B-GGUF_Qwen3.5-9B-Q4_K_M.gguf").write_bytes(b"GGUF")
        found = llm_client._find_external_gguf("unsloth/Qwen3.5-9B-GGUF:Q4_K_M")
        assert found is not None and found.name.startswith("unsloth_")

    def test_bare_stem_matches_llama_cache(self, tmp_path, monkeypatch):
        cache = self._llama_cache(tmp_path, monkeypatch)
        (cache / "local-model.gguf").write_bytes(b"GGUF")
        assert (
            llm_client._find_external_gguf("local-model") == cache / "local-model.gguf"
        )

    def test_quant_mismatch_finds_nothing(self, tmp_path, monkeypatch):
        cache = self._llama_cache(tmp_path, monkeypatch)
        self._hub(tmp_path, monkeypatch)
        (cache / "acme_tiny_tiny-Q2_K.gguf").write_bytes(b"GGUF")
        assert llm_client._find_external_gguf("acme/tiny:Q8_0") is None

    def test_q4km_does_not_match_iq4km(self, tmp_path, monkeypatch):
        self._llama_cache(tmp_path, monkeypatch)
        hub = self._hub(tmp_path, monkeypatch)
        snap = hub / "models--acme--tiny" / "snapshots" / "abc123"
        snap.mkdir(parents=True)
        (snap / "tiny-IQ4_K_M.gguf").write_bytes(b"IQ")
        (snap / "tiny-Q4_K_M.gguf").write_bytes(b"Q4")
        found = llm_client._find_external_gguf("acme/tiny:Q4_K_M")
        assert found == snap / "tiny-Q4_K_M.gguf"

    def test_installed_check_materializes_symlink(self, tmp_path, monkeypatch):
        cache = self._llama_cache(tmp_path, monkeypatch)
        self._hub(tmp_path, monkeypatch)
        (cache / "acme_tiny_tiny-Q8_0.gguf").write_bytes(b"GGUF")
        assert llm_client.is_model_installed("acme/tiny:Q8_0") is True
        target = llm_client.model_file("acme/tiny:Q8_0")
        assert target.is_symlink()
        assert target.read_bytes() == b"GGUF"
        # Served under the deterministic stem via the models-dir scan.
        assert [m["name"] for m in llm_client.list_models()] == ["acme--tiny--Q8_0"]

    def test_download_short_circuits_on_external(self, tmp_path, monkeypatch):
        cache = self._llama_cache(tmp_path, monkeypatch)
        self._hub(tmp_path, monkeypatch)
        (cache / "acme_tiny_tiny-Q8_0.gguf").write_bytes(b"GGUF")
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            assert llm_client.download_model("acme/tiny:Q8_0") is True
            mock_urlopen.assert_not_called()

    def test_no_external_no_link(self, tmp_path, monkeypatch):
        self._llama_cache(tmp_path, monkeypatch)
        self._hub(tmp_path, monkeypatch)
        assert llm_client.is_model_installed("acme/tiny:Q8_0") is False
        assert not llm_client.model_file("acme/tiny:Q8_0").exists()


class TestOllamaStore:
    """Ollama-installed models are discovered from manifests and reused."""

    def _seed(
        self, tmp_path, monkeypatch, namespace="library", name="llama3.2", tag="latest"
    ):
        root = tmp_path / "ollama"
        monkeypatch.setenv("OLLAMA_MODELS", str(root))
        blob = root / "blobs" / "sha256-abc"
        blob.parent.mkdir(parents=True)
        blob.write_bytes(b"GGUF-ollama")
        manifest = root / "manifests" / "registry.ollama.ai" / namespace / name / tag
        manifest.parent.mkdir(parents=True)
        manifest.write_text(
            json.dumps(
                {
                    "layers": [
                        {
                            "mediaType": "application/vnd.ollama.image.template",
                            "digest": "sha256:zzz",
                        },
                        {
                            "mediaType": "application/vnd.ollama.image.model",
                            "digest": "sha256:abc",
                        },
                    ]
                }
            )
        )
        return blob

    def test_manifest_discovery(self, tmp_path, monkeypatch):
        blob = self._seed(tmp_path, monkeypatch)
        records = llm_client._ollama_manifest_models()
        assert records == [{"stem": "llama3.2-latest", "path": blob, "size_bytes": 11}]

    def test_namespaced_model_stem(self, tmp_path, monkeypatch):
        self._seed(tmp_path, monkeypatch, namespace="acme", name="custom", tag="7b")
        assert llm_client._ollama_manifest_models()[0]["stem"] == "acme-custom-7b"

    def test_listed_alongside_own_models(self, tmp_path, monkeypatch):
        self._seed(tmp_path, monkeypatch)
        directory = llm_client.models_dir()
        directory.mkdir(parents=True)
        (directory / "own.gguf").write_bytes(b"GGUF")
        names = [m["name"] for m in llm_client.list_models()]
        assert names == ["own", "llama3.2-latest"]

    def test_stem_selection_links_blob(self, tmp_path, monkeypatch):
        blob = self._seed(tmp_path, monkeypatch)
        assert llm_client.is_model_installed("llama3.2-latest") is True
        target = llm_client.model_file("llama3.2-latest")
        assert target.is_symlink() and target.resolve() == blob

    def test_dangling_symlink_swept_from_list(self, tmp_path, monkeypatch):
        blob = self._seed(tmp_path, monkeypatch)
        assert llm_client.is_model_installed("llama3.2-latest") is True
        blob.unlink()  # e.g. `ollama rm`
        assert llm_client.list_models() == []
        assert not llm_client.model_file("llama3.2-latest").is_symlink()

    def test_missing_blob_not_offered(self, tmp_path, monkeypatch):
        blob = self._seed(tmp_path, monkeypatch)
        blob.unlink()
        assert llm_client._ollama_manifest_models() == []


class TestRouterRegistry:
    @patch("llm_client.urllib.request.urlopen")
    def test_router_model_ids_parses_data(self, mock_urlopen):
        resp = MagicMock()
        resp.read.return_value = json.dumps(
            {"data": [{"id": "a"}, {"id": "b"}]}
        ).encode()
        resp.__enter__ = MagicMock(return_value=resp)
        resp.__exit__ = MagicMock(return_value=False)
        mock_urlopen.return_value = resp
        assert llm_client._router_model_ids() == ["a", "b"]

    @patch("llm_client.urllib.request.urlopen")
    def test_router_model_ids_none_when_down(self, mock_urlopen):
        mock_urlopen.side_effect = urllib.error.URLError("refused")
        assert llm_client._router_model_ids() is None

    @patch("llm_client.start_server")
    @patch("llm_client._router_model_ids")
    def test_ensure_registered_noop_when_file_absent(self, mock_ids, mock_start):
        llm_client._ensure_registered("ghost")
        mock_ids.assert_not_called()
        mock_start.assert_not_called()

    @patch("llm_client.start_server")
    @patch("llm_client._router_model_ids")
    def test_ensure_registered_noop_when_id_present(self, mock_ids, mock_start):
        directory = llm_client.models_dir()
        directory.mkdir(parents=True)
        (directory / "known.gguf").write_bytes(b"GGUF")
        mock_ids.return_value = ["known"]
        llm_client._ensure_registered("known")
        mock_start.assert_not_called()

    @patch("llm_client.start_server")
    @patch("llm_client._terminate_server")
    @patch("llm_client._router_model_ids")
    def test_ensure_registered_restarts_owned_child(
        self, mock_ids, mock_term, mock_start, monkeypatch
    ):
        directory = llm_client.models_dir()
        directory.mkdir(parents=True)
        (directory / "fresh.gguf").write_bytes(b"GGUF")
        mock_ids.return_value = ["other"]
        monkeypatch.setattr(llm_client, "_server_proc", MagicMock())
        llm_client._ensure_registered("fresh")
        mock_term.assert_called_once()
        mock_start.assert_called_once()

    @patch("llm_client.start_server")
    @patch("llm_client._router_model_ids")
    def test_ensure_registered_warns_for_external_server(
        self, mock_ids, mock_start, monkeypatch
    ):
        directory = llm_client.models_dir()
        directory.mkdir(parents=True)
        (directory / "fresh.gguf").write_bytes(b"GGUF")
        mock_ids.return_value = ["other"]
        monkeypatch.setattr(llm_client, "_server_proc", None)
        llm_client._ensure_registered("fresh")
        mock_start.assert_not_called()


class TestUnloadModel:
    @patch("llm_client.urllib.request.urlopen")
    def test_posts_router_unload(self, mock_urlopen):
        mock_urlopen.return_value.__enter__ = MagicMock()
        mock_urlopen.return_value.__exit__ = MagicMock()
        assert llm_client.unload_model("acme/tiny:Q8_0") is True
        req = mock_urlopen.call_args[0][0]
        assert req.full_url.endswith("/models/unload")
        assert json.loads(req.data.decode()) == {"model": "acme--tiny--Q8_0"}

    @patch("llm_client.urllib.request.urlopen")
    def test_returns_false_on_connection_error(self, mock_urlopen):
        mock_urlopen.side_effect = urllib.error.URLError("refused")
        assert llm_client.unload_model("m") is False

    def test_a_request_waits_for_an_unload_being_sent(self, monkeypatch):
        """The request must reach the router after the unload, never before."""
        sending, finish = threading.Event(), threading.Event()
        order: list[str] = []

        def unload(_model):
            sending.set()
            finish.wait(5.0)
            order.append("unload")
            return True

        monkeypatch.setattr(llm_client, "unload_model", unload)
        monkeypatch.setattr(llm_client, "_materialize_external", lambda model: False)
        monkeypatch.setattr(llm_client, "_ensure_registered", lambda model: None)
        monkeypatch.setattr(
            llm_client,
            "_generate_attempt",
            lambda *a, **k: order.append("request") or "ok",
        )
        unloader = threading.Thread(target=llm_client.unload_if_idle, args=("m",))
        unloader.start()
        assert sending.wait(5.0)
        request = threading.Thread(
            target=llm_client.generate, args=("hi",), kwargs={"model": "m"}
        )
        request.start()
        request.join(0.05)
        assert order == []
        finish.set()
        unloader.join(5.0)
        request.join(5.0)
        assert order == ["unload", "request"]
        assert llm_client.models_in_use() == set()


class TestGenerate:
    @patch("llm_client.urllib.request.urlopen")
    def test_streams_and_concatenates_chunks(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("Hello"), _chunk(" world"), _chunk("", "stop"))
        )
        assert llm_client.generate("hi") == "Hello world"

    @patch("llm_client.urllib.request.urlopen")
    def test_request_shape(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("x", "stop"))
        )
        llm_client.generate("prompt text", model="acme/tiny:Q8_0", system="be brief")
        req = mock_urlopen.call_args[0][0]
        assert req.full_url.endswith("/v1/chat/completions")
        body = json.loads(req.data.decode())
        assert body["model"] == "acme--tiny--Q8_0"
        assert body["stream"] is True
        assert body["chat_template_kwargs"] == {"enable_thinking": False}
        # Progress chunks keep a long prompt read under the socket timeout.
        assert body["return_progress"] is True
        assert body["messages"] == [
            {"role": "system", "content": "be brief"},
            {"role": "user", "content": "prompt text"},
        ]

    @patch("llm_client.urllib.request.urlopen")
    def test_no_system_message_when_absent(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("x", "stop"))
        )
        llm_client.generate("prompt text")
        body = json.loads(mock_urlopen.call_args[0][0].data.decode())
        assert [m["role"] for m in body["messages"]] == ["user"]

    @patch("llm_client.urllib.request.urlopen")
    def test_uses_config_model_by_default(self, mock_urlopen, monkeypatch):
        monkeypatch.setattr(llm_client.config, "LLM_SUMMARY_MODEL", "acme/tiny:Q8_0")
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("x", "stop"))
        )
        llm_client.generate("hi")
        body = json.loads(mock_urlopen.call_args[0][0].data.decode())
        assert body["model"] == "acme--tiny--Q8_0"

    @patch("llm_client.urllib.request.urlopen")
    def test_returns_none_on_empty_stream(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(_sse_lines(_chunk("", "stop")))
        assert llm_client.generate("hi") is None

    @patch("llm_client.urllib.request.urlopen")
    def test_skips_malformed_sse_lines(self, mock_urlopen):
        lines = [
            b": keep-alive comment\n",
            b"data: {not json}\n",
            b"garbage without prefix\n",
        ] + _sse_lines(_chunk("ok", "stop"))
        mock_urlopen.return_value = _make_streaming_resp(lines)
        assert llm_client.generate("hi") == "ok"

    @patch("llm_client.urllib.request.urlopen")
    def test_error_chunk_returns_none(self, mock_urlopen):
        lines = [b'data: {"error": {"message": "boom"}}\n']
        mock_urlopen.return_value = _make_streaming_resp(lines)
        assert llm_client.generate("hi") is None

    @patch("llm_client.start_server")
    @patch("llm_client.urllib.request.urlopen")
    def test_returns_none_on_http_error(self, mock_urlopen, mock_start):
        mock_urlopen.side_effect = urllib.error.HTTPError(
            "url", 400, "Bad Request", email.message.Message(), None
        )
        assert llm_client.generate("hi") is None
        mock_start.assert_not_called()

    @patch("llm_client.urllib.request.urlopen")
    def test_cancel_event_set_before_call_returns_none(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("never", "stop"))
        )
        evt = threading.Event()
        evt.set()
        assert llm_client.generate("hi", cancel_event=evt) is None

    @patch("llm_client.urllib.request.urlopen")
    def test_on_token_fires_per_chunk_and_returns_joined(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("a"), _chunk("b"), _chunk("", "stop"))
        )
        seen: list[str] = []
        result = llm_client.generate("hi", on_token=seen.append)
        assert result == "ab"
        assert seen == ["a", "b"]

    @patch("llm_client.urllib.request.urlopen")
    def test_on_token_error_does_not_break_stream(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("a"), _chunk("b"), _chunk("", "stop"))
        )

        def _boom(_piece: str) -> None:
            raise RuntimeError("callback broke")

        assert llm_client.generate("hi", on_token=_boom) == "ab"


def _tool_delta(index, arguments, name="", call_id=""):
    function: dict = {"arguments": arguments}
    fragment: dict = {"index": index, "function": function}
    if name:
        function["name"] = name
        fragment.update(id=call_id, type="function")
    return {"choices": [{"delta": {"tool_calls": [fragment]}, "finish_reason": None}]}


_TOOLS = [{"type": "function", "function": {"name": "get_project", "parameters": {}}}]
_TOOLS_DONE = {"choices": [{"delta": {}, "finish_reason": "tool_calls"}]}


class TestChat:
    """Tool calling over the same stream ``generate`` reads."""

    @patch("llm_client.urllib.request.urlopen")
    def test_replays_a_recorded_two_call_turn(self, mock_urlopen):
        """A stream recorded from llama-server: two calls, arguments in fragments."""
        recorded = Path(__file__).parent / "fixtures" / "llm_tool_calls.sse"
        lines = [line + b"\n" for line in recorded.read_bytes().splitlines()]
        mock_urlopen.return_value = _make_streaming_resp(lines)

        turn = llm_client.chat([{"role": "user", "content": "find it"}], tools=_TOOLS)

        assert turn is not None
        assert turn["content"] == ""
        first, second = turn["tool_calls"]
        assert (first["name"], first["arguments"]) == (
            "search_transcript",
            {"query": "export button", "participant": "P01"},
        )
        assert (second["name"], second["arguments"]) == (
            "search_transcript",
            {"query": "upload"},
        )
        assert first["id"] and second["id"] and first["id"] != second["id"]

    @patch("llm_client.urllib.request.urlopen")
    def test_sends_the_conversation_and_tools_unchanged(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("done", "stop"))
        )
        messages = [
            {"role": "system", "content": "s"},
            {"role": "user", "content": "q"},
            {
                "role": "assistant",
                "content": "",
                "tool_calls": [{"id": "c1", "type": "function", "function": {}}],
            },
            {"role": "tool", "tool_call_id": "c1", "content": "{}"},
        ]

        turn = llm_client.chat(messages, tools=_TOOLS, model="acme/tiny:Q8_0")

        assert turn == {"content": "done", "tool_calls": []}
        body = json.loads(mock_urlopen.call_args[0][0].data.decode())
        assert body["messages"] == messages
        assert body["tools"] == _TOOLS
        assert body["model"] == "acme--tiny--Q8_0"
        assert body["stream"] is True

    @pytest.mark.parametrize("must_call", [False, True])
    @patch("llm_client.urllib.request.urlopen")
    def test_a_required_call_changes_only_the_reply(self, mock_urlopen, must_call):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("done", "stop"))
        )
        messages = [{"role": "user", "content": "q"}]
        llm_client.chat(messages, tools=_TOOLS, must_call=must_call)
        body = json.loads(mock_urlopen.call_args[0][0].data.decode())
        assert body.get("tool_choice") == ("required" if must_call else None)
        assert (body["messages"], body["tools"]) == (messages, _TOOLS)

    @patch("llm_client.urllib.request.urlopen")
    def test_text_beside_a_call_is_kept(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(
                _chunk("Let me look."),
                _tool_delta(0, "{}", name="get_project", call_id="c1"),
                _TOOLS_DONE,
            )
        )
        turn = llm_client.chat([{"role": "user", "content": "q"}], tools=_TOOLS)
        assert turn == {
            "content": "Let me look.",
            "tool_calls": [{"id": "c1", "name": "get_project", "arguments": {}}],
        }

    @patch("llm_client.urllib.request.urlopen")
    def test_arguments_that_are_not_an_object_come_back_as_none(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(
                _tool_delta(0, '{"query": "exp', name="search_transcript", call_id="a"),
                _tool_delta(1, "[1, 2]", name="get_project", call_id="b"),
                _tool_delta(2, "", name="get_project", call_id="c"),
                _TOOLS_DONE,
            )
        )
        turn = llm_client.chat([{"role": "user", "content": "q"}], tools=_TOOLS)
        assert turn is not None
        # Truncated JSON and a non-object are the caller's to report back.
        assert [c["arguments"] for c in turn["tool_calls"]] == [None, None, {}]

    @patch("llm_client.urllib.request.urlopen")
    def test_a_truncated_or_empty_turn_still_fails(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_tool_delta(0, "{}", name="get_project", call_id="c1"))
        )
        assert llm_client.chat([{"role": "user", "content": "q"}], tools=_TOOLS) is None
        assert "ended before completion" in llm_client.take_last_error()

        mock_urlopen.return_value = _make_streaming_resp(_sse_lines(_chunk("", "stop")))
        assert llm_client.chat([{"role": "user", "content": "q"}], tools=_TOOLS) is None
        assert "empty response" in llm_client.take_last_error()

    @patch("llm_client.urllib.request.urlopen")
    def test_generate_ignores_tool_calls(self, mock_urlopen):
        """A plain generate sends no tools and must not accept a tool-only turn."""
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(
                _tool_delta(0, "{}", name="get_project", call_id="c1"), _TOOLS_DONE
            )
        )
        assert llm_client.generate("hi") is None
        assert "tools" not in json.loads(mock_urlopen.call_args[0][0].data.decode())

    def test_chat_obeys_the_ai_switch(self, monkeypatch):
        monkeypatch.setattr(llm_client.config, "AI_ENABLED", False)
        assert llm_client.chat([{"role": "user", "content": "q"}], tools=_TOOLS) is None

    @patch("llm_client._do_generate")
    def test_a_retry_starts_from_no_calls(self, mock_run):
        """A refused connection restarts the request; stale fragments must go."""
        seen = []

        def run(body, *, tool_calls: list, cancel_event=None, on_token=None):
            seen.append(list(tool_calls))
            del tool_calls[:]
            tool_calls.append({"id": "c", "name": "get_project", "arguments": "{}"})
            return ""

        mock_run.side_effect = run
        turn = llm_client.chat([{"role": "user", "content": "q"}], tools=_TOOLS)
        assert turn is not None and len(turn["tool_calls"]) == 1
        assert seen == [[]]


class TestGenerateStreamTruncation:
    @patch("llm_client.urllib.request.urlopen")
    def test_eof_without_finish_reason_returns_none(self, mock_urlopen):
        # No finish_reason and no [DONE]: a mid-flight unload or server death.
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("partial "), _chunk("text"), done=False)
        )
        assert llm_client.generate("hi") is None

    @patch("llm_client.urllib.request.urlopen")
    def test_finish_reason_without_done_marker_still_returns_text(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            _sse_lines(_chunk("full"), _chunk("", "stop"), done=False)
        )
        assert llm_client.generate("hi") == "full"

    @patch("llm_client.urllib.request.urlopen")
    def test_non_dict_chunks_are_skipped(self, mock_urlopen):
        lines = [b"data: [1, 2, 3]\n"] + _sse_lines(_chunk("ok", "stop"))
        mock_urlopen.return_value = _make_streaming_resp(lines)
        assert llm_client.generate("hi") == "ok"

    @patch("llm_client.urllib.request.urlopen")
    def test_incomplete_read_is_handled_not_raised(self, mock_urlopen):
        resp = MagicMock()
        resp.readline.side_effect = http.client.IncompleteRead(b"partial")
        mock_urlopen.return_value = resp
        assert llm_client.generate("hi") is None

    @patch("llm_client.urllib.request.urlopen")
    def test_in_stream_error_is_not_reported_as_truncation(self, mock_urlopen):
        mock_urlopen.return_value = _make_streaming_resp(
            [b'data: {"error": "model overloaded"}\n']
        )
        llm_client.take_last_error()
        assert llm_client.generate("hi") is None
        reason = llm_client.take_last_error()
        assert "overloaded" in reason
        assert "stream ended" not in reason


class _SSEChatHandler(http.server.BaseHTTPRequestHandler):
    """Test HTTP handler that mimics llama-server /v1/chat/completions SSE.

    Behavior is selected by the request body's user message:
      - "complete" → send 3 SSE chunks + [DONE], finish quickly.
      - "block"    → send 1 chunk, then sleep so the connection blocks
                     readline() until shut down.
    """

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        body = json.loads(self.rfile.read(length).decode("utf-8"))
        prompt = body.get("messages", [{}])[-1].get("content", "")
        self.send_response(200)
        self.send_header("Content-Type", "text/event-stream")
        self.send_header("Transfer-Encoding", "chunked")
        self.end_headers()

        def _write_sse(obj) -> None:
            data = (
                b"data: "
                + (obj if isinstance(obj, bytes) else json.dumps(obj).encode("utf-8"))
                + b"\n\n"
            )
            self.wfile.write(b"%x\r\n" % len(data))
            self.wfile.write(data)
            self.wfile.write(b"\r\n")
            self.wfile.flush()

        try:
            if prompt == "complete":
                _write_sse(
                    {
                        "choices": [
                            {"delta": {"content": "Hello"}, "finish_reason": None}
                        ]
                    }
                )
                _write_sse(
                    {
                        "choices": [
                            {"delta": {"content": " world"}, "finish_reason": None}
                        ]
                    }
                )
                _write_sse({"choices": [{"delta": {}, "finish_reason": "stop"}]})
                _write_sse(b"[DONE]")
                self.wfile.write(b"0\r\n\r\n")
            elif prompt == "block":
                _write_sse(
                    {
                        "choices": [
                            {"delta": {"content": "Hello"}, "finish_reason": None}
                        ]
                    }
                )
                # Block; the test will close the socket via cancel.
                time.sleep(30)
        except (BrokenPipeError, ConnectionResetError, OSError):
            return

    def log_message(self, *_args, **_kwargs) -> None:
        return


@contextmanager
def _stub_chat_server():
    srv = socketserver.ThreadingTCPServer(("127.0.0.1", 0), _SSEChatHandler)
    srv.daemon_threads = True
    port = srv.server_address[1]
    thread = threading.Thread(
        target=lambda: srv.serve_forever(poll_interval=0.01), daemon=True
    )
    thread.start()
    try:
        yield f"http://127.0.0.1:{port}"
    finally:
        srv.shutdown()
        srv.server_close()


class TestServerAccess:
    """Only clipgen may call the AI server it starts, and only from here."""

    def _start(self, monkeypatch) -> MagicMock:
        popen = MagicMock()
        popen.return_value.poll.return_value = None
        answers = iter([False, True])
        monkeypatch.setattr(llm_client.subprocess, "Popen", popen, raising=False)
        monkeypatch.setattr(llm_client.shutil, "which", lambda name: "/bin/" + name)
        monkeypatch.setattr(llm_client, "is_available", lambda: next(answers))
        monkeypatch.setattr(llm_client, "_server_proc", None)
        monkeypatch.setattr(llm_client, "_started_sections", {})
        assert llm_client.start_server() is True
        return popen

    def test_the_router_refuses_other_origins_and_wants_the_key(self, monkeypatch):
        popen = self._start(monkeypatch)
        command = popen.call_args.args[0]
        assert command[command.index("--cors-origins") + 1] == "localhost"
        assert command[command.index("--host") + 1] == "127.0.0.1"
        key = popen.call_args.kwargs["env"]["LLAMA_API_KEY"]
        assert len(key) >= 32
        assert key == llm_client._api_key()
        # Every user of the machine can read the process list.
        assert not any(key in str(part) for part in command)

    def test_the_key_is_private_and_kept(self):
        assert llm_client._api_key() == ""
        key = llm_client._api_key(create=True)
        assert llm_client._api_key(create=True) == key
        path = llm_client.start_settings.config_json_path(llm_client._API_KEY_FILE)
        if os.name != "nt":
            assert path.stat().st_mode & 0o777 == 0o600

    @pytest.mark.parametrize(
        ("url", "sent"),
        [
            ("http://127.0.0.1:8790", True),
            ("http://localhost:8790", True),
            ("http://[::1]:8790", True),
            ("http://192.168.1.20:8790", False),
            ("https://models.example:443", False),
            ("http://127.0.0.1.example:8790", False),
        ],
    )
    def test_the_key_never_leaves_this_computer(self, monkeypatch, url, sent):
        key = llm_client._api_key(create=True)
        monkeypatch.setattr(llm_client.config, "LLM_BASE_URL", url)
        request = llm_client._server_request("/models")
        expected = f"Bearer {key}" if sent else None
        assert request.get_header("Authorization") == expected

    @patch("urllib.request.urlopen")
    def test_every_call_carries_the_key(self, mock_urlopen):
        key = llm_client._api_key(create=True)
        mock_urlopen.side_effect = OSError("down")
        llm_client.is_available()
        llm_client._router_models()
        llm_client.unload_model("m")
        with pytest.raises(OSError):
            llm_client._do_generate({"model": "m"})
        requests = [call.args[0] for call in mock_urlopen.call_args_list]
        assert len(requests) == 4
        assert {r.get_header("Authorization") for r in requests} == {f"Bearer {key}"}

    @pytest.mark.parametrize("host", ["0.0.0.0", "192.168.1.20", "models.example"])
    def test_no_server_starts_on_a_network_address(self, monkeypatch, host):
        monkeypatch.setattr(llm_client.config, "LLM_BASE_URL", f"http://{host}:8790")
        monkeypatch.setattr(llm_client.shutil, "which", lambda name: "/bin/" + name)
        monkeypatch.setattr(llm_client, "is_available", lambda: False)
        popen = MagicMock()
        monkeypatch.setattr(llm_client.subprocess, "Popen", popen, raising=False)
        assert llm_client.start_server() is False
        assert "not on this computer" in llm_client.take_last_error()
        popen.assert_not_called()

    def test_the_bundled_server_refuses_foreign_requests(self):
        """The real binary, when `build/fetch_binaries.py` has fetched it."""
        tests = Path(__file__).resolve().parent
        plat = "windows-x64" if sys.platform == "win32" else "macos-arm64"
        folder = tests.parent / "build" / "vendor" / plat / "bin"
        if sys.platform not in ("darwin", "win32") or not folder.is_dir():
            pytest.skip("no fetched llama-server")
        done = subprocess.run(
            [sys.executable, str(tests / "smoke_llama_server.py"), str(folder)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=60,
            check=False,
        )
        assert done.returncode == 0, done.stdout + done.stderr


class TestGenerateAgainstRealServer:
    """End-to-end tests against a real HTTP server.

    Mocking urlopen is not sufficient to exercise the cancel path because the
    abort relies on shutting down the underlying socket so a blocked
    readline() returns. These tests run against a stub HTTP server that
    blocks until the cancel actually closes the connection.
    """

    def test_streaming_completes_and_returns_text(self, monkeypatch):
        with _stub_chat_server() as url:
            monkeypatch.setattr(llm_client.config, "LLM_BASE_URL", url)
            assert llm_client.generate("complete") == "Hello world"

    def test_cancel_aborts_blocked_request_quickly(self, monkeypatch):
        with _stub_chat_server() as url:
            monkeypatch.setattr(llm_client.config, "LLM_BASE_URL", url)
            evt = threading.Event()
            # Trigger cancel shortly after the request starts so the watcher
            # has to shut down the underlying socket to unblock readline().
            timer = threading.Timer(0.2, evt.set)
            timer.start()
            start = time.monotonic()
            try:
                result = llm_client.generate("block", cancel_event=evt)
            finally:
                timer.cancel()
            elapsed = time.monotonic() - start
            assert result is None
            # Real abort should return well under the 30s server sleep and
            # under the urlopen connect timeout. Use a generous bound to
            # avoid flake on slow CI.
            assert elapsed < 5.0, f"Cancel took {elapsed:.2f}s — abort is broken"


class TestAutoStartServer:
    """Tests for the auto-start behavior when the server is not running."""

    @patch("llm_client.start_server")
    @patch("llm_client.urllib.request.urlopen")
    def test_retries_after_connection_refused(self, mock_urlopen, mock_start):
        refused = urllib.error.URLError(ConnectionRefusedError("refused"))
        mock_urlopen.side_effect = [
            refused,
            _make_streaming_resp(_sse_lines(_chunk("ok", "stop"))),
        ]
        mock_start.return_value = True
        assert llm_client.generate("hi") == "ok"
        mock_start.assert_called_once()

    @patch("llm_client.start_server")
    @patch("llm_client.urllib.request.urlopen")
    def test_returns_none_when_server_start_fails(self, mock_urlopen, mock_start):
        mock_urlopen.side_effect = urllib.error.URLError(
            ConnectionRefusedError("refused")
        )
        mock_start.return_value = False
        assert llm_client.generate("hi") is None

    @patch("llm_client.start_server")
    @patch("llm_client.urllib.request.urlopen")
    def test_does_not_start_server_on_other_errors(self, mock_urlopen, mock_start):
        mock_urlopen.side_effect = urllib.error.URLError("some DNS failure")
        assert llm_client.generate("hi") is None
        mock_start.assert_not_called()

    @patch("llm_client.subprocess.Popen")
    @patch("llm_client.is_available")
    @patch("llm_client.shutil.which")
    def test_start_server_polls_until_available(
        self, mock_which, mock_available, mock_popen, monkeypatch
    ):
        mock_which.return_value = "/usr/local/bin/llama-server"
        mock_available.side_effect = [False, False, True]
        mock_popen.return_value.poll.return_value = None
        monkeypatch.setattr(llm_client, "_START_POLL_INTERVAL", 0.01)
        assert llm_client.start_server() is True
        args = mock_popen.call_args[0][0]
        assert args[0] == "/usr/local/bin/llama-server"
        assert "--models-dir" in args
        assert "--no-webui" in args
        assert "--models-max" in args
        # Jinja enables tool calls. A router --ctx-size would override every preset.
        assert "--jinja" in args
        assert "--ctx-size" not in args
        assert "--models-preset" in args

    def test_http_error_detail_prefers_the_routers_own_message(self):
        """A 500 reason is "Internal Server Error"; the body names the model."""
        body = json.dumps(
            {"error": {"code": 500, "message": "model name=tiny failed to load"}}
        ).encode()
        exc = urllib.error.HTTPError(
            "http://x/v1/chat/completions",
            500,
            "Internal Server Error",
            Message(),
            None,
        )
        exc.read = lambda: body  # ty: ignore[invalid-assignment]
        assert llm_client._http_error_detail(exc) == "model name=tiny failed to load"

    def test_http_error_detail_falls_back_to_the_reason(self):
        exc = urllib.error.HTTPError(
            "http://x", 503, "Service Unavailable", Message(), None
        )
        exc.read = lambda: b"<html>nope</html>"  # ty: ignore[invalid-assignment]
        assert llm_client._http_error_detail(exc) == "Service Unavailable"

    def _load_error(self, model="tiny"):
        body = json.dumps(
            {"error": {"message": f"model name={model} failed to load"}}
        ).encode()
        exc = urllib.error.HTTPError(
            "http://x", 500, "Internal Server Error", Message(), None
        )
        exc.read = lambda: body  # ty: ignore[invalid-assignment]
        return exc

    @patch("llm_client._generate_with_load_retry")
    def test_generate_remembers_a_model_that_would_not_load(self, mock_run):
        """Discovery cannot predict this; only a failed load can teach it."""
        mock_run.side_effect = self._load_error()
        assert llm_client.generate("hi", model="tiny") is None
        assert "failed to load" in llm_client.load_failures()["tiny"]

    @patch("llm_client._generate_with_load_retry")
    def test_generate_forgets_the_mark_once_the_model_works(self, mock_run):
        """A llama.cpp upgrade can fix one, so the mark must not be permanent."""
        mock_run.side_effect = self._load_error()
        llm_client.generate("hi", model="tiny")
        assert "tiny" in llm_client.load_failures()

        mock_run.side_effect = None
        mock_run.return_value = "hello"
        assert llm_client.generate("hi", model="tiny") == "hello"
        assert "tiny" not in llm_client.load_failures()

    @patch("llm_client._generate_with_load_retry")
    def test_generate_does_not_blame_the_model_for_a_server_error(self, mock_run):
        """A 500 that is not a load failure says nothing about the model."""
        exc = urllib.error.HTTPError(
            "http://x", 500, "Internal Server Error", Message(), None
        )
        exc.read = lambda: b'{"error": {"message": "context shift failed"}}'  # ty: ignore[invalid-assignment]
        mock_run.side_effect = exc
        assert llm_client.generate("hi", model="tiny") is None
        assert llm_client.load_failures() == {}

    @patch("llm_client.start_server")
    @patch("llm_client.urllib.request.urlopen")
    def test_a_failed_server_start_reaches_the_caller(self, mock_urlopen, mock_start):
        """Otherwise the orchestrator can only say "produced no result".

        That is the path Overview's Generate takes now that a stopped server no
        longer blocks the button, and a chained agent takes if the router dies
        between steps.
        """
        mock_urlopen.side_effect = urllib.error.URLError(ConnectionRefusedError())
        mock_start.return_value = False
        llm_client.take_last_error()

        assert llm_client.generate("hi") is None
        assert llm_client.take_last_error() == (
            "The AI server is not running and would not start."
        )

    @patch("llm_client.subprocess.Popen")
    @patch("llm_client.is_available")
    @patch("llm_client.shutil.which")
    def test_start_server_records_why_it_could_not_start(
        self, mock_which, mock_available, mock_popen, monkeypatch
    ):
        """The specific reason beats the caller's generic fallback."""
        mock_which.return_value = "/usr/local/bin/llama-server"
        mock_available.return_value = False
        mock_popen.return_value.poll.return_value = 1
        monkeypatch.setattr(llm_client, "_START_POLL_INTERVAL", 0.01)
        monkeypatch.setattr(llm_client, "_START_TIMEOUT", 0.2)
        llm_client.take_last_error()

        assert llm_client.start_server() is False
        assert "exited immediately" in llm_client.take_last_error()

    @patch("llm_client.utils.warning_print")
    @patch("llm_client.subprocess.Popen")
    @patch("llm_client.is_available")
    @patch("llm_client.shutil.which")
    def test_a_failed_start_prints_the_server_log(
        self, mock_which, mock_available, mock_popen, mock_warn, monkeypatch
    ):
        """llama-server's own output is the only record of why it never answered."""
        mock_which.return_value = "/usr/local/bin/llama-server"
        mock_available.return_value = False

        def spawn(cmd, stdout, **kwargs):
            stdout.write(b"bind: Address already in use\n")
            return mock_popen.return_value

        mock_popen.side_effect = spawn
        mock_popen.return_value.poll.return_value = None
        monkeypatch.setattr(llm_client, "_START_POLL_INTERVAL", 0.01)
        monkeypatch.setattr(llm_client, "_START_TIMEOUT", 0.05)

        assert llm_client.start_server() is False
        details = mock_warn.call_args.kwargs["details"]
        assert "bind: Address already in use" in details
        assert details[-1].startswith("Full log: ")

    @patch("llm_client.subprocess.Popen")
    @patch("llm_client.is_available")
    @patch("llm_client.shutil.which")
    def test_start_checks_once_more_after_a_stalled_poll(
        self, mock_which, mock_available, mock_popen, monkeypatch
    ):
        """A thread starved past the deadline must still see a server that came up."""
        mock_which.return_value = "/usr/local/bin/llama-server"
        # Pre-spawn check, first poll, then the poll after a sleep past the deadline.
        mock_available.side_effect = [False, False, True]
        mock_popen.return_value.poll.return_value = None
        monkeypatch.setattr(llm_client, "_START_TIMEOUT", 0.02)
        monkeypatch.setattr(llm_client, "_START_POLL_INTERVAL", 0.05)

        assert llm_client.start_server() is True

    @patch("llm_client._generate_with_load_retry")
    def test_a_successful_generate_leaves_no_stale_reason(self, mock_run):
        """A load retry can fail once then succeed; that reason must not linger.

        It would otherwise be pinned on whatever stored nothing next.
        """

        def fail_once_then_succeed(*args, **kwargs):
            llm_client._fail("transient load hiccup")
            return "hello"

        mock_run.side_effect = fail_once_then_succeed
        assert llm_client.generate("hi", model="tiny") == "hello"
        assert llm_client.take_last_error() == ""

    @patch("llm_client._generate_with_load_retry")
    def test_a_failed_generate_keeps_its_reason(self, mock_run):
        """The specific reason is the whole point of the failure toast.

        _do_generate records why it gave up (empty answer, truncated stream,
        deadline) and returns None without raising; clearing that on the way out
        left the orchestrator with only "produced no result".
        """

        def fail(*args, **kwargs):
            llm_client._fail("AI returned empty response (model: tiny)")

        mock_run.side_effect = fail
        assert llm_client.generate("hi", model="tiny") is None
        assert "empty response" in llm_client.take_last_error()

    @patch("llm_client._generate_with_load_retry")
    def test_generate_drops_a_reason_left_by_an_earlier_call(self, mock_run):
        """Agent threads are reused across runs; a stale reason must not carry."""
        llm_client._fail("a reason from some earlier call")
        mock_run.return_value = None
        assert llm_client.generate("hi", model="tiny") is None
        assert llm_client.take_last_error() == ""

    def test_take_last_error_pops_the_recorded_reason(self):
        """The orchestrator reads it once and turns it into a toast."""
        llm_client.take_last_error()  # drain anything a prior test left
        llm_client._fail("AI generate failed: model name=tiny failed to load")
        assert "failed to load" in llm_client.take_last_error()
        assert llm_client.take_last_error() == ""

    @patch("llm_client.start_server")
    @patch("llm_client.is_available")
    def test_ensure_server_skips_the_start_when_already_up(
        self, mock_available, mock_start
    ):
        mock_available.return_value = True
        assert llm_client.ensure_server() is True
        mock_start.assert_not_called()

    @patch("llm_client.start_server")
    @patch("llm_client.is_available")
    def test_ensure_server_starts_a_stopped_server(self, mock_available, mock_start):
        """The whole point: nobody has to press a button to get the AI back."""
        mock_available.return_value = False
        mock_start.return_value = True
        assert llm_client.ensure_server() is True
        mock_start.assert_called_once()

    @patch("llm_client.shutil.which")
    def test_start_server_returns_false_when_binary_missing(self, mock_which):
        mock_which.return_value = None
        assert llm_client.start_server() is False

    @patch("llm_client.utils.warning_print")
    @patch("llm_client.shutil.which")
    def test_start_server_shows_install_guidance(self, mock_which, mock_warn):
        mock_which.return_value = None
        llm_client.start_server()
        details = mock_warn.call_args.kwargs.get("details") or []
        assert any("llama" in line.lower() for line in details)

    @patch("llm_client.subprocess.Popen")
    @patch("llm_client.is_available")
    @patch("llm_client.shutil.which")
    def test_start_server_reports_immediate_death(
        self, mock_which, mock_available, mock_popen, monkeypatch
    ):
        mock_which.return_value = "/usr/local/bin/llama-server"
        mock_available.return_value = False
        mock_popen.return_value.poll.return_value = 1
        monkeypatch.setattr(llm_client, "_START_POLL_INTERVAL", 0.01)
        monkeypatch.setattr(llm_client, "_START_TIMEOUT", 0.2)
        assert llm_client.start_server() is False

    @patch("llm_client.subprocess.Popen")
    @patch("llm_client.is_available")
    @patch("llm_client.shutil.which")
    def test_start_server_kills_the_child_on_timeout(
        self, mock_which, mock_available, mock_popen, monkeypatch
    ):
        mock_which.return_value = "/usr/local/bin/llama-server"
        mock_available.return_value = False
        proc = mock_popen.return_value
        proc.poll.return_value = None
        monkeypatch.setattr(llm_client, "_START_POLL_INTERVAL", 0.01)
        monkeypatch.setattr(llm_client, "_START_TIMEOUT", 0.05)
        monkeypatch.setattr(llm_client, "_server_proc", None)
        llm_client.take_last_error()

        assert llm_client.start_server() is False
        proc.terminate.assert_called()
        assert llm_client._server_proc is None
        assert "timeout" in llm_client.take_last_error()


def _tree_entry(path: str, size: int, sha: str | None = "a" * 64) -> dict:
    entry: dict = {"path": path, "size": size}
    if sha is not None:
        entry["lfs"] = {"oid": sha, "size": size}
    return entry


class TestDownloadModel:
    def _mock_hf(self, tree, payload: bytes = b"GGUF-payload"):
        """urlopen side effect serving the tree listing then the file body."""

        def _side_effect(req, timeout=None):
            url = req.full_url
            resp = MagicMock()
            if "/api/models/" in url:
                resp.read.return_value = json.dumps(tree).encode()
                resp.__enter__ = MagicMock(return_value=resp)
                resp.__exit__ = MagicMock(return_value=False)
                return resp
            chunks = [payload, b""]
            resp.read.side_effect = lambda *_a: chunks.pop(0)
            resp.headers = {"Content-Length": str(len(payload))}
            resp.headers = MagicMock()
            resp.headers.get.return_value = str(len(payload))
            resp.__enter__ = MagicMock(return_value=resp)
            resp.__exit__ = MagicMock(return_value=False)
            return resp

        return _side_effect

    def test_downloads_and_renames_into_place(self):
        import hashlib

        payload = b"GGUF-payload"
        sha = hashlib.sha256(payload).hexdigest()
        tree = [_tree_entry("tiny-Q8_0.gguf", len(payload), sha)]
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            mock_urlopen.side_effect = self._mock_hf(tree, payload)
            seen: list[dict] = []
            assert llm_client.download_model("acme/tiny:Q8_0", seen.append) is True
        target = llm_client.model_file("acme/tiny:Q8_0")
        assert target.read_bytes() == payload
        assert seen and seen[-1]["completed"] == len(payload)

    def test_rejects_sha_mismatch(self):
        tree = [_tree_entry("tiny-Q8_0.gguf", 12, "f" * 64)]
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            mock_urlopen.side_effect = self._mock_hf(tree)
            assert llm_client.download_model("acme/tiny:Q8_0") is False
        assert not llm_client.model_file("acme/tiny:Q8_0").exists()
        assert not list(llm_client.models_dir().glob("tmp*"))

    def test_size_check_when_sha_absent(self):
        tree = [_tree_entry("tiny-Q8_0.gguf", 999, sha=None)]
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            mock_urlopen.side_effect = self._mock_hf(tree)
            assert llm_client.download_model("acme/tiny:Q8_0") is False

    def test_quant_not_found(self):
        tree = [_tree_entry("tiny-Q2_K.gguf", 12)]
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            mock_urlopen.side_effect = self._mock_hf(tree)
            assert llm_client.download_model("acme/tiny:Q8_0") is False

    def test_sharded_model_rejected(self):
        tree = [
            _tree_entry("big-Q8_0-00001-of-00002.gguf", 12),
            _tree_entry("big-Q8_0-00002-of-00002.gguf", 12),
        ]
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            mock_urlopen.side_effect = self._mock_hf(tree)
            assert llm_client.download_model("acme/big:Q8_0") is False

    def test_iq4_does_not_make_q4_look_sharded(self):
        tree = [
            _tree_entry("tiny-IQ4_K_M.gguf", 12),
            _tree_entry("tiny-Q4_K_M.gguf", 12),
        ]
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            mock_urlopen.side_effect = self._mock_hf(tree)
            resolved = llm_client._resolve_hf_file("acme/tiny:Q4_K_M")
        assert resolved is not None
        assert resolved["path"] == "tiny-Q4_K_M.gguf"

    def test_gated_repo_reports_failure(self):
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            mock_urlopen.side_effect = urllib.error.HTTPError(
                "url", 401, "Unauthorized", email.message.Message(), None
            )
            assert llm_client.download_model("acme/tiny:Q8_0") is False

    def test_already_downloaded_returns_true_without_network(self):
        target = llm_client.model_file("acme/tiny:Q8_0")
        target.parent.mkdir(parents=True)
        target.write_bytes(b"GGUF")
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            assert llm_client.download_model("acme/tiny:Q8_0") is True
            mock_urlopen.assert_not_called()

    def test_second_download_keeps_first_part_file(self, tmp_path):
        """Only the first download sweeps; a later one must not delete live .part files."""
        stale = tmp_path / "tmpold.part"
        stale.write_bytes(b"x")

        def _resp(payload, during=None):
            resp = MagicMock()
            chunks = [payload, b""]

            def _read(*_a):
                if during is not None and len(chunks) == 1:
                    during()  # a second download starts mid-stream
                return chunks.pop(0)

            resp.read.side_effect = _read
            resp.headers.get.return_value = str(len(payload))
            resp.__enter__ = MagicMock(return_value=resp)
            return resp

        def _second():
            with patch("llm_client.urllib.request.urlopen", return_value=_resp(b"bb")):
                assert llm_client.stream_download(
                    "https://x/m", tmp_path / "b", sha256="", size=2
                )

        with patch(
            "llm_client.urllib.request.urlopen", return_value=_resp(b"aa", _second)
        ):
            assert llm_client.stream_download(
                "https://x/m", tmp_path / "a", sha256="", size=2
            )
        assert not stale.exists()
        assert (tmp_path / "a").read_bytes() == b"aa"

    def test_bare_stem_is_not_downloadable(self):
        assert llm_client.download_model("local-model") is False

    def test_empty_ref(self):
        assert llm_client.download_model("") is False


class TestInstallGuidance:
    def test_guidance_mentions_llama_server(self):
        lines = llm_client.install_guidance_lines()
        assert lines
        assert any("llama" in line.lower() for line in lines)


_SEEING = "unsloth/Qwen3.5-2B-GGUF:Q4_K_M"
_LARGE = "unsloth/Qwen3.5-9B-GGUF:Q4_K_M"


def _install(value: str, projector: bool = True) -> None:
    """Put a model file, and by default its projector, on disk."""
    target = llm_client.model_file(value)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(b"GGUF")
    if projector:
        llm_client.projectors_dir().mkdir(parents=True, exist_ok=True)
        llm_client.projector_file(value).write_bytes(b"MMPROJ")


class TestVision:
    """Projector files, the router preset that loads them, and the switch."""

    def test_a_model_sees_once_its_projector_is_on_disk(self):
        assert llm_client.can_see(_SEEING) is False
        _install(_SEEING)
        assert llm_client.can_see(_SEEING) is True
        assert llm_client.can_see(llm_client.model_name(_SEEING)) is True
        assert llm_client.can_see("") is False

    def test_the_switch_turns_sight_off(self, monkeypatch):
        _install(_SEEING)
        monkeypatch.setattr(llm_client.config, "LLM_VISION_ENABLED", False)
        assert llm_client.can_see(_SEEING) is False
        assert "mmproj" not in llm_client._preset_text()

    def test_the_catalog_says_which_models_have_a_projector(self):
        info = llm_client.projector_info(_SEEING)
        assert info == {"available": True, "installed": False, "size_mb": 637}
        gemma = llm_client.projector_info("unsloth/gemma-4-E2B-it-GGUF:Q4_K_M")
        assert gemma["available"] is False
        # A hand-placed projector counts for a model outside the catalog.
        _install("handmade")
        assert llm_client.projector_info("handmade") == {
            "available": False,
            "installed": True,
            "size_mb": 0,
        }

    def test_the_preset_names_each_projector_with_a_model(self):
        _install(_SEEING)
        # A projector whose model is gone loads nothing.
        llm_client.projector_file("orphan").write_bytes(b"MMPROJ")
        stem = llm_client.model_name(_SEEING)
        assert llm_client._preset_text() == (
            "version = 1\n\n"
            "[*]\nctx-size = 8192\n\n"
            f"[{stem}]\n"
            "ctx-size = 16384\n"
            f"mmproj = {llm_client.projector_file(_SEEING)}\n"
            "image-max-tokens = 400\n"
        )

    def test_the_preset_gives_every_model_its_window(self, monkeypatch):
        _install(_LARGE, projector=False)
        # At the default with no projector, [*] covers it.
        _install("handmade", projector=False)
        large = llm_client.model_name(_LARGE)
        assert llm_client._preset_text() == (
            f"version = 1\n\n[*]\nctx-size = 8192\n\n[{large}]\nctx-size = 32768\n"
        )
        monkeypatch.setattr(
            llm_client.hardware, "profile", lambda: {"memory_mb": 32768, "gpu": "none"}
        )
        assert f"[{large}]\nctx-size = 16384\n" in llm_client._preset_text()

    def test_a_bracket_in_a_name_keeps_the_default(self):
        # "[v2]" would end the INI header early, and llama-server would not start.
        _install("My model [v2]")
        _install("handmade")
        text = llm_client._preset_text()
        assert "[v2]" not in text
        assert "[handmade]\nctx-size = 8192\nmmproj = " in text

    @patch("llm_client.subprocess.Popen")
    @patch("llm_client.is_available")
    @patch("llm_client.shutil.which")
    def test_the_router_always_gets_the_preset(
        self, mock_which, mock_available, mock_popen, monkeypatch
    ):
        mock_which.return_value = "/usr/local/bin/llama-server"
        mock_popen.return_value.poll.return_value = None
        monkeypatch.setattr(llm_client, "_START_POLL_INTERVAL", 0.01)
        # start_server rebinds both; restore them for the tests that follow.
        monkeypatch.setattr(llm_client, "_server_proc", None)
        monkeypatch.setattr(llm_client, "_started_sections", {})
        _install(_SEEING, projector=False)
        mock_available.side_effect = [False, True]
        assert llm_client.start_server() is True
        args = mock_popen.call_args[0][0]
        preset = Path(args[args.index("--models-preset") + 1])
        assert "mmproj" not in preset.read_text(encoding="utf-8")
        assert llm_client._started_sections == llm_client._preset_sections()

        _install(_SEEING)
        mock_available.side_effect = [False, True]
        assert llm_client.start_server() is True
        args = mock_popen.call_args[0][0]
        preset = Path(args[args.index("--models-preset") + 1])
        assert preset.read_text(encoding="utf-8") == llm_client._preset_text()
        assert llm_client._started_sections == llm_client._preset_sections()

    @patch("llm_client.subprocess.Popen")
    @patch("llm_client.is_available")
    @patch("llm_client.shutil.which")
    def test_an_unwritable_preset_falls_back_to_the_smallest_window(
        self, mock_which, mock_available, mock_popen, monkeypatch
    ):
        mock_which.return_value = "/usr/local/bin/llama-server"
        mock_popen.return_value.poll.return_value = None
        monkeypatch.setattr(llm_client, "_START_POLL_INTERVAL", 0.01)
        monkeypatch.setattr(llm_client, "_server_proc", None)
        monkeypatch.setattr(llm_client, "_started_sections", {})
        _install(_SEEING)

        def refuse(*_args, **_kwargs):
            raise OSError("read-only")

        monkeypatch.setattr(Path, "write_text", refuse)
        mock_available.side_effect = [False, True]
        assert llm_client.start_server() is True
        args = mock_popen.call_args[0][0]
        assert "--models-preset" not in args
        assert args[args.index("--ctx-size") + 1] == "8192"
        # Remembered anyway, so the staleness check cannot restart in a loop.
        assert llm_client._started_sections == llm_client._preset_sections()

    @patch("llm_client.start_server")
    @patch("llm_client._terminate_server")
    @patch("llm_client._router_model_ids")
    def test_a_new_projector_restarts_our_router(
        self, mock_ids, mock_term, mock_start, monkeypatch
    ):
        _install(_SEEING)
        mock_ids.return_value = [llm_client.model_name(_SEEING)]
        monkeypatch.setattr(llm_client, "_server_proc", MagicMock())
        monkeypatch.setattr(llm_client, "_started_sections", {})
        llm_client._ensure_registered(_SEEING)
        mock_term.assert_called_once()
        mock_start.assert_called_once()

    @patch("llm_client.start_server")
    @patch("llm_client._router_model_ids")
    def test_another_models_change_restarts_nothing(
        self, mock_ids, mock_start, monkeypatch
    ):
        _install(_SEEING)
        monkeypatch.setattr(llm_client, "_server_proc", MagicMock())
        monkeypatch.setattr(
            llm_client, "_started_sections", llm_client._preset_sections()
        )
        # A download adds a section; a restart would abort runs on other threads.
        _install(_LARGE)
        mock_ids.return_value = [llm_client.model_name(_SEEING)]
        llm_client._ensure_registered(_SEEING)
        mock_start.assert_not_called()

    @patch("llm_client.start_server")
    @patch("llm_client._router_model_ids")
    def test_an_unchanged_preset_restarts_nothing(
        self, mock_ids, mock_start, monkeypatch
    ):
        _install(_SEEING)
        mock_ids.return_value = [llm_client.model_name(_SEEING)]
        monkeypatch.setattr(llm_client, "_server_proc", MagicMock())
        monkeypatch.setattr(
            llm_client, "_started_sections", llm_client._preset_sections()
        )
        llm_client._ensure_registered(_SEEING)
        mock_start.assert_not_called()
        # Someone else's router is left alone, whatever it loaded.
        monkeypatch.setattr(llm_client, "_server_proc", None)
        monkeypatch.setattr(llm_client, "_started_sections", {})
        llm_client._ensure_registered(_SEEING)
        mock_start.assert_not_called()

    def test_downloads_the_projector_the_catalog_names(self):
        import hashlib

        payload = b"MMPROJ-payload"
        sha = hashlib.sha256(payload).hexdigest()
        tree = [
            _tree_entry("Qwen3.5-2B-Q4_K_M.gguf", 99),
            _tree_entry("mmproj-BF16.gguf", 98),
            _tree_entry("mmproj-F16.gguf", len(payload), sha),
        ]
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            mock_urlopen.side_effect = TestDownloadModel()._mock_hf(tree, payload)
            assert llm_client.download_projector(_SEEING) is True
            fetched = mock_urlopen.call_args[0][0].full_url
        assert fetched.endswith("/unsloth/Qwen3.5-2B-GGUF/resolve/main/mmproj-F16.gguf")
        assert llm_client.projector_file(_SEEING).read_bytes() == payload
        # Not a model: the models dir, which the router scans flat, stays empty.
        assert not list(llm_client.models_dir().glob("*.gguf"))

    def test_no_projector_download_outside_the_catalog(self):
        with patch("llm_client.urllib.request.urlopen") as mock_urlopen:
            assert llm_client.download_projector("acme/tiny:Q8_0") is False
            gemma = "unsloth/gemma-4-E2B-it-GGUF:Q4_K_M"
            assert llm_client.download_projector(gemma) is False
        mock_urlopen.assert_not_called()

    @patch("llm_client.urllib.request.urlopen")
    def test_an_image_part_reaches_the_router_unchanged(self, mock_urlopen):
        """Replays a stream recorded from a live router answering about a frame."""
        _install(_SEEING)
        recorded = Path(__file__).parent / "fixtures" / "llm_image_turn.sse"
        lines = [line + b"\n" for line in recorded.read_bytes().splitlines()]
        mock_urlopen.return_value = _make_streaming_resp(lines)
        picture = {
            "type": "image_url",
            "image_url": {"url": "data:image/jpeg;base64,anBlZw=="},
        }
        label = {"type": "text", "text": "Frame P01 at 0s:"}
        messages = [{"role": "user", "content": [label, picture]}]

        with patch("llm_client._ensure_registered"):
            turn = llm_client.chat(messages, tools=_TOOLS, model=_SEEING)

        assert turn is not None and turn["tool_calls"] == []
        assert "white box" in turn["content"]
        sent = json.loads(mock_urlopen.call_args[0][0].data)
        assert sent["messages"] == messages
