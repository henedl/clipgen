import io
import json
import os
from pathlib import Path
from unittest.mock import Mock

import pytest
from _frontend_source import NODE, node_eval, read, slice_between
from _open_sheet import set_sheet

Flask = pytest.importorskip("flask").Flask
import config
import open_sheet
import server
import server_utils
import settings
import titlecards
import utils
import itertools


def _set_artifacts(monkeypatch, artifacts):
    """Patch _generated_artifacts and rebuild the lookup index in lockstep."""
    monkeypatch.setattr(server, "_generated_artifacts", list(artifacts))
    monkeypatch.setattr(server, "_generated_artifacts_index", {})
    server._rebuild_artifact_index()


@pytest.fixture(scope="module")
def studio_app():
    """The Flask app, built once for the module.

    Registering the blueprint compiles ~40 Werkzeug URL rules, which dominates
    this fixture's cost — and the app object holds no per-test state: everything
    these tests touch lives in ``server`` module globals, re-pinned per test by
    the function-scoped ``client`` below.
    """
    app = Flask(__name__)
    app.register_blueprint(server.studio_bp, url_prefix="/studio")
    server._register_settings_routes(app)
    return app


@pytest.fixture
def client(studio_app, monkeypatch):
    monkeypatch.setattr(server, "_sheet_payload_cache", None)
    _set_artifacts(monkeypatch, [])
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_manifest_removals", set())
    server._slots["generate"].release()
    server._slots["reel"].release()

    with studio_app.test_client() as c:
        yield c

    server._slots["generate"].release()
    server._slots["reel"].release()


@pytest.mark.parametrize(
    "method,path,payload",
    [
        ("post", "/studio/api/sheet/refresh", None),
        ("post", "/studio/api/generate", {"cells": ["P01.3"]}),
        ("post", "/studio/api/gallery", {"participant": "P01"}),
        ("post", "/studio/api/timeline-viewer", {}),
        ("post", "/studio/api/highlights-preview", {}),
        ("post", "/studio/api/reel", {"cells": ["P01.3"]}),
    ],
    ids=[
        "sheet_refresh",
        "generate",
        "gallery",
        "timeline_viewer",
        "highlights_preview",
        "reel",
    ],
)
def test_mutating_routes_return_400_when_no_sheet(client, method, path, payload):
    """Mutating routes report a precondition failure when no sheet is loaded."""
    fn = getattr(client, method)
    resp = fn(path, json=payload) if payload is not None else fn(path)
    assert resp.status_code == 400
    data = resp.get_json()
    assert data["ok"] is False
    assert "No spreadsheet loaded" in data["error"]


def test_api_sheet_returns_empty_placeholder_when_no_sheet(client):
    """/api/sheet returns ok with sheet_loaded=False when no spreadsheet is loaded."""
    resp = client.get("/studio/api/sheet")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["sheet_loaded"] is False
    assert data["rows"] == []
    assert data["participants"] == []


# ── Titlecard / endcard background picker endpoints ──────────────────────


@pytest.mark.parametrize(("kind", "status"), [("title", 200), ("end", 200), ("x", 400)])
def test_api_titlecard_default_serves_the_bundled_cards(client, kind, status):
    resp = client.get(f"/api/titlecards/default/{kind}")
    assert resp.status_code == status
    if status == 200:
        assert resp.mimetype == "image/png"
        assert resp.data.startswith(b"\x89PNG")


def test_api_open_viewer_opens_only_html_inside_the_output_dir(
    client, tmp_path, monkeypatch
):
    out_dir = tmp_path / "out"
    out_dir.mkdir()
    viewer_page = out_dir / "viewer.html"
    viewer_page.write_text("<html></html>", encoding="utf-8")
    (out_dir / "clip.mp4").write_bytes(b"x")
    outside = tmp_path / "elsewhere.html"
    outside.write_text("<html></html>", encoding="utf-8")
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(out_dir))
    opened: list[str] = []
    monkeypatch.setattr(server.webbrowser, "open", opened.append)

    def post(path):
        return client.post("/studio/api/open-viewer", json={"file": str(path)})

    assert post("").status_code == 400
    assert post(outside).status_code == 403
    assert post(out_dir / "clip.mp4").status_code == 403
    assert post(out_dir / "missing.html").status_code == 404
    assert opened == []

    assert post(viewer_page).get_json() == {"ok": True}
    assert opened == [viewer_page.resolve().as_uri()]


def test_api_titlecards_list_synthetic_items(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    data = client.get("/api/titlecards").get_json()
    assert data["ok"] is True
    title_kinds = [it["kind"] for it in data["title"]["items"]]
    assert "default" in title_kinds
    assert "color" in title_kinds
    assert "none" in title_kinds  # none turns cards off
    end_kinds = [it["kind"] for it in data["end"]["items"]]
    assert "default" in end_kinds
    assert "none" in end_kinds
    assert "color" in end_kinds


def test_api_titlecard_upload_rejects_bad_extension(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    resp = client.post(
        "/api/titlecards/upload",
        data={"file": (io.BytesIO(b"hello"), "notes.txt")},
        content_type="multipart/form-data",
    )
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False


def test_api_titlecard_upload_list_and_serve(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    resp = client.post(
        "/api/titlecards/upload",
        data={"file": (io.BytesIO(b"\x89PNG fake"), "card.png")},
        content_type="multipart/form-data",
    )
    assert resp.status_code == 200
    item = resp.get_json()["item"]
    assert item["kind"] == "upload"
    name = item["id"]
    assert name == "card.png"

    listing = client.get("/api/titlecards").get_json()
    upload_ids = [
        it["id"] for it in listing["title"]["items"] if it["kind"] == "upload"
    ]
    assert name in upload_ids

    served = client.get("/api/titlecards/image/" + name)
    assert served.status_code == 200
    assert served.data == b"\x89PNG fake"


def test_api_titlecard_upload_makes_filename_url_safe(client, tmp_path, monkeypatch):
    """A filename with URL-reserved chars is sanitized so its served URL works."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    resp = client.post(
        "/api/titlecards/upload",
        data={"file": (io.BytesIO(b"\x89PNG fake"), "my #1.png")},
        content_type="multipart/form-data",
    )
    assert resp.status_code == 200
    item = resp.get_json()["item"]
    name = item["id"]
    # No URL-reserved character survives into the stored name, id, or URL.
    for bad in ("#", " ", "%", "&"):
        assert bad not in name
        assert bad not in item["url"]
    assert item["url"] == "/api/titlecards/image/" + name

    served = client.get("/api/titlecards/image/" + name)
    assert served.status_code == 200
    assert served.data == b"\x89PNG fake"


def test_api_titlecard_delete_resets_selection(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    images = tmp_path / server.config.TITLECARD_IMAGES_DIRNAME
    images.mkdir()
    (images / "card.png").write_bytes(b"data")
    monkeypatch.setattr(server.config, "TITLECARD_IMAGE", "card.png")

    body = client.delete("/api/titlecards/image/card.png").get_json()
    assert body["ok"] is True
    assert body["reset"].get("TITLECARD_IMAGE") == ""
    assert not (images / "card.png").exists()
    assert server.config.TITLECARD_IMAGE == ""


def test_process_intake_item_releases_reservation_on_cut_exception(
    tmp_path, monkeypatch
):
    """An exception from cut_global_range must not leave a 0-byte intake placeholder."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda *a, **k: ["v.mp4"]
    )
    monkeypatch.setattr(server.video, "timeline_or_none", lambda *a, **k: None)

    def boom(*_a, **_k):
        raise RuntimeError("ffmpeg blew up")

    monkeypatch.setattr(server.pipeline, "cut_global_range", boom)

    item = {"participant": "P01", "start": 0.0, "end": 5.0}
    with pytest.raises(RuntimeError):
        server._process_intake_item(item, "clip", "study")
    assert list(tmp_path.glob("*.mp4")) == []


def test_process_intake_item_enforces_size_cap_for_clip_only(tmp_path, monkeypatch):
    """A clip intake compresses to the cap (no wrap here); screenshots/GIFs do not."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server.config, "MAX_FILESIZE_MB", 50)
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda *a, **k: ["v.mp4"]
    )
    monkeypatch.setattr(server.video, "timeline_or_none", lambda *a, **k: None)
    monkeypatch.setattr(
        server.pipeline,
        "cut_global_range",
        lambda *a, **k: "v.mp4",
    )

    monkeypatch.setattr(
        server.pipeline,
        "extract_global_still",
        lambda *a, **k: "v.mp4",
    )

    enforce = Mock()
    monkeypatch.setattr(server.video, "enforce_filesize_limit", enforce)

    item = {"participant": "P01", "start": 0.0, "end": 5.0}

    server._process_intake_item(item, "clip", "study")
    assert enforce.call_count == 1

    server._process_intake_item(item, "screen", "study")
    server._process_intake_item(item, "gif", "study")
    assert enforce.call_count == 1  # unchanged — only the clip was compressed


def test_process_intake_item_writes_stills_for_screen_and_gif(tmp_path, monkeypatch):
    """Screenshot and GIF intake items must not come back as .mp4 clips."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda *a, **k: ["v.mp4"]
    )
    monkeypatch.setattr(server.video, "timeline_or_none", lambda *a, **k: None)
    cut = Mock(return_value=None)
    monkeypatch.setattr(server.pipeline, "cut_global_range", cut)
    stills = []

    def fake_still(timeline, base, start, end, out_path, output_format, **k):
        stills.append((out_path, output_format))
        return "v.mp4"

    monkeypatch.setattr(server.pipeline, "extract_global_still", fake_still)
    item = {"participant": "P01", "start": 3.0, "end": 8.0}

    screen = server._process_intake_item(item, "screen", "study")
    gif = server._process_intake_item(item, "gif", "study")
    assert screen["file"].endswith(server.config.SCREENSHOT_FORMAT)
    assert gif["file"].endswith(server.config.GIF_FORMAT)
    assert [fmt for _path, fmt in stills] == ["screen", "gif"]
    cut.assert_not_called()
    # A shared id would let the by-id upsert unlink the other format's file.
    assert screen["id"].endswith("_s0-screen")
    assert gif["id"].endswith("_s0-gif")


def test_extract_global_still_maps_into_owning_part(monkeypatch):
    """A multi-part participant's still is taken from the part owning the start."""
    import pipeline

    calls = []
    monkeypatch.setattr(
        pipeline.video,
        "extract_gif",
        lambda **kw: calls.append(kw) or True,
    )
    timeline = [("a.mp4", 80, 0), ("b.mp4", 120, 80)]
    source = pipeline.extract_global_still(
        timeline, "a.mp4", 124.0, 127.0, "out.gif", "gif"
    )
    assert calls[0]["input_file"] == "b.mp4"
    assert calls[0]["timestamp"] == "0:00:44"
    assert calls[0]["duration_seconds"] == 3  # capped by the 3 s span
    assert source == "b.mp4"


def test_settings_records_include_card_pickers(client):
    data = client.get("/studio/api/settings").get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    assert by_name["TITLECARD_IMAGE"]["type"] == "card_picker"
    assert by_name["TITLECARD_IMAGE"]["kind"] == "title"
    assert by_name["ENDCARD_IMAGE"]["kind"] == "end"
    # Solid-color fills are hidden settings (edited via the picker's swatch).
    assert by_name["TITLECARD_COLOR"]["type"] == "hidden"
    assert by_name["ENDCARD_COLOR"]["type"] == "hidden"


def test_settings_records_include_llm_model_slots(client):
    data = client.get("/studio/api/settings").get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    # The Models tab draws these as role tiles over the model lists.
    slots = (
        "LLM_SUMMARY_MODEL",
        "LLM_FRICTION_MODEL",
        "LLM_REPORT_MODEL",
        "LLM_INVESTIGATE_MODEL",
    )
    for name in slots:
        assert by_name[name]["type"] == "model_slot"
        assert by_name[name]["tab"] == "Models"
        assert by_name[name]["provider"] == "llm"
    # Friction and report inherit the summary model via a blank value.
    assert not by_name["LLM_SUMMARY_MODEL"]["emptyLabel"]
    assert by_name["LLM_FRICTION_MODEL"]["emptyLabel"]
    assert by_name["LLM_REPORT_MODEL"]["emptyLabel"]


def test_settings_records_include_update_toggle(client):
    data = client.get("/studio/api/settings").get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    assert by_name["UPDATE_CHECK_ON_LAUNCH"]["type"] == "bool"
    assert by_name["UPDATE_CHECK_ON_LAUNCH"]["group"] == "System"


def test_settings_records_carry_option_labels(client):
    rows = {
        s["name"]: s for s in client.get("/studio/api/settings").get_json()["settings"]
    }
    # Select rows carry readable option names.
    assert (
        rows["TRANSCRIBE_PREWARM"]["optionLabels"]["queue_open"]
        == "When a pill needs it"
    )


def test_settings_records_include_agent_prompts(client):
    data = client.get("/studio/api/settings").get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    for name in (
        "LLM_SUMMARY_PROMPT",
        "LLM_CITATIONS_SYSTEM",
        "LLM_CITATIONS_PROMPT",
        "LLM_FRICTION_SYSTEM",
        "LLM_FRICTION_PROMPT",
        "LLM_REPORT_SYSTEM",
        "LLM_REPORT_PROMPT",
    ):
        assert by_name[name]["type"] == "prompt"
        assert by_name[name]["tab"] == "Summaries"
        assert by_name[name]["group"] == "AI prompts"
        assert by_name[name]["advanced"] is True
    # User prompts are .format()-ed; their placeholders drive validation.
    assert by_name["LLM_SUMMARY_PROMPT"]["placeholders"] == ["text"]
    assert by_name["LLM_CITATIONS_PROMPT"]["placeholders"] == [
        "claims",
        "transcript",
    ]
    assert by_name["LLM_FRICTION_PROMPT"]["placeholders"] == [
        "summary",
        "segments",
        "limit",
    ]
    assert by_name["LLM_REPORT_PROMPT"]["placeholders"] == [
        "participant",
        "summary",
        "observations",
        "bookmarks",
    ]
    # System prompts are sent verbatim — no placeholders.
    assert by_name["LLM_CITATIONS_SYSTEM"]["placeholders"] == []
    assert by_name["LLM_FRICTION_SYSTEM"]["placeholders"] == []
    assert by_name["LLM_REPORT_SYSTEM"]["placeholders"] == []


def test_settings_put_persists_custom_prompt(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    # Baseline via monkeypatch so the PUT's direct setattr is restored on teardown.
    monkeypatch.setattr(
        server.config, "LLM_SUMMARY_PROMPT", server.config.LLM_SUMMARY_PROMPT
    )
    custom = "Custom summary instructions.\n\nTranscript:\n{text}"
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"LLM_SUMMARY_PROMPT": custom}},
    )
    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True
    assert server.config.LLM_SUMMARY_PROMPT == custom
    saved = server.start_settings.load_config_json(
        server.config.STUDIO_SETTINGS_FILENAME, default={}
    )
    assert saved.get("LLM_SUMMARY_PROMPT") == custom
    # GET reflects the new value.
    by_name = {
        s["name"]: s for s in client.get("/studio/api/settings").get_json()["settings"]
    }
    assert by_name["LLM_SUMMARY_PROMPT"]["value"] == custom


def test_settings_put_rejects_prompt_missing_placeholder(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    default = server.config.LLM_SUMMARY_PROMPT
    monkeypatch.setattr(server.config, "LLM_SUMMARY_PROMPT", default)
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"LLM_SUMMARY_PROMPT": "No placeholder here."}},
    )
    assert resp.status_code == 400
    body = resp.get_json()
    assert body["ok"] is False
    assert "{text}" in body["error"]
    assert server.config.LLM_SUMMARY_PROMPT == default  # unchanged


def test_settings_put_rejects_prompt_unknown_placeholder(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    default = server.config.LLM_CITATIONS_PROMPT
    monkeypatch.setattr(server.config, "LLM_CITATIONS_PROMPT", default)
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"LLM_CITATIONS_PROMPT": "{claims} {transcript} {bogus}"}},
    )
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False
    assert server.config.LLM_CITATIONS_PROMPT == default


def test_settings_put_accepts_system_prompt_verbatim(client, tmp_path, monkeypatch):
    """*_SYSTEM prompts are never .format()-ed, so braces are literal and any
    text is accepted."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server.config, "LLM_CITATIONS_SYSTEM", "baseline")
    weird = 'Reply with JSON like {"a": 1} and emphasise {clarity}.'
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"LLM_CITATIONS_SYSTEM": weird}},
    )
    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True
    assert server.config.LLM_CITATIONS_SYSTEM == weird


def test_settings_reset_summaries_restores_prompt(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    default = server.config.SETTING_DEFAULTS["LLM_SUMMARY_PROMPT"]
    monkeypatch.setattr(server.config, "LLM_SUMMARY_PROMPT", "Edited {text}")
    resp = client.put("/studio/api/settings", json={"reset": "tab:Summaries"})
    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True
    assert server.config.LLM_SUMMARY_PROMPT == default


def test_settings_records_include_boundary_post_processing(client):
    data = client.get("/studio/api/settings").get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    assert by_name["SCREENSPACE_BOUNDARY_MERGE_THRESHOLD"]["type"] == "float"
    assert by_name["SCREENSPACE_BOUNDARY_MERGE_THRESHOLD"]["tab"] == "Screenspace"
    assert by_name["SCREENSPACE_BOUNDARY_TYPE_THRESHOLD"]["type"] == "float"
    assert by_name["SCREENSPACE_BOUNDARY_RELATIVE_PRUNE_ENABLED"]["type"] == "bool"


def test_settings_put_persists_boundary_knobs(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    resp = client.put(
        "/studio/api/settings",
        json={
            "settings": {
                "SCREENSPACE_BOUNDARY_MERGE_THRESHOLD": 0.3,
                "SCREENSPACE_BOUNDARY_RELATIVE_PRUNE_ENABLED": False,
            }
        },
    )
    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True
    assert server.config.SCREENSPACE_BOUNDARY_MERGE_THRESHOLD == 0.3
    assert server.config.SCREENSPACE_BOUNDARY_RELATIVE_PRUNE_ENABLED is False


def test_settings_put_persists_friction_model(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server.config, "LLM_FRICTION_MODEL", "")
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"LLM_FRICTION_MODEL": "gemma4:latest"}},
    )
    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True
    assert server.config.LLM_FRICTION_MODEL == "gemma4:latest"


def test_settings_put_persists_card_color(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    # Baseline via monkeypatch so the PUT's direct setattr is restored on teardown.
    monkeypatch.setattr(server.config, "TITLECARD_COLOR", "#000000")
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"TITLECARD_COLOR": "#ff8800"}},
    )
    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True
    assert server.config.TITLECARD_COLOR == "#ff8800"


def test_settings_partial_put_preserves_other_settings(client, tmp_path, monkeypatch):
    """A partial PUT must not drop unrelated non-default settings already saved."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    # A previously-selected card image (non-default) is live on config.
    monkeypatch.setattr(server.config, "TITLECARD_IMAGE", "card.png")

    # Submit only an inline titlecard key (mirrors the studio.js partial PUT;
    # duration has no ffmpeg-support gate so the test stays dependency-free).
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"TITLECARD_DURATION_SECONDS": 5}},
    )
    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True

    saved = server.start_settings.load_config_json(
        server.config.STUDIO_SETTINGS_FILENAME, default={}
    )
    assert saved.get("TITLECARD_IMAGE") == "card.png"  # preserved, not dropped
    assert saved.get("TITLECARD_DURATION_SECONDS") == 5


def test_settings_put_rejects_card_image_traversal(client, tmp_path, monkeypatch):
    """A card image setting that escapes the upload pool is rejected, not stored."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server.config, "TITLECARD_IMAGE", "")
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"TITLECARD_IMAGE": "../secret.png"}},
    )
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False
    assert server.config.TITLECARD_IMAGE == ""


def test_settings_rejects_non_hex_card_color(client, tmp_path, monkeypatch):
    """Card colors feed ffmpeg's lavfi color input — only #rrggbb is accepted."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server.config, "TITLECARD_COLOR", "#000000")
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"TITLECARD_COLOR": "red; drawbox"}},
    )
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False
    assert server.config.TITLECARD_COLOR == "#000000"  # unchanged


def test_settings_put_cards_accept_none(client, tmp_path, monkeypatch):
    """`__none__` is valid for both cards; a titlecard of none turns cards off."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server.config, "ENDCARD_IMAGE", "")
    monkeypatch.setattr(server.config, "TITLECARD_IMAGE", "")

    ok = client.put(
        "/studio/api/settings",
        json={"settings": {"ENDCARD_IMAGE": server.config.CARD_IMAGE_NONE}},
    )
    assert ok.status_code == 200
    assert server.config.ENDCARD_IMAGE == server.config.CARD_IMAGE_NONE

    off = client.put(
        "/studio/api/settings",
        json={"settings": {"TITLECARD_IMAGE": server.config.CARD_IMAGE_NONE}},
    )
    assert off.status_code == 200
    assert server.config.TITLECARD_IMAGE == server.config.CARD_IMAGE_NONE


def test_settings_put_card_image_validates_against_pool(client, tmp_path, monkeypatch):
    """An existing uploaded basename is accepted; a missing one is rejected."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server.config, "TITLECARD_IMAGE", "")
    images = tmp_path / server.config.TITLECARD_IMAGES_DIRNAME
    images.mkdir()
    (images / "card.png").write_bytes(b"x")

    ok = client.put(
        "/studio/api/settings",
        json={"settings": {"TITLECARD_IMAGE": "card.png"}},
    )
    assert ok.status_code == 200
    assert server.config.TITLECARD_IMAGE == "card.png"

    missing = client.put(
        "/studio/api/settings",
        json={"settings": {"TITLECARD_IMAGE": "ghost.png"}},
    )
    assert missing.status_code == 400
    # A rejected value must not overwrite the prior good selection.
    assert server.config.TITLECARD_IMAGE == "card.png"


def test_api_sheet_baseline_returns_empty_when_no_sheet(client):
    resp = client.get("/studio/api/sheet/baseline")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["sheet_loaded"] is False
    assert data["baselines"] == {}


def test_api_thumbnail_returns_404_when_no_sheet(client):
    resp = client.get("/studio/api/thumbnail/P01/0")
    assert resp.status_code == 404
    data = resp.get_json()
    assert data["ok"] is False


def test_api_thumbnail_accepts_fractional_timestamp(client, monkeypatch, tmp_path):
    """A fractional second must not 400 (bare int('12.5') would); it floors to
    the second-granular thumbnail."""
    import types

    import video

    set_sheet(monkeypatch, context=types.SimpleNamespace())
    source = tmp_path / "study_P01.mp4"
    source.write_bytes(b"x")
    monkeypatch.setattr(server, "_resolve_participant_sources", lambda _p: [source])

    captured = {}

    def fake_extract(path, cut_sec, *, width):
        captured["cut_sec"] = cut_sec
        return b"jpegbytes"

    monkeypatch.setattr(video, "extract_thumbnail_bytes", fake_extract)

    resp = client.get("/studio/api/thumbnail/P01/12.5")
    assert resp.status_code == 200
    assert resp.mimetype == "image/jpeg"
    assert captured["cut_sec"] == 12


@pytest.mark.parametrize(
    "path,payload,context_attr,expected_err",
    [
        ("/studio/api/generate", {"cells": []}, "worksheet", "No cells"),
        (
            "/studio/api/generate",
            {"cells": ["P01.3"], "format": "pdf"},
            "worksheet",
            "Invalid format",
        ),
        ("/studio/api/reel", {"cells": []}, "worksheet", "No cells"),
        (
            "/studio/api/gallery",
            {"participant": "", "format": "screen"},
            "context",
            "No participant",
        ),
        (
            "/studio/api/gallery",
            {"participant": "P01", "format": "clip"},
            "context",
            "Invalid format",
        ),
    ],
    ids=[
        "generate_no_cells",
        "generate_bad_format",
        "reel_no_cells",
        "gallery_no_participant",
        "gallery_bad_format",
    ],
)
def test_api_returns_400_for_invalid_input(
    client, monkeypatch, path, payload, context_attr, expected_err
):
    set_sheet(monkeypatch, **{context_attr: object()})
    resp = client.post(path, json=payload)
    assert resp.status_code == 400
    data = resp.get_json()
    assert expected_err in data["error"]


def test_api_sheet_refresh_success(client, monkeypatch):
    import spreadsheet

    fake_context = object()
    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr(spreadsheet, "build_sheet_context", lambda ws: fake_context)

    resp = client.post("/studio/api/sheet/refresh")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert open_sheet.current().context is fake_context


def test_api_sheet_refresh_rereads_excel_workbook(client, monkeypatch, tmp_path):
    """Refresh picks up edits saved to the .xlsx after it was opened."""
    import excel_io
    import openpyxl

    path = tmp_path / "study.xlsx"

    def write(ts):
        wb = openpyxl.Workbook()
        for row in [["Study"], ["ID", "P01", "Observation", "Category"], ["1", ts]]:
            wb.active.append(row)
        wb.save(path)

    write("1:23-1:45")
    set_sheet(monkeypatch, worksheet=excel_io.open_excel_workbook(str(path)))
    write("5:00-5:30")

    resp = client.post("/studio/api/sheet/refresh")
    assert resp.get_json()["ok"] is True
    ctx = open_sheet.current().context
    assert ctx is not None
    assert ctx.sheet_data[2][1] == "5:00-5:30"


def test_api_sheet_refresh_500_when_build_fails(client, monkeypatch):
    import spreadsheet

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr(spreadsheet, "build_sheet_context", lambda ws: None)

    resp = client.post("/studio/api/sheet/refresh")
    assert resp.status_code == 500
    data = resp.get_json()
    assert data["ok"] is False
    assert "Failed to refresh" in data["error"]


def test_api_sheet_baseline_no_baseline_row(client, monkeypatch):
    import types

    ctx = types.SimpleNamespace(
        header_row=["ID", "P01", "P02"],
        id_cell=types.SimpleNamespace(col=1),
        num_participants=2,
        baseline_row_idx=None,
        sheet_data=[["study"], ["ID", "P01", "P02"]],
    )
    set_sheet(monkeypatch, context=ctx)

    resp = client.get("/studio/api/sheet/baseline")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["baselines"] == {}


def test_api_sheet_baseline_with_values(client, monkeypatch):
    import types

    ctx = types.SimpleNamespace(
        header_row=["ID", "P01", "P02"],
        id_cell=types.SimpleNamespace(col=1),
        num_participants=2,
        baseline_row_idx=2,
        sheet_data=[
            ["study"],
            ["ID", "P01", "P02"],
            ["Baseline time", "09:12:00", "09:15:30"],
        ],
    )
    set_sheet(monkeypatch, context=ctx)

    resp = client.get("/studio/api/sheet/baseline")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["baselines"] == {"P01": 33120, "P02": 33330}


def test_api_sheet_baseline_partial(client, monkeypatch):
    import types

    ctx = types.SimpleNamespace(
        header_row=["ID", "P01", "P02", "P03"],
        id_cell=types.SimpleNamespace(col=1),
        num_participants=3,
        baseline_row_idx=2,
        sheet_data=[
            ["study"],
            ["ID", "P01", "P02", "P03"],
            ["Baseline time", "09:12:00", "", "09:20:00"],
        ],
    )
    set_sheet(monkeypatch, context=ctx)

    resp = client.get("/studio/api/sheet/baseline")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["baselines"] == {"P01": 33120, "P02": None, "P03": 33600}


def test_api_sheet_baseline_tells_midnight_blank_and_unreadable_apart(
    client, monkeypatch
):
    """Three states prepare_clip treats differently must not collapse to 0."""
    import types

    ctx = types.SimpleNamespace(
        header_row=["ID", "P01", "P02", "P03", "P04"],
        id_cell=types.SimpleNamespace(col=1),
        num_participants=4,
        baseline_row_idx=2,
        sheet_data=[
            ["study"],
            ["ID", "P01", "P02", "P03", "P04"],
            ["Baseline time", "00:00:00", " ", "soon", "25:99"],
        ],
    )
    set_sheet(monkeypatch, context=ctx)

    raw = client.get("/studio/api/sheet/baseline").get_data(as_text=True)
    baselines = json.loads(raw)["baselines"]
    # 0 == False in Python, so compare the JSON text of each value.
    assert {pid: json.dumps(value) for pid, value in baselines.items()} == {
        "P01": "0",
        "P02": "null",
        "P03": "false",
        "P04": "false",
    }


def test_api_reel_highlights_duration_override(client, monkeypatch):
    """highlights_duration temporarily overrides config and is restored after."""
    import config

    set_sheet(monkeypatch, worksheet=object())
    original = config.HIGHLIGHTS_REEL_DURATION_SECONDS
    captured = {}

    def fake_generate_list(ws, mode, *, ctx=None, reel_input):
        captured["duration"] = config.HIGHLIGHTS_REEL_DURATION_SECONDS
        return []

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)

    resp = client.post(
        "/studio/api/reel",
        json={"cells": ["highlights", "batch"], "highlights_duration": 120},
    )
    # Reel route is now NDJSON-streaming, so empty-clips errors arrive as a
    # single line in the response body rather than an HTTP 400.
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert lines[-1]["ok"] is False
    assert captured["duration"] == 120
    assert config.HIGHLIGHTS_REEL_DURATION_SECONDS == original


def test_api_reel_highlights_duration_restored_on_error(client, monkeypatch):
    """Config is restored even if generate_list raises."""
    import config

    set_sheet(monkeypatch, worksheet=object())
    original = config.HIGHLIGHTS_REEL_DURATION_SECONDS

    def raise_generate_list(ws, mode, *, ctx=None, reel_input):
        raise RuntimeError("boom")

    monkeypatch.setattr("spreadsheet.generate_list", raise_generate_list)

    resp = client.post(
        "/studio/api/reel",
        json={"cells": ["highlights"], "highlights_duration": 999},
    )
    # Exceptions inside the streaming generator are caught and surfaced as a
    # single JSON line; status stays at 200 because headers were already sent.
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert lines[-1]["ok"] is False
    assert "boom" in lines[-1].get("error", "")
    assert config.HIGHLIGHTS_REEL_DURATION_SECONDS == original


def test_api_thumbnail_returns_jpeg(client, monkeypatch, tmp_path):
    import types

    import video

    fake_jpeg = b"\xff\xd8\xff\xe0fake-jpeg-data"
    dummy_video = tmp_path / "study_P01.mp4"
    dummy_video.write_bytes(b"not a real video")

    ctx = types.SimpleNamespace(
        header_row=["ID", "P01"],
        id_cell=types.SimpleNamespace(col=1),
        num_participants=1,
        study_name="study",
        filename_row_idx=None,
        sheet_data=[],
    )
    set_sheet(monkeypatch, context=ctx)
    monkeypatch.setattr(
        server, "_thumbnail_cache", server_utils.MediaCache(server._THUMBNAIL_CACHE_MAX)
    )
    monkeypatch.setattr("config.INPUT_DIR", str(tmp_path))
    monkeypatch.setattr(video, "extract_thumbnail_bytes", lambda *a, **kw: fake_jpeg)

    resp = client.get("/studio/api/thumbnail/P01/10")
    assert resp.status_code == 200
    assert resp.content_type == "image/jpeg"
    assert resp.data == fake_jpeg


def test_api_thumbnail_caches(client, monkeypatch, tmp_path):
    import types

    import video

    call_count = [0]
    fake_jpeg = b"\xff\xd8\xff\xe0cached"
    dummy_video = tmp_path / "study_P01.mp4"
    dummy_video.write_bytes(b"x")

    ctx = types.SimpleNamespace(
        header_row=["ID", "P01"],
        id_cell=types.SimpleNamespace(col=1),
        num_participants=1,
        study_name="study",
        filename_row_idx=None,
        sheet_data=[],
    )
    set_sheet(monkeypatch, context=ctx)
    monkeypatch.setattr(
        server, "_thumbnail_cache", server_utils.MediaCache(server._THUMBNAIL_CACHE_MAX)
    )
    monkeypatch.setattr("config.INPUT_DIR", str(tmp_path))

    def counting_extract(*a, **kw):
        call_count[0] += 1
        return fake_jpeg

    monkeypatch.setattr(video, "extract_thumbnail_bytes", counting_extract)

    resp1 = client.get("/studio/api/thumbnail/P01/5")
    resp2 = client.get("/studio/api/thumbnail/P01/5")
    assert resp1.status_code == 200
    assert resp2.status_code == 200
    assert call_count[0] == 1


def test_api_manifest_get_returns_artifacts(client, monkeypatch):
    import viewer

    fake_artifacts = [
        {"id": "a5c2s0", "type": "clip", "participant": "P01", "cellRow": 5}
    ]
    monkeypatch.setattr(viewer, "load_manifest_both", lambda: (fake_artifacts, []))
    resp = client.get("/studio/api/manifest")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert len(data["artifacts"]) == 1
    assert data["artifacts"][0]["id"] == "a5c2s0"
    assert data["reels"] == []


def test_manifest_dismiss_flags_disk_and_memory(client, tmp_path, monkeypatch):
    """A dismissed cell is flagged on disk and in memory, and can be restored."""
    import manifest
    import viewer

    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    records = [
        {"id": "a5c2s0", "type": "clip", "participant": "P01", "cellRow": 5},
        {"id": "a6c2s0", "type": "clip", "participant": "P01", "cellRow": 6},
    ]
    manifest.save_manifest_section("clips", {"artifacts": records, "reels": []})
    _set_artifacts(monkeypatch, [dict(r) for r in records])

    cells = [{"participant": "P01", "row": 5}]
    resp = client.post("/studio/api/manifest/dismiss", json={"cells": cells})
    assert resp.get_json() == {"ok": True, "changed": 1}
    on_disk = {a["id"]: a for a in viewer.load_manifest_artifacts()}
    assert on_disk["a5c2s0"]["dismissed"] is True
    assert "dismissed" not in on_disk["a6c2s0"]
    # A later save rewrites the in-memory records over the file.
    assert server._generated_artifacts[0]["dismissed"] is True

    resp = client.post(
        "/studio/api/manifest/dismiss", json={"cells": cells, "dismissed": False}
    )
    assert resp.get_json()["changed"] == 1
    assert "dismissed" not in viewer.load_manifest_artifacts()[0]
    assert "dismissed" not in server._generated_artifacts[0]


def test_manifest_dismiss_rejects_malformed_cells(client):
    resp = client.post("/studio/api/manifest/dismiss", json={"cells": [{"row": "5"}]})
    assert resp.status_code == 400


def test_api_sheet_counts_off_sheet_participants(client, tmp_path, monkeypatch):
    """The subheader count covers videos on disk, with or without a sheet."""
    monkeypatch.setattr(server.config, "INPUT_DIR", str(tmp_path))
    assert client.get("/studio/api/sheet").get_json()["participantCount"] == 0

    (tmp_path / "study_P01.mp4").write_bytes(b"")
    (tmp_path / "study_P07.mp4").write_bytes(b"")
    assert client.get("/studio/api/sheet").get_json()["participantCount"] == 2


def test_api_manifest_get_empty(client, monkeypatch):
    import viewer

    monkeypatch.setattr(viewer, "load_manifest_both", lambda: ([], []))
    resp = client.get("/studio/api/manifest")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["artifacts"] == []
    assert data["reels"] == []


def test_api_generate_skips_existing_artifacts(client, monkeypatch, tmp_path):
    """Already-generated artifacts are returned without re-running process_clips."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))

    # Create the artifact file on disk
    (tmp_path / "clip.mp4").write_bytes(b"video")

    existing = [
        {
            "id": "a5c2s0",
            "type": "clip",
            "file": "clip.mp4",
            "cellRow": 5,
            "cellCol": 2,
            "start": 60.0,
            "end": 65.0,
        }
    ]
    _set_artifacts(monkeypatch, list(existing))

    cell = types.SimpleNamespace(row=5, col=2, value="1:00")

    def fake_generate_list(ws, mode, *, ctx=None, cell_specs):
        return [{"participant": "P01", "cell": cell, "times": [("1:00", "1:05")]}]

    def fake_parse_cell_specs(text):
        return [("P01", 5)]

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)
    monkeypatch.setattr("spreadsheet.parse_cell_specifications", fake_parse_cell_specs)

    process_called = []
    monkeypatch.setattr(
        "pipeline.process_clips",
        lambda *a, **kw: process_called.append(1) or (1, []),
    )

    resp = client.post(
        "/studio/api/generate", json={"cells": ["P01.5"], "format": "clip"}
    )
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert lines[0]["ok"] is True
    assert lines[0]["skipped"] is True
    assert lines[0]["artifacts"] == existing
    assert process_called == []


def test_api_generate_regenerates_when_file_missing(client, monkeypatch, tmp_path):
    """If artifact file is missing from disk, regeneration proceeds normally."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))

    # Artifact record exists but file does NOT
    stale = [
        {"id": "a5c2s0", "type": "clip", "file": "gone.mp4", "cellRow": 5, "cellCol": 2}
    ]
    _set_artifacts(monkeypatch, list(stale))

    cell = types.SimpleNamespace(row=5, col=2, value="1:00")

    def fake_generate_list(ws, mode, *, ctx=None, cell_specs):
        return [{"participant": "P01", "cell": cell}]

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)
    monkeypatch.setattr("spreadsheet.parse_cell_specifications", lambda t: [("P01", 5)])

    new_artifact = {
        "id": "a5c2s0",
        "type": "clip",
        "file": "new.mp4",
        "cellRow": 5,
        "cellCol": 2,
        "start": 60,
        "end": 60 + config.DEFAULT_DURATION_SECONDS,
    }
    monkeypatch.setattr(
        "pipeline.process_clips",
        lambda *a, **kw: (1, [new_artifact]),
    )

    resp = client.post(
        "/studio/api/generate", json={"cells": ["P01.5"], "format": "clip"}
    )
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert lines[0]["ok"] is True
    assert "skipped" not in lines[0]
    assert lines[0]["artifacts"] == [new_artifact]


def test_api_generate_regenerates_when_titlecards_toggled(
    client, monkeypatch, tmp_path
):
    """Toggling titlecards on regenerates a cached no-titlecard clip and discards
    the stale record + file."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))

    # Existing clip generated WITHOUT titlecards; file present on disk.
    (tmp_path / "clip.mp4").write_bytes(b"video")
    existing = [
        {
            "id": "a5c2s0",
            "type": "clip",
            "file": "clip.mp4",
            "cellRow": 5,
            "cellCol": 2,
            "titlecards": False,
            "titlecardDuration": 0,
        }
    ]
    _set_artifacts(monkeypatch, list(existing))

    cell = types.SimpleNamespace(row=5, col=2, value="1:00")
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, *, ctx=None, cell_specs: [
            {"participant": "P01", "cell": cell}
        ],
    )
    monkeypatch.setattr("spreadsheet.parse_cell_specifications", lambda t: [("P01", 5)])

    process_called = []
    new_artifact = {
        "id": "a5c2s0",
        "type": "clip",
        "file": "clip-1.mp4",
        "cellRow": 5,
        "cellCol": 2,
        "titlecards": True,
        "titlecardDuration": 2,
    }
    monkeypatch.setattr(
        "pipeline.process_clips",
        lambda *a, **kw: process_called.append(kw) or (1, [new_artifact]),
    )

    resp = client.post(
        "/studio/api/generate",
        json={"cells": ["P01.5"], "format": "clip", "titlecards_enabled": True},
    )
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert process_called and process_called[0]["titlecards_enabled"] is True
    assert "skipped" not in lines[0]
    assert lines[0]["artifacts"] == [new_artifact]
    # The stale no-titlecard file was discarded.
    assert not (tmp_path / "clip.mp4").exists()


def test_api_generate_skips_when_titlecards_match(client, monkeypatch, tmp_path):
    """A cached clip whose titlecard state matches the request is reused."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr("config.TITLECARD_DURATION_SECONDS", 2)

    (tmp_path / "clip.mp4").write_bytes(b"video")
    existing = [
        {
            "id": "a5c2s0",
            "type": "clip",
            "file": "clip.mp4",
            "cellRow": 5,
            "cellCol": 2,
            "titlecards": True,
            "titlecardDuration": 2,
            "start": 60.0,
            "end": 65.0,
        }
    ]
    _set_artifacts(monkeypatch, list(existing))

    cell = types.SimpleNamespace(row=5, col=2, value="1:00")
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, *, ctx=None, cell_specs: [
            {"participant": "P01", "cell": cell, "times": [("1:00", "1:05")]}
        ],
    )
    monkeypatch.setattr("spreadsheet.parse_cell_specifications", lambda t: [("P01", 5)])

    process_called = []
    monkeypatch.setattr(
        "pipeline.process_clips",
        lambda *a, **kw: process_called.append(1) or (1, []),
    )

    resp = client.post(
        "/studio/api/generate",
        json={"cells": ["P01.5"], "format": "clip", "titlecards_enabled": True},
    )
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert lines[0]["skipped"] is True
    assert lines[0]["artifacts"] == existing
    assert process_called == []
    # The matching cached file is left intact.
    assert (tmp_path / "clip.mp4").exists()


def test_api_reel_regenerates_when_titlecards_toggled(client, monkeypatch, tmp_path):
    """Toggling titlecards on must not reuse a cached reel built without them."""
    import types

    import pipeline

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))

    (tmp_path / "study_reel.mp4").write_bytes(b"old-reel")
    cell = types.SimpleNamespace(row=5, col=2, value="1:00-1:30")
    components = [{"cellRow": 5, "cellCol": 2, "start": 60.0, "end": 90.0}]
    expected_id = pipeline.compute_reel_id(components)

    existing_reel = {
        "id": expected_id,
        "file": "study_reel.mp4",
        "study": "study",
        "components": components,
        "titlecards": False,
        "titlecardDuration": 0,
    }
    monkeypatch.setattr(server, "_generated_reels", [existing_reel])

    def fake_generate_list(ws, mode, *, ctx=None, reel_input):
        return [
            {
                "participant": "P01",
                "cell": cell,
                "desc": "test",
                "category": "cat",
                "study": "study",
                "severity": "",
                "times": [("1:00", "1:30")],
            }
        ]

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)
    monkeypatch.setattr("files.prepare_clip", lambda clip: clip)

    process_called = []
    new_reel = {**existing_reel, "file": "study_reel-1.mp4", "titlecards": True}

    def fake_process_reel(clips, **kwargs):
        process_called.append(kwargs)
        return (1, [new_reel])

    monkeypatch.setattr("pipeline.process_reel", fake_process_reel)
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    resp = client.post(
        "/studio/api/reel",
        json={"cells": ["P01.5"], "titlecards_enabled": True, "titlecard_duration": 2},
    )
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert lines[-1]["ok"] is True
    assert process_called
    assert process_called[0]["titlecards_enabled"] is True
    assert server._generated_reels == [new_reel]
    assert not (tmp_path / "study_reel.mp4").exists()


def test_api_reel_keeps_the_old_reel_when_a_remake_fails(client, monkeypatch, tmp_path):
    """A failed rebuild leaves the outdated reel and its record in place."""
    import types

    import pipeline

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    (tmp_path / "study_reel.mp4").write_bytes(b"old-reel")
    components = [{"cellRow": 5, "cellCol": 2, "start": 60.0, "end": 90.0}]
    old_reel = {
        "id": pipeline.compute_reel_id(components),
        "file": "study_reel.mp4",
        "titlecards": False,
    }
    monkeypatch.setattr(server, "_generated_reels", [old_reel])
    clip = {
        "participant": "P01",
        "study": "study",
        "desc": "",
        "category": "",
        "cell": types.SimpleNamespace(row=5, col=2, value="1:00-1:30"),
        "times": [("1:00", "1:30")],
    }
    monkeypatch.setattr("spreadsheet.generate_list", lambda *_a, **_k: [clip])
    monkeypatch.setattr("pipeline.process_reel", lambda *_a, **_k: (0, []))

    lines = _drain_ndjson(
        client.post(
            "/studio/api/reel", json={"cells": ["P01.5"], "titlecards_enabled": True}
        )
    )
    assert lines[-1]["ok"] is False
    assert (tmp_path / "study_reel.mp4").exists()
    assert server._generated_reels == [old_reel]
    assert server._manifest_removals == set()


def test_api_reel_skips_existing_reel(client, monkeypatch, tmp_path):
    """An identical reel is returned without re-running process_reel."""
    import types

    import pipeline

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))

    # Create the reel file on disk
    (tmp_path / "study_reel.mp4").write_bytes(b"reel")

    cell = types.SimpleNamespace(row=5, col=2, value="1:00-1:30")

    # Compute expected reel ID using the same function the server will use
    components = [{"cellRow": 5, "cellCol": 2, "start": 60.0, "end": 90.0}]
    expected_id = pipeline.compute_reel_id(components)

    existing_reel = {
        "id": expected_id,
        "file": "study_reel.mp4",
        "study": "study",
        "components": components,
        "titlecards": False,
        "titlecardDuration": 0,
    }
    monkeypatch.setattr(server, "_generated_reels", [existing_reel])

    def fake_generate_list(ws, mode, *, ctx=None, reel_input):
        return [
            {
                "participant": "P01",
                "cell": cell,
                "desc": "test",
                "category": "cat",
                "study": "study",
                "severity": "",
            }
        ]

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)

    process_called = []
    monkeypatch.setattr(
        "pipeline.process_reel",
        lambda *a, **kw: process_called.append(1) or (1, []),
    )

    resp = client.post(
        "/studio/api/reel",
        json={"cells": ["P01.5"], "titlecards_enabled": False},
    )
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    final = lines[-1]
    assert final["ok"] is True
    assert final["skipped"] is True
    assert final["reels"] == [existing_reel]
    assert process_called == []


def test_apply_time_overrides_single_and_multi_segment():
    """Overrides replace a cell's whole time list; un-overridden clips untouched."""
    import types

    clips = [
        {"participant": "P01", "cell": types.SimpleNamespace(row=5)},
        {"participant": "P02", "cell": types.SimpleNamespace(row=3)},
        {"participant": "P09", "cell": types.SimpleNamespace(row=1)},
    ]
    server._apply_time_overrides(
        clips,
        {"P01.5": [[10, 70]], "P02.3": [[5, 15], [100, 160]]},
    )
    assert clips[0]["times"] == [("0:10", "1:10")]
    assert clips[1]["times"] == [("0:05", "0:15"), ("1:40", "2:40")]
    assert "times" not in clips[2]


def test_apply_time_overrides_matches_a_ref_case_insensitively():
    """The posted ref and the sheet header only ever match case-insensitively.

    find_participant_column resolves a ref against the header with .lower(), so
    an exact-match lookup here would silently drop the user's trimmed in/out
    points for any ref not spelled exactly like its column.
    """
    import types

    clips = [{"participant": "P01", "cell": types.SimpleNamespace(row=5)}]
    server._apply_time_overrides(clips, {"p01.5": [[10, 70]]})
    assert clips[0]["times"] == [("0:10", "1:10")]


def test_apply_time_overrides_forces_hours_across_hour_boundary():
    """When either endpoint crosses an hour, both render H:MM:SS (no mixed pair)."""
    import types

    clips = [{"participant": "P01", "cell": types.SimpleNamespace(row=7)}]
    server._apply_time_overrides(clips, {"P01.7": [[3590, 3660]]})
    assert clips[0]["times"] == [("0:59:50", "1:01:00")]


def test_apply_time_overrides_skips_invalid_and_empty():
    """Zero/negative-length pairs are dropped; empty overrides are a no-op."""
    import types

    clips = [{"participant": "P01", "cell": types.SimpleNamespace(row=2)}]
    server._apply_time_overrides(clips, {"P01.2": [[50, 50]]})
    assert "times" not in clips[0]
    server._apply_time_overrides(clips, {})
    assert "times" not in clips[0]


def test_api_generate_applies_time_overrides_and_forces_regen(
    client, monkeypatch, tmp_path
):
    """An override replaces the clip times and recuts a cached clip that has
    other times."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))

    # A cached clip that would normally be reused (titlecards match the request).
    (tmp_path / "clip.mp4").write_bytes(b"video")
    existing = [
        {
            "id": "a5c2s0",
            "type": "clip",
            "file": "clip.mp4",
            "cellRow": 5,
            "cellCol": 2,
            "titlecards": False,
            "titlecardDuration": 0,
        }
    ]
    _set_artifacts(monkeypatch, list(existing))

    cell = types.SimpleNamespace(row=5, col=2, value="1:00")
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, *, ctx=None, cell_specs: [
            {"participant": "P01", "cell": cell}
        ],
    )
    monkeypatch.setattr("spreadsheet.parse_cell_specifications", lambda t: [("P01", 5)])

    captured = {}

    def fake_process(clips, **kw):
        captured["times"] = clips[0].get("times")
        return (1, [{"id": "a5c2s0", "type": "clip", "file": "clip.mp4"}])

    monkeypatch.setattr("pipeline.process_clips", fake_process)

    resp = client.post(
        "/studio/api/generate",
        json={
            "cells": ["P01.5"],
            "format": "clip",
            "overrides": {"P01.5": [[10, 70]]},
        },
    )
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert "skipped" not in lines[0]
    assert captured["times"] == [("0:10", "1:10")]


def test_api_reel_applies_time_overrides(client, monkeypatch, tmp_path):
    """The pure-spreadsheet reel path honours edited in/out points."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    cell = types.SimpleNamespace(row=5, col=2, value="1:00-1:30")
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, *, ctx=None, reel_input: [
            {
                "participant": "P01",
                "cell": cell,
                "desc": "t",
                "category": "c",
                "study": "study",
                "severity": "",
            }
        ],
    )
    # Pass-through prepare_clip: the override already set clip["times"].
    monkeypatch.setattr("files.prepare_clip", lambda clip: clip)

    captured = {}

    def fake_build(clips, emit_event, **kwargs):
        captured["times"] = clips[0].get("times")
        emit_event({"ok": True, "generated": 1, "reels": [{"id": "x"}]})

    monkeypatch.setattr(server, "_build_reel", fake_build)

    resp = client.post(
        "/studio/api/reel",
        json={"cells": ["P01.5"], "overrides": {"P01.5": [[10, 70]]}},
    )
    assert _drain_ndjson(resp)[-1]["ok"] is True
    assert captured["times"] == [("0:10", "1:10")]


def test_api_gallery_404_when_video_not_found(client, monkeypatch):
    set_sheet(monkeypatch, context=object())
    monkeypatch.setattr(server, "_resolve_participant_sources", lambda p: [])
    resp = client.post(
        "/studio/api/gallery",
        json={"participant": "P01", "format": "screen", "interval": 10},
    )
    assert resp.status_code == 404
    data = resp.get_json()
    assert "not found" in data["error"]


def test_api_viewer_400_when_no_artifacts(client):
    resp = client.post("/studio/api/viewer")
    assert resp.status_code == 400
    data = resp.get_json()
    assert data["ok"] is False
    assert "No artifacts" in data["error"]


def _viewer_clip():
    """A batch clip record for P01 row 5 with one cut span."""
    import types

    cell = types.SimpleNamespace(row=5, col=2, value="0:00-0:05")
    return {"desc": "test", "participant": "P01", "cell": cell}


def test_api_timeline_viewer_without_intake(client, monkeypatch):
    import pipeline
    import spreadsheet
    import viewer

    fake_ws = type("FakeWS", (), {"title": "Sheet1"})()
    set_sheet(monkeypatch, worksheet=fake_ws)

    fake_clips = [_viewer_clip()]
    fake_artifacts = [
        {
            "id": "a1",
            "type": "clip",
            "study": "s",
            "participant": "P01",
            "start": 0,
            "end": 5,
        }
    ]
    monkeypatch.setattr(spreadsheet, "generate_list", lambda *a, **kw: fake_clips)
    monkeypatch.setattr(pipeline, "process_clips", lambda *a, **kw: (1, fake_artifacts))
    monkeypatch.setattr(spreadsheet, "is_excel_worksheet", lambda ws: False)
    monkeypatch.setattr(viewer, "load_screenspace_events_for_viewer", list)
    monkeypatch.setattr(viewer, "finalize_timeline_data", lambda *a, **kw: {"meta": {}})
    monkeypatch.setattr(
        viewer, "generate_timeline_viewer", lambda *a, **kw: "/out/viewer.html"
    )
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    resp = client.post("/studio/api/timeline-viewer", json={})
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["generated"] == 1


def test_api_timeline_viewer_reuses_existing_clips(client, monkeypatch, tmp_path):
    """A cell already cut is reused, so Studio's Log keeps a live file."""
    import pipeline
    import spreadsheet
    import utils
    import viewer

    set_sheet(monkeypatch, worksheet=type("FakeWS", (), {"title": "S"})())
    monkeypatch.setattr(utils, "resolve_output_path", lambda name: tmp_path / name)
    (tmp_path / "obs.mp4").write_text("v")
    existing = {"id": "a5c2s0", "type": "clip", "file": "obs.mp4", "study": "s"}
    existing.update(cellRow=5, cellCol=2, start=0.0, end=5.0)
    _set_artifacts(monkeypatch, [existing])
    process = Mock(return_value=(0, []))
    monkeypatch.setattr(pipeline, "process_clips", process)
    monkeypatch.setattr(spreadsheet, "generate_list", lambda *a, **kw: [_viewer_clip()])
    monkeypatch.setattr(spreadsheet, "is_excel_worksheet", lambda ws: False)
    monkeypatch.setattr(viewer, "load_screenspace_events_for_viewer", list)
    seen: list = []
    monkeypatch.setattr(
        viewer, "finalize_timeline_data", lambda arts, **kw: seen.extend(arts) or {}
    )
    monkeypatch.setattr(viewer, "generate_timeline_viewer", lambda *a, **kw: "v.html")
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    assert client.post("/studio/api/timeline-viewer", json={}).get_json()["ok"]
    process.assert_not_called()
    assert seen == [existing]
    assert (tmp_path / "obs.mp4").exists()


def test_api_timeline_viewer_with_intake(client, monkeypatch):
    import pipeline
    import spreadsheet
    import viewer

    fake_ws = type("FakeWS", (), {"title": "Sheet1"})()
    set_sheet(monkeypatch, worksheet=fake_ws)

    fake_clips = [_viewer_clip()]
    sheet_artifacts = [
        {
            "id": "a1",
            "type": "clip",
            "study": "s",
            "participant": "P01",
            "start": 0,
            "end": 5,
        }
    ]
    intake_artifact = {
        "id": "intake_abc_s0",
        "type": "clip",
        "source": "screenspace",
        "participant": "P02",
        "start": 10.0,
        "end": 15.0,
        "_ok": True,
        "_error": "",
    }

    monkeypatch.setattr(spreadsheet, "generate_list", lambda *a, **kw: fake_clips)
    monkeypatch.setattr(
        pipeline, "process_clips", lambda *a, **kw: (1, sheet_artifacts)
    )
    monkeypatch.setattr(spreadsheet, "is_excel_worksheet", lambda ws: False)
    monkeypatch.setattr(viewer, "load_screenspace_events_for_viewer", list)
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    captured_artifacts = []

    def fake_finalize(artifacts, **kw):
        captured_artifacts.extend(artifacts)
        return {"meta": {}}

    monkeypatch.setattr(viewer, "finalize_timeline_data", fake_finalize)
    monkeypatch.setattr(
        viewer, "generate_timeline_viewer", lambda *a, **kw: "/out/viewer.html"
    )
    monkeypatch.setattr(
        server, "_generate_intake_clips", lambda items, **kw: [intake_artifact]
    )

    resp = client.post(
        "/studio/api/timeline-viewer",
        json={
            "include_intake": True,
            "intake_items": [
                {
                    "participant": "P02",
                    "start": 10.0,
                    "end": 15.0,
                    "event_type": "text",
                },
            ],
        },
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["generated"] == 2
    assert len(captured_artifacts) == 2
    assert captured_artifacts[1]["source"] == "screenspace"


def test_api_timeline_viewer_cancel_endpoint(client):
    """POST /api/timeline-viewer/cancel sets the cancel event and returns ok."""
    server._slots["timeline_viewer"].cancel_event.clear()
    resp = client.post("/studio/api/timeline-viewer/cancel")
    data = resp.get_json()
    assert resp.status_code == 200
    assert data["ok"] is True
    assert server._slots["timeline_viewer"].cancel_event.is_set()
    server._slots["timeline_viewer"].cancel_event.clear()


def test_api_gallery_cancel_endpoint(client):
    """POST /api/gallery/cancel sets the cancel event and returns ok."""
    server._slots["gallery"].cancel_event.clear()
    resp = client.post("/studio/api/gallery/cancel")
    data = resp.get_json()
    assert resp.status_code == 200
    assert data["ok"] is True
    assert server._slots["gallery"].cancel_event.is_set()
    server._slots["gallery"].cancel_event.clear()


def test_api_timeline_viewer_cancel_discards_clips(client, monkeypatch, tmp_path):
    """A cancel mid-build unlinks clips already written to disk, leaving no orphan
    media (the manifest is never published in that case)."""
    import pipeline
    import spreadsheet
    import utils

    set_sheet(monkeypatch, worksheet=type("FakeWS", (), {"title": "S"})())

    clip_file = tmp_path / "clip_a1.mp4"
    clip_file.write_text("video-bytes")
    artifacts = [
        {
            "id": "a1",
            "type": "clip",
            "study": "s",
            "participant": "P01",
            "file": "clip_a1.mp4",
            "start": 0,
            "end": 5,
        }
    ]

    monkeypatch.setattr(spreadsheet, "generate_list", lambda *a, **kw: [_viewer_clip()])
    monkeypatch.setattr(utils, "resolve_output_path", lambda name: tmp_path / name)

    def fake_process(clips, **kwargs):
        # User clicks Cancel while ffmpeg is still writing clips.
        server._slots["timeline_viewer"].cancel_event.set()
        return (1, artifacts)

    monkeypatch.setattr(pipeline, "process_clips", fake_process)

    resp = client.post("/studio/api/timeline-viewer", json={})
    assert resp.status_code == 200
    assert resp.get_json()["cancelled"] is True
    assert not clip_file.exists()
    server._slots["timeline_viewer"].cancel_event.clear()


def test_recut_upserts_artifact_by_id(client, monkeypatch, tmp_path):
    """A timeline-viewer re-cut replaces the old record; Generate then reuses it."""
    import utils

    monkeypatch.setattr(utils, "resolve_output_path", lambda name: tmp_path / name)
    old = {"id": "a1", "type": "clip", "file": "obs.mp4", "start": 83, "end": 105}
    old["cellRow"], old["cellCol"] = 5, 3
    new = dict(old, file="obs-1.mp4")
    (tmp_path / "obs.mp4").write_text("v")
    (tmp_path / "obs-1.mp4").write_text("v")

    server._extend_generated_artifacts([old])
    server._extend_generated_artifacts([new])

    assert server._generated_artifacts == [new]
    assert server._find_existing_artifacts(5, 3, "clip") == [new]
    assert not (tmp_path / "obs.mp4").exists()
    assert (tmp_path / "obs-1.mp4").exists()


def test_api_gallery_cancel_discards_captures(client, monkeypatch, tmp_path):
    """A cancel mid-build unlinks gallery captures already written to disk."""
    import utils
    import video

    set_sheet(monkeypatch, context=object())
    (tmp_path / "v.mp4").write_text("v")
    cap_file = tmp_path / "gallery_0_05.png"
    cap_file.write_text("img")
    artifacts = [{"file": "gallery_0_05.png", "timestamp": 5.0, "type": "screen"}]

    monkeypatch.setattr(
        server, "_resolve_participant_sources", lambda pid: [tmp_path / "v.mp4"]
    )
    monkeypatch.setattr(utils, "resolve_output_path", lambda name: tmp_path / name)
    monkeypatch.setattr(video, "timeline_or_none", lambda paths: None)
    monkeypatch.setattr(video, "get_file_duration", lambda p: 10)

    def fake_captures(path, **kwargs):
        server._slots["gallery"].cancel_event.set()
        return artifacts

    monkeypatch.setattr(video, "generate_interval_captures", fake_captures)

    resp = client.post("/studio/api/gallery", json={"participant": "P01"})
    assert resp.status_code == 200
    assert resp.get_json()["cancelled"] is True
    assert not cap_file.exists()
    server._slots["gallery"].cancel_event.clear()


def test_api_timeline_viewer_passes_cancel_flag(client, monkeypatch):
    """process_clips must receive a callable cancel_flag so the build is
    interruptible mid-encode."""
    import pipeline
    import spreadsheet
    import viewer

    fake_ws = type("FakeWS", (), {"title": "Sheet1"})()
    set_sheet(monkeypatch, worksheet=fake_ws)

    captured = {}

    def fake_process_clips(clips, **kw):
        captured["cancel_flag"] = kw.get("cancel_flag")
        return (1, [{"id": "a1", "type": "clip", "study": "s", "participant": "P01"}])

    monkeypatch.setattr(spreadsheet, "generate_list", lambda *a, **kw: [_viewer_clip()])
    monkeypatch.setattr(pipeline, "process_clips", fake_process_clips)
    monkeypatch.setattr(spreadsheet, "is_excel_worksheet", lambda ws: False)
    monkeypatch.setattr(viewer, "load_screenspace_events_for_viewer", list)
    monkeypatch.setattr(viewer, "finalize_timeline_data", lambda *a, **kw: {"meta": {}})
    monkeypatch.setattr(
        viewer, "generate_timeline_viewer", lambda *a, **kw: "/out/viewer.html"
    )
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    server._slots["timeline_viewer"].cancel_event.clear()
    resp = client.post("/studio/api/timeline-viewer", json={})
    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True
    assert callable(captured["cancel_flag"])


def test_api_timeline_viewer_short_circuits_after_cancel(client, monkeypatch):
    """When cancel is signaled during process_clips, the handler returns
    {cancelled: true} and never writes the viewer HTML."""
    import pipeline
    import spreadsheet
    import viewer

    fake_ws = type("FakeWS", (), {"title": "Sheet1"})()
    set_sheet(monkeypatch, worksheet=fake_ws)

    def fake_process_clips(clips, **kw):
        server._slots["timeline_viewer"].cancel_event.set()
        return (1, [{"id": "a1", "type": "clip", "study": "s", "participant": "P01"}])

    generated_calls = []

    monkeypatch.setattr(spreadsheet, "generate_list", lambda *a, **kw: [_viewer_clip()])
    monkeypatch.setattr(pipeline, "process_clips", fake_process_clips)
    monkeypatch.setattr(spreadsheet, "is_excel_worksheet", lambda ws: False)
    monkeypatch.setattr(
        viewer,
        "generate_timeline_viewer",
        lambda *a, **kw: generated_calls.append(True) or "/out/viewer.html",
    )

    server._slots["timeline_viewer"].cancel_event.clear()
    try:
        resp = client.post("/studio/api/timeline-viewer", json={})
    finally:
        server._slots["timeline_viewer"].cancel_event.clear()

    assert resp.status_code == 200
    data = resp.get_json()
    assert data == {"ok": False, "reason": "cancelled", "cancelled": True}
    assert generated_calls == []


def test_api_gallery_short_circuits_after_cancel(client, monkeypatch, tmp_path):
    """When cancel is signaled during capture extraction, the handler returns
    {cancelled: true} and never writes the gallery HTML."""
    import video
    import viewer

    vid = tmp_path / "video.mp4"
    vid.write_bytes(b"x")
    set_sheet(monkeypatch, context=object())
    monkeypatch.setattr(server, "_resolve_participant_sources", lambda p: [vid])

    def fake_captures(*a, **kw):
        server._slots["gallery"].cancel_event.set()
        return [{"file": "f.png", "timestamp": 0.0, "type": "screen"}]

    generated_calls = []

    monkeypatch.setattr(video, "generate_interval_captures", fake_captures)
    monkeypatch.setattr(
        viewer,
        "generate_gallery_viewer",
        lambda *a, **kw: generated_calls.append(True) or "/out/gallery.html",
    )

    server._slots["gallery"].cancel_event.clear()
    try:
        resp = client.post(
            "/studio/api/gallery",
            json={"participant": "P01", "format": "screen", "interval": 10},
        )
    finally:
        server._slots["gallery"].cancel_event.clear()

    assert resp.status_code == 200
    data = resp.get_json()
    assert data == {"ok": False, "reason": "cancelled", "cancelled": True}
    assert generated_calls == []


def test_api_timeline_viewer_discards_sheet_clips_on_cancel_during_intake(
    client, monkeypatch
):
    """A cancel during intake discards the already-generated sheet clips (they
    never enter _generated_artifacts) and writes no viewer HTML."""
    import pipeline
    import spreadsheet
    import viewer

    fake_ws = type("FakeWS", (), {"title": "Sheet1"})()
    set_sheet(monkeypatch, worksheet=fake_ws)
    monkeypatch.setattr(server, "_generated_artifacts", [])

    sheet_artifacts = [{"id": "a1", "type": "clip", "study": "s", "participant": "P01"}]
    monkeypatch.setattr(spreadsheet, "generate_list", lambda *a, **kw: [_viewer_clip()])
    monkeypatch.setattr(
        pipeline, "process_clips", lambda *a, **kw: (1, sheet_artifacts)
    )
    monkeypatch.setattr(spreadsheet, "is_excel_worksheet", lambda ws: False)

    def fake_intake(items, **kw):
        # Cancel arrives while the intake clips are being generated.
        server._slots["timeline_viewer"].cancel_event.set()
        return []

    generated_calls = []
    monkeypatch.setattr(server, "_generate_intake_clips", fake_intake)
    monkeypatch.setattr(
        viewer,
        "generate_timeline_viewer",
        lambda *a, **kw: generated_calls.append(True) or "/out/viewer.html",
    )

    server._slots["timeline_viewer"].cancel_event.clear()
    try:
        resp = client.post(
            "/studio/api/timeline-viewer",
            json={
                "include_intake": True,
                "intake_items": [{"participant": "P02", "start": 1, "end": 2}],
            },
        )
    finally:
        server._slots["timeline_viewer"].cancel_event.clear()

    assert resp.status_code == 200
    assert resp.get_json() == {"ok": False, "reason": "cancelled", "cancelled": True}
    assert generated_calls == []
    assert server._generated_artifacts == []


def test_api_gallery_short_circuits_when_cancelled_before_finalize(
    client, monkeypatch, tmp_path
):
    """A cancel after capture extraction (during the finalize window) still
    prevents the gallery HTML from being written."""
    import video
    import viewer

    vid = tmp_path / "video.mp4"
    vid.write_bytes(b"x")
    set_sheet(monkeypatch, context=object())
    monkeypatch.setattr(server, "_resolve_participant_sources", lambda p: [vid])
    monkeypatch.setattr(
        video,
        "generate_interval_captures",
        lambda *a, **kw: [{"file": "f.png", "timestamp": 0.0, "type": "screen"}],
    )
    monkeypatch.setattr(video, "get_file_duration", lambda *a, **kw: 30)

    def fake_finalize(*a, **kw):
        # Cancel arrives after extraction, while finalizing.
        server._slots["gallery"].cancel_event.set()
        return {"meta": {}}

    generated_calls = []
    monkeypatch.setattr(viewer, "finalize_gallery_data", fake_finalize)
    monkeypatch.setattr(
        viewer,
        "generate_gallery_viewer",
        lambda *a, **kw: generated_calls.append(True) or "/out/gallery.html",
    )

    server._slots["gallery"].cancel_event.clear()
    try:
        resp = client.post(
            "/studio/api/gallery",
            json={"participant": "P01", "format": "screen", "interval": 10},
        )
    finally:
        server._slots["gallery"].cancel_event.clear()

    assert resp.status_code == 200
    assert resp.get_json() == {"ok": False, "reason": "cancelled", "cancelled": True}
    assert generated_calls == []


def test_api_gallery_multi_video_captures_all_parts_with_global_times(
    client, monkeypatch, tmp_path
):
    """A multi-video participant's gallery spans every part with global times."""
    import video
    import viewer

    a = tmp_path / "a.mp4"
    b = tmp_path / "b.mp4"
    a.write_bytes(b"x")
    b.write_bytes(b"x")
    set_sheet(monkeypatch, context=object())
    monkeypatch.setattr(server, "_resolve_participant_sources", lambda p: [a, b])
    monkeypatch.setattr(
        video,
        "timeline_or_none",
        lambda paths: [(str(a), 80, 0), (str(b), 120, 80)],
    )

    calls = []

    def fake_captures(path, **kw):
        calls.append(path)
        return [{"file": "f.png", "timestamp": 0.0, "type": "screen"}]

    monkeypatch.setattr(video, "generate_interval_captures", fake_captures)

    captured = {}

    def fake_finalize(artifacts, **kw):
        captured["artifacts"] = artifacts
        captured["duration"] = kw.get("video_duration")
        return {"meta": {}}

    monkeypatch.setattr(viewer, "finalize_gallery_data", fake_finalize)
    monkeypatch.setattr(
        viewer, "generate_gallery_viewer", lambda *a, **kw: "/out/gallery.html"
    )

    server._slots["gallery"].cancel_event.clear()
    resp = client.post(
        "/studio/api/gallery",
        json={"participant": "P01", "format": "screen", "interval": 10},
    )

    assert resp.status_code == 200
    assert resp.get_json()["ok"] is True
    assert calls == [str(a), str(b)]  # captured each part
    # Part 2's captures are shifted by its cumulative start (80s).
    timestamps = sorted(art["timestamp"] for art in captured["artifacts"])
    assert timestamps == [0.0, 80.0]
    assert captured["duration"] == 200  # total timeline duration


def test_api_gallery_multi_video_intervals_globally_aligned(
    client, monkeypatch, tmp_path
):
    """A part boundary keeps the global capture grid evenly spaced.

    A first part whose duration isn't a multiple of the interval must not push
    the next part's grid off the global cadence (the pre-fix behavior restarted
    each part's timestamps at 0 then shifted by the cumulative start).
    """
    import video
    import viewer

    a = tmp_path / "a.mp4"
    b = tmp_path / "b.mp4"
    a.write_bytes(b"x")
    b.write_bytes(b"x")
    set_sheet(monkeypatch, context=object())
    monkeypatch.setattr(server, "_resolve_participant_sources", lambda p: [a, b])
    # Part 1 is 95s (not a multiple of the 10s interval); part 2 starts at 95.
    monkeypatch.setattr(
        video,
        "timeline_or_none",
        lambda paths: [(str(a), 95, 0), (str(b), 120, 95)],
    )

    requested: dict[str, list[int]] = {}

    def fake_captures(path, *, timestamps=None, **kw):
        requested[path] = list(timestamps or [])
        return [
            {"file": f"{path}-{ts}.png", "timestamp": float(ts), "type": "screen"}
            for ts in (timestamps or [])
        ]

    monkeypatch.setattr(video, "generate_interval_captures", fake_captures)

    captured = {}

    def fake_finalize(artifacts, **kw):
        captured["artifacts"] = artifacts
        return {"meta": {}}

    monkeypatch.setattr(viewer, "finalize_gallery_data", fake_finalize)
    monkeypatch.setattr(
        viewer, "generate_gallery_viewer", lambda *a, **kw: "/out/gallery.html"
    )

    server._slots["gallery"].cancel_event.clear()
    resp = client.post(
        "/studio/api/gallery",
        json={"participant": "P01", "format": "screen", "interval": 10},
    )

    assert resp.status_code == 200
    # Each part is asked for an interval-aligned local grid.
    assert requested[str(a)] == list(range(0, 95, 10))  # 0,10,...,90
    assert requested[str(b)] == list(range(5, 120, 10))  # 5,15,...,115
    # Global timestamps are evenly spaced by the interval across the boundary.
    globals_ = sorted(art["timestamp"] for art in captured["artifacts"])
    diffs = {round(hi - lo, 6) for lo, hi in itertools.pairwise(globals_)}
    assert diffs == {10.0}


def test_api_timeline_viewer_returns_409_when_busy(client, monkeypatch):
    """A second timeline-viewer build is rejected while one holds the slot, so
    the two builds can't clobber the shared cancel event."""
    fake_ws = type("FakeWS", (), {"title": "Sheet1"})()
    set_sheet(monkeypatch, worksheet=fake_ws)
    assert server._slots["timeline_viewer"].claim()
    try:
        resp = client.post("/studio/api/timeline-viewer", json={})
    finally:
        server._slots["timeline_viewer"].release()
    assert resp.status_code == 409
    assert resp.get_json()["ok"] is False


def test_api_gallery_returns_409_when_busy(client, monkeypatch):
    """A second gallery build is rejected while one holds the slot."""
    set_sheet(monkeypatch, context=object())
    assert server._slots["gallery"].claim()
    try:
        resp = client.post(
            "/studio/api/gallery",
            json={"participant": "P01", "format": "screen", "interval": 10},
        )
    finally:
        server._slots["gallery"].release()
    assert resp.status_code == 409
    assert resp.get_json()["ok"] is False


# ---- Stash API tests ----


def test_api_stashes_get_empty(client, monkeypatch):
    monkeypatch.setattr(server, "_load_stashes", list)
    resp = client.get("/studio/api/stashes")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["stashes"] == []


def test_api_stashes_create(client, monkeypatch):
    saved = []
    monkeypatch.setattr(server, "_load_stashes", list)
    monkeypatch.setattr(server, "_save_stashes", lambda s: saved.append(s))

    items = [
        {"participant": "P01", "row": 5, "segDuration": 30},
        {"participant": "P02", "row": 7, "segDuration": 45},
    ]
    resp = client.post(
        "/studio/api/stashes",
        json={"action": "create", "items": items, "name": "My reel"},
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    stash = data["stash"]
    assert stash["name"] == "My reel"
    assert stash["count"] == 2
    assert stash["totalDuration"] == 75
    assert stash["id"].startswith("stash_")
    assert "createdAt" in stash
    assert len(saved) == 1
    assert len(saved[0]) == 1


def test_api_stashes_create_default_name(client, monkeypatch):
    monkeypatch.setattr(server, "_load_stashes", lambda: [{"id": "stash_old"}])
    monkeypatch.setattr(server, "_save_stashes", lambda s: None)

    resp = client.post(
        "/studio/api/stashes",
        json={"action": "create", "items": [{"segDuration": 10}]},
    )
    data = resp.get_json()
    assert data["stash"]["name"] == "Stash 2"


def test_api_stashes_create_empty_items_400(client, monkeypatch):
    monkeypatch.setattr(server, "_load_stashes", list)
    resp = client.post(
        "/studio/api/stashes",
        json={"action": "create", "items": []},
    )
    assert resp.status_code == 400
    data = resp.get_json()
    assert "No items" in data["error"]


def test_api_stashes_update_name(client, monkeypatch):
    existing = [{"id": "stash_abc", "name": "Old name", "items": [], "count": 0}]
    saved = []
    monkeypatch.setattr(server, "_load_stashes", lambda: list(existing))
    monkeypatch.setattr(server, "_save_stashes", lambda s: saved.append(s))

    resp = client.post(
        "/studio/api/stashes",
        json={"action": "update", "id": "stash_abc", "name": "New name"},
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["stash"]["name"] == "New name"
    assert saved[0][0]["name"] == "New name"


def test_api_stashes_update_404(client, monkeypatch):
    monkeypatch.setattr(server, "_load_stashes", list)
    resp = client.post(
        "/studio/api/stashes",
        json={"action": "update", "id": "stash_nope", "name": "x"},
    )
    assert resp.status_code == 404


def test_api_stashes_delete(client, monkeypatch):
    existing = [
        {"id": "stash_aaa", "name": "A"},
        {"id": "stash_bbb", "name": "B"},
    ]
    saved = []
    monkeypatch.setattr(server, "_load_stashes", lambda: list(existing))
    monkeypatch.setattr(server, "_save_stashes", lambda s: saved.append(s))

    resp = client.post(
        "/studio/api/stashes",
        json={"action": "delete", "id": "stash_aaa"},
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert len(saved[0]) == 1
    assert saved[0][0]["id"] == "stash_bbb"


def test_api_stashes_delete_not_found_404(client, monkeypatch):
    monkeypatch.setattr(server, "_load_stashes", list)
    resp = client.post(
        "/studio/api/stashes",
        json={"action": "delete", "id": "stash_nope"},
    )
    assert resp.status_code == 404


def test_api_stashes_unknown_action_400(client, monkeypatch):
    monkeypatch.setattr(server, "_load_stashes", list)
    resp = client.post(
        "/studio/api/stashes",
        json={"action": "bogus"},
    )
    assert resp.status_code == 400
    data = resp.get_json()
    assert "Unknown action" in data["error"]


# ---- Artifact stash API tests ----


def test_api_artifact_stashes_get_empty(client, monkeypatch):
    monkeypatch.setattr(server, "_load_artifact_stashes", list)
    resp = client.get("/studio/api/artifact-stashes")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["stashes"] == []


def test_api_artifact_stashes_create(client, monkeypatch):
    saved = []
    monkeypatch.setattr(server, "_load_artifact_stashes", list)
    monkeypatch.setattr(server, "_save_artifact_stashes", lambda s: saved.append(s))

    items = [
        {"participant": "P01", "row": 5, "segDuration": 30},
        {"participant": "P02", "row": 7, "segDuration": 45},
    ]
    resp = client.post(
        "/studio/api/artifact-stashes",
        json={"action": "create", "items": items, "name": "My artifacts"},
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    stash = data["stash"]
    assert stash["name"] == "My artifacts"
    assert stash["count"] == 2
    assert stash["totalDuration"] == 75
    assert stash["id"].startswith("astash_")
    assert "createdAt" in stash
    assert len(saved) == 1
    assert len(saved[0]) == 1


def test_api_artifact_stashes_create_default_name(client, monkeypatch):
    monkeypatch.setattr(
        server, "_load_artifact_stashes", lambda: [{"id": "astash_old"}]
    )
    monkeypatch.setattr(server, "_save_artifact_stashes", lambda s: None)

    resp = client.post(
        "/studio/api/artifact-stashes",
        json={"action": "create", "items": [{"segDuration": 10}]},
    )
    data = resp.get_json()
    assert data["stash"]["name"] == "Stash 2"


def test_api_artifact_stashes_create_empty_items_400(client, monkeypatch):
    monkeypatch.setattr(server, "_load_artifact_stashes", list)
    resp = client.post(
        "/studio/api/artifact-stashes",
        json={"action": "create", "items": []},
    )
    assert resp.status_code == 400
    data = resp.get_json()
    assert "No items" in data["error"]


def test_api_artifact_stashes_update_name(client, monkeypatch):
    existing = [{"id": "astash_abc", "name": "Old name", "items": [], "count": 0}]
    saved = []
    monkeypatch.setattr(server, "_load_artifact_stashes", lambda: list(existing))
    monkeypatch.setattr(server, "_save_artifact_stashes", lambda s: saved.append(s))

    resp = client.post(
        "/studio/api/artifact-stashes",
        json={"action": "update", "id": "astash_abc", "name": "New name"},
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["stash"]["name"] == "New name"
    assert saved[0][0]["name"] == "New name"


def test_api_artifact_stashes_update_404(client, monkeypatch):
    monkeypatch.setattr(server, "_load_artifact_stashes", list)
    resp = client.post(
        "/studio/api/artifact-stashes",
        json={"action": "update", "id": "astash_nope", "name": "x"},
    )
    assert resp.status_code == 404


def test_api_artifact_stashes_delete(client, monkeypatch):
    existing = [
        {"id": "astash_aaa", "name": "A"},
        {"id": "astash_bbb", "name": "B"},
    ]
    saved = []
    monkeypatch.setattr(server, "_load_artifact_stashes", lambda: list(existing))
    monkeypatch.setattr(server, "_save_artifact_stashes", lambda s: saved.append(s))

    resp = client.post(
        "/studio/api/artifact-stashes",
        json={"action": "delete", "id": "astash_aaa"},
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert len(saved[0]) == 1
    assert saved[0][0]["id"] == "astash_bbb"


def test_api_artifact_stashes_delete_not_found_404(client, monkeypatch):
    monkeypatch.setattr(server, "_load_artifact_stashes", list)
    resp = client.post(
        "/studio/api/artifact-stashes",
        json={"action": "delete", "id": "astash_nope"},
    )
    assert resp.status_code == 404


def test_api_artifact_stashes_unknown_action_400(client, monkeypatch):
    monkeypatch.setattr(server, "_load_artifact_stashes", list)
    resp = client.post(
        "/studio/api/artifact-stashes",
        json={"action": "bogus"},
    )
    assert resp.status_code == 400
    data = resp.get_json()
    assert "Unknown action" in data["error"]


# ---- Titlecard settings tests ----


def test_api_sheet_returns_titlecard_defaults(client, monkeypatch):
    """api/sheet includes titlecardsEnabled and titlecardDuration from config."""
    import types

    import config

    ctx = types.SimpleNamespace(
        header_row=["ID", "P01"],
        id_cell=types.SimpleNamespace(row=1, col=1),
        num_participants=1,
        study_name="study",
        observation_cell=types.SimpleNamespace(col=3),
        category_cell=types.SimpleNamespace(col=4),
        severity_cell=None,
        baseline_row_idx=None,
        filename_row_idx=None,
        first_data_row_idx=2,
        sheet_data=[["study"], ["ID", "P01", "Observation", "Category"]],
    )
    set_sheet(monkeypatch, context=ctx)

    resp = client.get("/studio/api/sheet")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["titlecardsEnabled"] == (
        config.TITLECARD_IMAGE != config.CARD_IMAGE_NONE
    )
    assert data["titlecardDuration"] == config.TITLECARD_DURATION_SECONDS


def test_api_sheet_exposes_keyword_annotations(client, monkeypatch):
    """api/sheet must include cell.keywords / row.keywords from !key annotations
    and config.annotations from utils.get_frontend_config()."""
    import types

    # Two data rows: row 2 has a !key annotation in P01, row 3 has none.
    sheet_data = [
        ["ID", "P01", "P02", "Observation", "Category"],
        ["1", "0:10-0:20 !key", "0:30", "obs A", "catA"],
        ["2", "0:40", "", "obs B", "catB"],
    ]
    ctx = types.SimpleNamespace(
        header_row=sheet_data[0],
        id_cell=types.SimpleNamespace(row=1, col=1),
        num_participants=2,
        study_name="study",
        observation_cell=types.SimpleNamespace(col=4),
        category_cell=types.SimpleNamespace(col=5),
        severity_cell=None,
        baseline_row_idx=None,
        filename_row_idx=None,
        first_data_row_idx=1,
        sheet_data=sheet_data,
    )
    set_sheet(monkeypatch, context=ctx)

    resp = client.get("/studio/api/sheet")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True

    # Annotations are surfaced through frontend config so the sidebar can label pills.
    annotations = data["config"]["annotations"]
    assert annotations, "config.annotations must be non-empty"
    assert {"id": "key", "token": "!key"} in annotations

    rows = data["rows"]
    assert len(rows) == 2

    # Row 0 (data row with !key in P01)
    assert rows[0]["keywords"] == ["key"]
    assert rows[0]["cells"]["P01"]["keywords"] == ["key"]
    assert rows[0]["cells"]["P02"]["keywords"] == []

    # Row 1 (no annotation)
    assert rows[1]["keywords"] == []
    assert rows[1]["cells"]["P01"]["keywords"] == []
    assert rows[1]["cells"]["P02"]["keywords"] == []


def test_api_sheet_marks_valid_timestamps_only(client, monkeypatch):
    """api/sheet distinguishes parseable timestamps from other cell text."""
    import types

    sheet_data = [
        ["ID", "P01", "P02", "Observation", "Category"],
        ["1", "1:23-1:45", "N/A", "obs valid", "catA"],
        ["2", "see notes", "0:30", "obs invalid", "catB"],
        ["3", "", "x", "obs empty-ish", "catC"],
    ]
    ctx = types.SimpleNamespace(
        header_row=sheet_data[0],
        id_cell=types.SimpleNamespace(row=1, col=1),
        num_participants=2,
        study_name="study",
        observation_cell=types.SimpleNamespace(col=4),
        category_cell=types.SimpleNamespace(col=5),
        severity_cell=None,
        baseline_row_idx=None,
        filename_row_idx=None,
        first_data_row_idx=1,
        sheet_data=sheet_data,
    )
    set_sheet(monkeypatch, context=ctx)

    resp = client.get("/studio/api/sheet")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True

    row_valid = data["rows"][0]["cells"]
    assert row_valid["P01"]["valid"] is True
    assert row_valid["P01"]["hasText"] is True
    assert row_valid["P02"]["valid"] is False
    assert row_valid["P02"]["hasText"] is True

    row_invalid = data["rows"][1]["cells"]
    assert row_invalid["P01"]["valid"] is False
    assert row_invalid["P01"]["hasText"] is True
    assert row_invalid["P02"]["valid"] is True
    assert row_invalid["P02"]["hasText"] is True

    row_empty = data["rows"][2]["cells"]
    assert row_empty["P01"]["valid"] is False
    assert row_empty["P01"]["hasText"] is False
    assert row_empty["P02"]["valid"] is False
    assert row_empty["P02"]["hasText"] is True


def test_sheet_observation_rows_apply_baseline(monkeypatch):
    """Clock-time columns report video seconds; relative and unreadable columns differ."""
    import types

    sheet_data = [
        ["ID", "P01", "P02", "P03", "Observation", "Category"],
        ["Baseline time", "09:12:00", "", "soon", "", ""],
        ["1", "09:14:00-09:14:30", "1:00-1:30", "09:14:00", "obs A", "catA"],
        ["2", "note", "", "", "obs B", "catB"],
    ]
    ctx = types.SimpleNamespace(
        header_row=sheet_data[0],
        id_cell=types.SimpleNamespace(row=1, col=1),
        num_participants=3,
        study_name="study",
        observation_cell=types.SimpleNamespace(col=5),
        category_cell=types.SimpleNamespace(col=6),
        severity_cell=None,
        baseline_row_idx=1,
        filename_row_idx=None,
        first_data_row_idx=1,
        sheet_data=sheet_data,
    )
    set_sheet(monkeypatch, context=ctx)
    monkeypatch.setattr(server, "_sheet_payload_cache", None)

    rows = {(r["participant"], r["row"]): r for r in server._sheet_observation_rows()}

    assert rows[("P01", 3)]["spans"] == [(120.0, 150.0)]
    assert rows[("P02", 3)]["spans"] == [(60.0, 90.0)]
    assert rows[("P03", 3)]["spans"] == []
    assert rows[("P01", 4)] == {
        "participant": "P01",
        "row": 4,
        "category": "catB",
        "severity": "",
        "text": "obs B",
        "spans": [],
    }


def test_api_sheet_reuses_derived_payload_for_same_context(client, monkeypatch):
    """Repeated /api/sheet calls should not re-parse unchanged sheet cells."""
    import types

    sheet_data = [
        ["ID", "P01", "Observation", "Category"],
        ["1", "0:10-0:20 !key", "obs A", "catA"],
    ]
    ctx = types.SimpleNamespace(
        header_row=sheet_data[0],
        id_cell=types.SimpleNamespace(row=1, col=1),
        num_participants=1,
        study_name="study",
        observation_cell=types.SimpleNamespace(col=3),
        category_cell=types.SimpleNamespace(col=4),
        severity_cell=None,
        baseline_row_idx=None,
        filename_row_idx=None,
        first_data_row_idx=1,
        sheet_data=sheet_data,
    )
    parse_calls = {"annotations": 0, "timestamps": 0}

    def fake_parse_cell_annotations(value):
        parse_calls["annotations"] += 1
        return value.replace(" !key", ""), set(), {"key"}

    def fake_parse_timestamps(value):
        parse_calls["timestamps"] += 1
        return [("0:10", "0:20")]

    set_sheet(monkeypatch, context=ctx)
    monkeypatch.setattr(
        server.utils, "parse_cell_annotations", fake_parse_cell_annotations
    )
    monkeypatch.setattr(server.utils, "parse_timestamps", fake_parse_timestamps)

    first = client.get("/studio/api/sheet").get_json()
    second = client.get("/studio/api/sheet").get_json()

    assert first["rows"] == second["rows"]
    assert parse_calls == {"annotations": 1, "timestamps": 1}


def test_api_sheet_refresh_invalidates_derived_payload(client, monkeypatch):
    """Refreshing the sheet swaps context and rebuilds the cached row payload."""
    import types

    def make_context(timestamp, observation):
        sheet_data = [
            ["ID", "P01", "Observation", "Category"],
            ["1", timestamp, observation, "catA"],
        ]
        return types.SimpleNamespace(
            header_row=sheet_data[0],
            id_cell=types.SimpleNamespace(row=1, col=1),
            num_participants=1,
            study_name="study",
            observation_cell=types.SimpleNamespace(col=3),
            category_cell=types.SimpleNamespace(col=4),
            severity_cell=None,
            baseline_row_idx=None,
            filename_row_idx=None,
            first_data_row_idx=1,
            sheet_data=sheet_data,
        )

    old_ctx = make_context("0:10-0:20", "old obs")
    new_ctx = make_context("0:30-0:40", "new obs")
    parse_calls = {"annotations": 0, "timestamps": 0}

    def fake_parse_cell_annotations(value):
        parse_calls["annotations"] += 1
        return value, set(), set()

    def fake_parse_timestamps(value):
        parse_calls["timestamps"] += 1
        return [tuple(value.split("-", 1))]

    set_sheet(monkeypatch, worksheet=object(), context=old_ctx)
    monkeypatch.setattr(server.spreadsheet, "build_sheet_context", lambda ws: new_ctx)
    monkeypatch.setattr(
        server.utils, "parse_cell_annotations", fake_parse_cell_annotations
    )
    monkeypatch.setattr(server.utils, "parse_timestamps", fake_parse_timestamps)

    old_data = client.get("/studio/api/sheet").get_json()
    refresh = client.post("/studio/api/sheet/refresh").get_json()
    new_data = client.get("/studio/api/sheet").get_json()

    assert refresh["ok"] is True
    assert old_data["rows"][0]["observation"] == "old obs"
    assert new_data["rows"][0]["observation"] == "new obs"
    assert parse_calls == {"annotations": 2, "timestamps": 2}


def test_api_sheet_version_cursor_skips_rows_until_context_swaps(client, monkeypatch):
    """A matching ?sheet_version= gets a slim unchanged reply; a swap invalidates it."""
    import types

    def make_context(observation):
        sheet_data = [
            ["ID", "P01", "Observation", "Category"],
            ["1", "0:10-0:20", observation, "catA"],
        ]
        return types.SimpleNamespace(
            header_row=sheet_data[0],
            id_cell=types.SimpleNamespace(row=1, col=1),
            num_participants=1,
            study_name="study",
            observation_cell=types.SimpleNamespace(col=3),
            category_cell=types.SimpleNamespace(col=4),
            severity_cell=None,
            baseline_row_idx=None,
            filename_row_idx=None,
            first_data_row_idx=1,
            sheet_data=sheet_data,
        )

    set_sheet(monkeypatch, context=make_context("old obs"))
    first = client.get("/studio/api/sheet").get_json()
    version = first["sheet_version"]
    assert first["rows"][0]["observation"] == "old obs"
    assert "sheet_unchanged" not in first

    same = client.get(f"/studio/api/sheet?sheet_version={version}").get_json()
    assert same["ok"] and same["sheet_loaded"] is True
    assert same["sheet_unchanged"] is True
    assert same["sheet_version"] == version
    assert "rows" not in same and "participants" not in same
    assert "config" in same  # live settings still ride along

    stale = client.get("/studio/api/sheet?sheet_version=not-a-number").get_json()
    assert stale["rows"][0]["observation"] == "old obs"

    set_sheet(monkeypatch, context=make_context("new obs"))
    swapped = client.get(f"/studio/api/sheet?sheet_version={version}").get_json()
    assert swapped["sheet_version"] != version
    assert swapped["rows"][0]["observation"] == "new obs"


def test_api_generate_passes_titlecard_options_to_pipeline(client, monkeypatch):
    """Generate passes per-request titlecard options without mutating config."""
    import types

    import config

    set_sheet(monkeypatch, worksheet=object())
    original_enabled = config.TITLECARD_IMAGE
    original_duration = config.TITLECARD_DURATION_SECONDS
    captured = {}

    cell = types.SimpleNamespace(row=5, col=2, value="1:00")

    def fake_generate_list(ws, mode, *, ctx=None, cell_specs):
        return [{"participant": "P01", "cell": cell}]

    def fake_process_clips(
        clips,
        *,
        output_format,
        cancel_flag=None,
        titlecards_enabled=None,
        titlecard_duration_seconds=None,
        clear_titlecard_cache=True,
    ):
        captured["enabled"] = titlecards_enabled
        captured["duration"] = titlecard_duration_seconds
        captured["clear_titlecard_cache"] = clear_titlecard_cache
        return (1, [{"id": "a1", "type": "clip"}])

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)
    monkeypatch.setattr("spreadsheet.parse_cell_specifications", lambda t: [("P01", 5)])
    monkeypatch.setattr("pipeline.process_clips", fake_process_clips)
    _set_artifacts(monkeypatch, [])

    resp = client.post(
        "/studio/api/generate",
        json={
            "cells": ["P01.5"],
            "format": "clip",
            "titlecards_enabled": True,
            "titlecard_duration": 5,
        },
    )
    assert resp.status_code == 200
    resp.data  # consume streamed response so generator finally-block runs
    assert captured["enabled"] is True
    assert captured["duration"] == 5
    # Per-cell workers must not purge the shared endcard cache; api_generate
    # clears it once after the stream finishes.
    assert captured["clear_titlecard_cache"] is False
    assert config.TITLECARD_IMAGE == original_enabled
    assert config.TITLECARD_DURATION_SECONDS == original_duration


def test_api_generate_titlecard_options_on_pipeline_error(client, monkeypatch):
    """Config stays unchanged when process_clips raises."""
    import types

    import config

    set_sheet(monkeypatch, worksheet=object())
    original_enabled = config.TITLECARD_IMAGE
    original_duration = config.TITLECARD_DURATION_SECONDS

    cell = types.SimpleNamespace(row=5, col=2, value="1:00")

    def fake_generate_list(ws, mode, *, ctx=None, cell_specs):
        return [{"participant": "P01", "cell": cell}]

    def fake_process_clips(clips, *, output_format, cancel_flag=None, **kwargs):
        raise RuntimeError("boom")

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)
    monkeypatch.setattr("spreadsheet.parse_cell_specifications", lambda t: [("P01", 5)])
    monkeypatch.setattr("pipeline.process_clips", fake_process_clips)
    _set_artifacts(monkeypatch, [])

    resp = client.post(
        "/studio/api/generate",
        json={
            "cells": ["P01.5"],
            "format": "clip",
            "titlecards_enabled": True,
            "titlecard_duration": 10,
        },
    )
    _ = resp.data  # consume streaming response to trigger finally
    assert resp.status_code == 200  # streaming response still 200
    assert config.TITLECARD_IMAGE == original_enabled
    assert config.TITLECARD_DURATION_SECONDS == original_duration


def test_api_reel_passes_titlecard_options_to_pipeline(client, monkeypatch):
    """Reel build forwards per-request titlecard options to the reel builder."""
    import types

    import config

    set_sheet(monkeypatch, worksheet=object())
    original_enabled = config.TITLECARD_IMAGE
    original_duration = config.TITLECARD_DURATION_SECONDS
    captured = {}

    cell = types.SimpleNamespace(row=5, col=2, value="1:00-1:30")

    def fake_generate_list(ws, mode, *, ctx=None, reel_input):
        return [
            {
                "participant": "P01",
                "cell": cell,
                "times": [("1:00", "1:30")],
                "study": "study",
                "category": "cat",
                "desc": "desc",
            }
        ]

    def fake_prepare_clip(clip):
        return clip

    def fake_build(
        clips, emit_event, *, titlecards_enabled, titlecard_duration_seconds
    ):
        captured["enabled"] = titlecards_enabled
        captured["duration"] = titlecard_duration_seconds
        emit_event({"ok": False, "error": "stub"})

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)
    monkeypatch.setattr("files.prepare_clip", fake_prepare_clip)
    monkeypatch.setattr(server, "_build_reel", fake_build)

    resp = client.post(
        "/studio/api/reel",
        json={
            "cells": ["P01.5"],
            "titlecards_enabled": True,
            "titlecard_duration": 4,
        },
    )
    assert resp.status_code == 200
    resp.data
    assert captured["enabled"] is True
    assert captured["duration"] == 4
    assert config.TITLECARD_IMAGE == original_enabled
    assert config.TITLECARD_DURATION_SECONDS == original_duration


def test_generate_and_reel_busy_slots_are_independent():
    """Artifact generation and reel builds can claim separate busy slots."""
    server._slots["generate"].release()
    server._slots["reel"].release()
    assert server._slots["generate"].claim()
    assert server._slots["reel"].claim()
    assert not server._slots["generate"].claim()
    assert not server._slots["reel"].claim()
    server._slots["generate"].release()
    server._slots["reel"].release()


# ---- Settings API tests ----


def test_api_settings_get(client):
    """GET /api/settings returns all Studio-exposed settings with metadata."""
    resp = client.get("/studio/api/settings")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    settings = data["settings"]
    assert len(settings) > 0

    names = {s["name"] for s in settings}
    assert "REENCODING" in names
    assert "TITLECARD_IMAGE" in names
    assert "HIGHLIGHTS_REEL_DURATION_SECONDS" in names

    for s in settings:
        assert "name" in s
        assert "value" in s
        assert "default" in s
        assert "description" in s
        assert "group" in s
        assert "type" in s
        assert "tab" in s


def test_api_settings_includes_transcription_settings(client):
    """GET /api/settings includes Transcription-tab settings."""
    resp = client.get("/studio/api/settings")
    data = resp.get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    for name in (
        "TRANSCRIBE_MODEL",
        "TRANSCRIBE_FORMAT",
        "TRANSCRIBE_PREWARM",
        "TRANSCRIBE_VAD_THRESHOLD",
        "TRANSCRIBE_NO_SPEECH_THRESHOLD",
        "TRANSCRIBE_LOG_PROB_THRESHOLD",
        "TRANSCRIBE_COMPRESSION_RATIO_THRESHOLD",
        "TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD",
        "TRANSCRIBE_CONDITION_ON_PREVIOUS_TEXT",
    ):
        assert name in by_name
        assert by_name[name]["tab"] == "Transcription"
    quality = by_name["TRANSCRIBE_VAD_THRESHOLD"]
    assert quality["group"] == "Transcription quality"
    assert quality["type"] == "float"
    speakers = by_name["TRANSCRIBE_SPEAKERS"]
    assert speakers["group"] == "Speakers"
    assert speakers["type"] == "select"
    assert speakers["value"] == 0
    assert speakers["options"] == [0, 2, 3, 4, 5, 6, 7, 8]
    assert speakers["optionLabels"]["0"] == "Off"
    assert config.STUDIO_SETTINGS["TRANSCRIBE_SPEAKERS"]["description"]


def test_api_settings_has_no_terminal_rows(client):
    """Terminal styling detects itself; the web settings carry no CLI rows."""
    data = client.get("/studio/api/settings").get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    assert not any(s["tab"] == "CLI" for s in data["settings"])
    for name in ("RICH_OUTPUT", "RICH_COLORS", "RICH_PANELS", "RICH_PROGRESS"):
        assert name not in by_name


def test_rich_output_gates_terminal_styling(monkeypatch):
    """Styling needs a terminal, no NO_COLOR, and RICH_OUTPUT left on."""
    import types

    tty = types.SimpleNamespace(isatty=lambda: True)
    monkeypatch.setattr(utils.sys, "stdout", tty)
    monkeypatch.setattr(utils.term, "ansi_ok", lambda: True)
    monkeypatch.delenv("NO_COLOR", raising=False)
    monkeypatch.setattr(config, "RICH_OUTPUT", True)
    assert utils.use_styling()
    monkeypatch.setenv("NO_COLOR", "1")
    assert not utils.use_styling()
    monkeypatch.delenv("NO_COLOR")
    monkeypatch.setattr(
        utils.sys, "stdout", types.SimpleNamespace(isatty=lambda: False)
    )
    assert not utils.use_styling()
    monkeypatch.setattr(utils.sys, "stdout", tty)
    monkeypatch.setattr(config, "RICH_OUTPUT", False)
    assert not utils.use_styling()


def test_api_settings_includes_screenspace_cv_resolution_scale(client):
    """GET /api/settings exposes the Screenspace CV resolution scale knob."""
    resp = client.get("/studio/api/settings")
    data = resp.get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    assert "SCREENSPACE_CV_RESOLUTION_SCALE" in by_name
    s = by_name["SCREENSPACE_CV_RESOLUTION_SCALE"]
    assert s["tab"] == "Screenspace"
    assert s["type"] == "float"
    assert s["min"] == 0.25
    assert s["max"] == 4.0
    assert s["step"] == 0.25
    assert isinstance(s["value"], float)


def test_api_settings_includes_grouped_tool_nav(client):
    """GET /api/settings exposes the grouped tool-nav toggle, default on."""
    import config

    assert config.SCREENSPACE_GROUPED_TOOL_NAV is True
    assert config.STUDIO_SETTINGS["SCREENSPACE_GROUPED_TOOL_NAV"]["description"]
    resp = client.get("/studio/api/settings")
    data = resp.get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    assert "SCREENSPACE_GROUPED_TOOL_NAV" in by_name
    s = by_name["SCREENSPACE_GROUPED_TOOL_NAV"]
    assert s["tab"] == "Screenspace"
    assert s["type"] == "bool"
    assert s["value"] is True
    assert s["default"] is True


def test_api_settings_includes_source_filename_pattern(client):
    """GET /api/settings exposes the source-video filename pattern."""
    import config

    assert config.STUDIO_SETTINGS["SOURCE_FILENAME_PATTERN"]["description"]
    resp = client.get("/studio/api/settings")
    by_name = {s["name"]: s for s in resp.get_json()["settings"]}
    s = by_name["SOURCE_FILENAME_PATTERN"]
    assert s["tab"] == "Video & Clips"
    assert s["group"] == "Source videos"
    assert s["type"] == "str"
    assert s["default"] == "{study}_{participant}"


def test_settings_put_rejects_bad_source_filename_pattern(
    client, tmp_path, monkeypatch
):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    default = server.config.SOURCE_FILENAME_PATTERN
    monkeypatch.setattr(server.config, "SOURCE_FILENAME_PATTERN", default)
    for bad in (
        "{study}",  # missing {participant}
        "{foo}_{participant}",  # unknown placeholder
        "a/{participant}",  # path separator
        "{participant}_{participant}",  # duplicate
        "",  # empty
    ):
        resp = client.put(
            "/studio/api/settings",
            json={"settings": {"SOURCE_FILENAME_PATTERN": bad}},
        )
        assert resp.status_code == 400, bad
        assert resp.get_json()["ok"] is False
        assert server.config.SOURCE_FILENAME_PATTERN == default  # unchanged


def test_settings_put_applies_source_filename_pattern(client, tmp_path, monkeypatch):
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server.config, "INPUT_DIR", str(tmp_path), raising=False)
    default = server.config.SOURCE_FILENAME_PATTERN
    monkeypatch.setattr(server.config, "SOURCE_FILENAME_PATTERN", default)
    (tmp_path / "P01_demo.mp4").write_text("v")
    assert server.utils.discover_participant_videos() == []

    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"SOURCE_FILENAME_PATTERN": "{participant}_{study}"}},
    )
    assert resp.status_code == 200
    assert server.config.SOURCE_FILENAME_PATTERN == "{participant}_{study}"
    # Discovery honors the new pattern immediately (memo keys on the pattern).
    assert [p["id"] for p in server.utils.discover_participant_videos()] == ["P01"]


def test_api_settings_includes_provider_field(client):
    """Model settings include a provider field."""
    resp = client.get("/studio/api/settings")
    data = resp.get_json()
    model_settings = [
        s for s in data["settings"] if s["type"] in ("model_select", "model_slot")
    ]
    assert len(model_settings) >= 2  # TRANSCRIBE_MODEL + LLM_SUMMARY_MODEL
    for s in model_settings:
        assert "provider" in s
        assert s["provider"] in ("whisper", "llm")


def test_api_settings_put_applies_values(client, monkeypatch):
    """PUT /api/settings applies values to config and returns applied dict."""
    import config

    # Capture+auto-restore: the endpoint mutates config.REENCODING; monkeypatch
    # teardown restores the original even if an assertion below fails.
    monkeypatch.setattr(config, "REENCODING", config.REENCODING)

    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"REENCODING": True}},
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["applied"]["REENCODING"] is True
    assert config.REENCODING is True


def test_api_settings_put_multi_select(client, monkeypatch):
    """A multi_select value keeps option order; an unknown option is refused."""
    import config

    monkeypatch.setattr(config, "SCREENSPACE_HEATMAP_TOOLS", ["template"])
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"SCREENSPACE_HEATMAP_TOOLS": ["change", "flow"]}},
    )
    assert resp.get_json()["applied"]["SCREENSPACE_HEATMAP_TOOLS"] == ["flow", "change"]
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"SCREENSPACE_HEATMAP_TOOLS": ["boundary"]}},
    )
    assert resp.get_json()["ok"] is False
    assert config.SCREENSPACE_HEATMAP_TOOLS == ["flow", "change"]


def test_api_settings_put_ignores_unknown(client):
    """Unknown setting names are silently ignored."""

    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"FAKE_SETTING": 42, "REENCODING": False}},
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert "FAKE_SETTING" not in data["applied"]
    assert "REENCODING" in data["applied"]


def test_api_settings_put_type_coercion(client, monkeypatch):
    """Int and bool values are coerced correctly."""
    import config

    # Capture+auto-restore (see test_api_settings_put_applies_values).
    monkeypatch.setattr(
        config,
        "HIGHLIGHTS_REEL_DURATION_SECONDS",
        config.HIGHLIGHTS_REEL_DURATION_SECONDS,
    )

    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"HIGHLIGHTS_REEL_DURATION_SECONDS": "120"}},
    )
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["applied"]["HIGHLIGHTS_REEL_DURATION_SECONDS"] == 120
    assert config.HIGHLIGHTS_REEL_DURATION_SECONDS == 120


def test_api_settings_put_invalid_payload(client):
    """PUT /api/settings with no settings dict returns 400."""
    resp = client.put(
        "/studio/api/settings",
        json={"not_settings": {}},
    )
    assert resp.status_code == 400
    data = resp.get_json()
    assert data["ok"] is False


def test_api_settings_reset_tab(client):
    """PUT {reset: 'tab:<Name>'} resets only that tab's settings to defaults."""
    import config

    original_enabled = config.TRANSCRIBE_WORD_TIMESTAMPS
    original_reenc = config.REENCODING

    # Move two settings off their defaults: one in the target tab, one outside.
    config.TRANSCRIBE_WORD_TIMESTAMPS = not server.config.SETTING_DEFAULTS[
        "TRANSCRIBE_WORD_TIMESTAMPS"
    ]
    config.REENCODING = not server.config.SETTING_DEFAULTS["REENCODING"]

    try:
        resp = client.put(
            "/studio/api/settings",
            json={"reset": "tab:Transcription"},
        )
        assert resp.status_code == 200
        data = resp.get_json()
        assert data["ok"] is True
        applied = data["applied"]

        # Target-tab settings are back to defaults.
        assert (
            applied["TRANSCRIBE_WORD_TIMESTAMPS"]
            == server.config.SETTING_DEFAULTS["TRANSCRIBE_WORD_TIMESTAMPS"]
        )
        assert (
            config.TRANSCRIBE_WORD_TIMESTAMPS
            == server.config.SETTING_DEFAULTS["TRANSCRIBE_WORD_TIMESTAMPS"]
        )

        # Settings outside that tab are not in applied and not reset.
        assert "REENCODING" not in applied
        assert config.REENCODING != server.config.SETTING_DEFAULTS["REENCODING"]
    finally:
        config.TRANSCRIBE_WORD_TIMESTAMPS = original_enabled
        config.REENCODING = original_reenc


def test_api_settings_reset_all(client):
    """PUT {reset: 'all'} resets all but the AI, vision, agent and sharing settings."""
    import config

    original_reenc = config.REENCODING
    original_enabled = config.TRANSCRIBE_WORD_TIMESTAMPS

    config.REENCODING = not server.config.SETTING_DEFAULTS["REENCODING"]
    config.TRANSCRIBE_WORD_TIMESTAMPS = not server.config.SETTING_DEFAULTS[
        "TRANSCRIBE_WORD_TIMESTAMPS"
    ]

    try:
        resp = client.put("/studio/api/settings", json={"reset": "all"})
        assert resp.status_code == 200
        data = resp.get_json()
        assert data["ok"] is True
        applied = data["applied"]

        for name, meta in config.STUDIO_SETTINGS.items():
            default = config.SETTING_DEFAULTS[name]
            group = meta.get("group")
            if group in ("AI", "Vision", "Agents", "Sharing"):
                assert name not in applied
                continue
            assert applied[name] == default
            assert getattr(config, name) == default
    finally:
        config.REENCODING = original_reenc
        config.TRANSCRIBE_WORD_TIMESTAMPS = original_enabled


def test_api_settings_reset_unknown_tab(client):
    """Unknown tab resets nothing and returns ok with empty applied."""
    resp = client.put("/studio/api/settings", json={"reset": "tab:Bogus"})
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["applied"] == {}


def test_load_settings(monkeypatch, tmp_path):
    """load() reads the file and applies it to config."""
    import config

    monkeypatch.setattr(server.start_settings, "config_dir", lambda: tmp_path)
    # Capture+auto-restore (see test_api_settings_put_applies_values).
    monkeypatch.setattr(config, "REENCODING", config.REENCODING)

    settings_file = tmp_path / config.STUDIO_SETTINGS_FILENAME
    settings_file.write_text(json.dumps({"REENCODING": True}))

    applied = settings.load()
    assert applied["REENCODING"] is True
    assert config.REENCODING is True


def _pin_model_flag(monkeypatch, saved):
    """Fake `--set TRANSCRIBE_MODEL=small` over a saved settings file."""
    import config

    monkeypatch.setattr(config, "CLI_PINNED", {"TRANSCRIBE_MODEL"})
    monkeypatch.setattr(config, "TRANSCRIBE_MODEL", "small")
    monkeypatch.setattr(config, "REENCODING", config.REENCODING)
    server.start_settings.save_config_json(config.STUDIO_SETTINGS_FILENAME, saved)
    settings.load()
    return config


def test_load_settings_keeps_cli_flag(monkeypatch):
    config = _pin_model_flag(monkeypatch, {"TRANSCRIBE_MODEL": "medium"})
    assert config.TRANSCRIBE_MODEL == "small"


def test_settings_put_never_saves_cli_flag(client, monkeypatch):
    config = _pin_model_flag(monkeypatch, {"TRANSCRIBE_MODEL": "medium"})
    # The modal sends every key, the pinned one unchanged.
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"REENCODING": True, "TRANSCRIBE_MODEL": "small"}},
    )
    assert resp.get_json()["ok"] is True
    saved = server.start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME)
    assert saved["REENCODING"] is True
    assert saved["TRANSCRIBE_MODEL"] == "medium"
    assert config.TRANSCRIBE_MODEL == "small"


def test_settings_put_unsaved_flag_stays_out(client, monkeypatch):
    config = _pin_model_flag(monkeypatch, {})
    client.put("/studio/api/settings", json={"settings": {"REENCODING": True}})
    saved = server.start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME)
    assert saved["REENCODING"] is True
    assert "TRANSCRIBE_MODEL" not in saved


def test_settings_put_change_releases_cli_flag(client, monkeypatch):
    config = _pin_model_flag(monkeypatch, {"TRANSCRIBE_MODEL": "medium"})
    resp = client.put(
        "/studio/api/settings", json={"settings": {"TRANSCRIBE_MODEL": "tiny"}}
    )
    assert resp.get_json()["ok"] is True
    assert config.TRANSCRIBE_MODEL == "tiny"
    assert "TRANSCRIBE_MODEL" not in config.CLI_PINNED
    saved = server.start_settings.load_config_json(config.STUDIO_SETTINGS_FILENAME)
    assert saved["TRANSCRIBE_MODEL"] == "tiny"


def test_load_settings_missing_file(monkeypatch, tmp_path):
    """Missing settings file returns empty dict without error."""
    monkeypatch.setattr(server.start_settings, "config_dir", lambda: tmp_path)
    applied = settings.load()
    assert applied == {}


def test_load_settings_skips_invalid_card_image(monkeypatch, tmp_path):
    """A persisted card image that PUT would reject is not applied on load."""
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server.start_settings, "config_dir", lambda: tmp_path)
    monkeypatch.setattr(server.config, "TITLECARD_IMAGE", "")
    monkeypatch.setattr(server.config, "ENDCARD_IMAGE", "")

    images = tmp_path / server.config.TITLECARD_IMAGES_DIRNAME
    images.mkdir()
    (images / "good.png").write_bytes(b"x")

    settings_file = tmp_path / server.config.STUDIO_SETTINGS_FILENAME
    settings_file.write_text(
        json.dumps(
            {
                "TITLECARD_IMAGE": "../escape.png",  # traversal → rejected
                "ENDCARD_IMAGE": "good.png",  # real upload → applied
            }
        )
    )

    applied = settings.load()
    # The bad value is skipped (config stays at default); the good one applies.
    assert "TITLECARD_IMAGE" not in applied
    assert server.config.TITLECARD_IMAGE == ""
    assert applied["ENDCARD_IMAGE"] == "good.png"
    assert server.config.ENDCARD_IMAGE == "good.png"


def test_load_settings_skips_invalid_prompt(monkeypatch, tmp_path):
    """A persisted prompt that PUT would reject is not applied on load.

    Regression: the load path shared its coercion ladder with the PUT path, but
    used to lack the ``prompt`` branch, so a tampered prompt was applied without
    _validate_prompt. It must now be skipped (config keeps its default), matching
    the card_picker guard, while a valid setting alongside it still applies.
    """
    monkeypatch.setattr(server.start_settings, "config_dir", lambda: tmp_path)
    default_prompt = server.config.LLM_FRICTION_PROMPT
    monkeypatch.setattr(server.config, "LLM_FRICTION_PROMPT", default_prompt)
    monkeypatch.setattr(server.config, "REENCODING", server.config.REENCODING)

    settings_file = tmp_path / server.config.STUDIO_SETTINGS_FILENAME
    settings_file.write_text(
        json.dumps(
            {
                # Missing required {summary}/{segments}/{limit} placeholders → rejected.
                "LLM_FRICTION_PROMPT": "tampered prompt with no placeholders",
                "REENCODING": True,  # valid → applied
            }
        )
    )

    applied = settings.load()
    assert "LLM_FRICTION_PROMPT" not in applied
    assert server.config.LLM_FRICTION_PROMPT == default_prompt
    assert applied["REENCODING"] is True
    assert server.config.REENCODING is True


@pytest.mark.parametrize(
    ("name", "value", "fragment"),
    [
        ("TRANSCRIBE_BEAM_SIZE", 0, "at least 1"),
        ("TRANSCRIBE_BEAM_SIZE", 6, "at most 5"),
        ("CLIP_PARALLEL_WORKERS", -2, "at least 0"),
        ("TRANSCRIBE_VAD_THRESHOLD", 1.5, "at most 1.0"),
        ("TRANSCRIBE_VAD_THRESHOLD", "nan", "expected a number"),
        ("FILEFORMAT", ".avi", "expected one of"),
        ("LLM_BASE_URL", "", "http://"),
        ("LLM_BASE_URL", "ftp://127.0.0.1:8790", "http://"),
    ],
)
def test_settings_put_rejects_out_of_range(client, monkeypatch, name, value, fragment):
    """Bounds and options declared in STUDIO_SETTINGS hold on save; the reply names the key."""
    import config

    monkeypatch.setattr(config, name, getattr(config, name))
    monkeypatch.setattr(config, "REENCODING", config.REENCODING)
    before = getattr(config, name)
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {name: value, "REENCODING": not config.REENCODING}},
    )
    assert resp.status_code == 400
    body = resp.get_json()
    assert body["setting"] == name
    assert fragment in body["error"]
    # All or nothing: the valid key in the same payload is not applied either.
    assert getattr(config, name) == before


@pytest.mark.parametrize(
    ("name", "value"),
    [
        ("TRANSCRIBE_BEAM_SIZE", 1),
        ("TRANSCRIBE_BEAM_SIZE", 5),
        ("CLIP_PARALLEL_WORKERS", 0),
        ("FILEFORMAT", ".mkv"),
        ("LLM_BASE_URL", " https://models.local:8790 "),
    ],
)
def test_settings_put_accepts_bounds(client, monkeypatch, name, value):
    import config

    monkeypatch.setattr(config, name, getattr(config, name))
    resp = client.put("/studio/api/settings", json={"settings": {name: value}})
    assert resp.status_code == 200
    expected = value.strip() if isinstance(value, str) else value
    assert getattr(config, name) == expected


def test_load_settings_skips_out_of_range(monkeypatch, tmp_path):
    """A stored value outside its bounds keeps the default on load."""
    monkeypatch.setattr(server.start_settings, "config_dir", lambda: tmp_path)
    default = server.config.TRANSCRIBE_BEAM_SIZE
    monkeypatch.setattr(server.config, "TRANSCRIBE_BEAM_SIZE", default)
    settings_file = tmp_path / server.config.STUDIO_SETTINGS_FILENAME
    settings_file.write_text(json.dumps({"TRANSCRIBE_BEAM_SIZE": 0}))
    applied = settings.load()
    assert "TRANSCRIBE_BEAM_SIZE" not in applied
    assert server.config.TRANSCRIBE_BEAM_SIZE == default


def test_numeric_settings_declare_a_minimum():
    """Every number row has a floor, so the server can refuse a negative."""
    import config

    for name, meta in config.STUDIO_SETTINGS.items():
        if meta.get("type") in ("int", "float"):
            assert meta.get("min") is not None, name


def test_settings_records_mark_host_only(client):
    records = {
        r["name"]: r for r in client.get("/studio/api/settings").get_json()["settings"]
    }
    assert records["AI_ENABLED"]["hostOnly"] is True
    assert records["AGENT_ACCESS_ENABLED"]["hostOnly"] is True
    assert records["REENCODING"]["hostOnly"] is True
    assert records["MARK_CATEGORIES"]["hostOnly"] is False


def test_settings_put_names_the_refused_ffmpeg_setting(client, monkeypatch):
    import config

    monkeypatch.setattr(server.video, "check_drawtext_support", lambda: False)
    monkeypatch.setattr(config, "TITLECARD_IMAGE", config.CARD_IMAGE_NONE)
    resp = client.put(
        "/studio/api/settings", json={"settings": {"TITLECARD_IMAGE": ""}}
    )
    assert resp.status_code == 400
    assert resp.get_json()["setting"] == "TITLECARD_IMAGE"


def test_settings_reset_reports_what_it_kept(client):
    """Collaboration holds only sharing settings, which a reset never touches."""
    data = client.put(
        "/studio/api/settings", json={"reset": "tab:Collaboration"}
    ).get_json()
    assert data["ok"] is True
    assert data["applied"] == {}
    assert sorted(data["skipped"]) == [
        "COLLAB_ALLOWED_NAMES",
        "COLLAB_ENABLED",
        "COLLAB_SHARED_FOLDERS",
    ]
    everything = client.put("/studio/api/settings", json={"reset": "all"}).get_json()
    assert {"AI_ENABLED", "AGENT_ACCESS_ENABLED", "LLM_VISION_ENABLED"} <= set(
        everything["skipped"]
    )
    # Hidden settings have no row to name.
    assert "AI_CHOICE_MADE" not in everything["skipped"]


def test_api_reel_cancel_endpoint(client):
    """POST /api/reel/cancel should set the cancel event and return ok."""
    server._slots["reel"].cancel_event.clear()
    resp = client.post("/studio/api/reel/cancel")
    data = resp.get_json()
    assert resp.status_code == 200
    assert data["ok"] is True
    assert server._slots["reel"].cancel_event.is_set()


def test_api_generate_cancel_endpoint(client):
    """POST /api/generate/cancel should set the cancel event and return ok."""
    server._slots["generate"].cancel_event.clear()
    resp = client.post("/studio/api/generate/cancel")
    data = resp.get_json()
    assert resp.status_code == 200
    assert data["ok"] is True
    assert server._slots["generate"].cancel_event.is_set()


def test_api_generate_intake_streams_per_item(client, monkeypatch):
    """POST /api/generate-intake yields one NDJSON line per item with index/ok."""
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    items = [
        {
            "participant": "P01",
            "start": 0.0,
            "end": 5.0,
            "event_type": "x",
            "event_ids": [],
            "source": "screenspace",
            "mark_ids": [],
        },
        {
            "participant": "P02",
            "start": 0.0,
            "end": 5.0,
            "event_type": "y",
            "event_ids": [],
            "source": "screenspace",
            "mark_ids": [],
        },
    ]
    resp = client.post(
        "/studio/api/generate-intake",
        json={"items": items, "format": "clip"},
    )
    assert resp.status_code == 200
    assert resp.mimetype == "application/x-ndjson"
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert len(lines) == 2
    assert {ln["index"] for ln in lines} == {0, 1}
    for ln in lines:
        assert ln["ok"] is True
        assert ln["artifact"]["participant"] in {"P01", "P02"}


def test_api_generate_intake_streams_failure(client, monkeypatch):
    """Items with no resolvable video stream an ok=false line with error."""
    monkeypatch.setattr(server, "_resolve_intake_video_paths", lambda p, s="": [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    items = [
        {
            "participant": "Pxx",
            "start": 0.0,
            "end": 5.0,
            "event_type": "",
            "event_ids": [],
            "source": "screenspace",
            "mark_ids": [],
        },
    ]
    resp = client.post(
        "/studio/api/generate-intake",
        json={"items": items, "format": "clip"},
    )
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert len(lines) == 1
    assert lines[0]["ok"] is False
    assert lines[0]["index"] == 0
    assert "No video" in lines[0]["error"]


def test_api_generate_intake_rejects_empty(client):
    """POST /api/generate-intake without items returns a 400."""
    resp = client.post("/studio/api/generate-intake", json={"items": []})
    assert resp.status_code == 400
    data = resp.get_json()
    assert data["ok"] is False


def test_api_reel_streams_progress_events(client, monkeypatch, tmp_path):
    """/api/reel emits NDJSON phase events plus a final result line.

    The streaming contract is what the new Studio button-progress UI relies on
    to fill the Build Reel button as encoding advances. We mock process_reel to
    fire start/clip_done/concat/done events and assert each one appears in the
    response, followed by the {"ok": True, ...} payload.
    """
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    # Prevent the skip-existing-reel branch from short-circuiting the stream.
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    cell = types.SimpleNamespace(row=5, col=2, value="1:00-1:30")

    def fake_generate_list(ws, mode, *, ctx=None, reel_input):
        return [
            {
                "participant": "P01",
                "cell": cell,
                "times": [("1:00", "1:30")],
                "desc": "test",
                "category": "cat",
                "study": "study",
                "severity": "",
            }
        ]

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)
    monkeypatch.setattr("files.prepare_clip", lambda clip: clip)

    reel_record = {
        "id": "r1",
        "file": "reel.mp4",
        "study": "study",
        "components": [],
    }

    def fake_process_reel(
        clips_list,
        output_file=None,
        cancel_flag=None,
        progress_cb=None,
        **kwargs,
    ):
        if progress_cb is not None:
            progress_cb({"phase": "start", "total_clips": 2})
            progress_cb({"phase": "clip_done", "clip_index": 0, "total_clips": 2})
            progress_cb({"phase": "clip_done", "clip_index": 1, "total_clips": 2})
            progress_cb({"phase": "concat", "progress": 0.5})
            progress_cb({"phase": "concat", "progress": 0.99})
            progress_cb({"phase": "done"})
        return (1, [reel_record])

    monkeypatch.setattr("pipeline.process_reel", fake_process_reel)

    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    assert resp.status_code == 200
    assert resp.mimetype == "application/x-ndjson"

    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    # Expect at minimum a "start", a "clip_done", a "concat", "done", and the
    # final result line — order matters for monotonic UI updates.
    phases = [ln.get("phase") for ln in lines if "phase" in ln]
    assert "start" in phases
    assert "clip_done" in phases
    assert "concat" in phases
    assert phases[-1] == "done"

    final = lines[-1]
    assert final["ok"] is True
    assert final["generated"] == 1
    assert final["reels"] == [reel_record]


def test_api_generate_intake_distinct_ids_for_same_span(client, monkeypatch):
    """Two intake items over the same participant span receive distinct artifact
    ids, so manifest dedup does not silently collapse them onto one record."""
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr(
        server.files, "get_unique_filename", lambda name, file_format=None: name
    )

    same_span = {
        "participant": "P01",
        "start": 1.0,
        "end": 5.0,
        "event_type": "",
        "source": "screenspace",
        "mark_ids": [],
    }
    items = [
        {**same_span, "event_ids": ["e1"]},
        {**same_span, "event_ids": ["e2"]},
    ]
    resp = client.post(
        "/studio/api/generate-intake", json={"items": items, "format": "clip"}
    )
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    ids = [ln["artifact"]["id"] for ln in lines]
    assert len(ids) == 2
    assert len(set(ids)) == 2


def test_api_generate_intake_persists_when_later_item_raises(client, monkeypatch):
    """A later intake item raising still persists the earlier successes via the
    generator's finally block."""
    saved: list[bool] = []
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: saved.append(True))

    def flaky(item, output_format, study, index=0):
        if index == 1:
            raise RuntimeError("boom")
        return {
            "_ok": True,
            "_error": "",
            "id": f"art{index}",
            "participant": item["participant"],
        }

    monkeypatch.setattr(server, "_process_intake_item", flaky)

    items = [
        {"participant": "P01", "start": 0, "end": 5},
        {"participant": "P02", "start": 0, "end": 5},
    ]
    resp = client.post(
        "/studio/api/generate-intake", json={"items": items, "format": "clip"}
    )
    try:
        resp.data  # the generator raises mid-stream; the finally still runs
    except RuntimeError:
        pass
    assert saved == [True]


def test_api_generate_intake_persists_on_early_client_close(client, monkeypatch):
    """Closing the response after one line still persists via the finally."""
    saved: list[bool] = []
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: saved.append(True))
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    monkeypatch.setattr(
        server.files, "get_unique_filename", lambda name, file_format=None: name
    )

    items = [
        {"participant": f"P0{i}", "start": 0, "end": 5, "source": "screenspace"}
        for i in range(1, 5)
    ]
    resp = client.post(
        "/studio/api/generate-intake", json={"items": items, "format": "clip"}
    )
    encoded = resp.iter_encoded()
    next(encoded)  # consume only the first NDJSON line
    resp.close()  # disconnect mid-stream
    assert saved == [True]


def test_media_cache_lru_is_threadsafe(monkeypatch):
    """Concurrent get_or_compute calls keep the LRU bounded without corrupting
    the OrderedDict mid-eviction."""
    import concurrent.futures

    cache = server_utils.MediaCache(server._THUMBNAIL_CACHE_MAX)
    monkeypatch.setattr(server, "_thumbnail_cache", cache)

    def put(i: int) -> None:
        cache.get_or_compute((f"v{i}", i), lambda: b"jpeg")

    with concurrent.futures.ThreadPoolExecutor(max_workers=16) as pool:
        list(pool.map(put, range(2000)))

    assert len(cache._store) <= server._THUMBNAIL_CACHE_MAX


def test_media_cache_single_flight():
    """Concurrent identical cache misses must run the producer (ffmpeg) once —
    the stampede guard the plain lock-around-dict-access could not provide. A
    barrier forces every thread into the miss path before any producer returns,
    which the old release-lock-before-compute pattern would have failed."""
    import concurrent.futures
    import threading
    import time

    cache = server_utils.MediaCache(server._THUMBNAIL_CACHE_MAX)
    workers = 8
    barrier = threading.Barrier(workers)
    call_count = [0]
    count_lock = threading.Lock()

    def produce():
        with count_lock:
            call_count[0] += 1
        time.sleep(0.05)  # hold the producer so overlapping misses would stack
        return b"jpeg"

    def fetch(_):
        barrier.wait()  # release all threads into get_or_compute together
        return cache.get_or_compute(("v", 5), produce)

    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool:
        results = list(pool.map(fetch, range(workers)))

    assert all(r == b"jpeg" for r in results)
    assert call_count[0] == 1


def _poll_until(predicate, *, timeout=5.0, interval=0.02):
    """Spin until predicate() returns truthy or timeout elapses."""
    import time

    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if predicate():
            return True
        time.sleep(interval)
    return False


def _fake_reel_clip():
    """Single-clip payload that satisfies /api/reel's setup phase."""
    import types

    cell = types.SimpleNamespace(row=5, col=2, value="1:00-1:30")
    return {
        "participant": "P01",
        "cell": cell,
        "times": [("1:00", "1:30")],
        "desc": "test",
        "category": "cat",
        "study": "study",
        "severity": "",
    }


def _setup_api_reel(monkeypatch, tmp_path, *, clips=None):
    """Shared mocks for /api/reel tests."""
    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    payload = [_fake_reel_clip()] if clips is None else clips
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, *, ctx=None, reel_input: payload,
    )
    monkeypatch.setattr("files.prepare_clip", lambda clip: clip)
    server._slots["reel"].cancel_event.clear()


def test_api_reel_continues_worker_after_client_disconnect(
    client, monkeypatch, tmp_path
):
    """A client disconnect (browser navigation to a sibling frontend) must NOT
    abort the background encoder. The worker keeps running, persists the reel
    record to the manifest, and releases the busy slot when it completes.

    Reverses PR #353's behavior: GeneratorExit no longer sets the cancel event;
    only explicit cancels do.
    """
    import threading

    _setup_api_reel(monkeypatch, tmp_path)

    reel_record = {"id": "r1", "file": "reel.mp4", "study": "study", "components": []}
    worker_blocked = threading.Event()
    allow_finish = threading.Event()

    def fake_process_reel(clips_list, **kwargs):
        progress_cb = kwargs.get("progress_cb")
        if progress_cb is not None:
            progress_cb({"phase": "start", "total_clips": 1})
        worker_blocked.set()
        # Block briefly so the test can disconnect mid-encode.
        allow_finish.wait(timeout=5)
        return (1, [reel_record])

    monkeypatch.setattr("pipeline.process_reel", fake_process_reel)

    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    try:
        stream = resp.iter_encoded()
        first = json.loads(next(stream).decode().strip())
        assert first["phase"] == "start"
        assert worker_blocked.wait(timeout=5)

        resp.close()  # simulate browser tab navigating away
        # No auto-cancel on disconnect anymore.
        assert server._slots["reel"].cancel_event.is_set() is False
        # Slot still held: worker is running.
        assert server._slots["reel"].busy is True
    finally:
        allow_finish.set()

    # Once the worker finishes, manifest is updated and slot is released.
    assert _poll_until(lambda: server._slots["reel"].busy is False)
    assert reel_record in server._generated_reels


def test_api_reel_aborted_build_reports_failure(client, monkeypatch, tmp_path):
    """A reel that cut nothing must end on ok: false with its failure lines."""
    _setup_api_reel(monkeypatch, tmp_path)

    def fake_process_reel(clips_list, **kwargs):
        kwargs["progress_cb"]({"phase": "failed", "failures": ["P01 obs — boom"]})
        return (0, [])

    monkeypatch.setattr("pipeline.process_reel", fake_process_reel)
    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    lines = [json.loads(line) for line in resp.get_data(as_text=True).splitlines()]
    assert lines[-1]["ok"] is False
    assert lines[-1]["failedSegments"] == ["P01 obs — boom"]
    assert not any(line.get("phase") == "failed" for line in lines)
    assert server._generated_reels == []


def test_api_reel_busy_slot_held_during_worker_after_disconnect(
    client, monkeypatch, tmp_path
):
    """While the background worker is running, a second /api/reel POST must
    receive 409 even after the original client has disconnected. The slot only
    frees once the worker actually completes."""
    import threading

    _setup_api_reel(monkeypatch, tmp_path)

    worker_blocked = threading.Event()
    allow_finish = threading.Event()

    def fake_process_reel(clips_list, **kwargs):
        progress_cb = kwargs.get("progress_cb")
        if progress_cb is not None:
            progress_cb({"phase": "start", "total_clips": 1})
        worker_blocked.set()
        allow_finish.wait(timeout=5)
        return (1, [{"id": "r1", "file": "r.mp4"}])

    monkeypatch.setattr("pipeline.process_reel", fake_process_reel)

    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    try:
        stream = resp.iter_encoded()
        next(stream)
        assert worker_blocked.wait(timeout=5)
        resp.close()

        # Worker still running → second request rejected.
        second = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
        assert second.status_code == 409
    finally:
        allow_finish.set()

    # After worker exits, the slot frees and a fresh request can proceed.
    assert _poll_until(lambda: server._slots["reel"].busy is False)
    third = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    assert third.status_code == 200


def test_api_reel_explicit_cancel_still_works(client, monkeypatch, tmp_path):
    """The Cancel button (POST /api/reel/cancel) must continue to abort an
    in-flight build. This is the only path that should kill ffmpeg."""
    import threading

    _setup_api_reel(monkeypatch, tmp_path)

    started = threading.Event()

    def fake_process_reel(clips_list, **kwargs):
        progress_cb = kwargs.get("progress_cb")
        cancel_flag = kwargs.get("cancel_flag")
        if progress_cb is not None:
            progress_cb({"phase": "start", "total_clips": 1})
        started.set()
        # Honor cancel_flag instead of running ffmpeg.
        for _ in range(500):
            if cancel_flag and cancel_flag():
                return (0, [])
            threading.Event().wait(0.01)
        return (1, [{"id": "r1", "file": "r.mp4"}])

    monkeypatch.setattr("pipeline.process_reel", fake_process_reel)

    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    stream = resp.iter_encoded()
    next(stream)
    assert started.wait(timeout=5)

    cancel_resp = client.post("/studio/api/reel/cancel")
    assert cancel_resp.status_code == 200
    assert server._slots["reel"].cancel_event.is_set()

    # The worker observes the cancel and emits a cancelled-error event.
    final = json.loads(resp.data.decode().strip().split("\n")[-1])
    assert final.get("cancelled") is True
    assert _poll_until(lambda: server._slots["reel"].busy is False)


def test_api_reel_releases_slot_on_no_clips_early_return(client, monkeypatch, tmp_path):
    """When generate_list returns no clips, the route reports the error and
    releases the slot itself — no worker takes over."""
    _setup_api_reel(monkeypatch, tmp_path, clips=[])

    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert lines[-1]["ok"] is False
    assert "No clips" in lines[-1]["error"]
    assert server._slots["reel"].busy is False


def test_api_reel_releases_slot_on_cached_match(client, monkeypatch, tmp_path):
    """A cached-reel hit short-circuits before the worker runs. The route must
    release the slot on this early-return path."""
    _setup_api_reel(monkeypatch, tmp_path)

    # Pre-populate a matching reel record and create the file on disk.
    (tmp_path / "cached.mp4").write_bytes(b"video")
    cached = {
        "id": "cached-id",
        "file": "cached.mp4",
        "study": "study",
        "components": [],
    }
    monkeypatch.setattr(server, "_generated_reels", [cached])
    monkeypatch.setattr("pipeline.compute_reel_id", lambda components: "cached-id")
    monkeypatch.setattr(
        "viewer.build_reel_component", lambda clip, src, s, e: {"start": s, "end": e}
    )

    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert lines[-1]["ok"] is True
    assert lines[-1]["skipped"] is True
    assert server._slots["reel"].busy is False


def test_api_reel_releases_slot_on_pipeline_exception(
    client, monkeypatch, tmp_path, capsys
):
    """If pipeline.process_reel raises, the worker's finally still releases the
    busy slot — the route does not need to know the worker failed."""
    _setup_api_reel(monkeypatch, tmp_path)

    def raises(*a, **kw):
        raise RuntimeError("ffmpeg exploded")

    monkeypatch.setattr("pipeline.process_reel", raises)

    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    assert resp.status_code == 200
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert any(
        ln.get("ok") is False and "ffmpeg exploded" in ln.get("error", "")
        for ln in lines
    )
    printed = capsys.readouterr()
    assert "Traceback" in printed.out + printed.err
    assert _poll_until(lambda: server._slots["reel"].busy is False)


def test_api_reel_direct_continues_worker_after_client_disconnect(
    client, monkeypatch, tmp_path
):
    """Same disconnect-survives-work contract for /api/reel-direct: the
    intake-reel worker continues, persists, and releases the slot."""
    import threading

    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)

    concat_blocked = threading.Event()
    allow_finish = threading.Event()

    def fake_concat(clip_paths, reel_name, **kwargs):
        concat_blocked.set()
        allow_finish.wait(timeout=5)
        return True

    monkeypatch.setattr("video.concatenate_clips", fake_concat)
    server._slots["reel"].cancel_event.clear()

    resp = client.post(
        "/studio/api/reel-direct",
        json={"segments": [{"participant": "P01", "start": 0, "end": 5}]},
    )
    try:
        stream = resp.iter_encoded()
        first = json.loads(next(stream).decode().strip())
        assert first["phase"] == "start"
        assert concat_blocked.wait(timeout=5)
        resp.close()
        assert server._slots["reel"].cancel_event.is_set() is False
        assert server._slots["reel"].busy is True
    finally:
        allow_finish.set()

    assert _poll_until(lambda: server._slots["reel"].busy is False)
    assert len(server._generated_reels) == 1
    assert server._generated_reels[0]["source"] == "intake"


def test_api_reel_direct_cleans_temp_clips_after_disconnect(
    client, monkeypatch, tmp_path
):
    """The worker's finally must unlink per-segment temp files even when the
    client has disconnected before the worker completed."""
    import threading
    from pathlib import Path

    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    # Track every tempfile that run_ffmpeg "produces".
    created_temps: list[str] = []

    def fake_run_ffmpeg(*a, output_file, **kw):
        Path(output_file).write_bytes(b"clip")
        created_temps.append(output_file)
        return True

    monkeypatch.setattr("video.run_ffmpeg", fake_run_ffmpeg)

    concat_started = threading.Event()
    allow_finish = threading.Event()

    def fake_concat(clip_paths, reel_name, **kwargs):
        concat_started.set()
        allow_finish.wait(timeout=5)
        return True

    monkeypatch.setattr("video.concatenate_clips", fake_concat)
    server._slots["reel"].cancel_event.clear()

    resp = client.post(
        "/studio/api/reel-direct",
        json={
            "segments": [
                {"participant": "P01", "start": 0, "end": 5},
                {"participant": "P01", "start": 5, "end": 10},
            ]
        },
    )
    try:
        stream = resp.iter_encoded()
        next(stream)
        assert concat_started.wait(timeout=5)
        resp.close()
    finally:
        allow_finish.set()

    assert _poll_until(lambda: server._slots["reel"].busy is False)
    assert created_temps  # sanity: ffmpeg ran
    for tmp in created_temps:
        assert not Path(tmp).exists(), f"temp clip {tmp} was not cleaned up"


def test_api_reel_direct_explicit_cancel_still_works(client, monkeypatch, tmp_path):
    """POST /api/reel/cancel during a reel-direct build must abort the
    per-segment loop and yield a cancelled-error event."""
    import threading

    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    started = threading.Event()

    def slow_ffmpeg(*a, **kw):
        started.set()
        for _ in range(500):
            if kw.get("cancel_flag") and kw["cancel_flag"]():
                return False
            threading.Event().wait(0.01)
        return True

    monkeypatch.setattr("video.run_ffmpeg", slow_ffmpeg)
    monkeypatch.setattr("video.concatenate_clips", lambda *a, **kw: True)
    server._slots["reel"].cancel_event.clear()

    resp = client.post(
        "/studio/api/reel-direct",
        json={"segments": [{"participant": "P01", "start": 0, "end": 5}]},
    )
    stream = resp.iter_encoded()
    next(stream)
    assert started.wait(timeout=5)

    cancel_resp = client.post("/studio/api/reel/cancel")
    assert cancel_resp.status_code == 200

    final = json.loads(resp.data.decode().strip().split("\n")[-1])
    assert final.get("cancelled") is True
    assert _poll_until(lambda: server._slots["reel"].busy is False)
    assert os.listdir(tmp_path) == []


def test_api_generate_persists_artifacts_after_disconnect(
    client, monkeypatch, tmp_path
):
    """After a client disconnect mid-/api/generate, every clip whose worker
    completed (including ones still in the pool when the for-loop died) lands
    in the manifest. Validates that _extend_generated_artifacts moved into the
    per-clip worker."""
    import threading
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    _set_artifacts(monkeypatch, [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("titlecards.clear_endcard_cache", lambda: None)
    # Force the parallel path: pool size > 1, more cells than pool workers so
    # some clips queue up behind in-flight ones.
    monkeypatch.setattr("pipeline._resolve_clip_workers", lambda: 2)

    cells = [types.SimpleNamespace(row=r, col=2, value="1:00") for r in (5, 6, 7, 8)]
    monkeypatch.setattr(
        "spreadsheet.parse_cell_specifications",
        lambda text: [("P01", r) for r in (5, 6, 7, 8)],
    )
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, *, ctx=None, cell_specs: [
            {"participant": "P01", "cell": c} for c in cells
        ],
    )

    started_count = [0]
    finished_count = [0]
    started_lock = threading.Lock()

    # Rows 7 and 8 park until released, so one is provably in flight at disconnect.
    release = threading.Event()

    def fake_process_clips(clip_list, **kwargs):
        clip = clip_list[0]
        with started_lock:
            started_count[0] += 1
        if clip["cell"].row in (7, 8):
            release.wait(5.0)
        artifact = {
            "id": f"a{clip['cell'].row}",
            "type": "clip",
            "file": f"clip{clip['cell'].row}.mp4",
            "cellRow": clip["cell"].row,
            "cellCol": clip["cell"].col,
        }
        with started_lock:
            finished_count[0] += 1
        return (1, [artifact])

    monkeypatch.setattr("pipeline.process_clips", fake_process_clips)

    resp = client.post(
        "/studio/api/generate",
        json={
            "cells": ["P01.5", "P01.6", "P01.7", "P01.8"],
            "format": "clip",
        },
    )
    # A parked row-7/8 worker has started: it is in flight until released.
    assert _poll_until(lambda: started_count[0] >= 3)
    with started_lock:
        in_flight_at_disconnect = started_count[0] - finished_count[0]
    # close() drains the pool, so release the parked workers just after it begins.
    threading.Timer(0.05, release.set).start()
    resp.close()

    assert in_flight_at_disconnect >= 1
    assert _poll_until(lambda: server._slots["generate"].busy is False)
    persisted_rows = {a["cellRow"] for a in server._generated_artifacts}
    assert persisted_rows == {5, 6, 7, 8}


def test_api_job_status_idle(client):
    """/api/job-status reports neither slot in progress when nothing is running."""
    resp = client.get("/studio/api/job-status")
    assert resp.status_code == 200
    data = resp.get_json()
    assert data["ok"] is True
    assert data["reel"]["in_progress"] is False
    assert data["generate"]["in_progress"] is False
    assert data["intake"]["in_progress"] is False
    assert "done" in data["intake"]
    assert "total" in data["intake"]
    # Snapshot fields are always present so the client can render without
    # null-checks.
    assert "phase" in data["reel"]
    assert "clips_done" in data["reel"]
    assert "total_clips" in data["reel"]
    assert "concat_progress" in data["reel"]
    assert "done" in data["generate"]
    assert "total" in data["generate"]
    # started_at lets a reattaching client show accurate elapsed time.
    assert "started_at" in data["reel"]
    assert "started_at" in data["generate"]
    assert "started_at" in data["intake"]


def test_api_job_status_reflects_reel_progress(client, monkeypatch, tmp_path):
    """While a reel worker is running, /api/job-status surfaces phase + counts
    so Studio can rebuild the progress bar after navigating back."""
    import threading

    _setup_api_reel(monkeypatch, tmp_path)

    proceed = threading.Event()
    started = threading.Event()

    def fake_process_reel(clips_list, **kwargs):
        progress_cb = kwargs.get("progress_cb")
        if progress_cb is not None:
            progress_cb({"phase": "start", "total_clips": 3})
            progress_cb({"phase": "clip_done", "clip_index": 0, "total_clips": 3})
            progress_cb({"phase": "clip_done", "clip_index": 1, "total_clips": 3})
            progress_cb({"phase": "concat", "progress": 0.4})
        started.set()
        proceed.wait(timeout=5)
        return (1, [{"id": "r1", "file": "r.mp4"}])

    monkeypatch.setattr("pipeline.process_reel", fake_process_reel)

    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    try:
        assert started.wait(timeout=5)

        status = client.get("/studio/api/job-status").get_json()
        reel = status["reel"]
        assert reel["in_progress"] is True
        assert reel["endpoint"] == "reel"
        assert reel["total_clips"] == 3
        assert reel["clips_done"] == 2
        assert reel["concat_progress"] == 0.4
        assert reel["phase"] == "concat"
        assert reel["cancelling"] is False
        # Stamped when the build began so a reattach can show elapsed time.
        assert isinstance(reel["started_at"], (int, float))
    finally:
        proceed.set()
        resp.close()

    assert _poll_until(lambda: server._slots["reel"].busy is False)
    final = client.get("/studio/api/job-status").get_json()
    assert final["reel"]["in_progress"] is False


def test_api_job_status_reflects_generate_progress(client, monkeypatch, tmp_path):
    """The generate side of /api/job-status reports done/total so Studio's
    Generate button can be re-filled after navigation. Uses the parallel
    path so the test can observe mid-flight state without driving the
    streaming response (the busy pool worker thread keeps the job alive)."""
    import threading
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    _set_artifacts(monkeypatch, [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("titlecards.clear_endcard_cache", lambda: None)
    monkeypatch.setattr("pipeline._resolve_clip_workers", lambda: 2)

    cells = [types.SimpleNamespace(row=r, col=2, value="1:00") for r in (5, 6, 7)]
    monkeypatch.setattr(
        "spreadsheet.parse_cell_specifications",
        lambda text: [("P01", r) for r in (5, 6, 7)],
    )
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, *, ctx=None, cell_specs: [
            {"participant": "P01", "cell": c} for c in cells
        ],
    )

    started_lock = threading.Lock()
    started_count = [0]
    proceed = threading.Event()

    def fake_process_clips(clip_list, **kwargs):
        with started_lock:
            started_count[0] += 1
        row = clip_list[0]["cell"].row
        if row != 5:
            # Row 5 finishes immediately; rows 6 and 7 block so the test can
            # observe the state when one clip is done and others are mid-flight.
            proceed.wait(timeout=5)
        return (
            1,
            [
                {
                    "id": f"a{row}",
                    "type": "clip",
                    "file": f"c{row}.mp4",
                    "cellRow": row,
                    "cellCol": 2,
                }
            ],
        )

    monkeypatch.setattr("pipeline.process_clips", fake_process_clips)
    server._slots["generate"].cancel_event.clear()

    resp = client.post(
        "/studio/api/generate",
        json={"cells": ["P01.5", "P01.6", "P01.7"], "format": "clip"},
    )
    try:
        # Wait for the snapshot to record at least one completed clip.
        assert _poll_until(lambda: server._generate_job_state["done"] >= 1)

        status = client.get("/studio/api/job-status").get_json()
        gen = status["generate"]
        assert gen["in_progress"] is True
        assert gen["total"] == 3
        assert gen["done"] >= 1  # at least row 5 fully processed
        assert gen["cancelling"] is False
    finally:
        proceed.set()
        resp.close()

    assert _poll_until(lambda: server._slots["generate"].busy is False)


def _setup_single_cell_generate(monkeypatch, tmp_path, cell_value, *, generated=1):
    """Wire /api/generate down to one P01.5 cell holding *cell_value*."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    _set_artifacts(monkeypatch, [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)

    cell = types.SimpleNamespace(row=5, col=2, value=cell_value)
    monkeypatch.setattr("spreadsheet.parse_cell_specifications", lambda t: [("P01", 5)])
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, *, ctx=None, cell_specs: [
            {"participant": "P01", "cell": cell, "desc": "obs", "category": "nav"}
        ],
    )

    def fake_process_clips(clips, **kw):
        arts = [
            {
                "start": utils.timestamp_to_seconds(s),
                "end": utils.timestamp_to_seconds(e),
            }
            for s, e in clips[0]["times"][:generated]
        ]
        return (len(arts), arts)

    monkeypatch.setattr("pipeline.process_clips", fake_process_clips)


def test_api_generate_progress_counts_artifacts_not_cells(
    client, monkeypatch, tmp_path
):
    """A multi-timestamp cell is one NDJSON line but several artifacts.

    Studio's Artifacts badge counts queue cards — one per timestamp segment — so
    the job-state total has to count segments too. Counting cells is what made
    the panel read "(58)" next to "51 / 52 cells" for one Generate click.
    """
    _setup_single_cell_generate(
        monkeypatch, tmp_path, "1:00-1:30 2:00-2:30", generated=2
    )

    resp = client.post(
        "/studio/api/generate", json={"cells": ["P01.5"], "format": "clip"}
    )
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]

    assert len(lines) == 1, "one cell still yields one line"
    assert lines[0]["ok"] is True
    # ...but the progress snapshot advances by both segments, in one step.
    assert server._generate_job_state["total"] == 2
    assert server._generate_job_state["done"] == 2


def test_api_generate_partial_cell_flags_each_segment(client, monkeypatch, tmp_path):
    """A cell whose second segment fails is not ok, and says which one cut."""
    _setup_single_cell_generate(
        monkeypatch, tmp_path, "1:23-1:45, 95:00-95:30", generated=1
    )
    resp = client.post(
        "/studio/api/generate", json={"cells": ["P01.5"], "format": "clip"}
    )
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]
    assert lines[0]["ok"] is False
    assert lines[0]["segments"] == [True, False]
    assert len(lines[0]["artifacts"]) == 1


def test_api_generate_progress_counts_trimmed_override_segments(
    client, monkeypatch, tmp_path
):
    """Trimming in the queue replaces the cell's segments, and the count follows.

    The frontend posts the complete remaining segment list whenever a cell was
    edited or had cards removed, so the override — not the sheet value — decides
    how many artifacts that cell contributes.
    """
    _setup_single_cell_generate(monkeypatch, tmp_path, "1:00", generated=2)

    resp = client.post(
        "/studio/api/generate",
        json={
            "cells": ["P01.5"],
            "format": "clip",
            "overrides": {"P01.5": [[10, 40], [60, 90]]},
        },
    )
    assert resp.status_code == 200
    assert server._generate_job_state["total"] == 2
    assert server._generate_job_state["done"] == 2


def test_api_generate_progress_skips_unmatched_refs(client, monkeypatch, tmp_path):
    """A ref that resolves to no clip contributes 0 segments to both counters.

    It still gets its own "No clip found" line, but advancing on that line would
    push done past total and overfill the Generate button.
    """
    _setup_single_cell_generate(monkeypatch, tmp_path, "1:00", generated=1)

    resp = client.post(
        "/studio/api/generate", json={"cells": ["P01.5", "P09.99"], "format": "clip"}
    )
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]

    assert [line["cell"] for line in lines] == ["P01.5", "P09.99"]
    assert lines[1]["error"] == "No clip found"
    assert server._generate_job_state["total"] == 1
    assert server._generate_job_state["done"] == 1


def test_api_generate_ref_spelled_unlike_its_header_gets_one_line(
    client, monkeypatch, tmp_path
):
    """A resolved ref must not also draw a trailing "No clip found".

    The result line echoes the sheet header the ref resolved to, while the
    unmatched-ref sweep compares against the ref as posted — and the two only
    match case-insensitively. Exact-match comparison emitted both lines for one
    cell, which double-advanced the readout and painted succeeded cards failed.
    """
    _setup_single_cell_generate(monkeypatch, tmp_path, "1:00", generated=1)

    resp = client.post(
        "/studio/api/generate", json={"cells": ["p01.5"], "format": "clip"}
    )
    lines = [json.loads(line) for line in resp.data.decode().strip().split("\n")]

    assert [line["cell"] for line in lines] == ["P01.5"]
    assert lines[0]["ok"] is True
    assert server._generate_job_state["done"] == 1


def test_api_job_status_cancelling_flag(client, monkeypatch, tmp_path):
    """When cancel has been signaled but the worker hasn't yet exited, the
    status reflects in_progress=True + cancelling=True so the UI can show
    'Cancelling…' instead of allowing another Cancel click."""
    import threading

    _setup_api_reel(monkeypatch, tmp_path)

    started = threading.Event()
    proceed = threading.Event()

    def slow_proc(clips_list, **kwargs):
        progress_cb = kwargs.get("progress_cb")
        if progress_cb is not None:
            progress_cb({"phase": "start", "total_clips": 1})
        started.set()
        proceed.wait(timeout=5)
        return (0, [])

    monkeypatch.setattr("pipeline.process_reel", slow_proc)

    resp = client.post("/studio/api/reel", json={"cells": ["P01.5"]})
    try:
        assert started.wait(timeout=5)
        client.post("/studio/api/reel/cancel")

        status = client.get("/studio/api/job-status").get_json()
        assert status["reel"]["in_progress"] is True
        assert status["reel"]["cancelling"] is True
    finally:
        proceed.set()
        resp.close()

    assert _poll_until(lambda: server._slots["reel"].busy is False)


def test_api_generate_finishes_waiting_cells_after_disconnect(
    client, monkeypatch, tmp_path
):
    """A closed page still cuts, records and saves the cells that were waiting."""
    import types

    _setup_single_cell_generate(monkeypatch, tmp_path, "1:00")
    rows = range(5, 11)
    clips = [
        {
            "participant": "P01",
            "cell": types.SimpleNamespace(row=r, col=2, value="1:00"),
        }
        for r in rows
    ]
    monkeypatch.setattr("spreadsheet.generate_list", lambda *_a, **_k: clips)
    monkeypatch.setattr("pipeline._resolve_clip_workers", lambda: 2)
    monkeypatch.setattr(
        "pipeline.process_clips",
        lambda clips, **_k: (1, [{"id": f"a{clips[0]['cell'].row}", "type": "clip"}]),
    )
    saved: list[int] = []
    monkeypatch.setattr(
        server,
        "_save_manifest_quiet",
        lambda: saved.append(len(server._generated_artifacts)),
    )
    server._slots["generate"].cancel_event.clear()

    with client.post(
        "/studio/api/generate",
        json={"cells": [f"P01.{r}" for r in rows]},
        buffered=False,
    ) as resp:
        next(resp.iter_encoded())  # read one line, then disconnect
    assert _poll_until(lambda: server._slots["generate"].busy is False)
    assert sorted(a["id"] for a in server._generated_artifacts) == sorted(
        f"a{r}" for r in rows
    )
    assert saved == [len(rows)]


def test_api_generate_explicit_cancel_still_works(client, monkeypatch, tmp_path):
    """POST /api/generate/cancel during a generate must terminate the run and
    surface a cancelled event in the stream."""
    import threading
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    _set_artifacts(monkeypatch, [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("titlecards.clear_endcard_cache", lambda: None)
    monkeypatch.setattr("pipeline._resolve_clip_workers", lambda: 1)  # sequential

    cells = [types.SimpleNamespace(row=r, col=2, value="1:00") for r in (5, 6)]
    monkeypatch.setattr(
        "spreadsheet.parse_cell_specifications", lambda text: [("P01", 5), ("P01", 6)]
    )
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, *, ctx=None, cell_specs: [
            {"participant": "P01", "cell": c} for c in cells
        ],
    )

    started = threading.Event()

    def one_clip(clip_list, **kwargs):
        started.set()
        cancel_flag = kwargs.get("cancel_flag")
        if cancel_flag and cancel_flag():
            return (0, [])
        return (1, [{"id": "a", "type": "clip", "file": "x.mp4"}])

    monkeypatch.setattr("pipeline.process_clips", one_clip)
    server._slots["generate"].cancel_event.clear()

    resp = client.post(
        "/studio/api/generate", json={"cells": ["P01.5", "P01.6"], "format": "clip"}
    )
    # `client.post` does not run the stream in the background: it returns having
    # buffered the first cell's chunk, and `resp.data` below drains the rest. So
    # the cancel is posted between the two cells by program order, and the route
    # sees it when it checks between clips — no timing window to hit. This used to
    # spin a 150 x 10 ms busy-loop here to "post a cancel mid-run"; the cancel
    # provably landed only after that loop finished, so the 2 s bought nothing.
    # If Werkzeug ever drained both cells inside post(), the `cancelled`
    # assertion below fails loudly rather than passing vacuously.
    assert started.wait(timeout=5)

    cancel_resp = client.post("/studio/api/generate/cancel")
    assert cancel_resp.status_code == 200

    # The stream must eventually emit a cancelled marker and close.
    text = resp.data.decode()
    lines = [json.loads(ln) for ln in text.strip().split("\n") if ln.strip()]
    assert any(ln.get("cancelled") is True for ln in lines)
    assert _poll_until(lambda: server._slots["generate"].busy is False)


# ---- /api/reel-direct titlecards ----


def _drain_ndjson(resp):
    """Drain an NDJSON streaming response into a list of parsed dicts."""
    text = resp.data.decode()
    return [json.loads(ln) for ln in text.strip().split("\n") if ln.strip()]


def test_api_generate_discards_artifacts_completed_after_cancel(
    client, monkeypatch, tmp_path
):
    """A worker whose ffmpeg wraps up just as the cancel event is set must
    drop its produced artifact (no manifest append, file unlinked)."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr(server, "_generated_artifacts", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr(server, "_find_existing_artifacts", lambda *a, **kw: [])
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))

    cell = types.SimpleNamespace(row=5, col=2)

    def fake_generate_list(ws, mode, **kwargs):
        return [{"participant": "P01", "cell": cell, "times": [("0:00", "0:05")]}]

    monkeypatch.setattr("spreadsheet.generate_list", fake_generate_list)

    file_a = tmp_path / "a.mp4"
    file_a.write_bytes(b"x")

    # Worker returns its artifact and ALSO trips the cancel event mid-call —
    # simulates a worker whose ffmpeg subprocess finished successfully just
    # as the cancel signal was set. The drop-after-cancel guard inside
    # _generate_and_persist should reject the artifact and unlink the file.
    def fake_process_clips(clips, *, cancel_flag=None, **kwargs):
        server._slots["generate"].cancel_event.set()
        return (1, [{"id": "a", "type": "clip", "file": "a.mp4"}])

    monkeypatch.setattr("pipeline.process_clips", fake_process_clips)
    server._slots["generate"].cancel_event.clear()

    resp = client.post(
        "/studio/api/generate",
        json={"cells": ["P01.5"], "format": "clip"},
    )
    resp.data  # drain stream
    server._slots["generate"].cancel_event.clear()

    assert _poll_until(lambda: server._slots["generate"].busy is False)
    ids = [a.get("id") for a in server._generated_artifacts]
    assert "a" not in ids
    assert not file_a.exists()


# ---- /api/generate-intake cancellation ----


def test_api_job_status_reflects_intake_progress(client, monkeypatch, tmp_path):
    """While /api/generate-intake is running, job-status reports intake progress."""
    import threading

    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    proceed = threading.Event()
    started = threading.Event()

    def slow_item(item, output_format, study, index=0, *, cancel_flag=None):
        started.set()
        proceed.wait(timeout=5)  # hold worker until status is polled
        return {
            "id": f"intake_{index}",
            "type": "clip",
            "file": f"clip_{index}.mp4",
            "study": study,
            "participant": item["participant"],
            "_ok": True,
            "_error": "",
        }

    monkeypatch.setattr(server, "_process_intake_item", slow_item)
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["vid.mp4"]
    )
    monkeypatch.setattr("pipeline._resolve_clip_workers", lambda: 1)

    items = [{"participant": "P01", "start": 0, "end": 5, "source": "screenspace"}]
    stream_error = []

    def run_intake():
        try:
            with client.post(
                "/studio/api/generate-intake",
                json={"items": items, "format": "clip"},
                buffered=False,
            ) as resp:
                list(resp.iter_encoded())
        except Exception as exc:
            stream_error.append(exc)

    worker = threading.Thread(target=run_intake)
    worker.start()
    try:
        assert started.wait(timeout=5)
        status = client.get("/studio/api/job-status").get_json()
        assert status["intake"]["in_progress"] is True
        assert status["intake"]["total"] == 1
        assert status["intake"]["done"] == 0
        proceed.set()
    finally:
        worker.join(timeout=10)
    assert not stream_error

    assert _poll_until(lambda: server._slots["intake"].busy is False)
    final = client.get("/studio/api/job-status").get_json()
    assert final["intake"]["in_progress"] is False


def test_api_generate_intake_cancel_endpoint_returns_ok(client):
    """POST /api/generate-intake/cancel sets the cancel event and returns ok."""
    server._slots["intake"].cancel_event.clear()
    resp = client.post("/studio/api/generate-intake/cancel")
    assert resp.status_code == 200
    assert resp.get_json() == {"ok": True}
    assert server._slots["intake"].cancel_event.is_set() is True
    server._slots["intake"].cancel_event.clear()


def test_api_generate_intake_passes_cancel_flag_to_run_ffmpeg(
    client, monkeypatch, tmp_path
):
    """_process_intake_item must forward cancel_flag into video.run_ffmpeg
    so an in-flight ffmpeg encode can be terminated."""
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_artifacts", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr(
        "files.get_unique_filename", lambda name, file_format=None: name
    )

    captured = {}

    def fake_run_ffmpeg(*args, **kwargs):
        captured["cancel_flag"] = kwargs.get("cancel_flag")
        return True

    monkeypatch.setattr("video.run_ffmpeg", fake_run_ffmpeg)
    server._slots["intake"].cancel_event.clear()

    resp = client.post(
        "/studio/api/generate-intake",
        json={"items": [{"participant": "P01", "start": 0, "end": 5}]},
    )
    resp.data
    cb = captured.get("cancel_flag")
    assert callable(cb)
    # Verify the callable tracks the intake cancel event.
    assert cb() is False
    server._slots["intake"].cancel_event.set()
    try:
        assert cb() is True
    finally:
        server._slots["intake"].cancel_event.clear()


def test_api_generate_intake_short_circuits_after_cancel(client, monkeypatch, tmp_path):
    """When cancel is signaled before the worker starts, no ffmpeg is
    invoked and a {cancelled: true} marker is yielded."""
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_artifacts", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr(
        "files.get_unique_filename", lambda name, file_format=None: name
    )

    ffmpeg_calls = []

    def fake_run_ffmpeg(*args, **kwargs):
        ffmpeg_calls.append(args)
        return True

    monkeypatch.setattr("video.run_ffmpeg", fake_run_ffmpeg)

    # Set cancel event inside _process_intake_item to simulate cancel arriving
    # during the first worker. Use a wrapper that flips the event then calls
    # through to the real function.
    real_process = server._process_intake_item

    def wrapped(item, output_format, study, index=0, *, cancel_flag=None):
        server._slots["intake"].cancel_event.set()
        return real_process(
            item, output_format, study, index=index, cancel_flag=cancel_flag
        )

    monkeypatch.setattr(server, "_process_intake_item", wrapped)
    server._slots["intake"].cancel_event.clear()

    try:
        resp = client.post(
            "/studio/api/generate-intake",
            json={
                "items": [
                    {"participant": "P01", "start": 0, "end": 5},
                    {"participant": "P01", "start": 10, "end": 15},
                    {"participant": "P01", "start": 20, "end": 25},
                ]
            },
        )
        text = resp.data.decode()
    finally:
        server._slots["intake"].cancel_event.clear()

    lines = [json.loads(ln) for ln in text.strip().split("\n") if ln.strip()]
    assert any(ln.get("cancelled") is True for ln in lines), lines
    # Only the first item should have invoked ffmpeg; remaining items must
    # short-circuit via the pre-ffmpeg cancel check.
    assert len(ffmpeg_calls) <= 1


def test_api_reel_direct_wraps_segments_when_titlecards_enabled(
    client, monkeypatch, tmp_path
):
    """Each segment must be wrapped via titlecards.wrap_clip_with_cards with the
    per-request duration before the concat list is assembled."""
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    monkeypatch.setattr("video.concatenate_clips", lambda *a, **kw: True)

    wrap_calls: list[dict] = []

    def fake_wrap(clip, clip_path, *, resolution=None, **kwargs):
        wrap_calls.append(
            {
                "text": clip.get("card_text"),
                "resolution": resolution,
                "duration": kwargs.get("titlecard_duration_seconds"),
                "enabled": kwargs.get("titlecards_enabled"),
            }
        )
        return (True, True)

    monkeypatch.setattr("titlecards.wrap_clip_with_cards", fake_wrap)
    server._slots["reel"].cancel_event.clear()

    resp = client.post(
        "/studio/api/reel-direct",
        json={
            "segments": [
                {
                    "participant": "P01",
                    "start": 0,
                    "end": 5,
                    "event_type": "first",
                },
                {
                    "participant": "P01",
                    "start": 10,
                    "end": 20,
                    "event_type": "second",
                },
            ],
            "titlecards_enabled": True,
            "titlecard_duration": 3,
        },
    )
    _drain_ndjson(resp)
    assert _poll_until(lambda: server._slots["reel"].busy is False)
    assert len(wrap_calls) == 2
    wrap_calls.sort(key=lambda call: call["text"])  # cut side by side
    assert wrap_calls[0]["duration"] == 3
    assert wrap_calls[0]["enabled"] is True
    # No forced resolution: wrap_clip_with_cards probes the cut clip itself, so a
    # span cut from a later source part is wrapped at that part's resolution.
    assert wrap_calls[0]["resolution"] is None
    assert wrap_calls[0]["text"] == "first"
    assert wrap_calls[1]["text"] == "second"


def test_api_reel_direct_skips_wrap_when_titlecards_disabled(
    client, monkeypatch, tmp_path
):
    """No wrap_clip_with_cards calls when titlecards_enabled is False."""
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    monkeypatch.setattr("video.concatenate_clips", lambda *a, **kw: True)

    wrap_calls: list[dict] = []
    monkeypatch.setattr(
        "titlecards.wrap_clip_with_cards",
        lambda *a, **kw: wrap_calls.append(kw) or True,
    )
    server._slots["reel"].cancel_event.clear()

    resp = client.post(
        "/studio/api/reel-direct",
        json={
            "segments": [{"participant": "P01", "start": 0, "end": 5}],
            "titlecards_enabled": False,
        },
    )
    _drain_ndjson(resp)
    assert _poll_until(lambda: server._slots["reel"].busy is False)
    assert wrap_calls == []


def test_api_reel_direct_clears_endcard_cache(client, monkeypatch, tmp_path):
    """The worker's finally block must purge the endcard cache so per-request
    titlecard temp files don't leak between reel builds."""
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    monkeypatch.setattr("video.concatenate_clips", lambda *a, **kw: True)

    clear_calls = []
    monkeypatch.setattr("titlecards.clear_endcard_cache", lambda: clear_calls.append(1))
    server._slots["reel"].cancel_event.clear()

    resp = client.post(
        "/studio/api/reel-direct",
        json={"segments": [{"participant": "P01", "start": 0, "end": 5}]},
    )
    _drain_ndjson(resp)
    assert _poll_until(lambda: server._slots["reel"].busy is False)
    assert len(clear_calls) == 1


def _reel_direct_env(monkeypatch, tmp_path, *names):
    """Fake cuts and joins for /api/reel-direct; returns the joined parts' spans.

    Each fake part holds its source and span as text, so a join shows what was
    cut and in which order.
    """
    inputs, out = tmp_path / "in", tmp_path / "out"
    inputs.mkdir()
    out.mkdir()
    for name in names:
        (inputs / name).write_bytes(b"x")
    monkeypatch.setattr(config, "INPUT_DIR", str(inputs))
    monkeypatch.setattr(config, "OUTPUT_DIR", str(out))
    monkeypatch.setattr(server, "_effective_study", lambda: "study")
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr(
        server,
        "_resolve_intake_video_paths",
        lambda p: [str(inputs / n) for n in names if f"_{p}" in n],
    )
    joined: list[list[str]] = []

    def cut(*, input_file, output_file, start_pos, end_pos, **_kw):
        name = os.path.basename(input_file)
        Path(output_file).write_text(f"{name} {start_pos} {end_pos}")
        return True

    def join(paths, output_file, **_kw):
        joined.append([Path(p).read_text() for p in paths])
        Path(output_file).write_text(" + ".join(joined[-1]))
        return True

    monkeypatch.setattr("video.run_ffmpeg", cut)
    monkeypatch.setattr("video.concatenate_clips", join)
    server._slots["reel"].cancel_event.clear()
    return joined


def _post_reel_direct(client, *segments, **body):
    """Build a reel of ``(participant, start, end, desc)`` items; its last line."""
    keys = ("participant", "start", "end", "desc")
    body["segments"] = [dict(zip(keys, s, strict=True)) for s in segments]
    body.setdefault("titlecards_enabled", False)
    lines = _drain_ndjson(client.post("/studio/api/reel-direct", json=body))
    assert _poll_until(lambda: server._slots["reel"].busy is False)
    return lines[-1]


def test_reel_direct_keeps_panel_order_and_fractions(client, monkeypatch, tmp_path):
    """Parts join in the order sent, cut to the millisecond."""
    joined = _reel_direct_env(monkeypatch, tmp_path, "study_P01.mp4", "study_P02.mp4")
    final = _post_reel_direct(
        client,
        ("P02", 83.45, 85.125, "from Composer"),
        ("P01", 0.2, 0.4, "from the sheet"),
        ("P02", 5, 9, "whole seconds"),
    )
    assert final["ok"] is True
    assert joined == [
        [
            "study_P02.mp4 0:01:23.450 0:01:25.125",
            "study_P01.mp4 0:00:00.200 0:00:00.400",
            "study_P02.mp4 0:00:05 0:00:09",
        ]
    ]
    assert os.listdir(tmp_path / "out") == ["study intake reel.mp4"]


def test_make_segment_reel_credits_its_maker(client, monkeypatch, tmp_path):
    """An agent's reel is recorded under the agent's name."""
    _reel_direct_env(monkeypatch, tmp_path, "study_P01.mp4")
    span = {"participant": "P01", "start": 1.5, "end": 2, "desc": "quote"}
    reel = server.make_segment_reel([span], False, "agent:helper")
    assert reel["created_by"] == "agent:helper"
    assert server._generated_reels == [reel]


def test_reel_direct_records_each_part(client, monkeypatch, tmp_path):
    """The record keeps each part's participant, times and card text, in order."""
    joined = _reel_direct_env(
        monkeypatch, tmp_path, "study_P01.mp4", "study_P02-1.mp4", "study_P02-2.mp4"
    )
    monkeypatch.setattr(
        "video.build_source_timeline",
        lambda paths: [(p, 6, 6 * i) for i, p in enumerate(paths)],
    )
    monkeypatch.setattr(
        "titlecards._build_card_frame",
        lambda *, drawtext_filter, **_kw: drawtext_filter,
    )

    def add_card(clip, path, **_kw):
        card = titlecards.build_titlecard_frame(clip, "16x16")
        Path(path).write_text(f"{card} {Path(path).read_text()}")
        return (True, True)

    monkeypatch.setattr("titlecards.wrap_clip_with_cards", add_card)
    segments = [
        ("P02", 4.25, 7.75, "[P02] across: two files?"),
        ("P01", 10.4, 11.65, "What's 50%?"),
    ]
    final = _post_reel_direct(client, *segments, titlecards_enabled=True)
    (reel,) = final["reels"]
    assert server._generated_reels == [reel]
    assert (reel["source"], reel["description"]) == (
        "intake",
        "Intake reel (2 segments)",
    )
    assert [
        (c["participant"], c["start"], c["end"], c["description"])
        for c in reel["components"]
    ] == segments
    parts = joined[-1]
    assert "study_P02-1.mp4 0:00:04.250 0:00:06 + study_P02-2.mp4" in parts[0]
    assert os.listdir(tmp_path / "out") == [reel["file"]]


# ---- A finished reel's clips back in the queue ----

_REQUEUE_STUBS = """
var no = function () {}, _reelEtaTracker = {reset: no, start: no}, _studioEtaTicker = {ensure: no};
var _paintReelElapsed = no, setReelGenerating = no, renderReelQueue = no, updateCellClasses = no;
var isReelQueueLocked = no, isArtifactQueueLocked = no, renderArtifactQueue = no;
var readTitlecardControls = function () { return {titlecards_enabled: false}; };
var qs = function () { return {classList: {remove: no}, querySelectorAll: function () { return []; }}; };
var cellKey = function (p, r) { return p + "." + r; };
var asked = null, sent = null;
var showConfirm = function (title, message, yes, keep) { asked = message; if (ANSWER) yes(); else keep(); };
var apiPostNDJSON = function (url, body) { sent = {url: url, body: body}; return new Promise(no); };
"""


def _requeue(components, queue=(), replace=True):
    """Put a reel's clips back and build; returns the queue, question and request."""
    stash, reel, hub = (read(f"studio{part}.js") for part in ("-stash", "-reel", ""))
    page = "\n".join(
        [
            slice_between(read("utils.js"), "var clipgenPluralUnit = ", "\n\n"),
            slice_between(
                read("utils.js"), "var buildCellOverrides = ", "// Rounds rather than"
            ),
            slice_between(hub, "  function isIntakeSource(", "  var _xref"),
            slice_between(stash, "  var REEL_STASH = ", "  var ARTIFACT_STASH"),
            slice_between(
                stash, "  function recallStashItem(", "  function deleteStash("
            ),
            slice_between(reel, "  function onBuildReel(", "  function onBuildViewer("),
        ]
    )
    data = (
        f"var ANSWER = {json.dumps(replace)};"
        f" var state = {{reelQueue: {json.dumps(list(queue))}}};"
    )
    out = node_eval(
        page,
        f"requeueReel({json.dumps({'components': components})}); onBuildReel();"
        "console.log(JSON.stringify([state.reelQueue, asked, sent]));",
        _REQUEUE_STUBS + data,
    )
    return json.loads(out[0])


def _parts(components, *keys):
    keys = ("participant", "start", "end", "description", *keys)
    return [[c.get(k) for k in keys] for c in components]


def _rebuild(client, sent):
    """Post the page's own request; the new reel's parts."""
    assert sent["url"] == "api/reel-direct"
    lines = _drain_ndjson(client.post("/studio/api/reel-direct", json=sent["body"]))
    assert _poll_until(lambda: not server._slots["reel"].busy)
    return lines[-1]["reels"][0]


@pytest.mark.skipif(NODE is None, reason="node not installed")
def test_sheet_reel_survives_requeue(client, monkeypatch, tmp_path):
    """Order, a trim, card text and cells hold, and the sheet is never reread."""
    _reel_direct_env(monkeypatch, tmp_path, "study_P01.mp4", "study_P02.mp4")
    base = {"cellCol": 3, "severity": "Very Positive", "annotations": []}
    saved = [
        base
        | dict(
            zip(
                ("participant", "cellRow", "start", "end", "description"),
                c,
                strict=True,
            )
        )
        for c in (
            ("P02", 9, 40.0, 50.0, "Later row first"),
            ("P01", 5, 70.0, 80.0, "Trimmed [P01]"),
            ("P01", 5, 200.0, 210.0, "Trimmed [P01]"),
        )
    ]
    queue, asked, sent = _requeue(saved)
    assert asked is None
    assert [(q["row"], q["segIdx"], q["segTotal"]) for q in queue] == [
        (9, 0, 1),
        (5, 0, 2),
        (5, 1, 2),
    ]
    reel = _rebuild(client, sent)
    assert _parts(reel["components"], "cellRow") == _parts(saved, "cellRow")
    assert {c["severity"] for c in reel["components"]} == {"very-positive"}
    assert (reel["file"], reel["description"]) == (
        "study reel.mp4",
        "Reel (3 segments)",
    )


@pytest.mark.skipif(NODE is None, reason="node not installed")
def test_mixed_reel_survives_requeue(client, monkeypatch, tmp_path):
    """Each part keeps its kind and ids through build, requeue and rebuild."""
    _reel_direct_env(monkeypatch, tmp_path, "study_P01.mp4")
    spans = [
        {"source": "transcript", "mark_ids": ["m1", "m2"]},
        {"row": 7, "severity": "low"},
        {"source": "screenspace", "event_ids": ["e1"]},
        {"source": "composer", "event_ids": ["c1"]},
        {"source": "mindnode", "event_ids": ["n1"]},
    ]
    segments = [
        {"participant": "P01", "start": 50.25 - i, "end": 60.5, "desc": f"card {i}"} | s
        for i, s in enumerate(spans)
    ]
    first = _rebuild(
        client,
        {
            "url": "api/reel-direct",
            "body": {"segments": segments, "titlecards_enabled": False},
        },
    )
    queue, _, sent = _requeue(first["components"])
    assert [q.get("source") for q in queue] == [s.get("source") for s in spans]
    second = _rebuild(client, sent)
    assert second["components"] == first["components"]
    assert [c.get("cellRow") for c in second["components"]] == [
        None,
        7,
        None,
        None,
        None,
    ]
    assert second["components"][0]["mark_ids"] == ["m1", "m2"]
    # A second reel, not a replacement.
    assert second["file"] != first["file"]
    assert server._generated_reels == [first, second]


@pytest.mark.skipif(NODE is None, reason="node not installed")
def test_older_mixed_reel_requeues_unlinked(client, monkeypatch, tmp_path):
    _reel_direct_env(monkeypatch, tmp_path, "study_P01.mp4")
    saved = [
        {"participant": "P01", "start": s, "end": s + 4.5, "description": d}
        | {"cellRow": None, "cellCol": None, "severity": ""}
        for s, d in ((30.25, "second"), (3.0, "first"))
    ]
    queue, _, sent = _requeue(saved)
    assert [q["source"] for q in queue] == ["unlinked", "unlinked"]
    assert _parts(_rebuild(client, sent)["components"]) == _parts(saved)


@pytest.mark.skipif(NODE is None, reason="node not installed")
@pytest.mark.parametrize("replace", [True, False])
def test_requeue_asks_before_replacing(replace):
    part = {"participant": "P01", "start": 1, "end": 2, "description": "new"}
    kept = {"participant": "P02", "row": 4, "start": 5, "end": 9, "desc": "old"}
    queue, asked, _ = _requeue([part, part], [kept], replace)
    assert asked == "Replace 1 queued clip with this reel's 2 clips?"
    assert [q["desc"] for q in queue] == (["new", "new"] if replace else ["old"])


# ── Card scrubber media endpoints (opt-in hover scrub) ──────────────────────


def test_card_scrubber_flag_in_sheet_payload(client):
    """/api/sheet exposes the card-scrubber flag for the frontend toggle."""
    data = client.get("/studio/api/sheet").get_json()
    assert data["cardScrubberEnabled"] is False


def test_metadata_cluster_flag_in_sheet_payload(client):
    """/api/sheet exposes the Metadata clustering flag (default on)."""
    data = client.get("/studio/api/sheet").get_json()
    assert data["metadataClusterScreenspace"] is True


def test_api_settings_includes_metadata_cluster_toggle(client):
    """GET /api/settings exposes the Metadata clustering toggle (Display tab)."""
    data = client.get("/studio/api/settings").get_json()
    by_name = {s["name"]: s for s in data["settings"]}
    s = by_name["STUDIO_METADATA_CLUSTER_SCREENSPACE"]
    assert s["tab"] == "Display"
    assert s["group"] == "Overview"
    assert s["type"] == "bool"
    assert s["default"] is True


@pytest.mark.parametrize(
    "path", ["/studio/api/sprite/P01", "/studio/api/clip-audio/P01"]
)
def test_scrubber_media_404_when_no_sheet(client, path):
    resp = client.get(path + "?start=0&end=5")
    assert resp.status_code == 404
    data = resp.get_json()
    assert data["ok"] is False
    assert "No spreadsheet loaded" in data["error"]


@pytest.mark.parametrize(
    "path", ["/studio/api/sprite/P01", "/studio/api/clip-audio/P01"]
)
@pytest.mark.parametrize(
    "query", ["", "?start=5&end=5", "?start=5&end=2", "?start=abc&end=9"]
)
def test_scrubber_media_400_on_bad_window(client, monkeypatch, path, query):
    set_sheet(monkeypatch, context=object())
    resp = client.get(path + query)
    assert resp.status_code == 400
    assert resp.get_json()["ok"] is False


def test_api_sprite_happy_path(client, monkeypatch):
    from pathlib import Path

    set_sheet(monkeypatch, context=object())
    monkeypatch.setattr(
        server, "_resolve_clip_media_source", lambda p, s: (Path("/nope.mp4"), 0.0)
    )
    monkeypatch.setattr(
        server.video, "extract_sprite_sheet_bytes", lambda *a, **k: b"JPEGDATA"
    )
    resp = client.get("/studio/api/sprite/P01?start=0&end=5")
    assert resp.status_code == 200
    assert resp.mimetype == "image/jpeg"
    assert resp.headers["Cache-Control"] == "public, max-age=86400"
    assert resp.data == b"JPEGDATA"


def test_api_sprite_seeks_only_long_clips(client, monkeypatch):
    """Short clips decode in one pass; long ones seek per frame (O(frames))."""
    from pathlib import Path

    set_sheet(monkeypatch, context=object())
    monkeypatch.setattr(
        server, "_resolve_clip_media_source", lambda p, s: (Path("/nope.mp4"), 0.0)
    )
    monkeypatch.setattr(server.config, "STUDIO_SCRUBBER_SEEK_SECONDS", 120.0)
    seen = []

    def fake(*_a, seek_frames=False, **_k):
        seen.append(seek_frames)
        return b"JPEG"

    monkeypatch.setattr(server.video, "extract_sprite_sheet_bytes", fake)
    assert client.get("/studio/api/sprite/P01?start=0&end=30").status_code == 200
    assert client.get("/studio/api/sprite/P01?start=0&end=180").status_code == 200
    assert seen == [False, True]


def test_api_clip_audio_happy_path(client, monkeypatch):
    from pathlib import Path

    set_sheet(monkeypatch, context=object())
    monkeypatch.setattr(
        server, "_resolve_clip_media_source", lambda p, s: (Path("/nope.mp4"), 0.0)
    )
    monkeypatch.setattr(
        server.video, "extract_audio_segment_bytes", lambda *a, **k: b"WAVDATA"
    )
    resp = client.get("/studio/api/clip-audio/P01?start=0&end=5")
    assert resp.status_code == 200
    assert resp.mimetype == "audio/wav"
    assert resp.headers["Cache-Control"] == "public, max-age=86400"
    assert resp.data == b"WAVDATA"


def test_static_cache_headers():
    """HTML/JS/CSS revalidate every request (no-cache + 304s); svg keeps a TTL.

    Regression guards: (1) ``send_from_directory`` defaults to a bare
    ``no-cache``, which the ``_set_cache_headers`` after_request hook must
    normalize rather than treat as a deliberate cache header (server.py);
    (2) JS/CSS must NOT get a max-age — a TTL once let browsers run hour-old
    page scripts against fresh HTML after an update. The ``client`` fixture
    omits the hook, so register it explicitly here.
    """
    app = Flask(__name__)
    app.register_blueprint(server.studio_bp, url_prefix="/studio")
    app.after_request(server._set_cache_headers)
    with app.test_client() as c:
        assert c.get("/studio/utils.js").headers["Cache-Control"] == "no-cache"
        assert c.get("/studio/tokens.css").headers["Cache-Control"] == "no-cache"
        assert (
            c.get("/studio/icons/x-mark.svg").headers["Cache-Control"]
            == "public, max-age=86400"
        )
        assert c.get("/studio/").headers["Cache-Control"] == "no-cache"
        # Conditional requests answer 304 so no-cache stays cheap on localhost.
        etag = c.get("/studio/utils.js").headers.get("ETag")
        assert etag
        resp = c.get("/studio/utils.js", headers={"If-None-Match": etag})
        assert resp.status_code == 304


def test_media_route_serves_generated_artifacts(client, tmp_path, monkeypatch):
    """/studio/media/<file> serves the *current* output dir (the Overview
    Reports tab plays generated clips from it). The getter resolves per
    request, so a mid-session OUTPUT_DIR change is picked up immediately —
    unlike screenspace's startup-snapshot media dir."""
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(tmp_path))
    (tmp_path / "Study P01 clip.mp4").write_bytes(b"not-really-mp4")
    resp = client.get("/studio/media/Study%20P01%20clip.mp4")
    assert resp.status_code == 200
    assert resp.data == b"not-really-mp4"

    other = tmp_path / "elsewhere"
    other.mkdir()
    (other / "moved.mp4").write_bytes(b"x")
    monkeypatch.setattr(server.config, "OUTPUT_DIR", str(other))
    assert client.get("/studio/media/moved.mp4").status_code == 200
    assert client.get("/studio/media/Study%20P01%20clip.mp4").status_code == 404


def test_api_generate_intake_resolves_mark_ids_to_segment_text(client, monkeypatch):
    """Marks name segments; the fallback joins those segments' text."""
    import transcripts_server

    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr(
        transcripts_server,
        "_manifest",
        {
            "source_transcripts": {
                "P01": {
                    "transcribed_at": "2026-01-01T00:00:00+00:00",
                    "segments": [
                        {"id": "P01:0", "text": "hello there"},
                        {"id": "P01:1", "text": "not marked"},
                    ],
                }
            },
            "marks": [{"id": "m_1", "segment_id": "P01:0"}],
        },
    )

    items = [
        {
            "participant": "P01",
            "start": 0.0,
            "end": 5.0,
            "event_type": "transcript",
            "event_ids": [],
            "source": "transcript",
            "mark_ids": ["m_1"],
        }
    ]
    resp = client.post(
        "/studio/api/generate-intake", json={"items": items, "format": "clip"}
    )
    assert resp.status_code == 200
    line = json.loads(resp.data.decode().strip().split("\n")[0])
    assert line["ok"] is True, resp.data.decode()
    assert line["artifact"]["transcriptText"] == "hello there"


def test_api_reel_releases_busy_slot_when_stream_never_starts(
    studio_app, client, monkeypatch, tmp_path
):
    """A response torn down before iteration must not hold the slot forever."""
    _setup_api_reel(monkeypatch, tmp_path)
    endpoint = next(
        rule.endpoint
        for rule in studio_app.url_map.iter_rules()
        if rule.rule == "/studio/api/reel" and "POST" in (rule.methods or set())
    )
    view = studio_app.view_functions[endpoint]

    with studio_app.test_request_context(
        "/studio/api/reel", method="POST", json={"cells": ["P01.5"]}
    ):
        resp = view()
        assert server._slots["reel"].busy is True
        resp.close()

    assert server._slots["reel"].busy is False


# ---- Studio bug-hunt regressions ----


def _fake_intake_item(item, output_format, study, index=0, *, cancel_flag=None):
    if item.get("boom"):
        raise RuntimeError("cut exploded")
    return {
        "id": f"intake_{index}",
        "type": output_format,
        "file": f"clip_{index}.mp4",
        "participant": item["participant"],
        "_ok": True,
        "_error": "",
    }


def test_generate_intake_exception_keeps_streaming(client, monkeypatch, capsys):
    """One raising item reports an error line; later items still run."""
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr(server, "_process_intake_item", _fake_intake_item)
    monkeypatch.setattr("pipeline._resolve_clip_workers", lambda: 1)
    items = [{"participant": "P01", "boom": True}, {"participant": "P01"}]
    lines = _drain_ndjson(
        client.post("/studio/api/generate-intake", json={"items": items})
    )
    assert lines[0] == {"index": 0, "ok": False, "error": "cut exploded"}
    printed = capsys.readouterr()
    assert "Traceback" in printed.out + printed.err
    assert lines[1]["ok"] is True
    assert server._intake_job_state["done"] == 2


def test_generate_intake_rejects_second_stream(client, monkeypatch):
    """A second stream would clear the first one's cancel event."""
    monkeypatch.setattr(server._slots["intake"], "busy", True)
    resp = client.post(
        "/studio/api/generate-intake", json={"items": [{"participant": "P01"}]}
    )
    assert resp.status_code == 409
    assert server._slots["intake"].busy is True


def test_generate_intake_records_artifacts_after_disconnect(client, monkeypatch):
    """Items finishing after the client leaves still reach the artifact list."""
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr(server, "_process_intake_item", _fake_intake_item)
    monkeypatch.setattr("pipeline._resolve_clip_workers", lambda: 2)
    items = [{"participant": "P01"} for _ in range(4)]
    with client.post(
        "/studio/api/generate-intake", json={"items": items}, buffered=False
    ) as resp:
        next(resp.iter_encoded())  # read one line, then disconnect
    assert _poll_until(lambda: server._slots["intake"].busy is False)
    ids = sorted(a["id"] for a in server._generated_artifacts)
    assert ids == ["intake_0", "intake_1", "intake_2", "intake_3"]


def test_reel_direct_aborts_on_segment_without_video(client, monkeypatch, tmp_path):
    """A segment with no source video fails the reel instead of vanishing."""
    monkeypatch.setattr(
        server,
        "_resolve_intake_video_paths",
        lambda p, s="": ["/fake/video.mp4"] if p == "P01" else [],
    )
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    concat = Mock(return_value=True)
    monkeypatch.setattr("video.concatenate_clips", concat)
    server._slots["reel"].cancel_event.clear()

    lines = _drain_ndjson(
        client.post(
            "/studio/api/reel-direct",
            json={
                "segments": [
                    {"participant": "P01", "start": 0, "end": 5},
                    {"participant": "P09", "start": 0, "end": 5, "desc": "gone"},
                ],
                "titlecards_enabled": False,
            },
        )
    )
    assert _poll_until(lambda: server._slots["reel"].busy is False)
    final = lines[-1]
    assert final["ok"] is False
    assert final["failedSegments"] == ["P09 gone — source video not found"]
    concat.assert_not_called()


def test_api_generate_regenerates_when_cached_span_differs(
    client, monkeypatch, tmp_path
):
    """A cached trim must not answer a request for the untrimmed cell."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    (tmp_path / "clip.mp4").write_bytes(b"video")
    trimmed = {
        "id": "a5c2s0",
        "type": "clip",
        "file": "clip.mp4",
        "cellRow": 5,
        "cellCol": 2,
        "start": 62.0,
        "end": 64.0,
    }
    _set_artifacts(monkeypatch, [trimmed])
    cell = types.SimpleNamespace(row=5, col=2, value="1:00")
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, **kw: [
            {"participant": "P01", "cell": cell, "times": [("1:00", "1:05")]}
        ],
    )
    process = Mock(return_value=(1, [dict(trimmed, start=60.0, end=65.0)]))
    monkeypatch.setattr("pipeline.process_clips", process)

    lines = _drain_ndjson(
        client.post("/studio/api/generate", json={"cells": ["P01.5"]})
    )
    assert process.call_count == 1
    assert "skipped" not in lines[0]


def test_api_generate_reuses_a_trim_after_restart(client, monkeypatch, tmp_path):
    """A kept trim is not recut; one made from other sheet times is."""
    import types

    import viewer

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    _set_artifacts(monkeypatch, [])
    cell = types.SimpleNamespace(row=5, col=2, value="1:00-1:30")
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, **kw: [{"participant": "P01", "cell": cell}],
    )
    cuts = []

    def fake_process(clips, **kw):
        cuts.append(clips[0]["times"])
        out = tmp_path / f"cut{len(cuts)}.mp4"
        out.write_bytes(b"video")
        return 1, viewer.build_artifact_records_for_clip(
            clips[0], "study_P01.mp4", [(str(out), 0)], "clip"
        )

    monkeypatch.setattr("pipeline.process_clips", fake_process)

    def generate(trimmed_from):
        overrides = {"P01.5": [[70, 80, trimmed_from]]}
        resp = client.post(
            "/studio/api/generate", json={"cells": ["P01.5"], "overrides": overrides}
        )
        return _drain_ndjson(resp)[0]

    generate([60, 90])
    server._load_generated_output()  # what a restart reads back
    assert server._generated_artifacts[0]["trimmedFrom"] == [60, 90]
    assert generate([60, 90])["skipped"] is True
    assert cuts == [[("1:10", "1:20")]]
    assert (tmp_path / "cut1.mp4").exists()

    assert "skipped" not in generate([50, 90])
    assert viewer.load_manifest_artifacts()[0]["trimmedFrom"] == [50, 90]


def test_api_generate_reuses_a_cell_with_one_trim(client, monkeypatch, tmp_path):
    """What a report sends for a cell with a trimmed and a whole segment."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    base = {"type": "clip", "participant": "P01", "cellRow": 5, "cellCol": 2}
    trim = {"id": "a5c2s0", "start": 70, "end": 80, "trimmedFrom": [60, 90]}
    whole = {"id": "a5c2s1", "start": 200, "end": 210}
    records = [base | trim | {"file": "0.mp4"}, base | whole | {"file": "1.mp4"}]
    for record in records:
        (tmp_path / str(record["file"])).write_bytes(b"video")
    _set_artifacts(monkeypatch, records)
    cell = types.SimpleNamespace(row=5, col=2, value="1:00-1:30, 3:20-3:30")
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, **kw: [{"participant": "P01", "cell": cell}],
    )
    overrides = {"P01.5": [[70, 80, [60, 90]], [200, 210, None]]}
    resp = client.post(
        "/studio/api/generate", json={"cells": ["P01.5"], "overrides": overrides}
    )
    line = _drain_ndjson(resp)[0]
    assert line["skipped"] is True
    assert line["artifacts"] == records
    assert (tmp_path / "0.mp4").exists()


def _build_viewer_over_trims(client, monkeypatch, tmp_path, cell, trims, overrides):
    """Build a timeline viewer over trimmed clips; returns its cuts and clips."""
    import types

    import viewer

    set_sheet(monkeypatch, worksheet=type("FakeWS", (), {"title": "S"})())
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    base = {"type": "clip", "participant": "P01", "cellRow": 5, "cellCol": 2}
    records = []
    for i, trim in enumerate(trims):
        (tmp_path / f"trim{i}.mp4").write_bytes(b"video")
        records.append(base | {"id": f"a5c2s{i}", "file": f"trim{i}.mp4"} | trim)
    _set_artifacts(monkeypatch, records)
    fake_cell = types.SimpleNamespace(row=5, col=2, value=cell)
    monkeypatch.setattr(
        "spreadsheet.generate_list",
        lambda ws, mode, **kw: [{"participant": "P01", "cell": fake_cell}],
    )
    cuts = []

    def fake_process(clips, **kw):
        cuts.extend(clips)
        details = []
        for i in range(len(clips[0]["times"])):
            out = tmp_path / f"cut{i}.mp4"
            out.write_bytes(b"video")
            details.append((str(out), i))
        return len(details), viewer.build_artifact_records_for_clip(
            clips[0], "study_P01.mp4", details, "clip"
        )

    monkeypatch.setattr("pipeline.process_clips", fake_process)
    shown: list = []
    monkeypatch.setattr(
        viewer, "finalize_timeline_data", lambda arts, **kw: shown.extend(arts) or {}
    )
    monkeypatch.setattr(viewer, "generate_timeline_viewer", lambda *a, **kw: "v.html")
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    resp = client.post("/studio/api/timeline-viewer", json={"overrides": overrides})
    assert resp.get_json()["ok"]
    return cuts, shown


def test_api_timeline_viewer_keeps_a_trim(client, monkeypatch, tmp_path):
    trim = {"start": 70, "end": 80, "trimmedFrom": [60, 90]}
    cuts, shown = _build_viewer_over_trims(
        client,
        monkeypatch,
        tmp_path,
        "1:00-1:30",
        [trim],
        {"P01.5": [[70, 80, [60, 90]]]},
    )
    assert (tmp_path / "trim0.mp4").exists()
    assert cuts == []
    assert [(a["start"], a["end"], a["file"]) for a in shown] == [(70, 80, "trim0.mp4")]


def test_api_timeline_viewer_follows_changed_sheet_times(client, monkeypatch, tmp_path):
    """The changed segment follows the sheet; the other keeps its trim and mark."""
    trims = [
        {"start": 70, "end": 80, "trimmedFrom": [60, 90]},
        {"start": 202, "end": 205, "trimmedFrom": [200, 210]},
    ]
    cuts, shown = _build_viewer_over_trims(
        client,
        monkeypatch,
        tmp_path,
        "1:05-1:30, 3:20-3:30 !key",
        trims,
        {"P01.5": [[65, 90, None], [202, 205, [200, 210]]]},
    )
    assert cuts[0]["segment_annotations"] == {"key": [1]}
    assert [(a["start"], a["end"], a.get("trimmedFrom")) for a in shown] == [
        (65, 90, None),
        (202, 205, [200, 210]),
    ]


def test_api_timeline_viewer_drops_a_removed_time(client, monkeypatch, tmp_path):
    """A time deleted from the sheet takes its old clip out of the log for good."""
    times = [{"start": 60, "end": 90}, {"start": 200, "end": 210}]
    cuts, _ = _build_viewer_over_trims(
        client, monkeypatch, tmp_path, "3:20-3:30", times, {}
    )
    assert len(cuts) == 1
    assert [(a["start"], a["end"]) for a in server._generated_artifacts] == [(200, 210)]
    assert not (tmp_path / "trim0.mp4").exists()
    assert not (tmp_path / "trim1.mp4").exists()
    assert client.post("/studio/api/timeline-viewer", json={}).get_json()["ok"]
    assert len(cuts) == 1


def test_save_manifest_puts_a_remade_clip_last(monkeypatch, tmp_path):
    """Studio reads a cell's trim from its newest record."""
    import viewer

    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    viewer.save_manifest([{"id": "clip"}, {"id": "gif"}])
    viewer.save_manifest([{"id": "clip"}])
    assert [a["id"] for a in viewer.load_manifest_artifacts()] == ["gif", "clip"]


def test_api_generate_cancel_during_sheet_fetch_counts(client, monkeypatch, tmp_path):
    """A Cancel during the sheet fetch stops the build and keeps the old cache."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    (tmp_path / "trimmed.mp4").write_bytes(b"video")
    trimmed = {
        "id": "a5c2s0",
        "type": "clip",
        "file": "trimmed.mp4",
        "cellRow": 5,
        "cellCol": 2,
        "start": 1.0,
        "end": 3.0,
    }
    _set_artifacts(monkeypatch, [trimmed])
    cell = types.SimpleNamespace(row=5, col=2)

    def fetch_then_cancel(ws, mode, **kw):
        server._slots["generate"].cancel_event.set()
        return [{"participant": "P01", "cell": cell, "times": [("0:00", "0:05")]}]

    monkeypatch.setattr("spreadsheet.generate_list", fetch_then_cancel)
    process = Mock(return_value=(1, []))
    monkeypatch.setattr("pipeline.process_clips", process)

    lines = _drain_ndjson(
        client.post("/studio/api/generate", json={"cells": ["P01.5"]})
    )
    server._slots["generate"].cancel_event.clear()
    process.assert_not_called()
    assert lines[-1] == {"cancelled": True}
    # The stale trim was never replaced, so it must survive.
    assert (tmp_path / "trimmed.mp4").exists()
    assert server._generated_artifacts == [trimmed]
    assert "a5c2s0" not in server._manifest_removals


def test_api_generate_keeps_the_old_clip_without_a_model(client, monkeypatch, tmp_path):
    """A missing Whisper model stops a remake before the old clip is deleted."""
    import types

    import transcripts

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr("config.INPUT_DIR", str(tmp_path))
    monkeypatch.setattr("config.TRANSCRIBE_FORMAT", "md")
    monkeypatch.setattr(transcripts, "missing_model_error", lambda: "No model.")
    (tmp_path / "study_P01.mp4").write_bytes(b"video")
    (tmp_path / "trimmed.mp4").write_bytes(b"video")
    trimmed = {
        "id": "a5c2s0",
        "type": "clip",
        "file": "trimmed.mp4",
        "cellRow": 5,
        "cellCol": 2,
        "start": 1.0,
        "end": 3.0,
    }
    _set_artifacts(monkeypatch, [trimmed])
    clip = {
        "participant": "P01",
        "study": "study",
        "desc": "",
        "category": "",
        "cell": types.SimpleNamespace(row=5, col=2, value="0:00-0:05"),
        "times": [("0:00", "0:05")],
    }
    monkeypatch.setattr("spreadsheet.generate_list", lambda *_a, **_k: [clip])

    lines = _drain_ndjson(
        client.post("/studio/api/generate", json={"cells": ["P01.5"]})
    )
    assert lines == [{"cell": "P01.5", "ok": False, "error": "No model."}]
    assert (tmp_path / "trimmed.mp4").exists()
    assert server._generated_artifacts == [trimmed]
    assert "a5c2s0" not in server._manifest_removals


def test_api_generate_replaces_only_the_segments_it_cut(client, monkeypatch, tmp_path):
    """A failed segment keeps its old clip; the one that cut replaces its own."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr("config.OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr("config.INPUT_DIR", str(tmp_path))
    (tmp_path / "study_P01.mp4").write_bytes(b"video")
    old = [
        {
            "id": f"a5c2s{i}",
            "type": "clip",
            "file": f"old{i}.mp4",
            "cellRow": 5,
            "cellCol": 2,
            "start": 1.0 + i,
            "end": 3.0 + i,
        }
        for i in range(2)
    ]
    for record in old:
        (tmp_path / record["file"]).write_bytes(b"video")
    _set_artifacts(monkeypatch, list(old))
    clip = {
        "participant": "P01",
        "study": "study",
        "desc": "obs",
        "category": "cat",
        "cell": types.SimpleNamespace(row=5, col=2, value="0:00-0:05, 0:10-0:15"),
        "times": [("0:00", "0:05"), ("0:10", "0:15")],
    }
    monkeypatch.setattr("spreadsheet.generate_list", lambda *_a, **_k: [clip])
    monkeypatch.setattr(
        "pipeline.cut_global_range",
        lambda _timeline, _video, start, *_a, **_k: object() if start else None,
    )

    (line,) = _drain_ndjson(
        client.post(
            "/studio/api/generate",
            json={"cells": ["P01.5"], "titlecards_enabled": False},
        )
    )
    assert line["segments"] == [False, True]
    kept, remade = server._generated_artifacts
    assert kept == old[0]
    assert (remade["id"], remade["start"]) == ("a5c2s1", 10.0)
    assert (tmp_path / "old0.mp4").exists()
    assert not (tmp_path / "old1.mp4").exists()
    assert server._manifest_removals == set()


def test_api_reel_cancel_during_sheet_fetch_stops_early(client, monkeypatch):
    """A Cancel during the reel's sheet fetch ends the build before any work."""
    import types

    set_sheet(monkeypatch, worksheet=object())
    cell = types.SimpleNamespace(row=5, col=2)

    def fetch_then_cancel(ws, mode, **kw):
        server._slots["reel"].cancel_event.set()
        return [{"participant": "P01", "cell": cell, "times": [("0:00", "0:05")]}]

    monkeypatch.setattr("spreadsheet.generate_list", fetch_then_cancel)
    process = Mock(return_value=(1, []))
    monkeypatch.setattr("pipeline.process_reel", process)

    lines = _drain_ndjson(client.post("/studio/api/reel", json={"cells": ["P01.5"]}))
    server._slots["reel"].cancel_event.clear()
    process.assert_not_called()
    assert lines[-1]["cancelled"] is True
    assert server._slots["reel"].busy is False


def test_save_manifest_quiet_keeps_removals_when_save_fails(monkeypatch):
    """A failed write must retry the stale removals on the next save."""
    monkeypatch.setattr(server, "_generated_artifacts", [])
    monkeypatch.setattr(server, "_generated_reels", [])
    monkeypatch.setattr(server, "_manifest_removals", {"a5c2s0"})

    def fail(*_a, **_k):
        raise OSError("disk full")

    monkeypatch.setattr("viewer.save_manifest", fail)
    server._save_manifest_quiet()
    assert server._manifest_removals == {"a5c2s0"}

    seen = []
    monkeypatch.setattr(
        "viewer.save_manifest",
        lambda *_a, removed_ids=None, **_k: seen.append(removed_ids) or "path",
    )
    server._save_manifest_quiet()
    assert seen == [{"a5c2s0"}]
    assert server._manifest_removals == set()


def test_settings_put_invalid_key_applies_nothing(client, monkeypatch):
    """One bad value must not leave the valid keys before it applied."""
    monkeypatch.setattr(config, "TITLECARD_COLOR", "#000000")
    resp = client.put(
        "/studio/api/settings",
        json={"settings": {"TITLECARD_COLOR": "#ff0000", "ENDCARD_COLOR": "red"}},
    )
    assert resp.status_code == 400
    assert config.TITLECARD_COLOR == "#000000"


def test_cut_intake_items_tags_and_publishes(client, monkeypatch):
    monkeypatch.setattr(
        server,
        "_resolve_intake_video_paths",
        lambda p, s="": ["/fake/video.mp4"] if p == "P01" else [],
    )
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    saves = []
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: saves.append(1))
    monkeypatch.setattr(server, "_generated_artifacts", [])
    item = {"start": 0.0, "end": 5.0, "event_type": "x", "source": "screenspace"}

    results = server.cut_intake_items(
        [{**item, "participant": "P01"}, {**item, "participant": "Pxx"}],
        "clip",
        "agent:scout",
    )

    assert [r["_ok"] for r in results] == [True, False]
    assert "No video" in results[1]["_error"]
    (published,) = server._generated_artifacts
    assert published["created_by"] == "agent:scout"
    assert "_ok" not in published
    assert saves == [1]
    assert server._slots["intake"].busy is False


def test_cut_intake_items_keeps_a_persons_clip(client, monkeypatch):
    monkeypatch.setattr(
        server, "_resolve_intake_video_paths", lambda p, s="": ["/fake/video.mp4"]
    )
    monkeypatch.setattr("video.run_ffmpeg", lambda *a, **kw: True)
    monkeypatch.setattr(server, "_save_manifest_quiet", lambda: None)
    monkeypatch.setattr(server, "_generated_artifacts", [])
    item = {"participant": "P01", "start": 0.0, "end": 5.0, "source": "screenspace"}
    (mine,) = server.cut_intake_items([item], "clip")
    discarded = []
    monkeypatch.setattr(server, "_discard_artifact_files", discarded.extend)

    (agent,) = server.cut_intake_items([item], "clip", "agent:scout")

    assert agent["_ok"] is False
    assert "already made" in agent["_error"]
    (kept,) = server._generated_artifacts
    assert kept["file"] == mine["file"]
    assert "created_by" not in kept
    assert [a["file"] for a in discarded] == [agent["file"]]


def test_cut_intake_items_refuses_while_another_runs(client, monkeypatch):
    monkeypatch.setattr(server._slots["intake"], "busy", True)
    with pytest.raises(server.ApiError) as raised:
        server.cut_intake_items([{"participant": "P01"}])
    assert raised.value.code == 409
    assert server._slots["intake"].busy is True
