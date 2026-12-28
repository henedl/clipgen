import base64
import io
import json
import shutil
import subprocess

import pytest
from PIL import Image

import utils
import video
import viewer

from _frontend_source import WEB

_VIEWER_JS = WEB / "viewer.js"


def test_generate_timeline_viewer_inlines_css_and_js(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    data = {
        "meta": {},
        "artifacts": [],
        "timeline": {"duration": 0, "startOffset": 0},
    }

    out_path = viewer.generate_timeline_viewer(data, output_basename="viewer.html")
    assert out_path is not None and out_path.is_file()

    html = out_path.read_text(encoding="utf-8")

    # External link/script tags must be replaced by inlined blocks.
    assert '<link rel="stylesheet" href="viewer.css">' not in html
    assert '<script src="viewer.js" defer></script>' not in html
    assert '<script src="utils.js" defer></script>' not in html

    # The card-scrubber module is inlined too (external tags stripped).
    assert '<link rel="stylesheet" href="card-scrubber.css">' not in html
    assert '<script src="card-scrubber.js" defer></script>' not in html
    assert "clipgenCardScrubber" in html
    assert ".waveform-canvas" in html

    # So is the shared motion engine — an export has no asset routes, so a left
    # behind <script src> would 404 and showToast's guarded fade would no-op.
    assert '<script src="motion.js" defer></script>' not in html
    assert "global.ClipgenMotion" in html

    # Inlined blocks present, with the data payload bound.
    assert "<style>" in html
    assert "<script defer>" in html
    assert "window.CLIPGEN_DATA" in html


def test_generate_timeline_viewer_has_attribution_footer(tmp_path, monkeypatch):
    # The export is shared outside the machine that made it, so it must say which
    # clipgen built it. Version and repo travel in meta and the renderer is inlined.
    monkeypatch.chdir(tmp_path)
    data = viewer.finalize_timeline_data([])

    out_path = viewer.generate_timeline_viewer(data, output_basename="viewer.html")
    assert out_path is not None and out_path.is_file()

    html = out_path.read_text(encoding="utf-8")
    assert 'id="pageFooter"' in html
    assert 'id="footerCredit"' in html
    assert "clipgenRenderFooter" in html
    assert data["meta"]["clipgenVersion"] in html
    assert data["meta"]["repoUrl"] in html


def test_footer_credit_survives_empty_exports():
    # Regression: the credit used to render inside populateHeader(), which the
    # empty-state and attachment-only paths return before reaching. An export with
    # no timeline clips still has to say which clipgen wrote it.
    for name in ("viewer.js", "gallery.js"):
        src = (WEB / name).read_text(encoding="utf-8")
        boot = src.index('addEventListener("DOMContentLoaded"')
        header = src.index("function populateHeader")
        credit = src.index("clipgenRenderFooter(")
        assert boot < credit < header


def test_viewer_data_escapes_script_break_sequences(tmp_path, monkeypatch):
    # Regression: user text is embedded into an HTML <script> tag as JSON. json.dumps
    # does not escape `<`, so `</script>` (and the `<!--<script>` double-escape variant)
    # in an observation could close/confuse the tag, breaking the exported viewer and
    # injecting arbitrary HTML. The embed must escape these so the page stays intact.
    monkeypatch.chdir(tmp_path)
    hostile = "see </script><!--<script><b>x</b> &  more"
    data = {
        "meta": {},
        "artifacts": [{"desc": hostile}],
        "timeline": {"duration": 0, "startOffset": 0},
    }

    out_path = viewer.generate_timeline_viewer(data, output_basename="viewer.html")
    assert out_path is not None and out_path.is_file()
    html = out_path.read_text(encoding="utf-8")

    # Isolate the embedded payload from the surrounding template/inlined assets.
    marker = "window.CLIPGEN_DATA="
    start = html.index(marker) + len(marker)
    end = html.index(";</script>", start)
    payload = html[start:end]

    # The raw break sequences from user text must not survive into the payload.
    assert "</script>" not in payload
    assert "<script" not in payload
    assert "<!--" not in payload
    assert " " not in payload

    # ...but the payload is still valid JSON and round-trips the original text unchanged.
    assert json.loads(payload)["artifacts"][0]["desc"] == hostile


def test_viewer_renders_reels_from_data():
    # Regression: reels live in their own `data.reels` slot (no start/end), so the
    # viewer must surface them as playable cards — else a Build Reel → Viewer
    # workflow (or CLI `reel --viewer`) produces an empty viewer.
    src = _VIEWER_JS.read_text(encoding="utf-8")
    assert "data.reels" in src


@pytest.mark.skipif(shutil.which("ffmpeg") is None, reason="needs real ffmpeg")
def test_export_carries_clip_images(tmp_path, monkeypatch):
    # A page opened from disk can't read frames from a video, so the export must.
    monkeypatch.setattr(utils, "get_effective_output_dir", lambda: tmp_path)
    source = "testsrc2=s=320x180:r=10:d=2"
    argv = ["-f", "lavfi", "-i", source, "-pix_fmt", "yuv420p"]
    subprocess.run(video.ffmpeg_cmd(*argv, str(tmp_path / "a.mp4")), check=True)
    clip = {"id": "a", "type": "clip", "file": "a.mp4", "start": 0, "end": 2}
    short = clip | {"id": "b", "end": 0.1}
    missing = clip | {"id": "c", "file": "gone.mp4"}
    data = viewer.finalize_timeline_data([clip, short, missing])

    def image_sizes(template_name):
        out_path = viewer.generate_timeline_viewer(data, template_name=template_name)
        assert out_path is not None
        html = out_path.read_text(encoding="utf-8")
        payload = html.split("window.CLIPGEN_DATA=", 1)[1].split(";</script>", 1)[0]
        sizes = []
        for artifact in json.loads(payload)["artifacts"]:
            urls = {k: artifact[k] for k in ("thumbnail", "filmstrip") if k in artifact}
            sizes.append({k: _image_size(url) for k, url in urls.items()})
        return sizes

    # The long clip's marker needs 14 frames; the short one's shows the card image.
    card = (612, 344)
    strip = {"thumbnail": card, "filmstrip": (2192, 88)}
    assert image_sizes("viewer.html") == [strip, {"thumbnail": card}, {}]
    # This page has no cards.
    rows = image_sizes("timeline-viewer.html")
    assert [list(row) for row in rows] == [["filmstrip"], ["filmstrip"], []]
    # The caller saves its own records to the manifest, so they stay as they were.
    assert "thumbnail" not in clip


def _image_size(url):
    head, encoded = url.split(",", 1)
    assert head == "data:image/webp;base64"
    return Image.open(io.BytesIO(base64.b64decode(encoded))).size
