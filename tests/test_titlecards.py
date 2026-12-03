import os
import subprocess


import config
import titlecards
import utils
import video


def test_build_titlecard_frame_uses_png_background_and_scaling(monkeypatch, make_clip):
    clip = make_clip(desc="My description")

    commands = []

    def fake_run_ffmpeg_process(cmd, **_kwargs):
        commands.append(cmd)
        return subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")

    monkeypatch.setattr(video, "run_ffmpeg_process", fake_run_ffmpeg_process)
    monkeypatch.setattr(video, "verify_output_file", lambda *_args, **_kwargs: True)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)

    path = titlecards.build_titlecard_frame(clip, "1280x720")
    assert path is not None
    assert commands, "ffmpeg was not invoked for titlecard generation"

    cmd = commands[0]
    joined = " ".join(cmd)
    assert "assets/titlecard.png" in joined
    assert "scale=1280x720:force_original_aspect_ratio=decrease" in joined
    assert "pad=1280:720:(ow-iw)/2:(oh-ih)/2" in joined
    assert "drawtext=text='My description'" in joined


def test_build_titlecard_frame_uses_black_background_when_no_asset(
    monkeypatch, make_clip
):
    clip = make_clip(desc="No asset")

    commands = []

    def fake_run_ffmpeg_process(cmd, **_kwargs):
        commands.append(cmd)
        return subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")

    monkeypatch.setattr(video, "run_ffmpeg_process", fake_run_ffmpeg_process)
    monkeypatch.setattr(video, "verify_output_file", lambda *_args, **_kwargs: True)

    def fake_is_file(self):
        return False

    monkeypatch.setattr(titlecards.Path, "is_file", fake_is_file)

    path = titlecards.build_titlecard_frame(clip, "1920x1080")
    assert path is not None
    cmd = commands[0]
    joined = " ".join(cmd)
    assert "assets/titlecard.png" not in joined
    assert "color=c=black:s=1920x1080" in joined
    assert "drawtext=text='No asset'" in joined


def test_build_drawtext_filter_disables_expansion():
    # "%" survives sanitize_filename; with drawtext's default expansion=normal
    # a "%{" in the description would trigger text expansion and error the
    # encode. The filter must render the text literally.
    filt = titlecards._build_drawtext_filter("Progress 50%{pts}")
    assert ":expansion=none" in filt
    assert "Progress 50%{pts}" in filt


def test_wrap_clip_with_cards_respects_disabled_flag(monkeypatch, make_clip):
    clip = make_clip()

    calls = {"build_title": 0, "build_end": 0, "ffmpeg": 0}

    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", False)
    monkeypatch.setattr(
        titlecards,
        "build_titlecard_frame",
        lambda *_a, **_k: calls.__setitem__("build_title", calls["build_title"] + 1),
    )
    monkeypatch.setattr(
        titlecards,
        "get_or_build_endcard",
        lambda *_a, **_k: calls.__setitem__("build_end", calls["build_end"] + 1),
    )
    monkeypatch.setattr(
        video,
        "run_ffmpeg_process",
        lambda *_a, **_k: calls.__setitem__("ffmpeg", calls["ffmpeg"] + 1),
    )

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is False
    assert calls == {"build_title": 0, "build_end": 0, "ffmpeg": 0}


def test_wrap_clip_with_cards_single_encode_happy_path(monkeypatch, make_clip):
    clip = make_clip()

    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(
        video,
        "probe_video_properties",
        lambda _p: {
            "width": 1280,
            "height": 720,
            "video_codec": "h264",
            "audio_tracks": [
                {
                    "index": 0,
                    "codec": "aac",
                    "channels": 2,
                    "sample_rate": 48000,
                    "channel_layout": "stereo",
                }
            ],
            "fps": 30.0,
            "duration": 12.0,
            "nb_frames": 360,
        },
    )
    monkeypatch.setattr(
        titlecards, "build_titlecard_frame", lambda *_a, **_k: "titlecard.mp4"
    )
    monkeypatch.setattr(
        titlecards, "get_or_build_endcard", lambda *_a, **_k: "endcard.mp4"
    )
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    commands = []

    def fake_run_ffmpeg_process(cmd, **_kwargs):
        commands.append(cmd)
        return subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")

    monkeypatch.setattr(video, "run_ffmpeg_process", fake_run_ffmpeg_process)
    replaced = {}
    monkeypatch.setattr(
        titlecards.os,
        "replace",
        lambda src, dst: replaced.update({"src": src, "dst": dst}),
    )

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is True
    assert len(commands) == 1, "expected exactly one ffmpeg invocation"

    cmd = commands[0]
    joined = " ".join(cmd)
    # All three video inputs (title, clip, end) should be present.
    assert cmd.count("-i") == 5  # 3 video inputs + 2 silent anullsrc audio inputs
    assert "titlecard.mp4" in cmd
    assert "endcard.mp4" in cmd
    assert "clip.mp4" in cmd
    # Single concat covers all three segments with audio.
    assert "concat=n=3:v=1:a=1" in joined
    # Clip audio is normalized before concat.
    assert "aresample=48000" in joined
    # Silent audio pads the two cards.
    assert joined.count("anullsrc=channel_layout=stereo:sample_rate=48000") == 2
    # Output replaces the original clip.
    assert replaced.get("dst") == "clip.mp4"


def test_wrap_clip_with_cards_title_only_fallback(monkeypatch, make_clip):
    clip = make_clip()

    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(
        video,
        "probe_video_properties",
        lambda _p: {
            "width": 1920,
            "height": 1080,
            "video_codec": "h264",
            "audio_tracks": [
                {
                    "index": 0,
                    "codec": "aac",
                    "channels": 2,
                    "sample_rate": 48000,
                    "channel_layout": "stereo",
                }
            ],
            "fps": 30.0,
            "duration": 8.0,
            "nb_frames": 240,
        },
    )
    monkeypatch.setattr(
        titlecards, "build_titlecard_frame", lambda *_a, **_k: "titlecard.mp4"
    )
    # Endcard build fails.
    monkeypatch.setattr(titlecards, "get_or_build_endcard", lambda *_a, **_k: None)
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    commands = []
    monkeypatch.setattr(
        video,
        "run_ffmpeg_process",
        lambda cmd, **_k: (
            commands.append(cmd)
            or subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")
        ),
    )
    monkeypatch.setattr(titlecards.os, "replace", lambda src, dst: None)

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is True
    assert len(commands) == 1
    joined = " ".join(commands[0])
    assert "concat=n=2:v=1:a=1" in joined
    assert "titlecard.mp4" in commands[0]
    assert "endcard.mp4" not in commands[0]


def test_wrap_clip_with_cards_no_audio_drops_audio_stream(monkeypatch, make_clip):
    clip = make_clip()

    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(
        video,
        "probe_video_properties",
        lambda _p: {
            "width": 1280,
            "height": 720,
            "video_codec": "h264",
            "audio_tracks": [],
            "fps": 30.0,
            "duration": 4.0,
            "nb_frames": 120,
        },
    )
    monkeypatch.setattr(
        titlecards, "build_titlecard_frame", lambda *_a, **_k: "titlecard.mp4"
    )
    monkeypatch.setattr(
        titlecards, "get_or_build_endcard", lambda *_a, **_k: "endcard.mp4"
    )
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    commands = []
    monkeypatch.setattr(
        video,
        "run_ffmpeg_process",
        lambda cmd, **_k: (
            commands.append(cmd)
            or subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")
        ),
    )
    monkeypatch.setattr(titlecards.os, "replace", lambda src, dst: None)

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is True
    cmd = commands[0]
    joined = " ".join(cmd)
    # No audio stream in output: concat a=0 and no anullsrc inputs.
    assert "concat=n=3:v=1:a=0" in joined
    assert "anullsrc" not in joined
    assert "-c:a" not in cmd


def test_wrap_clip_with_cards_no_cards_is_noop(monkeypatch, make_clip):
    clip = make_clip()

    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(
        video,
        "probe_video_properties",
        lambda _p: {
            "width": 1280,
            "height": 720,
            "video_codec": "h264",
            "audio_tracks": [
                {
                    "index": 0,
                    "codec": "aac",
                    "channels": 2,
                    "sample_rate": 48000,
                    "channel_layout": "stereo",
                }
            ],
            "fps": 30.0,
            "duration": 4.0,
            "nb_frames": 120,
        },
    )
    monkeypatch.setattr(titlecards, "build_titlecard_frame", lambda *_a, **_k: None)
    monkeypatch.setattr(titlecards, "get_or_build_endcard", lambda *_a, **_k: None)

    ffmpeg_calls = []
    monkeypatch.setattr(
        video,
        "run_ffmpeg_process",
        lambda cmd, **_k: ffmpeg_calls.append(cmd) or None,
    )

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is False
    assert ffmpeg_calls == []


_COPY_SAFE_PROBE = {
    "width": 1280,
    "height": 720,
    "video_codec": "h264",
    "pix_fmt": "yuv420p",
    "audio_tracks": [
        {
            "index": 0,
            "codec": "aac",
            "channels": 2,
            "sample_rate": 48000,
            "channel_layout": "stereo",
        }
    ],
    "fps": 30.0,
    "duration": 12.0,
    "nb_frames": 360,
    "video_timescale": 15360,
}


def test_wrap_clip_with_cards_copy_path_builds_matching_cards(monkeypatch, make_clip):
    """A copy-safe body: cards get a matching silent AAC track + fixed fps and the
    body is joined via concat-demuxer -c copy (no re-encode)."""
    clip = make_clip()
    titlecards.clear_endcard_cache()
    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(titlecards.config, "ENDCARD_IMAGE", "")
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(
        video, "probe_video_properties", lambda _p: dict(_COPY_SAFE_PROBE)
    )
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    commands = []

    def fake_run(cmd, **_k):
        commands.append(cmd)
        return subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")

    monkeypatch.setattr(video, "run_ffmpeg_process", fake_run)
    replaced = {}
    monkeypatch.setattr(
        titlecards.os, "replace", lambda src, dst: replaced.update({"dst": dst})
    )

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is True

    joined = [" ".join(c) for c in commands]
    # Both card builds carry a matching silent AAC track, fixed fps, and SAR.
    card_cmds = [j for j in joined if "anullsrc" in j]
    assert len(card_cmds) == 2
    for j in card_cmds:
        assert "anullsrc=channel_layout=stereo:sample_rate=48000" in j
        assert "-c:a aac" in j
        assert "-r 30" in j
        assert "setsar=1" in j
    # The body is joined with the concat demuxer + stream copy, not filter_complex.
    concat_cmds = [j for j in joined if "-f concat" in j]
    assert len(concat_cmds) == 1
    assert "-c copy" in concat_cmds[0]
    assert not any("-filter_complex" in j for j in joined)
    assert replaced.get("dst") == "clip.mp4"
    titlecards.clear_endcard_cache()


def test_wrap_clip_with_cards_copy_path_no_audio(monkeypatch, make_clip):
    """A copy-safe body without audio: video-only cards, still concat -c copy."""
    clip = make_clip()
    titlecards.clear_endcard_cache()
    probe: dict = {
        **_COPY_SAFE_PROBE,
        "audio_tracks": [],
    }
    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(titlecards.config, "ENDCARD_IMAGE", "")
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(video, "probe_video_properties", lambda _p: dict(probe))
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    commands = []
    monkeypatch.setattr(
        video,
        "run_ffmpeg_process",
        lambda cmd, **_k: (
            commands.append(cmd)
            or subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")
        ),
    )
    monkeypatch.setattr(titlecards.os, "replace", lambda src, dst: None)

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is True
    joined = [" ".join(c) for c in commands]
    assert not any("anullsrc" in j for j in joined)
    assert not any("-c:a" in j for j in joined)
    concat_cmds = [j for j in joined if "-f concat" in j]
    assert len(concat_cmds) == 1 and "-c copy" in concat_cmds[0]
    # Cards take the body's time base; the concat demuxer never rescales.
    card_cmds = [j for j in joined if "-video_track_timescale" in j]
    assert card_cmds and all("-video_track_timescale 15360" in j for j in card_cmds)
    titlecards.clear_endcard_cache()


def test_wrap_clip_with_cards_non_copy_safe_reencodes(monkeypatch, make_clip):
    """A non-yuv420p body is not copy-safe → filter_complex re-encode path."""
    clip = make_clip()
    probe = dict(_COPY_SAFE_PROBE)
    probe["pix_fmt"] = "yuv444p"
    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(video, "probe_video_properties", lambda _p: dict(probe))
    monkeypatch.setattr(
        titlecards, "build_titlecard_frame", lambda *_a, **_k: "titlecard.mp4"
    )
    monkeypatch.setattr(
        titlecards, "get_or_build_endcard", lambda *_a, **_k: "endcard.mp4"
    )
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    commands = []
    kinds = []

    def fake_run(cmd, **kwargs):
        commands.append(cmd)
        kinds.append(kwargs.get("kind"))
        return subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")

    monkeypatch.setattr(video, "run_ffmpeg_process", fake_run)
    monkeypatch.setattr(titlecards.os, "replace", lambda src, dst: None)

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is True
    assert len(commands) == 1
    assert kinds == ["wrap"]  # not "card": the profile must split the two
    joined = " ".join(commands[0])
    assert "-filter_complex" in joined
    assert "concat=n=3:v=1:a=1" in joined
    assert "-f concat" not in joined
    assert "-c copy" not in joined


def test_wrap_clip_with_cards_copy_failure_falls_back(monkeypatch, make_clip):
    """When the -c copy concat fails, wrap re-encodes via the filter path."""
    clip = make_clip()
    titlecards.clear_endcard_cache()
    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(titlecards.config, "ENDCARD_IMAGE", "")
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(
        video, "probe_video_properties", lambda _p: dict(_COPY_SAFE_PROBE)
    )
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    commands = []

    def fake_run(cmd, **_k):
        commands.append(cmd)
        # Fail only the stream-copy concat; card builds and re-encode succeed.
        rc = 1 if ("-f" in cmd and "concat" in cmd and "copy" in cmd) else 0
        return subprocess.CompletedProcess(args=cmd, returncode=rc, stderr="boom")

    monkeypatch.setattr(video, "run_ffmpeg_process", fake_run)
    replaced = {}
    monkeypatch.setattr(
        titlecards.os, "replace", lambda src, dst: replaced.update({"dst": dst})
    )

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is True
    joined = [" ".join(c) for c in commands]
    # The copy concat was attempted...
    assert any("-f concat" in j and "-c copy" in j for j in joined)
    # ...then the filter_complex re-encode ran and produced the final output.
    assert any("-filter_complex" in j for j in joined)
    assert replaced.get("dst") == "clip.mp4"
    titlecards.clear_endcard_cache()


def test_get_or_build_endcard_cache_keyed_by_audio_and_fps(monkeypatch):
    """Endcards built for different body fps/audio params must not be cross-reused."""
    titlecards.clear_endcard_cache()
    builds = []

    def fake_build(_resolution, *, match_fps=None, audio_match=None, **_k):
        sig = f"{match_fps}:{audio_match and audio_match.get('sample_rate')}"
        path = f"endcard_{sig}.mp4"
        builds.append(path)
        return path

    monkeypatch.setattr(titlecards, "build_endcard_frame", fake_build)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(config, "ENDCARD_IMAGE", "")

    a = titlecards.get_or_build_endcard(
        "1280x720",
        match_fps=30.0,
        audio_match={"sample_rate": 48000, "channel_layout": "stereo"},
    )
    a2 = titlecards.get_or_build_endcard(
        "1280x720",
        match_fps=30.0,
        audio_match={"sample_rate": 48000, "channel_layout": "stereo"},
    )
    b = titlecards.get_or_build_endcard(
        "1280x720",
        match_fps=25.0,
        audio_match={"sample_rate": 44100, "channel_layout": "mono"},
    )
    assert a2 == a  # same params → cached
    assert b != a  # different params → rebuilt
    assert len(builds) == 2
    titlecards.clear_endcard_cache()


def test_resolve_card_background_title_default(monkeypatch):
    monkeypatch.setattr(config, "TITLECARD_IMAGE", "")
    path, allow_color, skip, fill_color = titlecards.resolve_card_background("title")
    assert path == utils.get_bundled_assets_root() / "assets" / "titlecard.png"
    assert allow_color is True
    assert skip is False
    assert fill_color == "black"  # missing-image fallback stays black


def test_resolve_card_background_title_color(monkeypatch):
    monkeypatch.setattr(config, "TITLECARD_IMAGE", config.CARD_IMAGE_COLOR)
    monkeypatch.setattr(config, "TITLECARD_COLOR", "#ff8800")
    path, allow_color, skip, fill_color = titlecards.resolve_card_background("title")
    assert path is None
    assert allow_color is True
    assert skip is False
    assert fill_color == "#ff8800"


def test_resolve_card_background_end_default_no_color(monkeypatch):
    monkeypatch.setattr(config, "ENDCARD_IMAGE", "")
    path, allow_color, skip, _fill = titlecards.resolve_card_background("end")
    assert path == utils.get_bundled_assets_root() / "assets" / "endcard.png"
    # Endcards keep historical behavior: render only when an image is present.
    assert allow_color is False
    assert skip is False


def test_resolve_card_background_end_none_skips(monkeypatch):
    monkeypatch.setattr(config, "ENDCARD_IMAGE", config.CARD_IMAGE_NONE)
    path, _allow_color, skip, _fill = titlecards.resolve_card_background("end")
    assert path is None
    assert skip is True


def test_resolve_card_background_end_color(monkeypatch):
    monkeypatch.setattr(config, "ENDCARD_IMAGE", config.CARD_IMAGE_COLOR)
    monkeypatch.setattr(config, "ENDCARD_COLOR", "#123456")
    path, allow_color, skip, fill_color = titlecards.resolve_card_background("end")
    assert path is None
    assert allow_color is True
    assert skip is False
    assert fill_color == "#123456"


def test_resolve_card_background_upload_existing(monkeypatch, tmp_path):
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    images = tmp_path / config.TITLECARD_IMAGES_DIRNAME
    images.mkdir()
    (images / "mycard.png").write_bytes(b"x")
    monkeypatch.setattr(config, "TITLECARD_IMAGE", "mycard.png")
    path, allow_color, skip, _fill = titlecards.resolve_card_background("title")
    assert path == images / "mycard.png"
    assert allow_color is True
    assert skip is False


def test_resolve_card_background_upload_missing_falls_back(monkeypatch, tmp_path):
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(config, "TITLECARD_IMAGE", "ghost.png")
    path, _allow_color, skip, _fill = titlecards.resolve_card_background("title")
    assert path == utils.get_bundled_assets_root() / "assets" / "titlecard.png"
    assert skip is False


def test_resolve_card_background_rejects_traversal(monkeypatch, tmp_path):
    """A '../' value must fall back to the default, not resolve outside the pool."""
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    # Plant a real file one level above the pool that a traversal value targets.
    (tmp_path / "outside.png").write_bytes(b"x")
    monkeypatch.setattr(config, "TITLECARD_IMAGE", "../outside.png")
    path, _allow_color, skip, _fill = titlecards.resolve_card_background("title")
    assert path == utils.get_bundled_assets_root() / "assets" / "titlecard.png"
    assert skip is False


def test_build_titlecard_frame_uses_configured_solid_color(monkeypatch, make_clip):
    """An explicit solid-color titlecard fills with the configured color."""
    clip = make_clip(desc="Colored")
    monkeypatch.setattr(config, "TITLECARD_IMAGE", config.CARD_IMAGE_COLOR)
    monkeypatch.setattr(config, "TITLECARD_COLOR", "#ff8800")

    commands = []
    monkeypatch.setattr(
        video,
        "run_ffmpeg_process",
        lambda cmd, **_k: (
            commands.append(cmd)
            or subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")
        ),
    )
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    path = titlecards.build_titlecard_frame(clip, "1280x720")
    assert path is not None
    joined = " ".join(commands[0])
    # #rrggbb is converted to ffmpeg's 0xRRGGBB.
    assert "color=c=0xff8800:s=1280x720" in joined
    assert "drawtext=text='Colored'" in joined


def test_resolve_titlecard_images_bakes_color_into_identity(monkeypatch):
    import pipeline

    monkeypatch.setattr(
        pipeline.config, "TITLECARD_IMAGE", pipeline.config.CARD_IMAGE_COLOR
    )
    monkeypatch.setattr(pipeline.config, "TITLECARD_COLOR", "#ff0000")
    monkeypatch.setattr(pipeline.config, "ENDCARD_IMAGE", "")
    title, end = pipeline._resolve_titlecard_images(True)
    assert title == pipeline.config.CARD_IMAGE_COLOR + "#ff0000"
    assert end == ""


def test_get_or_build_endcard_cache_keyed_by_selection(monkeypatch):
    titlecards.clear_endcard_cache()
    builds = []

    def fake_build(_resolution, *, cancel_flag=None, card_duration_seconds=None, **_k):
        path = f"endcard_{config.ENDCARD_IMAGE or 'default'}.mp4"
        builds.append(path)
        return path

    monkeypatch.setattr(titlecards, "build_endcard_frame", fake_build)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)

    monkeypatch.setattr(config, "ENDCARD_IMAGE", "")
    first = titlecards.get_or_build_endcard("1280x720")
    again = titlecards.get_or_build_endcard("1280x720")  # cached, no rebuild
    monkeypatch.setattr(config, "ENDCARD_IMAGE", "custom.png")
    second = titlecards.get_or_build_endcard("1280x720")  # new key, rebuild

    assert first == "endcard_default.mp4"
    assert again == first
    assert second == "endcard_custom.png.mp4"
    assert builds == ["endcard_default.mp4", "endcard_custom.png.mp4"]
    titlecards.clear_endcard_cache()


def test_resolve_titlecard_images(monkeypatch, tmp_path):
    import pipeline

    # Uploads must exist on disk to be recorded by their filename.
    monkeypatch.setattr(pipeline.config, "OUTPUT_DIR", str(tmp_path))
    images = tmp_path / pipeline.config.TITLECARD_IMAGES_DIRNAME
    images.mkdir()
    (images / "a.png").write_bytes(b"x")
    (images / "b.png").write_bytes(b"x")
    monkeypatch.setattr(pipeline.config, "TITLECARD_IMAGE", "a.png")
    monkeypatch.setattr(pipeline.config, "ENDCARD_IMAGE", "b.png")
    assert pipeline._resolve_titlecard_images(True) == ("a.png", "b.png")
    assert pipeline._resolve_titlecard_images(False) == ("", "")


def test_resolve_titlecard_images_missing_upload_collapses_to_default(
    monkeypatch, tmp_path
):
    """A selected upload missing on disk records the default identity (""), so a
    clip rendered with the silent fallback regenerates once the file appears —
    rather than cache-matching on a filename it was never rendered with."""
    import pipeline

    monkeypatch.setattr(pipeline.config, "OUTPUT_DIR", str(tmp_path))
    monkeypatch.setattr(pipeline.config, "TITLECARD_IMAGE", "ghost.png")
    monkeypatch.setattr(pipeline.config, "ENDCARD_IMAGE", "")
    title, _end = pipeline._resolve_titlecard_images(True)
    assert title == ""  # not "ghost.png"

    # Once the file appears, the identity changes -> cache miss -> regenerate.
    images = tmp_path / pipeline.config.TITLECARD_IMAGES_DIRNAME
    images.mkdir()
    (images / "ghost.png").write_bytes(b"x")
    title2, _ = pipeline._resolve_titlecard_images(True)
    assert title2 == "ghost.png"


def test_get_or_build_endcard_cache_keyed_by_color(monkeypatch):
    titlecards.clear_endcard_cache()
    builds = []

    def fake_build(_resolution, *, cancel_flag=None, card_duration_seconds=None, **_k):
        path = f"endcard_{config.ENDCARD_COLOR}.mp4"
        builds.append(path)
        return path

    monkeypatch.setattr(titlecards, "build_endcard_frame", fake_build)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(config, "ENDCARD_IMAGE", config.CARD_IMAGE_COLOR)

    monkeypatch.setattr(config, "ENDCARD_COLOR", "#111111")
    first = titlecards.get_or_build_endcard("1280x720")
    monkeypatch.setattr(config, "ENDCARD_COLOR", "#222222")
    second = titlecards.get_or_build_endcard("1280x720")

    assert first == "endcard_#111111.mp4"
    assert second == "endcard_#222222.mp4"
    assert len(builds) == 2
    titlecards.clear_endcard_cache()


def test_card_encode_uses_fast_preset(monkeypatch, make_clip):
    """Card generation encodes with the configured fast preset + CRF."""
    clip = make_clip(desc="Fast")
    monkeypatch.setattr(config, "TITLECARD_IMAGE", "")
    monkeypatch.setattr(config, "TITLECARD_ENCODE_PRESET", "veryfast")
    monkeypatch.setattr(config, "TITLECARD_ENCODE_CRF", 20)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)

    commands = []
    monkeypatch.setattr(
        video,
        "run_ffmpeg_process",
        lambda cmd, **_k: (
            commands.append(cmd)
            or subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")
        ),
    )
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    path = titlecards.build_titlecard_frame(clip, "1280x720")
    assert path is not None
    joined = " ".join(commands[0])
    assert "-preset veryfast" in joined
    assert "-crf 20" in joined


def test_wrap_reencode_uses_fast_preset(monkeypatch, make_clip):
    """The clip-body wrap re-encode honors the fast preset + CRF."""
    clip = make_clip()
    monkeypatch.setattr(titlecards.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(titlecards.config, "TITLECARD_ENCODE_PRESET", "veryfast")
    monkeypatch.setattr(titlecards.config, "TITLECARD_ENCODE_CRF", 20)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)
    monkeypatch.setattr(
        video,
        "probe_video_properties",
        lambda _p: {
            "width": 1280,
            "height": 720,
            "video_codec": "h264",
            "audio_tracks": [
                {
                    "index": 0,
                    "codec": "aac",
                    "channels": 2,
                    "sample_rate": 48000,
                    "channel_layout": "stereo",
                }
            ],
            "fps": 30.0,
            "duration": 12.0,
            "nb_frames": 360,
        },
    )
    monkeypatch.setattr(
        titlecards, "build_titlecard_frame", lambda *_a, **_k: "titlecard.mp4"
    )
    monkeypatch.setattr(
        titlecards, "get_or_build_endcard", lambda *_a, **_k: "endcard.mp4"
    )
    monkeypatch.setattr(video, "verify_output_file", lambda *_a, **_k: True)

    commands = []
    monkeypatch.setattr(
        video,
        "run_ffmpeg_process",
        lambda cmd, **_k: (
            commands.append(cmd)
            or subprocess.CompletedProcess(args=cmd, returncode=0, stderr="")
        ),
    )
    monkeypatch.setattr(titlecards.os, "replace", lambda src, dst: None)

    ok, cards_applied = titlecards.wrap_clip_with_cards(clip, "clip.mp4")
    assert ok is True
    assert cards_applied is True
    joined = " ".join(commands[0])
    assert "-preset veryfast" in joined
    assert "-crf 20" in joined
    # Still a single encode that preserves audio.
    assert "-c:a aac" in joined


def test_pipeline_wraps_clip_without_forcing_source_resolution(monkeypatch, make_clip):
    """Pipeline lets wrap_clip_with_cards probe each generated clip itself.

    Previously the pipeline probed the first source video once and forced that
    resolution onto every wrap, which broke multi-video clips cut from a part
    with a different resolution. Now the pipeline does no source probe and wrap
    is called with resolution unset so it uses the actual clip's dimensions.
    """
    import pipeline

    clip = make_clip(value="00:10-00:20")
    clip["times"] = [("00:10", "00:20"), ("00:30", "00:40")]
    clip["severity"] = ""

    monkeypatch.setattr(pipeline.config, "TITLECARDS_ENABLED", True)
    monkeypatch.setattr(pipeline.config, "REENCODING", False)
    monkeypatch.setattr(pipeline.config, "DEBUGGING", False)

    probe_calls = []

    def fake_probe(path):
        probe_calls.append(path)
        return {
            "width": 1280,
            "height": 720,
            "video_codec": "h264",
            "audio_tracks": [
                {
                    "index": 0,
                    "codec": "aac",
                    "channels": 2,
                    "sample_rate": 48000,
                    "channel_layout": "stereo",
                }
            ],
            "fps": 30.0,
            "duration": 60.0,
            "nb_frames": 1800,
        }

    monkeypatch.setattr(pipeline.video, "probe_video_properties", fake_probe)
    monkeypatch.setattr(pipeline.video, "run_ffmpeg", lambda **_k: True)

    unique_names = iter(["out1.mp4", "out2.mp4"])
    monkeypatch.setattr(
        pipeline.files, "get_unique_filename", lambda *_a, **_k: next(unique_names)
    )

    wrap_calls = []

    def fake_wrap(_clip, out_name, resolution=None, **_kwargs):
        wrap_calls.append((out_name, resolution))
        return (True, True)

    monkeypatch.setattr(pipeline.titlecards, "wrap_clip_with_cards", fake_wrap)

    generated, _paths, _ = pipeline._process_single_clip_segments(
        clip, "source.mp4", output_format="clip"
    )

    assert generated == 2
    # The pipeline no longer probes the source; each clip's resolution is
    # determined by wrap_clip_with_cards itself (resolution left as None).
    assert probe_calls == []
    assert wrap_calls == [
        ("out1.mp4", None),
        ("out2.mp4", None),
    ]


def test_build_titlecard_frame_validates_before_creating_a_temp_file(
    monkeypatch, make_clip
):
    def boom(*_args, **_kwargs):
        raise AssertionError("temp file created before validation")

    monkeypatch.setattr(titlecards.tempfile, "NamedTemporaryFile", boom)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)

    assert titlecards.build_titlecard_frame(make_clip(), "1280") is None


def test_build_titlecard_frame_removes_card_when_verify_fails(monkeypatch, make_clip):
    seen = {}

    def fake_verify(path, *_args, **_kwargs):
        seen["path"] = path
        return False

    monkeypatch.setattr(
        video,
        "run_ffmpeg_process",
        lambda cmd, **_k: subprocess.CompletedProcess(
            args=cmd, returncode=0, stderr=""
        ),
    )
    monkeypatch.setattr(video, "verify_output_file", fake_verify)
    monkeypatch.setattr(titlecards.Path, "is_file", lambda self: True)

    assert titlecards.build_titlecard_frame(make_clip(), "1280x720") is None
    assert not os.path.exists(seen["path"])


def test_card_font_prefers_a_fontfile_over_fontconfig(monkeypatch, tmp_path):
    font = tmp_path / "a:b" / "Mono.ttf"
    font.parent.mkdir()
    font.write_bytes(b"\0")
    monkeypatch.setattr(titlecards, "_CARD_FONT_PATHS", (str(font),))
    titlecards._card_font_option.cache_clear()
    try:
        option = titlecards._card_font_option()
        assert option == f"fontfile='{str(font).replace(':', chr(92) + ':')}'"
        assert f":{option}:fontcolor" in titlecards._build_drawtext_filter("x")
    finally:
        titlecards._card_font_option.cache_clear()


def test_card_font_falls_back_to_fontconfig_monospace(monkeypatch):
    monkeypatch.setattr(titlecards, "_CARD_FONT_PATHS", ("/nonexistent/Mono.ttf",))
    titlecards._card_font_option.cache_clear()
    try:
        assert titlecards._card_font_option() == "font=monospace"
        assert ":font=monospace:" in titlecards._build_drawtext_filter("x")
    finally:
        titlecards._card_font_option.cache_clear()


def test_get_or_build_endcard_builds_once_under_parallel_workers(monkeypatch, tmp_path):
    """Four callers reach the flight lock while one build is held; one build wins."""
    import threading

    from _concurrency import WAIT, CountingLock, OneLockDict, join_all, start_threads

    titlecards.clear_endcard_cache()
    flight = CountingLock()
    monkeypatch.setattr(titlecards, "_endcard_flights", OneLockDict(flight))
    calls = []
    entered = threading.Event()
    release = threading.Event()

    def held_build(resolution, **_kwargs):
        calls.append(resolution)
        entered.set()
        assert release.wait(WAIT), "build never released"
        card = tmp_path / f"endcard-{len(calls)}.mp4"
        card.write_bytes(b"\0")
        return str(card)

    monkeypatch.setattr(titlecards, "build_endcard_frame", held_build)
    threads, results, errors = start_threads(
        lambda: titlecards.get_or_build_endcard("1280x720"), 4
    )
    try:
        assert entered.wait(WAIT), "no caller started a build"
        assert flight.wait_attempts(4), (
            f"only {flight.attempts} callers reached the lock"
        )
    finally:
        release.set()
        join_all(threads)
        titlecards.clear_endcard_cache()
    assert errors == []
    assert len(calls) == 1
    assert len(results) == 4
    assert len(set(results)) == 1 and results[0]


def test_pooled_wrap_of_large_frames_caps_encoder_threads(monkeypatch):
    """A 4K wrap inside the clip pool takes its share of cores; cards never do."""
    import video

    monkeypatch.setattr(video.os, "cpu_count", lambda: 12)
    assert "-threads" not in titlecards._x264_video_args(3840 * 2160)
    with video.encode_pool(4):
        assert titlecards._x264_video_args(3840 * 2160)[-2:] == ["-threads", "5"]
        assert "-threads" not in titlecards._x264_video_args(1920 * 1080)
        assert "-threads" not in titlecards._x264_video_args()


def test_drawtext_escapes_an_apostrophe_for_both_parsers():
    # The filtergraph and drawtext each unquote once; a single escape ate the options.
    assert titlecards._escape_drawtext("Can't") == "Can'\\\\\\''t"
