"""Canned ffmpeg output in the shape ``video._read_container`` parses."""

import subprocess


def fake_probe(
    *,
    codec: str = "h264",
    size: str = "1920x1080",
    pix_fmt: str = "yuv420p",
    tbr: str = "",
    tb: str = "1/15360",
    duration: str = "N/A",
    start: str = "",
    audio: tuple[dict[str, str], ...] = (),
) -> subprocess.CompletedProcess:
    """One finished probe; each *audio* dict holds ``codec``/``layout``/``rate``/tags."""
    rate = f", {tbr} fps, {tbr} tbr" if tbr else ""
    log = [
        "Input #0, mov,mp4,m4a,3gp,3g2,mj2, from 'clip.mp4':",
        f"  Duration: {duration}{f', start: {start}' if start else ''}, bitrate: N/A",
        f"  Stream #0:0(und): Video: {codec} (High), {pix_fmt}(tv), {size}{rate}, 15360 tbn",
    ]
    out = [
        "#software: Lavf63.16.100",
        f"#tb 0: {tb}",
        "#media_type 0: video",
        f"#codec_id 0: {codec}",
        f"#dimensions 0: {size}",
    ]
    sections = ["[STREAM]"]
    for index, track in enumerate(audio, start=1):
        fields = dict(track)
        out += [
            f"#tb {index}: 1/48000",
            f"#media_type {index}: audio",
            f"#codec_id {index}: {fields.pop('codec', 'aac')}",
            f"#sample_rate {index}: {fields.pop('rate', '48000')}",
            f"#channel_layout_name {index}: {fields.pop('layout', 'stereo')}",
        ]
        sections += ["[STREAM]", *(f"{key}={value}" for key, value in fields.items())]
    stdout = "\n".join([*out, ";FFMETADATA1", *sections, ""])
    stderr = "\n".join([*log, "Stream mapping:", ""])
    return subprocess.CompletedProcess([], 0, stdout.encode(), stderr.encode())
