"""Canned ffmpeg output in the shape ``video._read_container`` parses."""

import subprocess


def fake_probe(
    *,
    codec: str = "h264",
    size: str = "1920x1080",
    pix_fmt: str = "yuv420p",
    tbr: str = "",
    tbn: str = "15360",
    duration: str = "N/A",
    start: str = "",
    audio: tuple[dict[str, str], ...] = (),
) -> subprocess.CompletedProcess:
    """One finished probe; each *audio* dict holds ``codec``/``layout``/``rate``/tags."""
    rate = f", {tbr} fps, {tbr} tbr" if tbr else ""
    log = [
        "Input #0, mov,mp4,m4a,3gp,3g2,mj2, from 'clip.mp4':",
        f"  Duration: {duration}{f', start: {start}' if start else ''}, bitrate: N/A",
        f"  Stream #0:0(und): Video: {codec} (High), {pix_fmt}(tv), {size}{rate}, {tbn} tbn",
    ]
    for index, track in enumerate(audio, start=1):
        tags = dict(track)
        language = f"({tags.pop('language')})" if "language" in tags else ""
        parts = [
            tags.pop("codec", "aac"),
            f"{tags.pop('rate', '48000')} Hz",
            tags.pop("layout", "stereo"),
            "fltp",
        ]
        log += [f"  Stream #0:{index}{language}: Audio: {', '.join(parts)}"]
        log += ["    Metadata:", *(f"      {k:<16}: {v}" for k, v in tags.items())]
    log += ["At least one output file must be specified", ""]
    return subprocess.CompletedProcess([], 1, b"", "\n".join(log).encode())
