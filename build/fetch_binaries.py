#!/usr/bin/env python3
"""Fetch the pinned ffmpeg, llama.cpp and model files for the desktop bundle.

Run with `uv run build/fetch_binaries.py` (stdlib-only on purpose: CI runs it
before the project venv matters, and it must never pull dependencies). It
downloads the pinned archives for the host platform, verifies each archive's
SHA256 against PINS below, extracts the tools into
build/vendor/<platform>/bin/, and verifies the extracted binaries' SHA256 too.
It also fetches the pinned PP-OCR detection, angle and recognition models (OCR_MODEL_PINS,
platform-independent) into build/vendor/ocr/ and the speaker-embedding model
(SPEAKER_MODEL_PINS) into build/vendor/speakers/ so the frozen bundle never
downloads a model at runtime. The extracted-file hashes double as the
idempotency check: when the files are already present and hash-clean the
script exits without downloading. clipgen.spec refuses to build if any of
these files are missing.

Provenance (THIRD-PARTY-LICENSES cites this block):
  macos-arm64: Martin Riedl's FFmpeg build server, https://ffmpeg.martin-riedl.de
    Build 1795207104_9.1 — FFmpeg 9.1 release, GPLv3 build
    (--enable-gpl --enable-version3, with libx264/libvpx/libwebp/libfreetype;
    VideoToolbox enabled by default on macOS). Permanent per-build URLs.
    --repin cannot match these (no platform token in the filename); edit by
    hand against the provider's published <url>.sha256.
  windows-x64: Gyan Doshi's builds, https://www.gyan.dev/ffmpeg/builds/
    Package ffmpeg-9.1-essentials_build.zip — FFmpeg 9.1 release, GPLv3
    build (--enable-gpl --enable-version3, with libx264/libvpx/libwebp/
    libfreetype). Fetched from his GitHub mirror,
    https://github.com/GyanD/codexffmpeg/releases, which carries the same
    archive (identical SHA256) and keeps every release. gyan.dev itself
    keeps only the two newest and was down (HTTP 503) for the v0.19.1 tag
    build. Pin a version tag there, never a dated git build. (The
    earlier BtbN autobuild pin was dropped because BtbN prunes dated tags
    after ~2 weeks and any edit here rotates the CI cache key.)

  llama.cpp (both platforms): ggml-org/llama.cpp GitHub release b13368
    (stable tag v1.2.0, MIT),
    https://github.com/ggml-org/llama.cpp/releases/tag/b13368 — the build
    the router-mode checks ran against. Assets:
    llama-b13368-bin-macos-arm64.tar.gz (llama-server + its dylib closure,
    Metal + CPU backends) and llama-b13368-bin-win-vulkan-x64.zip
    (llama-server.exe + DLLs; Vulkan for vendor-agnostic GPU, with the
    ggml-cpu-* per-arch DLLs as the no-Vulkan fallback llama.cpp picks at
    runtime; ggml-vulkan.dll contains Shaderc, which compiles shaders on
    first use). Release assets are permanent; member hashes were computed from
    the archives at pin time.

  Speaker model: WeSpeaker CAM++ (VoxCeleb, large-margin fine-tune), the
    sherpa-onnx ONNX export, Apache-2.0, 29 MB. Pinned to a commit of the
    sherpa-onnx maintainer's Hugging Face mirror
    (csukuangfj/speaker-embedding-models), whose LFS sha256 equals the pin.
    The sherpa-onnx `speaker-recongition-models` GitHub release (sic) is not
    a usable pin: its assets were re-uploaded in place on 2026-11-19 under
    the same URLs. That re-export changes embeddings, and CLUSTER_THRESHOLD
    in speakers.py was tuned on this file, so moving to it needs a retune.
    speakers.py computes its own fbank and reads the model's metadata, so a
    re-pin only needs a 16 kHz wespeaker/3d-speaker export.

Updating the pins: `uv run build/fetch_binaries.py --repin <new-url>` finds
the entry the URL replaces (same host, same platform), downloads it, checks
the archive against the provider's published `<url>.sha256` when one exists,
re-hashes the members the old entry pinned, and rewrites the entry in place.
`--check-urls` probes every pinned URL (the weekly pin-health workflow runs
it). The full procedure — provenance notes, THIRD-PARTY-LICENSES, CI
dispatch, launching the frozen app — is agents/skills/bump-pins/SKILL.md.
"""

import argparse
import hashlib
import platform
import re
import sys
import tarfile
import tempfile
import urllib.error
import urllib.request
import zipfile
from pathlib import Path
from urllib.parse import urlsplit

PINS: dict[str, list[dict]] = {
    "macos-arm64": [
        {
            "url": "https://ffmpeg.martin-riedl.de/download/macos/arm64/1795207104_9.1/ffmpeg.zip",
            "sha256": "1f66e9a690a7f1c9e60b012379f8869c11818d1797f45b21dbb2f2564ba61ae1",
            "members": {
                "ffmpeg": {
                    "target": "ffmpeg",
                    "sha256": "bc18dd239c4e699e080f0d92d3707004a160da54e12f8d4946e4145080143d40",
                },
            },
        },
        {
            "url": "https://github.com/ggml-org/llama.cpp/releases/download/b13368/llama-b13368-bin-macos-arm64.tar.gz",
            "sha256": "615d610946ca893197d29d6fe4fced29db4a65aafc06c6883617902cdf8b066c",
            "members": {
                "llama-b13368/llama-server": {
                    "target": "llama-server",
                    "sha256": "b98ac18a32c1f421253cdf26b304884469a9f40f585d1bab8579544ca3a3108f",
                },
                "llama-b13368/libllama-server-impl.dylib": {
                    "target": "libllama-server-impl.dylib",
                    "sha256": "50d6e823b7ae097e5450af56492e4acd3b1d2d20587f46446c6e16138c1828fe",
                },
                "llama-b13368/libllama-common.1.2.0.dylib": {
                    "target": "libllama-common.1.dylib",
                    "sha256": "bd9ecca8fa3424c5647d88268cb61c9bcb4fc08c27a151db32021bd867e404d2",
                },
                "llama-b13368/libmtmd.1.2.0.dylib": {
                    "target": "libmtmd.1.dylib",
                    "sha256": "52736e36dab47c4607a61b21b19f6988e41228c4491f6f995d4c968b1269caac",
                },
                "llama-b13368/libllama.1.2.0.dylib": {
                    "target": "libllama.1.dylib",
                    "sha256": "0c655b4411957e794542ff92b580046b1a4f5b2882341e685faf1cd6f51b8593",
                },
                "llama-b13368/libggml.1.3.0.dylib": {
                    "target": "libggml.1.dylib",
                    "sha256": "ebac3289a44b9b2cb882515a84145490b7b6457c1a668bdaaae4a5d7621faf3a",
                },
                "llama-b13368/libggml-cpu.1.3.0.dylib": {
                    "target": "libggml-cpu.1.dylib",
                    "sha256": "0259378bd71db757e0bbfdeb77f001c4c223ab7a4d1e9ad452fef159acd31425",
                },
                "llama-b13368/libggml-blas.1.3.0.dylib": {
                    "target": "libggml-blas.1.dylib",
                    "sha256": "9efcc513016dfb65996c12e273a3b1b601b1de63d9bfe42f882c24a605efbeca",
                },
                "llama-b13368/libggml-metal.1.3.0.dylib": {
                    "target": "libggml-metal.1.dylib",
                    "sha256": "e2e64c1d09a40fdfaf1eec0f8dc48204baeb338aff1c53c3de227e9dd6605562",
                },
                "llama-b13368/libggml-rpc.1.3.0.dylib": {
                    "target": "libggml-rpc.1.dylib",
                    "sha256": "36e2ea47816ee35d75dd6c0b0833f9cfac814a4570c9876ff4bef3140a744a0e",
                },
                "llama-b13368/libggml-base.1.3.0.dylib": {
                    "target": "libggml-base.1.dylib",
                    "sha256": "fc190dcb463397b2c4625e10d85c11bfe17a62a628101861bb4bf96e2a5ee095",
                },
            },
        },
    ],
    "windows-x64": [
        {
            "url": "https://github.com/GyanD/codexffmpeg/releases/download/9.1/ffmpeg-9.1-essentials_build.zip",
            "sha256": "b9bbbb3acece000cbeec994f856649354e52c773807841e78908374b24d658fd",
            "members": {
                "ffmpeg-9.1-essentials_build/bin/ffmpeg.exe": {
                    "target": "ffmpeg.exe",
                    "sha256": "ed8f66cb877087a96f5bbb40a2944f0e764f2ad8870d5cb647360d912e62bc07",
                },
            },
        },
        {
            "url": "https://github.com/ggml-org/llama.cpp/releases/download/b13368/llama-b13368-bin-win-vulkan-x64.zip",
            "sha256": "77549767d85ad0fa04d8c5823394baad7b24ee032e2f444b065c65d51e125a07",
            "members": {
                "ggml-base.dll": {
                    "target": "ggml-base.dll",
                    "sha256": "71ece3f497486a5cd3c08893039b0ae44a8eae3833c157b7ef55e475ba3892c1",
                },
                "ggml-cpu-alderlake.dll": {
                    "target": "ggml-cpu-alderlake.dll",
                    "sha256": "3bcf7f7d7f01101e189cbb5758fc33ac9e0f3241d6f9134c1ee792b47077cf90",
                },
                "ggml-cpu-cannonlake.dll": {
                    "target": "ggml-cpu-cannonlake.dll",
                    "sha256": "f9fb5c4033e0655cf11586cba2d3d0100592260e96fcb7351b20ac14fa837537",
                },
                "ggml-cpu-cascadelake.dll": {
                    "target": "ggml-cpu-cascadelake.dll",
                    "sha256": "cbf18d2dd1f2a394c1351ae9ecaeb2b0ccf62592c7120d94b697acd9104b5c64",
                },
                "ggml-cpu-cooperlake.dll": {
                    "target": "ggml-cpu-cooperlake.dll",
                    "sha256": "f8e5d7440010aa6ebe6d0d0fcee4e3c0b53d6c395ce1c6c25227fff769a893fd",
                },
                "ggml-cpu-haswell.dll": {
                    "target": "ggml-cpu-haswell.dll",
                    "sha256": "f172cffa8600ade4d46d8c0ea403c5f3159b48d589202cfb058a6befd2355c77",
                },
                "ggml-cpu-icelake.dll": {
                    "target": "ggml-cpu-icelake.dll",
                    "sha256": "cdad66b5ed5ad8ad16e63f5a77eda192029dac2b1e9808e0810aba174531aadb",
                },
                "ggml-cpu-ivybridge.dll": {
                    "target": "ggml-cpu-ivybridge.dll",
                    "sha256": "2192762a2ddf644c67635d2916422be1488a19d84e6de20bc9b142e59d3aeb90",
                },
                "ggml-cpu-piledriver.dll": {
                    "target": "ggml-cpu-piledriver.dll",
                    "sha256": "10c72c810179201b4a6f801a37593f724580f833cde7be6c827bd50df1edb479",
                },
                "ggml-cpu-sandybridge.dll": {
                    "target": "ggml-cpu-sandybridge.dll",
                    "sha256": "7fd77da17d81509ede9978177f95d8590e3157bb9d2fb00ae7f71b38a3614ec0",
                },
                "ggml-cpu-sapphirerapids.dll": {
                    "target": "ggml-cpu-sapphirerapids.dll",
                    "sha256": "0c736ece3cd7d1c9b53d41a0caa2d8beee5d6ab927582585e3439f1a5caa6c3c",
                },
                "ggml-cpu-skylakex.dll": {
                    "target": "ggml-cpu-skylakex.dll",
                    "sha256": "d71160cdb034b017c238b352cbbbbe6750d7a9358245183e608ff55df2c843e5",
                },
                "ggml-cpu-sse42.dll": {
                    "target": "ggml-cpu-sse42.dll",
                    "sha256": "4b80a936290ef3a493569c122ae7b0751cb56fd721640c9d70592a9f83a771d8",
                },
                "ggml-cpu-x64.dll": {
                    "target": "ggml-cpu-x64.dll",
                    "sha256": "d23cd00a3fe8eed14f99b91a73187f2d1e900d0ddfb8673780159d14e223d416",
                },
                "ggml-cpu-zen4.dll": {
                    "target": "ggml-cpu-zen4.dll",
                    "sha256": "e72f464e72aa0f2ceb876bbc33efab741e7de67a62c02fb94160cac5653f5eaf",
                },
                "ggml-rpc.dll": {
                    "target": "ggml-rpc.dll",
                    "sha256": "34ab7d24aaa15eadd571c1568052a1dce35f35bab84b8faece53d17361bdb75c",
                },
                "ggml-vulkan.dll": {
                    "target": "ggml-vulkan.dll",
                    "sha256": "9eed4cc83f20c1d04f8085b8a2fb0aa6f33ab3eec24de43b8a4f1efbacbdc3fd",
                },
                "ggml.dll": {
                    "target": "ggml.dll",
                    "sha256": "7e929a23a5c800668d81862aad853286cf23c828651bf8adfef38567c85fd3d7",
                },
                "libomp.dll": {
                    "target": "libomp.dll",
                    "sha256": "1e4222f195d84e7355109d778e751dfe3c085e42c947f7fe3d7853181329dd40",
                },
                "llama-common.dll": {
                    "target": "llama-common.dll",
                    "sha256": "953a9c36db72f4edc162a728ef9cb9b02da7d85bbb0d1b0eaeb031a552361ebb",
                },
                "llama-server-impl.dll": {
                    "target": "llama-server-impl.dll",
                    "sha256": "31923b72b5b436294df62dc2804ece4bbffc30228166bc0cad6b9e3f63b6703c",
                },
                "llama-server.exe": {
                    "target": "llama-server.exe",
                    "sha256": "489ac235aecb3e3778bc2d42dec27d9eb06079cffbd9471a3d20dc97dd68fae2",
                },
                "llama.dll": {
                    "target": "llama.dll",
                    "sha256": "626c7a7d36af55e49eafafa7027006d3acce3514330be559d9c49376d7251d8e",
                },
                "mtmd.dll": {
                    "target": "mtmd.dll",
                    "sha256": "987ae9aba8773228d4c0043a60f0ffff833693fc9e2c0fd6268f4f2058119ca2",
                },
            },
        },
    ],
}

# Vendored PP-OCR models (ONNX exports from RapidOCR's model tree); see bump-pins/SKILL.md.
# Target names match screenspace_ocr._vendored_model.
OCR_MODEL_PINS: list[dict] = [
    {
        "url": "https://www.modelscope.cn/models/RapidAI/RapidOCR/resolve/v3.9.2/onnx/PP-OCRv6/det/PP-OCRv6_det_small.onnx",
        "sha256": "090f04abcd9d9a7498bc4ebf677e4cb9bdce1fe4197ddb7e529f1ef44e1ff94f",
        "target": "det.onnx",
    },
    {
        "url": "https://www.modelscope.cn/models/RapidAI/RapidOCR/resolve/v3.9.2/onnx/PP-OCRv4/cls/ch_ppocr_mobile_v2.0_cls_mobile.onnx",
        "sha256": "e47acedf663230f8863ff1ab0e64dd2d82b838fceb5957146dab185a89d6215c",
        "target": "cls.onnx",
    },
    {
        "url": "https://www.modelscope.cn/models/RapidAI/RapidOCR/resolve/v3.9.2/onnx/PP-OCRv6/rec/PP-OCRv6_rec_small.onnx",
        "sha256": "6f327246b50388f3c176ae304bd95767ea6dc0c9ae92153ef8cbe210b3c14884",
        "target": "default_rec.onnx",
    },
    {
        "url": "https://www.modelscope.cn/models/RapidAI/RapidOCR/resolve/v3.9.2/onnx/PP-OCRv5/rec/latin_PP-OCRv5_rec_mobile.onnx",
        "sha256": "b20bd37c168a570f583afbc8cd7925603890efbcdc000a59e22c269d160b5f5a",
        "target": "latin_rec.onnx",
    },
    {
        "url": "https://www.modelscope.cn/models/RapidAI/RapidOCR/resolve/v3.9.2/onnx/PP-OCRv4/rec/japan_PP-OCRv4_rec_mobile.onnx",
        "sha256": "e1075a67dba758ecfc7ebc78a10ae61c95ac8fb66a9c86fab5541e33f085cb7a",
        "target": "japan_rec.onnx",
    },
    {
        "url": "https://www.modelscope.cn/models/RapidAI/RapidOCR/resolve/v3.9.2/onnx/PP-OCRv5/rec/korean_PP-OCRv5_rec_mobile.onnx",
        "sha256": "cd6e2ea50f6943ca7271eb8c56a877a5a90720b7047fe9c41a2e541a25773c9b",
        "target": "korean_rec.onnx",
    },
]

# Vendored speaker-embedding model; target name matches speakers.MODEL_FILENAME.
SPEAKER_MODEL_PINS: list[dict] = [
    {
        "url": "https://huggingface.co/csukuangfj/speaker-embedding-models/resolve/0743f301363dec56491a490f6d6cbc9d67f9a3bf/wespeaker_en_voxceleb_CAM%2B%2B_LM.onnx",
        "sha256": "e197af7e9d473030cf486b3124149a19bf37014d0e4485e4c70c483b0ec10cb2",
        "target": "speaker_embed.onnx",
    },
]

_CHUNK = 1024 * 1024
_USER_AGENT = "clipgen-fetch-binaries"


def _request(
    url: str, method: str = "GET", headers: dict[str, str] | None = None
) -> urllib.request.Request:
    # martin-riedl.de returns 403 to urllib's default Python-urllib/3.x agent.
    return urllib.request.Request(
        url, method=method, headers={"User-Agent": _USER_AGENT, **(headers or {})}
    )


def host_platform() -> str:
    """Map the host to a PINS key, refusing hosts with no pinned build."""
    if sys.platform == "darwin":
        if platform.machine() != "arm64":
            raise SystemExit(
                "fetch_binaries: no pinned ffmpeg build for macOS "
                f"{platform.machine()} — only arm64 is pinned."
            )
        return "macos-arm64"
    if sys.platform == "win32":
        return "windows-x64"
    raise SystemExit(
        f"fetch_binaries: no pinned ffmpeg build for {sys.platform}. The "
        "desktop bundle is only built for macOS and Windows."
    )


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        while chunk := handle.read(_CHUNK):
            digest.update(chunk)
    return digest.hexdigest()


def vendor_up_to_date(vendor_bin: Path, archives: list[dict]) -> bool:
    for archive in archives:
        for member in archive["members"].values():
            target = vendor_bin / member["target"]
            if not target.is_file() or file_sha256(target) != member["sha256"]:
                return False
    return True


def download_archive(url: str, expected_sha256: str, dest: Path) -> None:
    """Stream *url* to *dest*, hashing as it downloads; delete on mismatch."""
    print(f"fetch_binaries: downloading {url}")
    digest = hashlib.sha256()
    received = 0
    try:
        with (
            urllib.request.urlopen(_request(url), timeout=60) as response,
            dest.open("wb") as out,
        ):
            while chunk := response.read(_CHUNK):
                digest.update(chunk)
                out.write(chunk)
                received += len(chunk)
    except OSError as exc:
        dest.unlink(missing_ok=True)
        raise SystemExit(f"fetch_binaries: download failed for {url}: {exc}") from exc
    if digest.hexdigest() != expected_sha256:
        dest.unlink(missing_ok=True)
        raise SystemExit(
            f"fetch_binaries: SHA256 mismatch for {url}\n"
            f"  expected {expected_sha256}\n"
            f"  received {digest.hexdigest()}\n"
            "The pinned archive changed upstream. Do not bypass this check — "
            "re-verify the pin against the provider's published checksums."
        )
    print(f"fetch_binaries: verified archive ({received / 1e6:.0f} MB)")


def _open_member(bundle, member_name: str):
    """One member as a readable file object, from a zip or tar bundle."""
    if isinstance(bundle, zipfile.ZipFile):
        return bundle.open(member_name)
    handle = bundle.extractfile(member_name)
    if handle is None:
        raise SystemExit(
            f"fetch_binaries: {member_name} is not a regular file in the archive"
        )
    return handle


def _opener(archive_path: Path):
    if archive_path.name.endswith((".tar.gz", ".tgz")):
        return tarfile.open
    return zipfile.ZipFile


def extract_members(
    archive_path: Path, members: dict[str, dict], vendor_bin: Path
) -> None:
    with _opener(archive_path)(archive_path) as bundle:
        for member_name, member in members.items():
            target = vendor_bin / member["target"]
            digest = hashlib.sha256()
            with _open_member(bundle, member_name) as src, target.open("wb") as out:
                while chunk := src.read(_CHUNK):
                    digest.update(chunk)
                    out.write(chunk)
            if digest.hexdigest() != member["sha256"]:
                target.unlink(missing_ok=True)
                raise SystemExit(
                    f"fetch_binaries: SHA256 mismatch for extracted {member_name}\n"
                    f"  expected {member['sha256']}\n"
                    f"  received {digest.hexdigest()}"
                )
            if sys.platform != "win32":
                target.chmod(0o755)
            print(f"fetch_binaries: extracted {target}")


def fetch_model_pins(pins: list[dict], subdir: str) -> None:
    """Fetch pinned single-file models into build/vendor/<subdir>/."""
    vendor_dir = Path(__file__).resolve().parent / "vendor" / subdir
    stale = [
        pin
        for pin in pins
        if not (vendor_dir / pin["target"]).is_file()
        or file_sha256(vendor_dir / pin["target"]) != pin["sha256"]
    ]
    if not stale:
        print(f"fetch_binaries: {vendor_dir} is up to date, nothing to do.")
        return
    vendor_dir.mkdir(parents=True, exist_ok=True)
    for pin in stale:
        # download_archive hashes plain files too and deletes on mismatch.
        download_archive(pin["url"], pin["sha256"], vendor_dir / pin["target"])
    print(f"fetch_binaries: done — {vendor_dir} is ready.")


def all_pinned_urls() -> list[str]:
    """Every pinned URL: both platforms' archives plus the models."""
    urls = [a["url"] for archives in PINS.values() for a in archives]
    return urls + [pin["url"] for pin in OCR_MODEL_PINS + SPEAKER_MODEL_PINS]


def _probe(url: str) -> int:
    """HTTP status for *url*: HEAD, then a one-byte GET for hosts that reject HEAD."""
    status = 0
    for method, headers in (("HEAD", {}), ("GET", {"Range": "bytes=0-0"})):
        try:
            with urllib.request.urlopen(
                _request(url, method, headers), timeout=30
            ) as response:
                return 200 if response.status in (200, 206) else response.status
        except urllib.error.HTTPError as exc:
            status = exc.code
        except OSError:
            status = 0
    return status


def check_urls() -> None:
    """Probe every pinned URL; exit non-zero when any has gone away."""
    urls = all_pinned_urls()
    gone = []
    for url in urls:
        status = _probe(url)
        print(f"fetch_binaries: {status or 'ERR':>3}  {url}")
        if status != 200:
            gone.append(url)
    if gone:
        raise SystemExit(
            f"fetch_binaries: {len(gone)} of {len(urls)} pinned URLs unreachable:\n  "
            + "\n  ".join(gone)
        )
    print(f"fetch_binaries: all {len(urls)} pinned URLs reachable.")


def published_sha256(url: str) -> str | None:
    """The provider's `<url>.sha256` digest, or None when it publishes none."""
    try:
        with urllib.request.urlopen(_request(url + ".sha256"), timeout=30) as resp:
            text = resp.read(4096).decode("utf-8", "replace")
    except OSError:
        return None
    match = re.search(r"\b[0-9a-f]{64}\b", text)
    return match.group(0) if match else None


_PLATFORM_TOKEN = {"macos-arm64": "macos", "windows-x64": "win"}


def _origin(url: str) -> str:
    """Host, plus owner/repo on GitHub, which several providers share."""
    parts = urlsplit(url)
    if parts.netloc != "github.com":
        return parts.netloc
    return "/".join([parts.netloc, *parts.path.split("/")[1:3]])


def _entry_for(url: str) -> dict:
    """The PINS / OCR entry *url* replaces: same origin, then platform or family."""
    host = urlsplit(url).netloc
    name = Path(urlsplit(url).path).name.lower()
    archives = [
        (plat, a)
        for plat, entries in PINS.items()
        for a in entries
        if _origin(a["url"]) == _origin(url)
    ]
    if len(archives) > 1:
        archives = [(p, a) for p, a in archives if _PLATFORM_TOKEN[p] in name]
    models = [
        ("ocr", pin)
        for pin in OCR_MODEL_PINS
        if urlsplit(pin["url"]).netloc == host
        and pin["target"].removesuffix("_rec.onnx") in name
    ]
    models += [
        ("speakers", pin)
        for pin in SPEAKER_MODEL_PINS
        if urlsplit(pin["url"]).netloc == host and "speaker" in name
    ]
    candidates = archives + models
    if len(candidates) != 1:
        raise SystemExit(
            f"fetch_binaries: {url} matches {len(candidates)} pinned entries; "
            "expected exactly one (same origin, platform token in the filename)."
        )
    return candidates[0][1]


def _member_target(name: str) -> str:
    """Pinned target for an archive member: basename, dylibs sans minor.patch."""
    base = name.rsplit("/", 1)[-1]
    return re.sub(r"^(.+?\.\d+)\.\d+\.\d+\.dylib$", r"\1.dylib", base)


def _archive_files(archive_path: Path) -> list[str]:
    with _opener(archive_path)(archive_path) as bundle:
        if isinstance(bundle, zipfile.ZipFile):
            return [i.filename for i in bundle.infolist() if not i.is_dir()]
        return [m.name for m in bundle.getmembers() if m.isfile()]


def _rehash_members(archive_path: Path, old_members: dict[str, dict]) -> dict:
    """Re-pin each old member target against the new archive's files."""
    by_target = {_member_target(n): n for n in _archive_files(archive_path)}
    missing = [
        m["target"] for m in old_members.values() if m["target"] not in by_target
    ]
    if missing:
        raise SystemExit(
            f"fetch_binaries: {archive_path.name} lacks pinned members {missing} "
            "— the provider's closure changed; edit the entry by hand."
        )
    members: dict[str, dict] = {}
    with _opener(archive_path)(archive_path) as bundle:
        for old in old_members.values():
            name = by_target[old["target"]]
            digest = hashlib.sha256()
            with _open_member(bundle, name) as src:
                while chunk := src.read(_CHUNK):
                    digest.update(chunk)
            members[name] = {"target": old["target"], "sha256": digest.hexdigest()}
    return members


def _render_entry(entry: dict, indent: int) -> list[str]:
    """The entry as source lines in ruff's layout, so the diff stays minimal."""
    pad = " " * indent
    lines = [
        f"{pad}{{\n",
        f'{pad}    "url": "{entry["url"]}",\n',
        f'{pad}    "sha256": "{entry["sha256"]}",\n',
    ]
    if "members" in entry:
        lines.append(f'{pad}    "members": {{\n')
        for name, member in entry["members"].items():
            lines += [
                f'{pad}        "{name}": {{\n',
                f'{pad}            "target": "{member["target"]}",\n',
                f'{pad}            "sha256": "{member["sha256"]}",\n',
                f"{pad}        }},\n",
            ]
        lines.append(f"{pad}    }},\n")
    else:
        lines.append(f'{pad}    "target": "{entry["target"]}",\n')
    lines.append(f"{pad}}},\n")
    return lines


def _replace_entry(old_url: str, entry: dict) -> None:
    """Rewrite the PINS / OCR entry holding *old_url* in this file."""
    source = Path(__file__)
    lines = source.read_text(encoding="utf-8").splitlines(keepends=True)
    url_line = next(i for i, line in enumerate(lines) if f'"url": "{old_url}"' in line)
    start = url_line - 1
    assert lines[start].strip() == "{", lines[start]
    depth = 0
    for end in range(start, len(lines)):
        depth += lines[end].count("{") - lines[end].count("}")
        if depth == 0:
            break
    indent = len(lines[start]) - len(lines[start].lstrip())
    lines[start : end + 1] = _render_entry(entry, indent)
    source.write_text("".join(lines), encoding="utf-8")


def repin(url: str) -> None:
    """Point the entry *url* replaces at *url*, with freshly computed hashes."""
    old = _entry_for(url)
    print(f"fetch_binaries: re-pinning {old['url']}\n  -> {url}")
    with tempfile.TemporaryDirectory() as tmp:
        archive_path = Path(tmp) / Path(urlsplit(url).path).name
        print(f"fetch_binaries: downloading {url}")
        try:
            with (
                urllib.request.urlopen(_request(url), timeout=60) as response,
                archive_path.open("wb") as out,
            ):
                while chunk := response.read(_CHUNK):
                    out.write(chunk)
        except OSError as exc:
            raise SystemExit(
                f"fetch_binaries: download failed for {url}: {exc}"
            ) from exc
        sha256 = file_sha256(archive_path)
        published = published_sha256(url)
        if published is None:
            print(
                "fetch_binaries: provider publishes no .sha256 — trusting first download"
            )
        elif published != sha256:
            raise SystemExit(
                f"fetch_binaries: {url} does not match the provider's .sha256\n"
                f"  published {published}\n  received  {sha256}"
            )
        else:
            print("fetch_binaries: archive matches the provider's published .sha256")
        entry = {"url": url, "sha256": sha256}
        if "members" in old:
            entry["members"] = _rehash_members(archive_path, old["members"])
        else:
            entry["target"] = old["target"]
    _replace_entry(old["url"], entry)
    print(
        f"fetch_binaries: rewrote {Path(__file__).name}. Next: update the provenance "
        "docstring and build/THIRD-PARTY-LICENSES, clear build/vendor/, rerun "
        "this script, dispatch build-binaries."
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    parser.add_argument(
        "--repin",
        metavar="URL",
        nargs="+",
        help="re-pin the entries these URLs replace",
    )
    parser.add_argument(
        "--check-urls", action="store_true", help="probe every pinned URL and exit"
    )
    args = parser.parse_args()
    if args.check_urls:
        check_urls()
        return
    if args.repin:
        for url in args.repin:
            repin(url)
        return
    fetch_vendor()


def fetch_vendor() -> None:
    plat = host_platform()
    archives = PINS[plat]
    vendor_bin = Path(__file__).resolve().parent / "vendor" / plat / "bin"
    if vendor_up_to_date(vendor_bin, archives):
        print(f"fetch_binaries: {vendor_bin} is up to date, nothing to do.")
    else:
        vendor_bin.mkdir(parents=True, exist_ok=True)
        for archive in archives:
            # Temp file beside the targets keeps the write on one filesystem.
            suffix = (
                ".tar.gz" if archive["url"].endswith((".tar.gz", ".tgz")) else ".zip"
            )
            with tempfile.NamedTemporaryFile(
                dir=vendor_bin, suffix=suffix, delete=False
            ) as tmp:
                archive_path = Path(tmp.name)
            try:
                download_archive(archive["url"], archive["sha256"], archive_path)
                extract_members(archive_path, archive["members"], vendor_bin)
            finally:
                archive_path.unlink(missing_ok=True)
        print(f"fetch_binaries: done — {vendor_bin} is ready.")
    fetch_model_pins(OCR_MODEL_PINS, "ocr")
    fetch_model_pins(SPEAKER_MODEL_PINS, "speakers")


if __name__ == "__main__":
    main()
