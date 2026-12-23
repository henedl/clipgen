"""Start a llama-server the way clipgen does, and check who may call it.

    uv run tests/smoke_llama_server.py build/vendor/macos-arm64/bin

The argument is the folder holding the binary. The router runs from a throwaway
config dir on a free port with no models. A request from another website must
get 403 and one without clipgen's key 401, while clipgen's own calls succeed.
build-binaries runs this against the finished bundle on both platforms.
"""

import argparse
import os
import socket
import sys
import tempfile
import time
import urllib.error
import urllib.request
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "source"))

import config
import llm_client
import start_settings

FOREIGN = {
    "another website": {"Origin": "https://example.com"},
    "a file or sandboxed page": {"Origin": "null"},
    "another local app's page": {"Origin": "http://localhost:3000"},
    "a rebinding hostname": {"Host": "example.com"},
    "a cross-site request with no Origin": {"Sec-Fetch-Site": "cross-site"},
}


def _status(headers: dict[str, str]) -> int:
    """HTTP status of a model unload request sent with only *headers*."""
    request = urllib.request.Request(
        f"{config.LLM_BASE_URL}/models/unload",
        data=b'{"model": "none"}',
        headers={"Content-Type": "text/plain", **headers},
    )
    try:
        with urllib.request.urlopen(request, timeout=10) as response:
            return response.status
    except urllib.error.HTTPError as exc:
        return exc.code


def check(bin_dir: Path) -> list[str]:
    """What went wrong with the binary in *bin_dir*; empty when all is well."""
    with socket.socket() as probe:
        probe.bind(("127.0.0.1", 0))
        port = probe.getsockname()[1]
    os.environ["PATH"] = str(bin_dir.resolve()) + os.pathsep + os.environ["PATH"]
    config.LLM_BASE_URL = f"http://127.0.0.1:{port}"
    problems = []
    # Non-ASCII on purpose: Windows user names often are.
    with tempfile.TemporaryDirectory(prefix="clipgen-åäö-") as folder:
        setattr(start_settings, "config_dir", lambda: Path(folder))  # noqa: B010
        started = time.monotonic()
        try:
            if not llm_client.start_server():
                return ["the server did not start"]
            took = time.monotonic() - started
            print(f"smoke_llama_server: answered after {took:.1f}s")
            key = {"Authorization": f"Bearer {llm_client._api_key()}"}
            for name, headers in FOREIGN.items():
                # With the key, so only the origin check can refuse it.
                status = _status({**key, **headers})
                print(f"smoke_llama_server: {status} for {name}")
                if status != 403:
                    problems.append(f"{name} got {status}, expected 403")
            status = _status({})
            print(f"smoke_llama_server: {status} without the key")
            if status != 401:
                problems.append(f"no key got {status}, expected 401")
            if llm_client._router_models() is None:
                problems.append("clipgen's own call was refused")
        finally:
            llm_client.stop_server()
    return problems


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    parser.add_argument("bin_dir", type=Path, help="folder holding llama-server")
    problems = check(parser.parse_args().bin_dir)
    for problem in problems:
        print(f"smoke_llama_server: FAILED: {problem}", file=sys.stderr)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
