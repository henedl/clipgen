"""One real loopback server for a whole test module, leaving nothing behind.

conftest's autouse fixtures restore state around each *test*, so whatever a
module-scoped server changes is already "original" to them. This puts back
every global of every ``source/`` module once the server has stopped.
"""

import copy
import importlib
import sys
import threading
import time
from collections import deque
from contextlib import contextmanager
from pathlib import Path
from typing import Any

import pytest

import config
import manifest
import server
import utils

_SOURCE = Path(server.__file__).parent
_CONTAINERS = (dict, list, set, deque)
# build_combined_app imports these late; loaded first, their clean state is saved.
_BLUEPRINTS = [
    "agent_server",
    "collab_server",
    "composer_server",
    "overview",
    "screenspace_server",
    "transcripts_server",
    "workflows_server",
]


@contextmanager
def restored_globals():
    """Put every ``source/`` module global back to its value on entry."""
    for name in _BLUEPRINTS:
        importlib.import_module(name)
    saved: list[tuple[dict[str, Any], str, Any, Any]] = []
    for module in list(sys.modules.values()):
        if Path(getattr(module, "__file__", None) or "/").parent != _SOURCE:
            continue
        names = vars(module)
        for name, value in names.items():
            if name.startswith("__"):
                continue
            held: Any = None
            if isinstance(value, _CONTAINERS):
                held = copy.copy(value)
            elif isinstance(value, threading.Event):
                held = value.is_set()
            saved.append((names, name, value, held))
    try:
        yield
    finally:
        for names, name, value, held in saved:
            names[name] = value
            if isinstance(value, threading.Event):
                value.set() if held else value.clear()
            elif isinstance(value, _CONTAINERS) and value != held:
                # In place: other modules may hold the same object.
                value.clear()
                value.extend(held) if isinstance(
                    value, (list, deque)
                ) else value.update(held)


@contextmanager
def live_server(root: Path, **settings: Any):
    """Serve the combined app on a free loopback port, with *settings* on config."""
    import screenspace_server

    with restored_globals(), pytest.MonkeyPatch.context() as mp:
        for name in ("in", "out"):
            (root / name).mkdir()
        mp.setattr(config, "INPUT_DIR", str(root / "in"))
        mp.setattr(config, "OUTPUT_DIR", str(root / "out"))
        for name, value in settings.items():
            mp.setattr(config, name, value)
        mp.setattr(utils, "preload_vision_libs_quietly", lambda **_kw: None)
        mp.setattr(manifest, "sweep_stale_temp_artifacts", lambda: None)
        mp.setattr(server, "_SERVER_POLL_INTERVAL", 0.01)
        live = server.serve_combined_app(port=0, block_until_ready=True)
        try:
            yield live
        finally:
            # A stream notices its closed socket on the next write.
            deadline = time.monotonic() + 5
            while screenspace_server._sse_clients and time.monotonic() < deadline:
                screenspace_server._notify_sse_clients()
                time.sleep(0.01)
            server.stop_combined_app(live)
