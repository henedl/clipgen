"""Client side of a running clipgen server: find it from another process.

Stdlib plus start_settings only, so a CLI call pays no heavy import.
"""

from __future__ import annotations

import json
import os
import urllib.error
import urllib.request
from typing import Any

import start_settings


def find_server(output_dir: str) -> dict[str, Any] | None:
    """Return the live server record whose project writes to *output_dir*.

    Liveness and the output dir come from each server's ``/api/status``, so a
    stale record or a project switch cannot mislead. A record whose port
    refuses connections outlived a killed server and is removed.
    """
    wanted = os.path.realpath(output_dir)
    for record in start_settings.load_server_records():
        url = f"http://127.0.0.1:{record['port']}/api/status"
        try:
            with urllib.request.urlopen(url, timeout=2.0) as resp:
                status = json.loads(resp.read().decode("utf-8"))
        except urllib.error.URLError as exc:
            if isinstance(exc.reason, ConnectionRefusedError):
                start_settings.remove_server_record(record["port"])
            continue
        except (OSError, ValueError):
            continue
        served = status.get("output_dir") if isinstance(status, dict) else None
        if served and os.path.realpath(served) == wanted:
            return record
    return None
