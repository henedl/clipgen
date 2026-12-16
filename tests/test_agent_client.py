"""Finding a running clipgen server from another process."""

import io
import json
import urllib.error

import pytest

import agent_client
import cli_event_clips
import config
import start_settings


@pytest.fixture
def servers(monkeypatch, tmp_path):
    """Two recorded servers; ``status`` maps a port to its /api/status reply."""
    status: dict[int, object] = {}
    requests: list[object] = []

    def fake_urlopen(req, timeout=0):
        url = req if isinstance(req, str) else req.full_url
        requests.append(req)
        port = int(url.split(":")[2].split("/")[0])
        reply = status.get(port)
        if isinstance(reply, Exception):
            raise reply
        if url.endswith("/api/status"):
            return io.BytesIO(json.dumps(reply).encode("utf-8"))
        return io.BytesIO(b'{"ok": true}')

    monkeypatch.setattr(agent_client.urllib.request, "urlopen", fake_urlopen)
    start_settings.save_server_record(9001)
    start_settings.save_server_record(9002, "tok")
    return status, requests


def test_find_server_matches_the_output_dir(servers, tmp_path):
    status, _requests = servers
    status[9001] = {"ok": True, "output_dir": str(tmp_path / "other")}
    status[9002] = {"ok": True, "output_dir": str(tmp_path / "out")}

    record = agent_client.find_server(str(tmp_path / "out" / ".." / "out"))

    assert record is not None
    assert (record["port"], record["token"]) == (9002, "tok")
    assert agent_client.find_server(str(tmp_path / "nowhere")) is None


def test_find_server_skips_dead_and_odd_servers(servers, tmp_path):
    status, _requests = servers
    status[9001] = urllib.error.URLError(ConnectionRefusedError())
    status[9002] = ["not", "a", "status"]
    assert agent_client.find_server(str(tmp_path)) is None
    # A refused port is a killed server; a slow or odd one keeps its record.
    assert [r["port"] for r in start_settings.load_server_records()] == [9002]
    status[9002] = urllib.error.URLError(TimeoutError())
    assert agent_client.find_server(str(tmp_path)) is None
    assert [r["port"] for r in start_settings.load_server_records()] == [9002]


def test_marks_post_to_the_recorded_port(servers, tmp_path, monkeypatch):
    status, requests = servers
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path))
    status[9001] = urllib.error.URLError("refused")
    status[9002] = {"ok": True, "output_dir": str(tmp_path)}

    assert cli_event_clips._post_marks_to_running_server(["P01:0"], "", "") == "posted"
    assert requests[-1].full_url == "http://127.0.0.1:9002/transcripts/api/marks"


def test_marks_never_post_to_another_project(servers, tmp_path, monkeypatch):
    status, requests = servers
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path / "mine"))
    status[9001] = {"ok": True, "output_dir": str(tmp_path / "theirs")}
    status[9002] = urllib.error.URLError("refused")

    result = cli_event_clips._post_marks_to_running_server(["P01:0"], "", "")

    assert result == "unreachable"
    assert all(str(req).endswith("/api/status") for req in requests)
