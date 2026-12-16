"""Every API path the frontend calls must be a route the server registers.

A renamed route, a wrong verb, or a shared script calling a page-relative path
on a page whose blueprint lacks it all fail the same way at runtime: a 404 or
405 inside one click handler, which no syntax or wiring check sees.

The scan reads each page's ``<script src>`` list, so a shared file such as
``media-banner.js`` is checked against every page that loads it. Only calls
whose first argument starts with a string literal are covered; a path held in
a variable is out of reach.
"""

import re
from functools import cache
from unittest import mock

import pytest
from werkzeug.routing import Rule

import server
from _frontend_source import WEB, read, strip_comments

PAGES = ("studio", "screenspace", "transcripts", "workflows", "composer", "overview")

# Helper name -> HTTP verb; None accepts any verb (fetch sets it in options).
CALLERS: dict[str, str | None] = {
    "apiGet": "GET",
    "apiGetBlob": "GET",
    "apiPost": "POST",
    "apiPostBlob": "POST",
    "apiPostNDJSON": "POST",
    "apiPut": "PUT",
    "apiPatch": "PATCH",
    "apiDelete": "DELETE",
    "createSSEStream": "GET",
    "pollDownloadStatus": "GET",
    "fetch": None,
}

_CALL = re.compile(
    r"\b(" + "|".join(CALLERS) + r")\(\s*\"([^\"]*)\"\s*(\+)?",
)
_SCRIPT = re.compile(r'<script[^>]*\bsrc="([^"]+\.js)"')

# A regex rot that matched nothing would pass every page; this floor catches it.
MIN_CALLS = 150


@cache
def _rules() -> list[Rule]:
    # Routes only: state init would start workers and wire seams for the worker.
    with mock.patch.object(server, "_init_combined_state", lambda *_a, **_k: None):
        app = server.build_combined_app(worksheet=None, default_page="studio")
    # The static catch-alls (``/<page>/<path:filename>``) would accept anything.
    return [rule for rule in app.url_map.iter_rules() if "/api/" in rule.rule]


def _resolve(page: str, literal: str) -> str:
    """The absolute URL path a page-relative literal requests."""
    path = literal.split("?", 1)[0]
    if path.startswith("/"):
        return path
    if path.startswith("../"):
        return "/" + path[3:]
    return f"/{page}/{path}"


def _rule_serves(rule: str, path: str, *, complete: bool) -> bool:
    """Segment-wise match; a converter segment accepts anything."""
    wanted = path.split("/")
    offered = rule.split("/")
    for index, segment in enumerate(wanted):
        if index >= len(offered):
            return False
        if "<path:" in offered[index]:
            return True
        last = index == len(wanted) - 1
        if "<" in offered[index]:
            continue
        if last and not complete:
            return offered[index].startswith(segment)
        if offered[index] != segment:
            return False
    return not complete or len(offered) == len(wanted)


def _served(path: str, verb: str | None, *, complete: bool) -> bool:
    """Whether some rule serves *path*; an incomplete path only has to start one."""
    return any(
        _rule_serves(rule.rule, path, complete=complete)
        for rule in _rules()
        if verb is None or verb in (rule.methods or ())
    )


def _api_calls(page: str) -> list[tuple[str, str, str, bool]]:
    """(script, helper, literal, complete) for each literal API call on *page*."""
    calls = []
    for script in _SCRIPT.findall(read(f"{page}.html")):
        source = strip_comments((WEB / script).read_text(encoding="utf-8"))
        for helper, literal, plus in _CALL.findall(source):
            if "api/" not in literal:
                continue
            # A query string ends the path even when more is appended.
            complete = not plus or "?" in literal
            calls.append((script, helper, literal, complete))
    return calls


@pytest.mark.parametrize("page", PAGES)
def test_frontend_api_calls_resolve_to_routes(page):
    missing = [
        f"{script}: {helper}({literal!r}) -> {_resolve(page, literal)}"
        for script, helper, literal, complete in _api_calls(page)
        if not _served(_resolve(page, literal), CALLERS[helper], complete=complete)
    ]
    assert not missing, (
        f"/{page}/ calls API paths no route serves with that verb:\n  "
        + "\n  ".join(missing)
    )


def test_scan_still_finds_the_call_sites():
    found = {call[:3] for page in PAGES for call in _api_calls(page)}
    assert len(found) >= MIN_CALLS, len(found)


def test_matcher_tells_served_from_unserved():
    """Guards the guard: each rejection branch must still reject."""
    assert _served("/studio/api/sheet", "GET", complete=True)
    assert not _served("/studio/api/sheet", "DELETE", complete=True)
    assert not _served("/studio/api/no-such-route", "GET", complete=True)
    assert _served("/screenspace/api/tasks/", None, complete=False)
    assert not _served("/screenspace/api/no-such/", None, complete=False)
    assert _served("/transcripts/api/agent/report/", "POST", complete=False)
    assert not _served(
        "/transcripts/api/agent/report/P01/nope/", "POST", complete=False
    )
    assert _resolve("studio", "../transcripts/api/marks/P01?x=1") == (
        "/transcripts/api/marks/P01"
    )


def test_agent_routes_are_mounted():
    served = {rule.rule for rule in _rules()}
    assert {
        "/agent/api/tools",
        "/agent/api/call/<name>",
        "/agent/api/activity",
    } <= served
