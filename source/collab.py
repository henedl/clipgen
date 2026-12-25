"""Collaboration state shared by every server module.

Flask-free and imports only ``config``, so any layer may ask whether sharing is
on or announce a change with :func:`bump`. Routes live in ``collab_server``.

Two facts are kept apart on purpose. :func:`active` says the collaboration
features are on (the saved switch, or a network ``--host``). :func:`shared` says
the socket is bound beyond loopback, which only a launch can change: turning the
switch on in Settings takes effect for other computers after a restart.
"""

from __future__ import annotations

import collections
import http.client
import ipaddress
import json
import os
import re
import socket
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from collections.abc import Callable
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import config

_WILDCARD_HOSTS = frozenset({"0.0.0.0", "::"})

# The browser writes this cookie itself: ``<id>.<hue>.<url-encoded name>``.
COOKIE = "clipgen_user"
_USER_ID = re.compile(r"^[0-9a-f]{16}$")
_TAB_ID = re.compile(r"^[0-9a-z]{6,32}$")
_HUE = re.compile(r"[0-9]{1,3}")
_CONTROL_CHARS = re.compile(r"[\x00-\x1f\x7f]+")

# Fields a client may set on its own presence; everyone sees them.
_PRESENCE_FIELDS = ("ctx", "focus", "editing", "away")
# Presence everyone shows (avatars, pills, follow); the rest is painted in-room.
_WIDE_FIELDS = frozenset({"ctx", "away"})
# High-rate fields relayed only to people on the same page and participant.
_PEER_FIELDS = ("cur", "ghost", "play", "view")
_MAX_FIELD_JSON = 2000

# Changes when the server restarts; a client that sees a new value reloads.
BOOT = str(time.time_ns())

Sink = Callable[[dict[str, Any]], None]

_lock = threading.Lock()
_versions: dict[str, int] = {}
# Counts study switches; a write stamped with an older count is refused.
_study_seq = 0
# (user id, tab id) -> live connection record.
_conns: dict[tuple[str, str], dict[str, Any]] = {}
# Closed connections still shown, with the monotonic time they expire.
_leaving: dict[tuple[str, str], tuple[dict[str, Any], float]] = {}
_local = threading.local()
# What happened lately that is not a comment: finished jobs, study switches.
_activity: collections.deque[dict[str, Any]] = collections.deque(maxlen=200)
_activity_seq = 0
# Document key -> name of the person who saved it last.
_revisers: dict[str, str] = {}


def active() -> bool:
    """True while collaboration is on: the saved switch, or a network ``--host``."""
    return bool(config.COLLAB_ENABLED or config.COLLAB_FORCED)


def path_is_shared(path: str | Path, extra: tuple[Path, ...] = ()) -> bool:
    """True when *path* sits inside a folder the host shares, or one of *extra*."""
    try:
        target = Path(path).expanduser()
        written = Path(os.path.abspath(target))
    except (OSError, RuntimeError):
        return False
    for folder in (*config.COLLAB_SHARED_FOLDERS, *extra):
        try:
            base = Path(folder).expanduser()
            real = base.resolve()
            # Resolving a network path contacts its server, so compare text first.
            named = any(map(written.is_relative_to, (os.path.abspath(base), real)))
            if named and target.resolve().is_relative_to(real):
                return True
        except (OSError, RuntimeError):
            continue
    return False


def is_loopback(address: str) -> bool:
    """True for a loopback address or ``localhost``; any other name is not."""
    if address == "localhost":
        return True
    try:
        ip = ipaddress.ip_address(address)
    except ValueError:
        return False
    # Dual-stack sockets report IPv4 peers as ::ffff:a.b.c.d.
    mapped = getattr(ip, "ipv4_mapped", None)
    return bool((mapped or ip).is_loopback)


def shared() -> bool:
    """True when the server is bound to an address other computers can reach."""
    return not is_loopback(config.BIND_HOST)


def local_host() -> str:
    """The address this machine's own clients use to reach the server."""
    host = config.BIND_HOST
    return "127.0.0.1" if host in _WILDCARD_HOSTS or is_loopback(host) else host


def lan_addresses() -> list[str]:
    """This machine's IPv4 addresses, the default route's first; may be empty."""
    found: list[str] = []
    try:
        # A UDP connect sends nothing; it only picks the outgoing interface.
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as probe:
            probe.connect(("192.0.2.1", 9))
            found.append(probe.getsockname()[0])
    except OSError:
        pass
    try:
        infos = socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET)
        found.extend(str(info[4][0]) for info in infos)
    except OSError:
        pass
    unique: list[str] = []
    for address in found:
        if address not in unique and not is_loopback(address):
            unique.append(address)
    return unique


def share_urls(port: int) -> list[str]:
    """URLs another computer can open; empty while bound to loopback."""
    if not shared():
        return []
    host = config.BIND_HOST
    hosts = lan_addresses() if host in _WILDCARD_HOSTS else [host]
    return [f"http://{address}:{port}/" for address in hosts]


# ---- Names this server answers to ----

# Any "host[:port]": a bracketed IPv6 address (zone allowed), or an ASCII name.
_NETLOC = re.compile(r"(\[[0-9a-f:.]+(?:%[\w.-]+)?\]|[a-z0-9._-]+)(?::([0-9]{1,5}))?")
_DEFAULT_PORTS = {"http": 80, "https": 443}
_BONJOUR_TTL = 60.0
# macOS renames itself on a clash, so the name is read again after a while.
_bonjour: tuple[str, float] = ("", 0.0)


def split_host(netloc: str) -> tuple[str, int | None] | None:
    """Parse a ``Host`` header or an origin's netloc; None when malformed.

    The host and origin checks share it, so both see one spelling: lower case,
    no brackets, no trailing dot. Repeated headers arrive joined by a comma,
    which no form allows.
    """
    match = _NETLOC.fullmatch((netloc or "").lower())
    if match is None:
        return None
    host = match[1].strip("[]").removesuffix(".")
    return (host, int(match[2]) if match[2] else None) if host else None


def host_name(text: str) -> str:
    """Reduce a typed name, ``host:port`` or URL to the name browsers send.

    Empty when nothing usable is left, such as for a wildcard.
    """
    raw = (text or "").strip()
    try:
        host = urllib.parse.urlsplit(raw if "://" in raw else f"//{raw}").hostname
        parsed = split_host((host or "").encode("idna").decode("ascii"))
    except ValueError:  # UnicodeError included
        return ""
    return parsed[0] if parsed else ""


def _is_ip(host: str) -> bool:
    try:
        ipaddress.ip_address(host)
    except ValueError:
        return False
    return True


def _bonjour_name() -> str:
    """The name macOS announces on the network, which can differ from the hostname."""
    global _bonjour
    name, expires = _bonjour
    if sys.platform != "darwin" or time.monotonic() < expires:
        return name
    try:
        reply = subprocess.run(
            ["/usr/sbin/scutil", "--get", "LocalHostName"],
            capture_output=True,
            text=True,
            timeout=2,
            check=False,
        )
        name = host_name(reply.stdout)
    except (OSError, subprocess.SubprocessError):
        name = ""
    _bonjour = (name, time.monotonic() + _BONJOUR_TTL)
    return name


def _is_own_name(host: str) -> bool:
    """True for this computer's hostname, its short form, and either plus ``.local``."""
    full = host_name(socket.gethostname())
    short = full.partition(".")[0]
    if short and host in (full, short, f"{short}.local"):
        return True
    announced = _bonjour_name()
    return bool(announced) and host in (announced, f"{announced}.local")


def host_allowed(header: str) -> bool:
    """True when a request's ``Host`` is one this server answers to.

    A web page can point its own hostname at this computer (DNS rebinding) and
    then counts as same-origin here, so an unknown name is refused. An IP
    address needs no list: a page opened by address has no name to re-point.
    The port is ignored, since a tunnel may change it.
    """
    parsed = split_host(header)
    if parsed is None:
        return False
    host = parsed[0]
    if host == "localhost" or _is_ip(host) or host in config.COLLAB_ALLOWED_NAMES:
        return True
    if host == host_name(config.BIND_HOST):
        return True
    # On loopback nobody needs these, and a network can suggest the hostname.
    return shared() and _is_own_name(host)


def same_origin(source: str, header: str) -> bool:
    """True when the ``Origin`` or ``Referer`` *source* names the ``Host`` *header*."""
    try:
        parts = urllib.parse.urlsplit(source)
    except ValueError:
        return False
    default = _DEFAULT_PORTS.get(parts.scheme)
    ours, theirs = split_host(header), split_host(parts.netloc)
    if default is None or ours is None or theirs is None:
        return False
    return ours[0] == theirs[0] and (ours[1] or default) == (theirs[1] or default)


# ---- Joining another host ----

_PROBE_TIMEOUT = 3.0
_PROBE_MAX_BYTES = 65536


# No proxy from the environment and no redirect handler, so a 3xx raises HTTPError.
_PROBE_OPENER = urllib.request.OpenerDirector()
for _handler in (
    urllib.request.ProxyHandler({}),
    urllib.request.HTTPHandler(),
    urllib.request.HTTPSHandler(),
    urllib.request.HTTPDefaultErrorHandler(),
    urllib.request.HTTPErrorProcessor(),
):
    _PROBE_OPENER.add_handler(_handler)


def host_url(text: str) -> str | None:
    """Turn a typed host into ``http://host:port``; None when unusable."""
    raw = (text or "").strip()
    if not raw:
        return None
    if "://" not in raw:
        raw = "http://" + raw
    try:
        parts = urllib.parse.urlsplit(raw)
        port = parts.port
    except ValueError:
        return None
    host = parts.hostname
    if parts.scheme not in ("http", "https") or not host:
        return None
    if ":" in host:
        host = f"[{host}]"
    return f"{parts.scheme}://{host}:{port or config.SERVER_PORT}"


def probe_host(url: str) -> tuple[dict[str, Any] | None, str]:
    """Ask a host for its sharing state: ``(info, "")`` or ``(None, reason)``.

    Reasons: ``unreachable``, ``collab_off``, ``unknown_host``, ``not_clipgen``,
    ``self``. The whole exchange shares one deadline, so a slow server cannot hold
    the request.
    """
    result: list[tuple[dict[str, Any] | None, str]] = []
    worker = threading.Thread(
        target=lambda: result.append(_probe_once(url)), daemon=True
    )
    worker.start()
    worker.join(_PROBE_TIMEOUT)
    return result[0] if result else (None, "unreachable")


def _probe_once(url: str) -> tuple[dict[str, Any] | None, str]:
    try:
        with _PROBE_OPENER.open(
            url + "/api/collab/info", timeout=_PROBE_TIMEOUT
        ) as response:
            body = response.read(_PROBE_MAX_BYTES)
    except urllib.error.HTTPError as exc:
        refused = _json_object(exc.read(_PROBE_MAX_BYTES))
        reason = refused.get("reason")
        if reason in ("collab_off", "unknown_host"):
            return None, str(reason)
        return None, "not_clipgen"
    except (OSError, ValueError, http.client.HTTPException):
        return None, "unreachable"
    info = _json_object(body)
    boot = info.get("boot")
    if info.get("ok") is not True or "active" not in info or not isinstance(boot, str):
        return None, "not_clipgen"
    # Our own boot id: the address reached this server, perhaps by a LAN address.
    if boot == BOOT:
        return None, "self"
    if not info["active"]:
        return None, "collab_off"
    return info, ""


def _json_object(body: bytes) -> dict[str, Any]:
    try:
        data = json.loads(body)
    except ValueError:
        return {}
    return data if isinstance(data, dict) else {}


# ---- Identity ----


def parse_identity(cookie: str) -> dict[str, Any] | None:
    """Read the identity cookie into ``{id, name, hue}``; None when malformed."""
    parts = (cookie or "").split(".", 2)
    if len(parts) != 3:
        return None
    user_id, hue, raw_name = parts
    # isdigit() accepts "²", which int() refuses.
    if not _USER_ID.match(user_id) or not _HUE.fullmatch(hue) or int(hue) > 359:
        return None
    name = _CONTROL_CHARS.sub(" ", urllib.parse.unquote(raw_name))
    name = " ".join(name.split())[: config.COLLAB_NAME_MAX_LEN]
    if not name:
        return None
    return {"id": user_id, "name": name, "hue": int(hue)}


def valid_tab(tab: str) -> bool:
    """True for a tab id the client minted: 6-32 lowercase letters and digits."""
    return bool(_TAB_ID.match(tab or ""))


def set_actor(user: dict[str, Any] | None, tab: str = "") -> None:
    """Name who the current thread acts for; request hooks set and clear it."""
    _local.user = user
    _local.tab = tab if valid_tab(tab) else ""


def actor() -> dict[str, Any] | None:
    """The person behind the current request; None for the CLI, workers and solo use."""
    return getattr(_local, "user", None)


def author_fields() -> dict[str, str]:
    """``created_by`` and ``author`` for a record the current person makes.

    Empty outside a collaborator's request (solo use, the CLI, workers, agents),
    so those records carry no author, as before.
    """
    user = actor()
    if not user:
        return {}
    return {"created_by": f"user:{user['id']}", "author": user["name"]}


def owner_refusal(record: dict[str, Any]) -> str:
    """The other person's name when *record* is theirs to stop; "" when it is not."""
    user = actor()
    owner = str(record.get("created_by") or "")
    if not user or not owner.startswith("user:") or owner == f"user:{user['id']}":
        return ""
    return str(record.get("author") or "someone else")


def actor_tab() -> str:
    """The browser tab behind the current request, so it can skip its own echo."""
    return getattr(_local, "tab", "")


# ---- Presence ----


def _room(conn: dict[str, Any]) -> str:
    """Page plus participant or blueprint: who shares a view with this tab."""
    ctx = conn.get("ctx")
    if not isinstance(ctx, dict):
        return ""
    return f"{ctx.get('page', '')}/{ctx.get('pid', '')}/{ctx.get('bp', '')}"


def _presence_ok(name: str, value: Any) -> bool:
    """Clients are untrusted: only the shapes every reader expects get stored."""
    if name == "away":
        return isinstance(value, bool)
    if name == "ctx":
        return isinstance(value, dict)
    return value is None or isinstance(value, dict)


def _users_locked() -> list[dict[str, Any]]:
    """Everyone connected or just gone, one entry per person with their tabs."""
    now = time.monotonic()
    records = list(_conns.values())
    records += [conn for conn, expires in _leaving.values() if expires > now]
    users: dict[str, dict[str, Any]] = {}
    for conn in records:
        user = conn["user"]
        entry = users.setdefault(user["id"], {**user, "tabs": []})
        # The newest cookie wins when a person renamed themselves.
        entry.update(user)
        entry["tabs"].append(
            {"tab": conn["tab"], **{name: conn.get(name) for name in _PRESENCE_FIELDS}}
        )
    return list(users.values())


def users() -> list[dict[str, Any]]:
    """Everyone connected right now, with what each of their tabs shows."""
    with _lock:
        return _users_locked()


def _sinks_locked(
    room: str | None = None, skip: dict[str, Any] | None = None
) -> list[Sink]:
    return [
        conn["sink"]
        for conn in _conns.values()
        if conn is not skip and (room is None or _room(conn) == room)
    ]


def _send(sinks: list[Sink], message: dict[str, Any]) -> None:
    # A sink only enqueues and never raises; the socket's writer does the I/O.
    for sink in sinks:
        sink(message)


def _announce_users(room: str | None = None) -> None:
    """Send the user list to every tab, or only to the tabs in *room*."""
    with _lock:
        message = {"type": "users", "users": _users_locked()}
        sinks = _sinks_locked(room)
    _send(sinks, message)


def join(user: dict[str, Any], tab: str, sink: Sink) -> dict[str, Any]:
    """Register a tab's socket and tell everyone; returns its connection record."""
    key = (user["id"], tab)
    conn: dict[str, Any] = {"user": user, "tab": tab, "sink": sink}
    with _lock:
        # A page navigation reconnects within the grace: carry its context over.
        previous = _conns.get(key) or (_leaving.pop(key, (None, 0.0))[0])
        for name in _PRESENCE_FIELDS:
            conn[name] = previous.get(name) if previous else None
        _conns[key] = conn
    _announce_users()
    return conn


def leave(conn: dict[str, Any]) -> None:
    """Drop a closed socket; its avatar lingers for the grace period."""
    key = (conn["user"]["id"], conn["tab"])
    grace = config.COLLAB_LEAVE_GRACE_SECONDS
    with _lock:
        # A newer socket for the same tab already replaced this one.
        if _conns.get(key) is not conn:
            return
        del _conns[key]
        _leaving[key] = (conn, time.monotonic() + grace)
    timer = threading.Timer(grace + 0.05, _expire_leaving)
    timer.daemon = True
    timer.name = "clipgen-collab-leave"
    timer.start()


def _expire_leaving() -> None:
    now = time.monotonic()
    with _lock:
        gone = [key for key, (_, expires) in _leaving.items() if expires <= now]
        for key in gone:
            del _leaving[key]
    if gone:
        _announce_users()


def _small(value: Any) -> bool:
    try:
        return len(json.dumps(value)) <= _MAX_FIELD_JSON
    except (TypeError, ValueError):
        return False


def update(conn: dict[str, Any], patch: dict[str, Any]) -> None:
    """Apply a client's presence patch and pass it on to whoever should see it."""
    changed: set[str] = set()
    peer: dict[str, Any] = {}
    with _lock:
        for name in _PRESENCE_FIELDS:
            if name not in patch or not _presence_ok(name, patch[name]):
                continue
            if _small(patch[name]) and conn.get(name) != patch[name]:
                conn[name] = patch[name]
                changed.add(name)
        for name in _PEER_FIELDS:
            if name in patch and _small(patch[name]):
                peer[name] = patch[name]
        room = _room(conn)
        sinks = _sinks_locked(room, skip=conn) if peer else []
    if changed & _WIDE_FIELDS:
        _announce_users()
    elif changed:
        # Focus moves with a playing video, and only this room paints it.
        _announce_users(room)
    if peer:
        message = {
            "type": "peer",
            "id": conn["user"]["id"],
            "tab": conn["tab"],
            "now": time.time(),
            **peer,
        }
        _send(sinks, message)


def state_frame(is_host: bool, user: dict[str, Any]) -> dict[str, Any]:
    """The first frame on a socket: who is here and every topic version."""
    with _lock:
        return {
            "type": "state",
            "boot": BOOT,
            "now": time.time(),
            "you": {"id": user["id"], "is_host": is_host},
            "users": _users_locked(),
            "versions": dict(_versions),
            "study_seq": _study_seq,
        }


# ---- Topic versions ----

# A mutating request whose path matches announces the topic; first match wins.
TOPIC_RULES: tuple[tuple[re.Pattern[str], str], ...] = tuple(
    (re.compile(pattern), topic)
    for pattern, topic in (
        (r"^/transcripts/api/marks", "marks"),
        (r"^/transcripts/api/agent/", "transcripts.analysis"),
        # Jobs that change nothing a page shows.
        (r"^/transcripts/api/(embed-subtitles|normalize-audio|transcribe/warmup)", ""),
        (r"^/transcripts/api/transcribe", "transcripts.tasks"),
        (r"^/transcripts/api/models", ""),
        (r"^/transcripts/api/", "transcripts"),
        (r"^/screenspace/api/(regions|stashes)", "screenspace.regions"),
        (r"^/screenspace/api/events", "screenspace.events"),
        (r"^/screenspace/api/(participants/[^/]+/notes|pins/)", "screenspace.notes"),
        (r"^/screenspace/api/tasks", "screenspace.tasks"),
        (r"^/composer/api/(cuts|trims|annotations)", "composer"),
        (r"^/workflows/api/(blueprints|stashes)", "workflows"),
        (r"^/workflows/api/(runs|batches)", "workflows.runs"),
        (r"^/overview/api/convergence", "convergence"),
        (r"^/overview/api/investigations", "investigations"),
        (r"^/studio/api/(stashes|artifact-stashes)", "stashes"),
        (r"^/(studio/)?api/settings$", "settings"),
        (r"^/studio/api/manifest/", "clips"),
        (r"^/studio/api/(generate|reel|viewer|gallery)", "studio.jobs"),
        (r"^/collab/api/comments", "comments"),
    )
)

# What an agent wrote (the ``kind`` in its activity entry) to the topic it changes.
WRITE_TOPICS = {
    "mark": "marks",
    "region": "screenspace.regions",
    "task": "screenspace.tasks",
    "event": "screenspace.events",
    "analysis": "transcripts.analysis",
    "clip": "clips",
    "reel": "clips",
    "finding": "investigations",
    "transcription": "transcripts",
}


def topic_for(path: str) -> str:
    """The topic a successful write to *path* changes; "" when none."""
    for pattern, topic in TOPIC_RULES:
        if pattern.search(path):
            return topic
    return ""


def bump(topic: str) -> int:
    """Advance *topic*'s version and tell every tab; 0 and no work while off."""
    if not active():
        return 0
    with _lock:
        _versions[topic] = _versions.get(topic, 0) + 1
        version = _versions[topic]
        sinks = _sinks_locked()
    if sinks:
        _send(
            sinks,
            {"type": "topic", "topic": topic, "n": version, "origin_tab": actor_tab()},
        )
    return version


def study_seq() -> int:
    """How many times the open study changed since launch."""
    return _study_seq


def announce_study() -> int:
    """The open study or its folders changed: every other tab must reload."""
    global _study_seq
    if not active():
        return 0
    user = actor()
    with _lock:
        _study_seq += 1
        seq = _study_seq
        sinks = _sinks_locked()
    add_activity("study", "opened another study")
    _send(
        sinks,
        {
            "type": "study",
            "study_seq": seq,
            "by": user["name"] if user else "",
            "origin_tab": actor_tab(),
        },
    )
    return seq


def others(user: dict[str, Any] | None) -> list[str]:
    """Names of everyone connected except *user*."""
    with _lock:
        return [u["name"] for u in _users_locked() if not user or u["id"] != user["id"]]


def add_activity(kind: str, text: str, **fields: Any) -> None:
    """Note something for the activity feed; nothing is kept while off."""
    global _activity_seq
    if not active():
        return
    user = actor()
    with _lock:
        _activity_seq += 1
        entry = {
            "id": f"act_{_activity_seq}",
            "ts": datetime.now(UTC).isoformat(),
            "kind": kind,
            "text": text,
            "actor": user["name"] if user else "",
            "actor_id": user["id"] if user else "",
            **fields,
        }
        _activity.append(entry)
    bump("activity")


def recent_activity() -> list[dict[str, Any]]:
    """The in-memory activity entries, oldest first."""
    with _lock:
        return [dict(entry) for entry in _activity]


# ---- Document revisions ----

# A document's revision is its own topic version; the study stores nothing.


def revision(doc: str) -> int:
    """The current revision of *doc*; 0 until someone saves it while sharing."""
    with _lock:
        return _versions.get(doc, 0)


def stale(doc: str, base_rev: Any) -> dict[str, Any] | None:
    """Who changed *doc* since *base_rev*, or None when the save may proceed.

    A save that names no revision (solo use, the CLI, an old tab) always proceeds.
    """
    if not active() or not isinstance(base_rev, int) or isinstance(base_rev, bool):
        return None
    with _lock:
        current = _versions.get(doc, 0)
        by = _revisers.get(doc, "")
    return None if base_rev == current else {"rev": current, "by": by}


def revise(doc: str) -> int:
    """Record that the current person saved *doc*; returns its new revision."""
    if not active():
        return 0
    user = actor()
    with _lock:
        _revisers[doc] = user["name"] if user else ""
    return bump(doc)


def versions() -> dict[str, int]:
    """A copy of every topic version bumped since collaboration turned on."""
    with _lock:
        return dict(_versions)


def stop() -> None:
    """Forget live state and hang up; called when the switch turns off."""
    with _lock:
        sinks = _sinks_locked()
        _versions.clear()
        _conns.clear()
        _leaving.clear()
        _activity.clear()
        _revisers.clear()
    _send(sinks, {"type": "stop"})
