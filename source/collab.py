"""Collaboration state shared by every server module.

Flask-free and imports only ``config``, so any layer may ask whether sharing is
on or announce a change with :func:`bump`. Routes live in ``collab_server``.

Two facts are kept apart on purpose. :func:`active` says the collaboration
features are on (the saved switch, or a network ``--host``). :func:`shared` says
the socket is bound beyond loopback, which only a launch can change: turning the
switch on in Settings takes effect for other computers after a restart.
"""

from __future__ import annotations

import ipaddress
import socket
import threading

import config

_WILDCARD_HOSTS = frozenset({"0.0.0.0", "::"})

_lock = threading.Lock()
_versions: dict[str, int] = {}


def active() -> bool:
    """True while collaboration is on: the saved switch, or a network ``--host``."""
    return bool(config.COLLAB_ENABLED or config.COLLAB_FORCED)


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


def bump(topic: str) -> int:
    """Advance *topic*'s version and return it; 0 and no work while off."""
    if not active():
        return 0
    with _lock:
        _versions[topic] = _versions.get(topic, 0) + 1
        return _versions[topic]


def versions() -> dict[str, int]:
    """A copy of every topic version bumped since collaboration turned on."""
    with _lock:
        return dict(_versions)


def stop() -> None:
    """Forget live state; called when the switch turns off."""
    with _lock:
        _versions.clear()
