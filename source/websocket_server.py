"""Server side of RFC 6455 WebSockets over the socket Werkzeug's dev server exposes.

``accept(environ)`` answers the upgrade on ``environ["werkzeug.socket"]`` and
returns a ``Server``. One thread calls ``receive``, which also answers pings and
sends its own every ``ping_interval``; any thread may call ``send``. No
extensions or subprotocols are offered, so every frame is plain. The client
helpers (``encode_frame`` with ``mask=True``) exist for tests.
"""

from __future__ import annotations

import base64
import hashlib
import os
import select
import socket
import struct
import threading
import time
from typing import Any, NoReturn

GUID = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11"

TEXT, BINARY, CLOSE, PING, PONG = 0x1, 0x2, 0x8, 0x9, 0xA
CONTINUATION = 0x0

NORMAL, PROTOCOL_ERROR, BAD_DATA, POLICY, TOO_BIG = 1000, 1002, 1007, 1008, 1009


class Closed(Exception):
    """The connection is closed; ``code`` is the close status when known."""

    def __init__(self, code: int | None = None) -> None:
        super().__init__(code)
        self.code = code


class HandshakeError(Exception):
    """The request is not a WebSocket upgrade this server accepts."""


def accept_key(key: str) -> str:
    """The ``Sec-WebSocket-Accept`` value for a client's key."""
    digest = hashlib.sha1((key + GUID).encode()).digest()
    return base64.b64encode(digest).decode()


def encode_frame(opcode: int, payload: bytes, mask: bool = False) -> bytes:
    """One final frame; clients must mask, servers must not."""
    n = len(payload)
    head = bytearray([0x80 | opcode])
    bit = 0x80 if mask else 0
    if n < 126:
        head.append(bit | n)
    elif n < 1 << 16:
        head.append(bit | 126)
        head += struct.pack("!H", n)
    else:
        head.append(bit | 127)
        head += struct.pack("!Q", n)
    if not mask:
        return bytes(head) + payload
    key = os.urandom(4)
    return bytes(head) + key + _unmask(payload, key)


def _unmask(data: bytes, key: bytes) -> bytes:
    n = len(data)
    if not n:
        return data
    pad = (key * (n // 4 + 1))[:n]
    return (int.from_bytes(data, "big") ^ int.from_bytes(pad, "big")).to_bytes(n, "big")


def parse_frame(
    buf: bytearray, max_size: int, masked: bool = True
) -> tuple[bool, int, bytes] | None:
    """Pop one ``(fin, opcode, payload)`` off *buf*, or None while it is incomplete.

    *masked* says whether frames must carry a mask (true for a server reading
    a client). Raises ``Closed`` with the status to send for a bad frame.
    """
    if len(buf) < 2:
        return None
    b0, b1 = buf[0], buf[1]
    fin, opcode, length = bool(b0 & 0x80), b0 & 0x0F, b1 & 0x7F
    if b0 & 0x70 or bool(b1 & 0x80) != masked:
        raise Closed(PROTOCOL_ERROR)
    if opcode not in (CONTINUATION, TEXT, BINARY, CLOSE, PING, PONG):
        raise Closed(PROTOCOL_ERROR)
    if opcode >= CLOSE and (not fin or length > 125):
        raise Closed(PROTOCOL_ERROR)
    pos = 2
    if length == 126:
        if len(buf) < 4:
            return None
        (length,) = struct.unpack_from("!H", buf, 2)
        pos = 4
    elif length == 127:
        if len(buf) < 10:
            return None
        (length,) = struct.unpack_from("!Q", buf, 2)
        pos = 10
    if length > max_size:
        raise Closed(TOO_BIG)
    key = b""
    if masked:
        key = bytes(buf[pos : pos + 4])
        pos += 4
    if len(buf) < pos + length:
        return None
    payload = bytes(buf[pos : pos + length])
    del buf[: pos + length]
    return fin, opcode, _unmask(payload, key) if masked else payload


class Server:
    """One accepted connection. ``receive`` blocks; ``send`` is thread-safe."""

    def __init__(
        self, sock: socket.socket, ping_interval: float | None, max_message_size: int
    ) -> None:
        self.sock = sock
        self.ping_interval = ping_interval
        self.max_message_size = max_message_size
        self._buf = bytearray()
        self._send_lock = threading.Lock()
        self._closed = False
        self._pong = True
        self._next_ping = time.monotonic() + (ping_interval or 0)

    def send(self, data: str | bytes) -> None:
        """Send one text (str) or binary (bytes) message."""
        if isinstance(data, str):
            self._send(TEXT, data.encode())
        else:
            self._send(BINARY, data)

    def _send(self, opcode: int, payload: bytes) -> None:
        with self._send_lock:
            if self._closed:
                raise Closed()
            self.sock.sendall(encode_frame(opcode, payload))

    def receive(self, timeout: float | None = None) -> str | bytes | None:
        """The next whole message, or None after *timeout* seconds of quiet."""
        deadline = None if timeout is None else time.monotonic() + timeout
        parts: list[bytes] = []
        kind = 0
        while True:
            frame = self._next_frame(deadline)
            if frame is None:
                return None
            fin, opcode, payload = frame
            if opcode == PING:
                self._send(PONG, payload)
                continue
            if opcode == PONG:
                self._pong = True
                continue
            if opcode == CLOSE:
                code = (
                    struct.unpack("!H", payload[:2])[0] if len(payload) >= 2 else None
                )
                self.close(code or NORMAL)
                raise Closed(code)
            if (opcode == CONTINUATION) != bool(parts):
                self._fail(PROTOCOL_ERROR)
            kind = kind or opcode
            parts.append(payload)
            if sum(len(p) for p in parts) > self.max_message_size:
                self._fail(TOO_BIG)
            if not fin:
                continue
            data = b"".join(parts)
            if kind == BINARY:
                return data
            try:
                return data.decode("utf-8")
            except UnicodeDecodeError:
                self._fail(BAD_DATA)

    def _next_frame(self, deadline: float | None) -> tuple[bool, int, bytes] | None:
        """Read until one frame is whole, pinging on schedule; None at *deadline*."""
        while True:
            try:
                frame = parse_frame(self._buf, self.max_message_size)
            except Closed as exc:
                self.close(exc.code or PROTOCOL_ERROR)
                raise
            if frame is not None:
                return frame
            now = time.monotonic()
            if self._closed:
                raise Closed()
            if self.ping_interval and now >= self._next_ping:
                self._ping()
                continue
            if deadline is not None and now >= deadline:
                return None
            waits = [d - now for d in (deadline,) if d is not None]
            if self.ping_interval:
                waits.append(self._next_ping - now)
            wait = max(0.0, min(waits)) if waits else None
            readable, _, _ = select.select([self.sock], [], [], wait)
            if not readable:
                continue
            chunk = self.sock.recv(65536)
            if not chunk:
                self._closed = True
                raise Closed()
            self._buf += chunk

    def _ping(self) -> None:
        """Drop a peer that ignored the last ping, else send the next one."""
        if not self._pong:
            self._fail(POLICY)
        self._pong = False
        self._next_ping = time.monotonic() + (self.ping_interval or 0)
        self._send(PING, b"")

    def _fail(self, code: int) -> NoReturn:
        self.close(code)
        raise Closed(code)

    def close(self, code: int = NORMAL) -> None:
        """Send a close frame once, then shut the socket.

        A writer stuck on a stalled peer holds the send lock; after a second the
        socket is shut without the frame, which also unblocks that writer.
        """
        locked = self._send_lock.acquire(timeout=1)
        try:
            if self._closed:
                return
            self._closed = True
            if locked:
                self.sock.sendall(encode_frame(CLOSE, struct.pack("!H", code)))
            self.sock.shutdown(socket.SHUT_RDWR)
        except OSError:
            pass
        finally:
            if locked:
                self._send_lock.release()


def accept(
    environ: dict[str, Any], ping_interval: float | None, max_message_size: int
) -> Server:
    """Answer a WebSocket upgrade; raises ``HandshakeError`` for anything else."""
    sock = environ.get("werkzeug.socket")
    key = environ.get("HTTP_SEC_WEBSOCKET_KEY", "")
    upgrade = environ.get("HTTP_UPGRADE", "").lower()
    connection = environ.get("HTTP_CONNECTION", "").lower()
    if sock is None or upgrade != "websocket" or "upgrade" not in connection:
        raise HandshakeError("Not a WebSocket upgrade")
    if environ.get("HTTP_SEC_WEBSOCKET_VERSION") != "13" or not key:
        raise HandshakeError("Unsupported WebSocket version")
    try:
        if len(base64.b64decode(key, validate=True)) != 16:
            raise HandshakeError("Bad WebSocket key")
    except ValueError as exc:
        raise HandshakeError("Bad WebSocket key") from exc
    sock.sendall(
        (
            "HTTP/1.1 101 Switching Protocols\r\n"
            "Upgrade: websocket\r\n"
            "Connection: Upgrade\r\n"
            f"Sec-WebSocket-Accept: {accept_key(key)}\r\n\r\n"
        ).encode()
    )
    return Server(sock, ping_interval, max_message_size)
