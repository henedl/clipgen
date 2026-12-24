"""A minimal WebSocket client for tests, built on ``websocket_server``'s frame codec."""

import base64
import os
import select
import socket
import struct
import time
from urllib.parse import urlsplit

import websocket_server as wss


class Refused(Exception):
    """The server answered the upgrade with something other than 101."""

    def __init__(self, status_code: int) -> None:
        super().__init__(status_code)
        self.status_code = status_code


class Client:
    def __init__(self, sock: socket.socket, buf: bytes) -> None:
        self.sock = sock
        self.buf = bytearray(buf)

    def send(self, text: str) -> None:
        self.sock.sendall(wss.encode_frame(wss.TEXT, text.encode(), mask=True))

    def send_frame(self, frame: bytes) -> None:
        self.sock.sendall(frame)

    def frame(self, timeout: float = 5.0) -> tuple[bool, int, bytes] | None:
        """The next raw frame from the server, or None after *timeout*."""
        deadline = time.monotonic() + timeout
        while True:
            frame = wss.parse_frame(self.buf, 1 << 24, masked=False)
            if frame is not None:
                return frame
            left = deadline - time.monotonic()
            if left <= 0 or not select.select([self.sock], [], [], left)[0]:
                return None
            chunk = self.sock.recv(65536)
            if not chunk:
                raise wss.Closed()
            self.buf += chunk

    def receive(self, timeout: float = 5.0) -> str | None:
        """The next text message, answering pings on the way."""
        while True:
            frame = self.frame(timeout)
            if frame is None:
                return None
            _fin, opcode, payload = frame
            if opcode == wss.PING:
                self.sock.sendall(wss.encode_frame(wss.PONG, payload, mask=True))
            elif opcode == wss.CLOSE:
                raise wss.Closed(
                    struct.unpack("!H", payload[:2])[0] if payload else None
                )
            elif opcode == wss.TEXT:
                return payload.decode()

    def close(self) -> None:
        try:
            self.sock.sendall(
                wss.encode_frame(wss.CLOSE, struct.pack("!H", 1000), mask=True)
            )
        except OSError:
            pass
        self.sock.close()


def connect(url: str, headers: dict[str, str] | None = None, host: str = "") -> Client:
    parts = urlsplit(url)
    sock = socket.create_connection((parts.hostname, parts.port), timeout=5)
    sock.settimeout(None)
    key = base64.b64encode(os.urandom(16)).decode()
    lines = [
        f"GET {parts.path}?{parts.query} HTTP/1.1",
        f"Host: {host or f'{parts.hostname}:{parts.port}'}",
        "Upgrade: websocket",
        "Connection: Upgrade",
        f"Sec-WebSocket-Key: {key}",
        "Sec-WebSocket-Version: 13",
    ] + [f"{k}: {v}" for k, v in (headers or {}).items()]
    sock.sendall(("\r\n".join(lines) + "\r\n\r\n").encode())
    data = b""
    while b"\r\n\r\n" not in data:
        chunk = sock.recv(4096)
        if not chunk:
            break
        data += chunk
    head, _, rest = data.partition(b"\r\n\r\n")
    status = int(head.split(b" ", 2)[1]) if head else 0
    if status != 101:
        sock.close()
        raise Refused(status)
    if f"Sec-WebSocket-Accept: {wss.accept_key(key)}".encode() not in head:
        sock.close()
        raise Refused(status)
    return Client(sock, rest)
