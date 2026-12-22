import socket
import struct
import threading

import pytest

import _ws_client
import websocket_server as wss


@pytest.fixture
def pair():
    """A Server on one end of a socketpair and a raw client on the other."""
    a, b = socket.socketpair()
    server = wss.Server(a, ping_interval=None, max_message_size=64)
    client = _ws_client.Client(b, b"")
    yield server, client
    a.close()
    b.close()


def _frame(opcode, payload, fin=True):
    raw = bytearray(wss.encode_frame(opcode, payload, mask=True))
    if not fin:
        raw[0] &= 0x7F
    return bytes(raw)


def test_accept_key_matches_the_rfc_example():
    assert wss.accept_key("dGhlIHNhbXBsZSBub25jZQ==") == "s3pPLMBiTxaQ9kYGzzhZRbK+xOo="


@pytest.mark.parametrize("size", [0, 5, 125, 126, 65535, 65536])
def test_frames_round_trip_at_every_length_boundary(size):
    payload = bytes(range(256)) * (size // 256 + 1)
    payload = payload[:size]
    buf = bytearray(wss.encode_frame(wss.BINARY, payload, mask=True))
    assert wss.parse_frame(buf, 1 << 20) == (True, wss.BINARY, payload)
    assert buf == bytearray()


def test_partial_frames_wait_for_more_bytes():
    whole = wss.encode_frame(wss.TEXT, b"hello", mask=True)
    buf = bytearray(whole[:4])
    assert wss.parse_frame(buf, 64) is None
    buf += whole[4:]
    assert wss.parse_frame(buf, 64) == (True, wss.TEXT, b"hello")


def test_server_reads_text_and_reassembles_fragments(pair):
    server, client = pair
    client.send("one")
    assert server.receive(timeout=1) == "one"
    client.send_frame(_frame(wss.TEXT, b"tw", fin=False))
    client.send_frame(_frame(wss.PING, b"p"))
    client.send_frame(_frame(wss.CONTINUATION, b"o"))
    assert server.receive(timeout=1) == "two"
    assert client.frame() == (True, wss.PONG, b"p")


def test_server_sends_unmasked_text(pair):
    server, client = pair
    server.send('{"a":1}')
    assert client.receive() == '{"a":1}'


def test_receive_times_out_quietly(pair):
    server, _client = pair
    assert server.receive(timeout=0.05) is None


@pytest.mark.parametrize(
    ("frame", "code"),
    [
        (wss.encode_frame(wss.TEXT, b"x"), wss.PROTOCOL_ERROR),
        (_frame(wss.TEXT, b"x" * 65), wss.TOO_BIG),
        (_frame(wss.TEXT, b"\xff\xfe"), wss.BAD_DATA),
        (_frame(wss.CONTINUATION, b"x"), wss.PROTOCOL_ERROR),
    ],
    # Masks are random, so xdist workers need fixed ids to agree.
    ids=["unmasked", "too_big", "bad_utf8", "stray_continuation"],
)
def test_bad_frames_close_with_a_status(pair, frame, code):
    server, client = pair
    client.send_frame(frame)
    with pytest.raises(wss.Closed) as caught:
        server.receive(timeout=1)
    assert caught.value.code == code
    assert client.frame() == (True, wss.CLOSE, struct.pack("!H", code))
    with pytest.raises(wss.Closed):
        server.send("late")


def test_fragments_count_toward_the_size_cap(pair):
    server, client = pair
    client.send_frame(_frame(wss.TEXT, b"x" * 40, fin=False))
    client.send_frame(_frame(wss.CONTINUATION, b"x" * 40))
    with pytest.raises(wss.Closed) as caught:
        server.receive(timeout=1)
    assert caught.value.code == wss.TOO_BIG


def test_client_close_is_echoed(pair):
    server, client = pair
    client.send_frame(_frame(wss.CLOSE, struct.pack("!H", 1001)))
    with pytest.raises(wss.Closed) as caught:
        server.receive(timeout=1)
    assert caught.value.code == 1001
    assert client.frame() == (True, wss.CLOSE, struct.pack("!H", 1001))


def test_idle_peer_is_pinged_then_dropped():
    a, b = socket.socketpair()
    server = wss.Server(a, ping_interval=0.05, max_message_size=64)
    client = _ws_client.Client(b, b"")
    try:
        assert server.receive(timeout=0.08) is None
        assert client.frame(timeout=1) == (True, wss.PING, b"")
        with pytest.raises(wss.Closed) as caught:
            server.receive(timeout=1)
        assert caught.value.code == wss.POLICY
    finally:
        a.close()
        b.close()


def test_a_pong_keeps_the_peer(pair):
    a, b = socket.socketpair()
    server = wss.Server(a, ping_interval=0.05, max_message_size=64)
    client = _ws_client.Client(b, b"")
    answered = threading.Event()

    def answer():
        for _ in range(3):
            client.receive(timeout=0.2)
        answered.set()

    thread = threading.Thread(target=answer)
    thread.start()
    try:
        assert server.receive(timeout=0.3) is None
    finally:
        thread.join()
        a.close()
        b.close()
