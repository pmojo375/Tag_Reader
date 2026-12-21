"""Tests for bounded PLC connection timeouts, safe socket recv, and instant cancellation."""

import socket
import threading
import time

import pytest

from tag_reader_app.plc_client import PlcSessionManager


def _start_tcp_server(mode: str):
    """Start a local TCP server in a daemon thread.

    mode='blackhole': accepts connection and holds it open without sending anything.
    mode='close': accepts connection and closes it immediately (tests recv returning b'').
    """
    server = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    server.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    server.bind(("127.0.0.1", 0))
    server.listen(5)
    server.settimeout(0.2)
    port = server.getsockname()[1]

    stop_event = threading.Event()
    held_clients: list[socket.socket] = []

    def _serve() -> None:
        while not stop_event.is_set():
            try:
                conn, _ = server.accept()
            except socket.timeout:
                continue
            except OSError:
                break
            if mode == "close":
                try:
                    conn.close()
                except OSError:
                    pass
            else:
                held_clients.append(conn)

    thread = threading.Thread(target=_serve, daemon=True)
    thread.start()

    def _cleanup() -> None:
        stop_event.set()
        for c in held_clients:
            try:
                c.close()
            except OSError:
                pass
        try:
            server.close()
        except OSError:
            pass
        thread.join(timeout=1.0)

    return port, _cleanup


def test_unreachable_ip_times_out_promptly():
    session = PlcSessionManager()
    start = time.monotonic()
    with pytest.raises((TimeoutError, ConnectionError)):
        session.connect("192.0.2.1", timeout=1.0)
    elapsed = time.monotonic() - start
    assert elapsed < 2.5, f"Expected fast timeout, took {elapsed:.2f}s"


def test_blackhole_tcp_server_times_out_promptly():
    port, cleanup = _start_tcp_server("blackhole")
    try:
        session = PlcSessionManager()
        start = time.monotonic()
        with pytest.raises((TimeoutError, ConnectionError)):
            session.connect(f"127.0.0.1:{port}", timeout=1.0)
        elapsed = time.monotonic() - start
        assert 0.8 <= elapsed < 2.8, f"Expected ~1s timeout, took {elapsed:.2f}s"
    finally:
        cleanup()


def test_immediate_close_server_fails_without_infinite_loop():
    port, cleanup = _start_tcp_server("close")
    try:
        session = PlcSessionManager()
        start = time.monotonic()
        with pytest.raises(ConnectionError, match="closed|connect"):
            session.connect(f"127.0.0.1:{port}", timeout=3.0)
        elapsed = time.monotonic() - start
        assert elapsed < 1.5, f"Expected immediate failure on closed socket, took {elapsed:.2f}s"
    finally:
        cleanup()


def test_cancel_aborts_blackhole_connect_immediately():
    port, cleanup = _start_tcp_server("blackhole")
    try:
        session = PlcSessionManager()
        cancel_event = threading.Event()

        def _trigger_cancel() -> None:
            time.sleep(0.2)
            cancel_event.set()
            session.abort_pending()

        threading.Thread(target=_trigger_cancel, daemon=True).start()
        start = time.monotonic()
        with pytest.raises(InterruptedError, match="cancelled"):
            session.connect(f"127.0.0.1:{port}", timeout=10.0, cancel_event=cancel_event)
        elapsed = time.monotonic() - start
        assert elapsed < 1.5, f"Expected fast cancel abort, took {elapsed:.2f}s"
    finally:
        cleanup()


def test_cancel_and_timeout_on_sim_slow():
    session = PlcSessionManager()
    start = time.monotonic()
    with pytest.raises(TimeoutError):
        session.connect("sim://slow", timeout=0.6)
    assert time.monotonic() - start < 1.5

    cancel_event = threading.Event()
    threading.Timer(0.15, cancel_event.set).start()
    start = time.monotonic()
    with pytest.raises(InterruptedError):
        session.connect("sim://slow", timeout=10.0, cancel_event=cancel_event)
    assert time.monotonic() - start < 1.0


def test_invalid_hostname_fails_promptly():
    session = PlcSessionManager()
    start = time.monotonic()
    with pytest.raises((TimeoutError, ConnectionError)):
        session.connect("nonexistent.invalid", timeout=1.0)
    assert time.monotonic() - start < 2.5


def test_slow_tag_upload_reports_progress_and_can_be_cancelled():
    session = PlcSessionManager()
    messages: list[str] = []
    cancel_event = threading.Event()

    def _status(msg: str) -> None:
        messages.append(msg)
        if msg.startswith("Uploading tag list from PLC: "):
            cancel_event.set()

    start = time.monotonic()
    with pytest.raises(InterruptedError):
        session.connect(
            "sim://slowtags", timeout=0.5, cancel_event=cancel_event, status_cb=_status
        )
    elapsed = time.monotonic() - start
    assert elapsed < 3.5, f"Cancel during tag upload should be prompt, took {elapsed:.2f}s"
    assert any("Uploading tag list" in m for m in messages)
    assert any("tags" in m for m in messages)
    assert not session.is_connected


def test_slow_tag_upload_is_not_bounded_by_connect_timeout():
    """The connect timeout (0.5s) must not abort a healthy-but-slow tag upload."""
    session = PlcSessionManager()
    info = session.connect("sim://slowtags", timeout=0.5)
    assert info["tags"]
    assert session.is_connected
    session.disconnect()
