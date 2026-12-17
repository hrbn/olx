"""Tests for outlook_classic_cli.server.worker.ComWorker."""

from __future__ import annotations

import sys
import time
import types

import pytest

for _name in ("pythoncom", "win32com", "win32com.client"):
    sys.modules.setdefault(_name, types.ModuleType(_name))
sys.modules["win32com"].client = sys.modules["win32com.client"]  # type: ignore[attr-defined]


class FakeConnection:
    instances: list["FakeConnection"] = []

    def __init__(self, attach_timeout=60):
        self.attach_timeout = attach_timeout
        self.entered = False
        self.exited = False
        self.mailbox_name = "test@example.com"
        FakeConnection.instances.append(self)

    def __enter__(self):
        self.entered = True
        return ("FAKE_OUTLOOK", "FAKE_NAMESPACE")

    def __exit__(self, *exc_info):
        self.exited = True


class FailingConnection:
    def __init__(self, attach_timeout=60):
        pass

    def __enter__(self):
        raise RuntimeError("Outlook not running")

    def __exit__(self, *exc_info):
        pass


@pytest.fixture(autouse=True)
def _reset_fake_connection():
    FakeConnection.instances.clear()
    yield
    FakeConnection.instances.clear()


def _wait_until(predicate, timeout=2.0):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if predicate():
            return True
        time.sleep(0.01)
    return False


def test_submit_after_stop_event_returns_worker_stopped():
    from outlook_classic_cli.server.worker import ComWorker, WorkerStopped

    worker = ComWorker()
    worker._stop_event.set()

    future = worker.submit(lambda outlook, ns: "unreachable")

    assert isinstance(future.exception(timeout=1), WorkerStopped)


def test_connect_sets_state_and_calls_on_connected(monkeypatch):
    monkeypatch.setattr("outlook_classic_cli.connection.OutlookConnection", FakeConnection)
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker()
    called = []
    worker.on_connected = lambda: called.append(True)

    worker._connect()

    assert worker.connected is True
    assert worker.outlook == "FAKE_OUTLOOK"
    assert worker.namespace == "FAKE_NAMESPACE"
    assert worker.mailbox_name == "test@example.com"
    assert called == [True]


def test_connect_tears_down_stale_connection_before_reconnecting(monkeypatch):
    monkeypatch.setattr("outlook_classic_cli.connection.OutlookConnection", FakeConnection)
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker()
    worker._connect()
    first = FakeConnection.instances[0]
    assert first.exited is False

    worker._connect()

    assert first.exited is True
    assert len(FakeConnection.instances) == 2


def test_start_stop_lifecycle(monkeypatch):
    monkeypatch.setattr("outlook_classic_cli.connection.OutlookConnection", FakeConnection)
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker()
    worker.start()

    assert _wait_until(lambda: worker.connected is True)

    worker.stop()

    assert worker.connected is False
    assert FakeConnection.instances[0].exited is True


def test_start_with_initial_connect_failure_does_not_crash_thread(monkeypatch):
    monkeypatch.setattr("outlook_classic_cli.connection.OutlookConnection", FailingConnection)
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker()
    worker.start()

    time.sleep(0.3)
    assert worker.connected is False

    worker.stop()


def test_submit_runs_operation_after_connecting(monkeypatch):
    monkeypatch.setattr("outlook_classic_cli.connection.OutlookConnection", FakeConnection)
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker()
    worker.start()
    assert _wait_until(lambda: worker.connected is True)

    future = worker.submit(lambda outlook, ns: (outlook, ns))
    assert future.result(timeout=2) == ("FAKE_OUTLOOK", "FAKE_NAMESPACE")

    worker.stop()


def test_submit_operation_error_sets_future_exception(monkeypatch):
    monkeypatch.setattr("outlook_classic_cli.connection.OutlookConnection", FakeConnection)
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker()
    worker.start()
    assert _wait_until(lambda: worker.connected is True)

    def boom(outlook, ns):
        raise ValueError("nope")

    future = worker.submit(boom)
    with pytest.raises(ValueError):
        future.result(timeout=2)
    assert worker.connected is True

    worker.stop()


def test_submit_disconnect_error_marks_worker_disconnected(monkeypatch):
    import pythoncom

    monkeypatch.setattr("outlook_classic_cli.connection.OutlookConnection", FakeConnection)
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker()
    worker.start()
    assert _wait_until(lambda: worker.connected is True)

    def disconnected(outlook, ns):
        raise pythoncom.com_error(-2147023174, "RPC server unavailable", None, None)

    future = worker.submit(disconnected)
    with pytest.raises(pythoncom.com_error):
        future.result(timeout=2)

    assert _wait_until(lambda: worker.connected is False)

    worker.stop()


def test_maybe_poll_invokes_on_poll_when_due():
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker(poll_interval=0)
    worker.connected = True
    worker.outlook = "O"
    worker.namespace = "N"
    calls = []
    worker.on_poll = lambda outlook, ns: calls.append((outlook, ns))

    result = worker._maybe_poll(time.monotonic() - 1000)

    assert calls == [("O", "N")]
    assert result > 0


def test_maybe_poll_skips_when_not_connected():
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker(poll_interval=0)
    worker.connected = False
    calls = []
    worker.on_poll = lambda outlook, ns: calls.append(True)

    last_poll = 123.0
    result = worker._maybe_poll(last_poll)

    assert calls == []
    assert result == last_poll


def test_maybe_poll_skips_when_no_on_poll_handler():
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker(poll_interval=0)
    worker.connected = True
    worker.on_poll = None

    last_poll = 55.0
    assert worker._maybe_poll(last_poll) == last_poll


def test_maybe_poll_respects_interval_not_yet_elapsed():
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker(poll_interval=1000)
    worker.connected = True
    calls = []
    worker.on_poll = lambda outlook, ns: calls.append(True)

    last_poll = time.monotonic()
    result = worker._maybe_poll(last_poll)

    assert calls == []
    assert result == last_poll


def test_maybe_poll_swallows_exceptions_from_on_poll():
    from outlook_classic_cli.server.worker import ComWorker

    worker = ComWorker(poll_interval=0)
    worker.connected = True

    def raising(outlook, ns):
        raise RuntimeError("poll blew up")

    worker.on_poll = raising

    result = worker._maybe_poll(time.monotonic() - 1000)

    assert result > 0


def test_drain_queue_fails_pending_futures():
    from concurrent.futures import Future

    from outlook_classic_cli.server.worker import ComWorker, WorkerStopped

    worker = ComWorker()
    pending = Future()
    already_done = Future()
    already_done.set_result("done")
    worker._queue.put((lambda o, n: None, pending))
    worker._queue.put((lambda o, n: None, already_done))

    worker._drain_queue()

    assert isinstance(pending.exception(), WorkerStopped)
    assert already_done.result() == "done"


def test_get_worker_reads_from_app_state():
    from outlook_classic_cli.server.worker import get_worker

    class FakeState:
        worker = "the-worker"

    class FakeApp:
        state = FakeState()

    class FakeRequest:
        app = FakeApp()

    assert get_worker(FakeRequest()) == "the-worker"
