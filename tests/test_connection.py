"""Tests for outlook_classic_cli.connection — OutlookConnection / _find_outlook_exe / _launch_outlook."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="connection module imports pywin32/winreg"
)


class FakeNamespace:
    def __init__(self, name="Alice Example"):
        class _CurrentUser:
            Name = name

        self.CurrentUser = _CurrentUser()


class FakeOutlookApp:
    def __init__(self, namespace):
        self._namespace = namespace

    def GetNamespace(self, kind):
        assert kind == "MAPI"
        return self._namespace


def test_find_outlook_exe_returns_path_from_first_hive(monkeypatch):
    import winreg

    from outlook_classic_cli.connection import _find_outlook_exe

    class FakeKey:
        def __enter__(self):
            return self

        def __exit__(self, *exc_info):
            return False

    def fake_open_key(hive, subkey):
        assert hive == winreg.HKEY_CURRENT_USER
        return FakeKey()

    def fake_query_value_ex(key, name):
        return (r"C:\Program Files\Microsoft Office\OUTLOOK.EXE", 1)

    monkeypatch.setattr(winreg, "OpenKey", fake_open_key)
    monkeypatch.setattr(winreg, "QueryValueEx", fake_query_value_ex)

    assert _find_outlook_exe() == r"C:\Program Files\Microsoft Office\OUTLOOK.EXE"


def test_find_outlook_exe_falls_back_to_second_hive(monkeypatch):
    import winreg

    from outlook_classic_cli.connection import _find_outlook_exe

    class FakeKey:
        def __enter__(self):
            return self

        def __exit__(self, *exc_info):
            return False

    def fake_open_key(hive, subkey):
        if hive == winreg.HKEY_CURRENT_USER:
            raise OSError("not found")
        return FakeKey()

    def fake_query_value_ex(key, name):
        return (r"C:\OUTLOOK.EXE", 1)

    monkeypatch.setattr(winreg, "OpenKey", fake_open_key)
    monkeypatch.setattr(winreg, "QueryValueEx", fake_query_value_ex)

    assert _find_outlook_exe() == r"C:\OUTLOOK.EXE"


def test_find_outlook_exe_returns_none_when_not_found_anywhere(monkeypatch):
    import winreg

    from outlook_classic_cli.connection import _find_outlook_exe

    def fake_open_key(hive, subkey):
        raise OSError("not found")

    monkeypatch.setattr(winreg, "OpenKey", fake_open_key)

    assert _find_outlook_exe() is None


def test_launch_outlook_returns_false_when_exe_not_located(monkeypatch):
    import outlook_classic_cli.connection as conn

    monkeypatch.setattr(conn, "_find_outlook_exe", lambda: None)

    assert conn._launch_outlook() is False


def test_launch_outlook_spawns_process_and_returns_true(monkeypatch):
    import subprocess

    import outlook_classic_cli.connection as conn

    monkeypatch.setattr(conn, "_find_outlook_exe", lambda: r"C:\OUTLOOK.EXE")

    calls = []

    class FakePopen:
        def __init__(self, args, **kwargs):
            calls.append((args, kwargs))

    monkeypatch.setattr(subprocess, "Popen", FakePopen)

    assert conn._launch_outlook() is True
    assert calls[0][0] == [r"C:\OUTLOOK.EXE"]


def test_launch_outlook_returns_false_on_popen_oserror(monkeypatch):
    import subprocess

    import outlook_classic_cli.connection as conn

    monkeypatch.setattr(conn, "_find_outlook_exe", lambda: r"C:\OUTLOOK.EXE")

    def raising_popen(*args, **kwargs):
        raise OSError("access denied")

    monkeypatch.setattr(subprocess, "Popen", raising_popen)

    assert conn._launch_outlook() is False


@pytest.fixture
def fake_pythoncom(monkeypatch):
    """Stub out the real COM apartment calls.

    ``OutlookConnection.__enter__``/``__exit__`` call the real
    ``pythoncom.CoInitializeEx``/``CoUninitialize``. If a test lets those
    run for real, they mutate the *process-wide* COM apartment on this
    thread — which corrupts any other COM connection alive on the same
    thread in the same pytest session (e.g. the session-scoped live-test
    connection in ``tests/live/conftest.py``), producing "Object is not
    connected to server" errors elsewhere even though Outlook itself never
    closed. Every test that drives the real ``OutlookConnection`` context
    manager must stub these out.
    """
    import pythoncom

    calls = {"init": 0, "uninit": 0}
    monkeypatch.setattr(pythoncom, "CoInitializeEx", lambda *a, **k: calls.__setitem__("init", calls["init"] + 1))
    monkeypatch.setattr(pythoncom, "CoUninitialize", lambda: calls.__setitem__("uninit", calls["uninit"] + 1))
    return calls


def test_outlook_connection_attaches_and_detaches(monkeypatch, fake_pythoncom):
    from win32com.client import dynamic

    from outlook_classic_cli.connection import OutlookConnection

    namespace = FakeNamespace(name="Alice Example")
    app = FakeOutlookApp(namespace)
    monkeypatch.setattr(dynamic, "Dispatch", lambda _prog_id: app)

    conn = OutlookConnection()
    with conn as (outlook, ns):
        assert outlook is app
        assert ns is namespace
        assert conn.mailbox_name == "Alice Example"
    assert conn._com_initialized is False
    assert fake_pythoncom == {"init": 1, "uninit": 1}


def test_outlook_connection_retries_then_succeeds(monkeypatch, fake_pythoncom):
    from win32com.client import dynamic

    import outlook_classic_cli.connection as conn_mod

    namespace = FakeNamespace()
    app = FakeOutlookApp(namespace)

    attempts = {"n": 0}

    def flaky_dispatch(_prog_id):
        attempts["n"] += 1
        if attempts["n"] < 3:
            raise RuntimeError("not ready yet")
        return app

    monkeypatch.setattr(dynamic, "Dispatch", flaky_dispatch)
    monkeypatch.setattr(conn_mod.time, "sleep", lambda _secs: None)
    launch_calls = []
    monkeypatch.setattr(conn_mod, "_launch_outlook", lambda: launch_calls.append(True) or True)

    conn = conn_mod.OutlookConnection()
    with conn as (outlook, ns):
        assert outlook is app
        assert ns is namespace

    assert attempts["n"] == 3
    # Outlook is only launched once, on the first failed attempt.
    assert launch_calls == [True]


def test_outlook_connection_raises_after_timeout(monkeypatch, fake_pythoncom):
    from win32com.client import dynamic

    import outlook_classic_cli.connection as conn_mod
    from outlook_classic_cli.connection import OutlookConnectionError

    def always_fails(_prog_id):
        raise RuntimeError("Outlook is not responding")

    monkeypatch.setattr(dynamic, "Dispatch", always_fails)
    monkeypatch.setattr(conn_mod, "_launch_outlook", lambda: False)
    monkeypatch.setattr(conn_mod.time, "sleep", lambda _secs: None)

    # Fake a clock that jumps straight past the deadline after the first read.
    clock = {"calls": 0}

    def fake_monotonic():
        clock["calls"] += 1
        return 0.0 if clock["calls"] <= 1 else 1000.0

    monkeypatch.setattr(conn_mod.time, "monotonic", fake_monotonic)

    conn = conn_mod.OutlookConnection(attach_timeout=1)
    with pytest.raises(OutlookConnectionError, match="Could not connect to Outlook"):
        conn.__enter__()
    # __enter__ raised before returning, so nothing ever called __exit__ for
    # this instance — confirm the leaked CoInitializeEx is at least visible
    # here rather than silently corrupting a real apartment.
    assert fake_pythoncom == {"init": 1, "uninit": 0}
