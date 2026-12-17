"""Unit tests for src/outlook_classic_cli/server/app.py helpers not reachable via HTTP routes:
``_resolve_poll_interval`` (env var parsing) and ``main`` (the
``python -m outlook_classic_cli.server.app`` entry point).
"""

from __future__ import annotations

from outlook_classic_cli.server.app import _resolve_poll_interval, main


def test_resolve_poll_interval_uses_explicit_value(monkeypatch):
    monkeypatch.delenv("OL_POLL_INTERVAL", raising=False)
    assert _resolve_poll_interval(5.0) == 5.0


def test_resolve_poll_interval_reads_env_var(monkeypatch):
    monkeypatch.setenv("OL_POLL_INTERVAL", "7.5")
    assert _resolve_poll_interval(None) == 7.5


def test_resolve_poll_interval_falls_back_on_invalid_env_var(monkeypatch):
    monkeypatch.setenv("OL_POLL_INTERVAL", "not-a-number")
    from outlook_classic_cli.server.worker import DEFAULT_POLL_INTERVAL_SEC

    assert _resolve_poll_interval(None) == DEFAULT_POLL_INTERVAL_SEC


def test_resolve_poll_interval_default_when_unset(monkeypatch):
    monkeypatch.delenv("OL_POLL_INTERVAL", raising=False)
    from outlook_classic_cli.server.worker import DEFAULT_POLL_INTERVAL_SEC

    assert _resolve_poll_interval(None) == DEFAULT_POLL_INTERVAL_SEC


def test_main_invokes_uvicorn_with_parsed_args(monkeypatch):
    calls = {}

    def fake_run(app, host, port):
        calls["host"] = host
        calls["port"] = port

    monkeypatch.setattr("uvicorn.run", fake_run)
    monkeypatch.setattr(
        "sys.argv",
        ["ol-server", "--host", "0.0.0.0", "--port", "9001"],
    )

    main()

    assert calls == {"host": "0.0.0.0", "port": 9001}
