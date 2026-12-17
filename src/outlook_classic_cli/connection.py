"""Synchronous COM connection to classic Outlook for the CLI.

The MCP server ran COM on a dedicated STA thread because an async event
loop can't block on COM. A CLI is a single-shot process: we run one
command and exit, so we just initialize COM on the main thread (which is
STA) and hold the ``Outlook.Application`` handle for the life of the
command.

Late-bound (``dynamic.Dispatch``) is used on purpose — a cached typed
proxy from pywin32's gencache carries thread affinity that breaks when
the typelib was pre-warmed in another process. The dynamic wrapper is
pure ``IDispatch::Invoke``: slower per call, but marshals correctly.
"""

from __future__ import annotations

import logging
import subprocess
import time
from typing import Any

logger = logging.getLogger("outlook_classic_cli.connection")

# Cold-launching Outlook from a fully closed state can take 15-25s before
# the MAPI session answers ``CurrentUser.Name``. Poll up to this long.
_ATTACH_TIMEOUT_SEC = 60


class OutlookConnectionError(RuntimeError):
    """Raised when we can't attach to (or launch) classic Outlook."""


def _find_outlook_exe() -> str | None:
    """Look up OUTLOOK.EXE via the App Paths registry key."""
    try:
        import winreg
    except ImportError:
        return None
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            with winreg.OpenKey(
                hive,
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE",
            ) as key:
                path, _ = winreg.QueryValueEx(key, None)
                if path:
                    return path
        except OSError:
            continue
    return None


def _launch_outlook() -> bool:
    """Spawn OUTLOOK.EXE detached from this process. Returns True if started."""
    path = _find_outlook_exe()
    if not path:
        logger.warning("Could not locate OUTLOOK.EXE in registry App Paths")
        return False
    try:
        flags = 0
        # DETACHED_PROCESS so Outlook outlives this CLI process.
        flags |= getattr(subprocess, "DETACHED_PROCESS", 0)
        flags |= getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        subprocess.Popen(  # noqa: S603 - path comes from HKLM registry
            [path],
            creationflags=flags,
            close_fds=True,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        logger.info("Launched Outlook from %s", path)
        return True
    except OSError as exc:
        logger.warning("Failed to launch Outlook (%s): %s", path, exc)
        return False


class OutlookConnection:
    """Owns COM init and the Outlook.Application / MAPI namespace handles.

    Use as a context manager so ``CoUninitialize`` always runs::

        with OutlookConnection() as (outlook, namespace):
            data = mail.list_mails(outlook, namespace, folder="inbox")
    """

    def __init__(self, attach_timeout: int = _ATTACH_TIMEOUT_SEC) -> None:
        self._attach_timeout = attach_timeout
        self.outlook: Any = None
        self.namespace: Any = None
        self.mailbox_name: str = "?"
        self._com_initialized = False

    def __enter__(self) -> tuple[Any, Any]:
        import pythoncom

        # Outlook is STA-only. DISABLE_OLE1DDE matches what Office itself
        # initializes COM with on its threads.
        pythoncom.CoInitializeEx(
            pythoncom.COINIT_APARTMENTTHREADED | pythoncom.COINIT_DISABLE_OLE1DDE
        )
        self._com_initialized = True
        self._attach()
        return self.outlook, self.namespace

    def __exit__(self, exc_type, exc, tb) -> None:
        if self._com_initialized:
            import pythoncom

            pythoncom.CoUninitialize()
            self._com_initialized = False

    def _attach(self) -> None:
        """Bind ``self.outlook`` / ``self.namespace``, launching Outlook if needed.

        When Outlook is not running, ``Dispatch()`` spawns OUTLOOK.EXE but
        the MAPI session isn't immediately usable — ``CurrentUser.Name``
        raises until the profile finishes loading. We poll, and if the
        first attempt fails we also kick off OUTLOOK.EXE ourselves in case
        Dispatch's auto-launch was blocked.
        """
        from win32com.client import dynamic

        deadline = time.monotonic() + self._attach_timeout
        launched = False
        stage = "init"
        last_exc: BaseException | None = None
        while time.monotonic() < deadline:
            try:
                stage = "Dispatch(Outlook.Application)"
                outlook = dynamic.Dispatch("Outlook.Application")
                stage = "GetNamespace('MAPI')"
                namespace = outlook.GetNamespace("MAPI")
                stage = "CurrentUser.Name"
                self.mailbox_name = str(namespace.CurrentUser.Name)
                self.outlook = outlook
                self.namespace = namespace
                logger.info("Attached to Outlook (mailbox: %s)", self.mailbox_name)
                return
            except BaseException as exc:  # noqa: BLE001
                last_exc = exc
                if not launched:
                    logger.info(
                        "Outlook not ready (stage=%s): %s - launching it",
                        stage,
                        exc,
                    )
                    _launch_outlook()
                    launched = True
                time.sleep(1.5)

        raise OutlookConnectionError(
            f"Could not connect to Outlook during '{stage}' after "
            f"{self._attach_timeout}s: {last_exc}. If Outlook didn't "
            "auto-launch, open classic Outlook manually and retry."
        )
