"""The one thread that talks to Outlook, and how it attaches.

Outlook's COM objects belong to a single-threaded apartment: every call has to come from the thread that got them.
So one thread (STA) holds the connection and runs each piece of work handed to it (`Bridge.call`), one at a time,
while the MCP server's event loop waits without blocking.

Attaching is GetActiveObject only: the Outlook that is already running. Before every attach the process check runs
(outlook_process.check: OUTLOOK.EXE in this session, signed by Microsoft). There is no Dispatch, no launching, no
relaunching: when Outlook isn't open, or closes, the connection is dropped and the call answers "Outlook Classic is
not running; open it and try again".

A call that takes longer than `timeout` seconds (Outlook busy, or waiting on its own "a program is trying to access"
prompt) answers so; the thread finishes that call in the background before taking the next.

Who uses it: entrypoint.py/server.py (each tool call, through asyncio.to_thread), export.py (Bridge(timeout=None):
its stall watchdog limits it instead) and pages.py. The work functions it runs are client/*.py's, handed the
ReadOnly Outlook. Tests replace `check` and `attach` with the fake Outlook (tests/fakecom.py), so no test asks COM.
"""

from __future__ import annotations

import concurrent.futures
import logging
import queue
import threading
import time
from typing import Any, Callable

from . import outlook_process
from .readonly import ReadOnly

log = logging.getLogger("outlook_reader")
TIMEOUT = 60


class NotAvailable(RuntimeError):
    """Outlook can't be read just now. `code` is outlook_process's: not_running, new_outlook, unsigned."""

    def __init__(self, code: str, message: str):
        super().__init__(message)
        self.code = code


class Busy(RuntimeError):
    """Outlook didn't answer in time."""


def _com():
    """pywin32's COM modules, imported on the STA thread (tests replace Bridge.attach instead)."""
    import pythoncom
    import win32com.client

    return pythoncom, win32com.client


class Bridge:
    """The STA thread and the attached Outlook (as a ReadOnly proxy)."""

    def __init__(self, check: Callable[[], outlook_process.Status] = outlook_process.check,
                 timeout: float | None = TIMEOUT):
        """Start the STA thread at once (a daemon, so it never keeps the process alive). `check` is the process check
        run before every call; `timeout` the seconds `call` waits (None: wait as long as it takes)."""
        self.check, self.timeout = check, timeout
        self.app: ReadOnly | None = None
        self.work: queue.Queue = queue.Queue()
        self.thread = threading.Thread(target=self._loop, name="outlook-sta", daemon=True)
        self.thread.start()

    # --- on the STA thread -------------------------------------------------------------------------------------

    def _loop(self) -> None:
        """The STA thread: take (function, future) jobs one at a time until `close` puts None. A read that fails
        because Outlook went away under it drops the connection: when Outlook is closed the caller hears NotAvailable;
        when it's running again (restarted during the read) the read is done once more on a fresh connection, which
        is safe because a read changes nothing. Any other error reaches the caller as it is. A job its caller gave up
        on (cancelled) is skipped.

        "Went away" is a COM error that says so (connection_lost), or any error at all after which the connection no
        longer answers (_answers): pywin32 often hides the disconnect behind a bare AttributeError
        ("GetNamespace.GetDefaultFolder"), which used to reach the caller as that, and only the next read recovered."""
        pythoncom = None
        try:
            pythoncom, _ = _com()
            pythoncom.CoInitialize()   # this thread is a single-threaded apartment
        except ImportError:
            pass   # the tests' fake Outlook needs no COM
        while True:
            job = self.work.get()
            if job is None:
                break
            function, future = job
            if not future.set_running_or_notify_cancel():
                continue
            try:
                future.set_result(function(self._outlook()))
                continue
            except BaseException as error:  # noqa: BLE001 - handed back to the caller
                failed = error
            if not isinstance(failed, NotAvailable) and (connection_lost(failed) or not self._answers()):
                self.app = None
                try:
                    status = self.check()
                except Exception:  # noqa: BLE001 - the thread must outlive a failed check, or every call waits
                    status = None
                if status is not None and not status.ok:
                    failed = NotAvailable(status.code, status.message)
                elif status is not None:
                    # Outlook is running again: it was restarted during the read. Once more, on a fresh connection.
                    try:
                        future.set_result(function(self._outlook()))
                        continue
                    except BaseException as again:  # noqa: BLE001 - handed back to the caller
                        failed = again
            future.set_exception(failed)
        if pythoncom is not None:
            self.app = None
            pythoncom.CoUninitialize()

    def _outlook(self) -> ReadOnly:
        """The attached Outlook, checked: attached again when it was dropped or Outlook restarted."""
        status = self.check()
        if not status.ok:
            self.app = None
            raise NotAvailable(status.code, status.message)
        if self.app is not None:
            try:
                self.app.Name   # a cheap read: fails when Outlook has gone
                return self.app
            except Exception:  # noqa: BLE001 - a dead connection is dropped and made again
                self.app = None
        self.app = self.attach()
        return self.app

    def _answers(self) -> bool:
        """Whether the kept connection still answers a cheap read (Outlook's Name). True when there is none: then
        nothing was lost (the failure came before attaching, or was Outlook being closed, already said)."""
        if self.app is None:
            return True
        try:
            self.app.Name
            return True
        except Exception:  # noqa: BLE001 - any failure here means the connection is gone
            return False

    def attach(self) -> ReadOnly:
        """GetActiveObject("Outlook.Application"), wrapped read-only. Never starts Outlook."""
        pythoncom, client = _com()
        try:
            return ReadOnly(client.GetActiveObject("Outlook.Application"))
        except pythoncom.com_error:
            status = outlook_process.MESSAGES["not_running"]
            raise NotAvailable("not_running", status) from None

    # --- from any thread -------------------------------------------------------------------------------------

    def call(self, function: Callable[[ReadOnly], Any]) -> Any:
        """Run `function(outlook)` on the STA thread and return its result (raises what it raised, NotAvailable,
        or Busy after `timeout` seconds)."""
        future: concurrent.futures.Future = concurrent.futures.Future()
        self.work.put((function, future))
        try:
            return future.result(timeout=self.timeout)
        except concurrent.futures.TimeoutError:
            future.cancel()
            raise Busy(f"Outlook didn't answer within {self.timeout:.0f} seconds. It may be busy, or showing a "
                       "question of its own (\"A program is trying to access e-mail address information\"): look at "
                       "Outlook's window.") from None

    def close(self) -> None:
        """Ask the STA thread to end after the work already queued (it lets go of Outlook and uninitializes COM)."""
        self.work.put(None)

    def watch_outlook(self, on_closed: Callable[[], None], every: float = 10.0) -> threading.Thread:
        """Call `on_closed` once Outlook, seen running, has closed (OUTLOOK_READER_EXIT_WITH_OUTLOOK). Polls the process
        check every `every` seconds on a daemon thread of its own; it never touches COM, so it needs no STA. Returns
        the thread. A check that itself fails (the process list can't be read, say) is logged to stderr and tried
        again after a longer wait (doubling up to a minute), never taken for "Outlook closed" and never allowed to end
        the watcher: the server would otherwise stay up after Outlook closes without anyone being told."""
        def watch():
            seen, pause = False, every
            while True:
                try:
                    # New Outlook left open on its own isn't the Outlook that was read.
                    running = self.check().code not in ("not_running", "new_outlook")
                except Exception as error:  # noqa: BLE001 - keep watching; a failed look says nothing about Outlook
                    log.warning("Outlook watch: the process check failed (%s); trying again", str(error)[:200])
                    time.sleep(pause)
                    pause = min(max(pause * 2, every), 60.0)
                    continue
                pause = every
                if seen and not running:
                    on_closed()
                    return
                seen = seen or running
                time.sleep(every)

        thread = threading.Thread(target=watch, name="outlook-watch", daemon=True)
        thread.start()
        return thread


def connection_lost(error: BaseException) -> bool:
    """True for COM errors that mean Outlook has gone (RPC server unavailable, disconnected, call rejected)."""
    codes = {-2147023174, -2147417848, -2147023170, -2147418111}   # RPC_S_SERVER_UNAVAILABLE, RPC_E_DISCONNECTED...
    hresult = getattr(error, "hresult", None)
    if hresult is None and getattr(error, "args", None):
        hresult = error.args[0] if isinstance(error.args[0], int) else None
    return hresult in codes
