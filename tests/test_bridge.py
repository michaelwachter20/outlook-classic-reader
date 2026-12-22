"""Attaching: only to a running, Microsoft-signed Outlook Classic; never launching; plain answers when it can't."""

import threading
import time
import unittest

import fakecom
from outlook_reader_mcp import outlook_process
from outlook_reader_mcp.bridge import Bridge, Busy, NotAvailable
from outlook_reader_mcp.outlook_process import Process, Status, check
from outlook_reader_mcp.readonly import ReadOnly


class ProcessCheckTest(unittest.TestCase):
    def test_states(self):
        """Each check result: not running, New Outlook only, ok, and unsigned when any OUTLOOK.EXE isn't Microsoft's."""
        signed = lambda path: "Microsoft Corporation" if "Office" in path else "Someone Else"
        outlook = Process(10, "OUTLOOK.EXE", r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE")
        fake = Process(11, "outlook.exe", r"C:\Users\x\AppData\Local\Temp\outlook.exe")
        new = Process(12, "olk.exe", r"C:\Program Files\WindowsApps\olk.exe")
        self.assertEqual(check([], signed).code, "not_running")
        self.assertEqual(check([new], signed).code, "new_outlook")
        self.assertEqual(check([outlook], signed).code, "ok")
        self.assertEqual(check([outlook, new], signed).code, "ok")
        self.assertEqual(check([outlook, fake], signed).code, "unsigned", "every OUTLOOK.EXE must be Microsoft's")
        self.assertEqual(check([Process(13, "OUTLOOK.EXE", None)], signed).code, "unsigned",
                         "one whose program file can't be seen isn't trusted")
        self.assertEqual(check([], signed).message, "Outlook Classic is not running; open it and try again")

    def test_signature_of_a_real_file(self):
        """The real Authenticode check runs offline without failing, and an unsigned script has no signer."""
        import sys
        self.assertIsNone(outlook_process.signer_of(__file__), "a script isn't signed")
        signer = outlook_process.signer_of(sys.executable)
        if signer is None:
            self.skipTest("this Python's own program file isn't validly signed, so there is no signer to read")
        self.assertIsInstance(signer, str)
        self.assertTrue(signer.strip(), "a signed file names its signer")


class BridgeTest(unittest.TestCase):
    def setUp(self):
        fakecom.CALLED.clear()
        self.raw, _ = fakecom.build()
        self.status = Status("ok")
        self.attached = 0

    def bridge(self, timeout=5):
        """A Bridge whose check is `self.status` and whose attach hands out the fake Outlook, counting attaches."""
        bridge = Bridge(check=lambda: self.status, timeout=timeout)

        def attach():
            self.attached += 1
            return ReadOnly(self.raw)

        bridge.attach = attach
        self.addCleanup(bridge.close)
        return bridge

    def test_reads_on_its_thread(self):
        """Work runs on the outlook-sta thread, and one attach serves many calls."""
        bridge = self.bridge()
        seen = bridge.call(lambda outlook: (outlook.Name, threading.current_thread().name))
        self.assertEqual(seen, ("Outlook", "outlook-sta"))
        bridge.call(lambda outlook: outlook.Name)
        self.assertEqual(self.attached, 1, "the connection is kept")

    def test_not_running_is_said_and_nothing_launched(self):
        """With Outlook closed the call says so and never attaches (so never launches); once it's back, it works."""
        self.status = Status("not_running", outlook_process.MESSAGES["not_running"])
        bridge = self.bridge()
        with self.assertRaises(NotAvailable) as said:
            bridge.call(lambda outlook: outlook.Name)
        self.assertEqual(said.exception.code, "not_running")
        self.assertEqual(self.attached, 0, "no attach (and so no launch) when Outlook isn't running")
        self.status = Status("ok")
        self.assertEqual(bridge.call(lambda outlook: outlook.Name), "Outlook")

    def test_closed_outlook_is_dropped(self):
        """Outlook closing drops the kept connection, and the next call attaches again."""
        bridge = self.bridge()
        bridge.call(lambda outlook: outlook.Name)
        self.status = Status("not_running", outlook_process.MESSAGES["not_running"])
        with self.assertRaises(NotAvailable):
            bridge.call(lambda outlook: outlook.Name)
        self.assertIsNone(bridge.app)
        self.status = Status("ok")
        bridge.call(lambda outlook: outlook.Name)
        self.assertEqual(self.attached, 2, "attached again once Outlook is back")

    def lively_bridge(self):
        """A Bridge whose Outlook can "go away" (self.gone): then every property, Name included, raises a bare
        AttributeError, as pywin32's dynamic dispatch does once Outlook has closed or restarted under it. Each attach
        is a fresh, live connection."""
        test = self
        self.gone = False

        class Connection:
            def __getattr__(self, name):
                if test.gone:
                    raise AttributeError(f"GetNamespace.{name}")
                return getattr(test.raw, name)

        bridge = self.bridge()

        def attach():
            self.attached += 1
            self.gone = False
            return ReadOnly(Connection())

        bridge.attach = attach
        return bridge

    def test_outlook_closed_during_a_read_is_said(self):
        """Outlook closing in the middle of a read: the caller hears "Outlook Classic is not running", not the bare
        AttributeError pywin32 hides the disconnect behind."""
        bridge = self.lively_bridge()
        bridge.call(lambda outlook: outlook.Name)

        def read(outlook):
            self.gone = True
            self.status = Status("not_running", outlook_process.MESSAGES["not_running"])
            return outlook.Session

        with self.assertRaises(NotAvailable) as said:
            bridge.call(read)
        self.assertEqual(said.exception.code, "not_running")
        self.assertIsNone(bridge.app, "the dead connection is dropped")

    def test_outlook_restarted_during_a_read_is_read_again(self):
        """Outlook restarted in the middle of a read: the read is done once more on a fresh connection (a read changes
        nothing, so doing it again is safe), and the caller gets its answer."""
        bridge = self.lively_bridge()
        tries = []

        def read(outlook):
            tries.append(1)
            if len(tries) == 1:
                self.gone = True        # restarted: the old connection is dead, Outlook is running again
            return outlook.Name

        self.assertEqual(bridge.call(read), "Outlook")
        self.assertEqual((len(tries), self.attached), (2, 2), "read once more, on a second connection")
        self.assertEqual(fakecom.CALLED, [])

    def test_a_mistake_with_outlook_fine_is_not_read_again(self):
        """An AttributeError while the connection still answers is the read's own mistake: it reaches the caller as it
        is, the read isn't done twice, and the connection is kept."""
        bridge = self.lively_bridge()
        tries = []

        def read(outlook):
            tries.append(1)
            raise AttributeError("NoSuchThing")

        with self.assertRaises(AttributeError):
            bridge.call(read)
        self.assertEqual((len(tries), self.attached), (1, 1))
        self.assertIsNotNone(bridge.app)

    def test_slow_outlook(self):
        """A call past the timeout answers Busy, pointing at Outlook's own security question."""
        bridge = self.bridge(timeout=0.2)
        with self.assertRaises(Busy) as said:
            bridge.call(lambda outlook: time.sleep(1))
        self.assertIn("A program is trying to access", str(said.exception))

    def test_errors_come_back(self):
        """An error in the work reaches the caller, and the thread keeps serving."""
        bridge = self.bridge()
        with self.assertRaises(ZeroDivisionError):
            bridge.call(lambda outlook: 1 / 0)
        self.assertEqual(bridge.call(lambda outlook: outlook.Name), "Outlook")
        self.assertEqual(fakecom.CALLED, [])

    def test_watch_survives_a_failed_check(self):
        """A process check that raises is not "Outlook closed" and doesn't end the watcher: it keeps watching, and
        still calls on_closed once Outlook, seen running, has closed."""
        answers = iter([RuntimeError("process list unavailable"), Status("ok"), OSError("again"), Status("ok"),
                        Status("not_running", outlook_process.MESSAGES["not_running"])])

        def check():
            answer = next(answers)
            if isinstance(answer, Exception):
                raise answer
            return answer

        closed = threading.Event()
        watcher = Bridge(check=check, timeout=5)
        self.addCleanup(watcher.close)
        thread = watcher.watch_outlook(closed.set, every=0.01)
        self.assertTrue(closed.wait(5), "the watcher died on a failed check, or never saw Outlook close")
        thread.join(5)
        self.assertFalse(thread.is_alive())

    def test_new_outlook_left_open_is_outlook_closed(self):
        """Outlook Classic closed while New Outlook stays open: the watcher says closed, as nothing is left to read."""
        answers = iter([Status("ok"), Status("new_outlook", outlook_process.MESSAGES["new_outlook"])])
        closed = threading.Event()
        watcher = Bridge(check=lambda: next(answers), timeout=5)
        self.addCleanup(watcher.close)
        watcher.watch_outlook(closed.set, every=0.01)
        self.assertTrue(closed.wait(5))

    def tearDown(self):
        self.assertEqual(fakecom.CALLED, [], "a write method reached the fake Outlook")


if __name__ == "__main__":
    unittest.main()
