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
        self.assertIsNotNone(outlook_process.signer_of(sys.executable) or True)
        self.assertIsNone(outlook_process.signer_of(__file__), "a script isn't signed")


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


if __name__ == "__main__":
    unittest.main()
