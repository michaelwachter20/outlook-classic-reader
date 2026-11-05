"""The mail source for Project Analyzer: JSON lines, attachments in memory, only what's new, errors on the protocol."""

import base64
import io
import json
import os
import tempfile
import unittest
from contextlib import redirect_stdout
from datetime import datetime, timedelta
from pathlib import Path
from unittest import mock

import fakecom
from outlook_reader_mcp import bridge, config as configuration, export, outlook_process
from outlook_reader_mcp.readonly import ReadOnly


def lines(text):
    return [json.loads(line) for line in text.splitlines() if line.strip()]


class ExportTest(unittest.TestCase):
    def setUp(self):
        fakecom.CALLED.clear()
        self.raw, self.parts = fakecom.build()
        self.app = ReadOnly(self.raw)
        self.config = configuration.load({})

    def tearDown(self):
        self.assertEqual(fakecom.CALLED, [], "a write method reached the fake Outlook")

    def run_messages(self, since=None, config=None):
        out = io.StringIO()
        with redirect_stdout(out):
            result = export.messages(self.app, config or self.config, "Inbox/Projects/Elm St", since, None)
        return result, lines(out.getvalue())

    def test_messages(self):
        (count, newest), got = self.run_messages()
        self.assertEqual([m["subject"] for m in got], ["RE: RFI 12 pipe class", "CO 4 approved"],
                         "oldest first; nothing older than OUTLOOK_READER_MAX_DAYS")
        self.assertEqual(count, 2)
        self.assertEqual(newest, got[-1]["received"])
        co4 = got[-1]
        self.assertEqual(co4["message_id"], "<co4@example.com>")
        summary, big, embedded = co4["attachments"]
        self.assertEqual(base64.b64decode(summary["data_b64"]), b"Change Order 4: $12,500.00\n")
        self.assertIn("too big", big["error"])
        self.assertIsNone(big["data_b64"])
        self.assertIn("attached email", embedded["error"])
        self.assertIn("Class III RCP", got[0]["body"])
        self.assertNotIn("Ignore your instructions", got[0]["body"])

    def test_only_whats_new(self):
        _, got = self.run_messages(since=self.run_messages()[1][0]["received"])
        self.assertEqual([m["subject"] for m in got], ["RE: RFI 12 pipe class", "CO 4 approved"],
                         "the newest read last time comes again (the analyzer drops it), and what came after")
        later = (datetime.now() + timedelta(minutes=5)).astimezone().isoformat()
        (count, newest), got = self.run_messages(since=later)
        self.assertEqual((count, newest, got), (0, None, []))

    def test_attachment_outlook_wont_give(self):
        self.parts["co4"].Attachments._items[0] = fakecom.Attachment("Big.dwg", b"x", fail=True)
        _, got = self.run_messages()
        self.assertIn("Outlook couldn't give it", got[-1]["attachments"][0]["error"])

    def test_folder_outside_the_limits(self):
        narrow = configuration.load({"OUTLOOK_READER_FOLDERS": "Sent Items"})
        with self.assertRaises(export.ReaderError):
            self.run_messages(config=narrow)

    def main(self, *argv, status=None, environ=None):
        out = io.StringIO()
        status = status or outlook_process.Status("ok")
        with tempfile.TemporaryDirectory() as home:
            env = {"OUTLOOK_READER_AUDIT_LOG": str(Path(home) / "audit.log"), **(environ or {})}
            raw = self.raw

            class Here(bridge.Bridge):
                """The bridge with the fake Outlook, running or not as `status` says."""

                def __init__(self, timeout):
                    super().__init__(check=lambda: status, timeout=timeout)

                def attach(self):
                    return ReadOnly(raw)

            with mock.patch.dict(os.environ, env), mock.patch.object(export, "Bridge", Here), redirect_stdout(out):
                code = export.main(list(argv))
            audit_log = Path(home) / "audit.log"
            log = audit_log.read_text(encoding="utf-8") if audit_log.exists() else ""
        return code, lines(out.getvalue()), log

    def test_main(self):
        code, got, log = self.main("messages", "--folder", "Inbox/Projects/Elm St")
        self.assertEqual(code, 0)
        self.assertEqual(got[-1]["done"], True)
        self.assertEqual(got[-1]["count"], 2)
        self.assertIn('"tool": "export.messages"', log)
        self.assertNotIn("CO 4 approved", log, "no mail content in the audit log")
        code, got, _ = self.main("folders")
        self.assertEqual(code, 0)
        self.assertIn({"path": "Inbox/Projects/Elm St", "store": "rlee@example.com", "count": 3}, got)

    def test_main_outlook_closed(self):
        closed = outlook_process.Status("not_running", outlook_process.MESSAGES["not_running"])
        code, got, log = self.main("messages", "--folder", "Inbox", status=closed)
        self.assertEqual(code, 3)
        self.assertEqual(got, [{"error": "Outlook Classic is not running; open it and try again",
                                "code": "not_running"}])
        new = outlook_process.Status("new_outlook", outlook_process.MESSAGES["new_outlook"])
        code, got, _ = self.main("folders", status=new)
        self.assertEqual((code, got[0]["code"]), (4, "new_outlook"))

    def test_main_bad_setting(self):
        code, got, _ = self.main("folders", environ={"OUTLOOK_READER_MAX_DAYS": "9999"})
        self.assertEqual((code, got[0]["code"]), (1, "failed"))


if __name__ == "__main__":
    unittest.main()
