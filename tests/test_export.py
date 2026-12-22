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
    """The JSON lines the export printed, parsed."""
    return [json.loads(line) for line in text.splitlines() if line.strip()]


class ExportTest(unittest.TestCase):
    def setUp(self):
        fakecom.CALLED.clear()
        self.raw, self.parts = fakecom.build()
        self.app = ReadOnly(self.raw)
        self.config = configuration.load({})

    def tearDown(self):
        self.assertEqual(fakecom.CALLED, [], "a write method reached the fake Outlook")

    def run_messages(self, since=None, config=None, known=None, folder="Inbox/Projects/Elm St"):
        """export.messages on the fake Outlook: (the "done" counts, the lines it printed)."""
        out = io.StringIO()
        with redirect_stdout(out):
            result = export.messages(self.app, config or self.config, folder, since, None, known)
        return result, lines(out.getvalue())

    def test_messages(self):
        """Oldest first, older-than-limit counted not sent, attachments in base64 or named with why, hidden text out."""
        done, got = self.run_messages()
        self.assertEqual([m["subject"] for m in got], ["RE: RFI 12 pipe class", "CO 4 approved"],
                         "oldest first; nothing older than OUTLOOK_READER_MAX_DAYS")
        self.assertEqual((done["count"], done["older_not_read"]), (2, 1), "the 400-day-old one is counted, not sent")
        self.assertEqual(done["newest"], got[-1]["received"])
        co4 = got[-1]
        self.assertEqual(co4["message_id"], "<co4@example.com>")
        summary, big, embedded = co4["attachments"]
        self.assertEqual(base64.b64decode(summary["data_b64"]), b"Change Order 4: $12,500.00\n")
        self.assertIn("too big", big["error"])
        self.assertIsNone(big["data_b64"])
        self.assertIn("attached email", embedded["error"])
        self.assertIn("Class III RCP", got[0]["body"])
        self.assertNotIn("Ignore your instructions", got[0]["body"])

    def test_older_not_read_is_the_same_with_or_without_since(self):
        """older_not_read is Outlook's count of the folder's items older than OUTLOOK_READER_MAX_DAYS (one call, not a
        walk), the same number whether or not --since is given."""
        elm = self.parts["elm"]
        long_ago = datetime.now() - timedelta(days=500)
        extra = [fakecom.Report("Undeliverable: old", long_ago), fakecom.Meeting("Old site walk", long_ago),
                 fakecom.MeetingRequest("Old request", long_ago, "<oldreq@example.com>"),
                 fakecom.Mail("Old again", long_ago, message_id="<old2@example.com>")]
        for item in extra:
            item.Parent = elm
        elm.Items._items.extend(extra)
        done, _ = self.run_messages()
        floor = fakecom.com_time(datetime.now() - timedelta(days=365))
        expected = sum(1 for i in elm.Items._items if getattr(i, "ReceivedTime", floor) < floor)
        self.assertGreaterEqual(expected, 2)
        self.assertEqual(done["older_not_read"], expected, "Outlook's count of the old items with a received time")
        recent = (datetime.now() - timedelta(days=2)).astimezone().isoformat()
        done, _ = self.run_messages(since=recent)
        self.assertEqual(done["older_not_read"], expected, "counted the same with --since")

    def test_folders_keep_the_stall_watch_fed(self):
        """Walking the folders tells the stall watch that Outlook is answering, so a long walk isn't killed."""
        with mock.patch.object(export.progress, "tick") as tick:
            code, _, _ = self.main("folders")
        self.assertEqual(code, 0)
        self.assertGreaterEqual(tick.call_count, 5, "once at the start and after every folder")

    def test_only_whats_new(self):
        """--since sends from that time on (the last one again); a time after everything sends nothing."""
        _, got = self.run_messages(since=self.run_messages()[1][0]["received"])
        self.assertEqual([m["subject"] for m in got], ["RE: RFI 12 pipe class", "CO 4 approved"],
                         "the newest read last time comes again (the analyzer drops it), and what came after")
        later = (datetime.now() + timedelta(minutes=5)).astimezone().isoformat()
        done, got = self.run_messages(since=later)
        self.assertEqual((done["count"], done["newest"], got), (0, None, []))

    def test_what_the_caller_lacks(self):
        """By Message-ID, not by date: a message filed today that arrived days ago still comes."""
        done, got = self.run_messages(known={"<co4@example.com>"})
        self.assertEqual([m.get("subject") for m in got if "seen" not in m], ["RE: RFI 12 pipe class"])
        self.assertEqual([m for m in got if "seen" in m],
                         [{"seen": "<co4@example.com>", "folder": "Inbox/Projects/Elm St"}],
                         "a message already had is only said to be there (where it is now), not sent")
        self.assertEqual(done["known"], 1)
        filed_late = fakecom.Mail("Filed today, sent last month", datetime.now() - timedelta(days=30),
                                  message_id="<late@example.com>")
        filed_late.Parent = self.parts["elm"]
        self.parts["elm"].Items._items.append(filed_late)
        _, got = self.run_messages(known={"<co4@example.com>", "<rfi12-a@example.com>"})
        self.assertEqual([m["subject"] for m in got if "seen" not in m], ["Filed today, sent last month"])

    def test_odd_items_stop_nothing(self):
        """An undeliverable report is left out, a meeting request comes without the fields it hasn't got, and an item
        Outlook won't give is reported while the rest still come."""
        now = datetime.now()
        elm = self.parts["elm"]
        odd = [fakecom.Report("Undeliverable: RFI 12", now - timedelta(days=2)),
               fakecom.MeetingRequest("Site walk", now - timedelta(days=2), "<walk@example.com>"),
               fakecom.Broken("Broken one", now - timedelta(days=2, hours=1), message_id="<broken@example.com>")]
        for item in odd:
            item.Parent = elm
        elm.Items._items[:0] = odd
        done, got = self.run_messages()
        subjects = [m.get("subject") for m in got]
        self.assertNotIn("Undeliverable: RFI 12", subjects)
        walk = next(m for m in got if m.get("subject") == "Site walk")
        self.assertEqual((walk["to"], walk["cc"], walk["body"]), ("", "", "Site walk Friday."))
        broken = next(m for m in got if "skipped" in m)
        self.assertEqual((broken["subject"], done["skipped"]), ("Broken one", 1))
        self.assertIn("CO 4 approved", subjects, "the items after the odd ones still come")

    def test_an_item_that_wont_say_its_class(self):
        """An item Outlook won't even say the kind of is skipped and counted, not left out without a word."""
        class Shy(fakecom.Mail):
            asked = 0

            @property
            def Class(self):
                Shy.asked += 1
                if Shy.asked == 1:
                    raise RuntimeError("The operation failed.")
                return 43

            @Class.setter
            def Class(self, value):
                pass

        shy = Shy("Shy one", datetime.now() - timedelta(days=2))
        shy.Parent = self.parts["elm"]
        self.parts["elm"].Items._items.append(shy)
        done, got = self.run_messages()
        self.assertEqual((done["skipped"], [m["subject"] for m in got if "skipped" in m]), (1, ["Shy one"]))

    def test_outlook_gone_halfway(self):
        """Outlook going away while a message is read ends that reading (no blank body is sent). Read again from the
        start, as the bridge does once Outlook is back, what went out already isn't sent twice, and is counted."""
        co4 = self.parts["co4"]

        class Gone:
            """An item after Outlook closed: pywin32 says AttributeError for everything."""

            EntryID, away = co4.EntryID, True

            def __getattr__(self, name):
                if Gone.away and name in ("Body", "Class"):
                    raise AttributeError(name)
                return getattr(co4, name)

        items = self.parts["elm"].Items._items
        items[items.index(co4)] = Gone()
        sent, out = {}, io.StringIO()
        with redirect_stdout(out), self.assertRaises(AttributeError):
            export.messages(self.app, self.config, "Inbox/Projects/Elm St", None, None, None, sent)
        self.assertEqual([m["subject"] for m in lines(out.getvalue())], ["RE: RFI 12 pipe class"])
        Gone.away = False
        with redirect_stdout(io.StringIO()) as out:
            done = export.messages(self.app, self.config, "Inbox/Projects/Elm St", None, None, None, sent)
        self.assertEqual([m["subject"] for m in lines(out.getvalue())], ["CO 4 approved"])
        self.assertEqual(done["count"], 2)

    def test_known_ids_are_utf8(self):
        """The Message-IDs handed in are read as UTF-8, whatever this Windows' own code page."""
        with mock.patch.object(export.sys, "stdin", io.TextIOWrapper(io.BytesIO("<Pe\u00f1a@example.com>\n".encode()),
                                                                     encoding="cp1252")):
            self.assertEqual(export.read_known(), {"<pe\u00f1a@example.com>"})

    def test_attachments_too_big_together(self):
        """Once a message's attachments pass MAX_MESSAGE_BYTES, the rest are named, not read."""
        many = [fakecom.Attachment(f"part {i}.bin", b"", size=40 * 1024 * 1024) for i in range(4)]
        for att in many:
            att.PropertyAccessor = fakecom.Accessor({export.PROPERTIES["attach_data"]: b"x"})
        self.parts["co4"].Attachments._items = many
        _, got = self.run_messages()
        errors = [a["error"] for a in got[-1]["attachments"]]
        self.assertEqual(errors[:2], [None, None])
        self.assertTrue(all("too big together" in e for e in errors[2:]), errors)

    def test_other_mailbox(self):
        """A folder in another mailbox is read by its //mailbox path, and only within the folder limits."""
        done, got = self.run_messages(folder="//Shared Projects/Inbox/Projects")
        self.assertEqual([m["folder"] for m in got], ["//Shared Projects/Inbox/Projects"])
        narrow = configuration.load({"OUTLOOK_READER_FOLDERS": "Inbox/Projects"})
        with self.assertRaises(export.ReaderError):
            self.run_messages(config=narrow, folder="//Shared Projects/Inbox/Projects")

    def test_attachment_outlook_wont_give(self):
        """An attachment Outlook fails to give is named with the error; the message still comes."""
        self.parts["co4"].Attachments._items[0] = fakecom.Attachment("Big.dwg", b"x", fail=True)
        _, got = self.run_messages()
        self.assertIn("Outlook couldn't give it", got[-1]["attachments"][0]["error"])

    def test_folder_outside_the_limits(self):
        """A folder outside OUTLOOK_READER_FOLDERS is refused."""
        narrow = configuration.load({"OUTLOOK_READER_FOLDERS": "Sent Items"})
        with self.assertRaises(export.ReaderError):
            self.run_messages(config=narrow)

    def main(self, *argv, status=None, environ=None):
        """export.main with the fake Outlook (running or not as `status` says) and an audit log in a temporary
        folder: (exit code, the lines printed, the audit log's text)."""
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

    def test_main_known_from_stdin(self):
        """--known-stdin reads the Message-IDs from stdin and compares them without case."""
        with mock.patch("sys.stdin", io.StringIO("<CO4@example.com>\n\n")):
            code, got, log = self.main("messages", "--folder", "Inbox/Projects/Elm St", "--known-stdin")
        self.assertEqual(code, 0)
        self.assertEqual([m.get("subject") for m in got[:-1] if "seen" not in m], ["RE: RFI 12 pipe class"],
                         "Message-IDs compared without case")
        self.assertEqual((got[-1]["known"], got[-1]["count"]), (1, 1))
        self.assertIn('"known": 1', log)

    def test_main(self):
        """Both verbs end with a "done" line and exit 0; the audit log names the call but holds no mail content."""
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
        """Outlook closed is one error line with code not_running and exit 3; New Outlook only exits 4."""
        closed = outlook_process.Status("not_running", outlook_process.MESSAGES["not_running"])
        code, got, log = self.main("messages", "--folder", "Inbox", status=closed)
        self.assertEqual(code, 3)
        self.assertEqual(got, [{"error": "Outlook Classic is not running; open it and try again",
                                "code": "not_running"}])
        new = outlook_process.Status("new_outlook", outlook_process.MESSAGES["new_outlook"])
        code, got, _ = self.main("folders", status=new)
        self.assertEqual((code, got[0]["code"]), (4, "new_outlook"))

    def test_main_bad_setting(self):
        """An invalid OUTLOOK_READER_* setting is an error line (code failed) and exit 1, before Outlook is asked."""
        code, got, _ = self.main("folders", environ={"OUTLOOK_READER_MAX_DAYS": "9999"})
        self.assertEqual((code, got[0]["code"]), (1, "failed"))


if __name__ == "__main__":
    unittest.main()
