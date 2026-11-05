"""Reading through the proxy: folders, mail, search, one message, the calendar (an endless recurring meeting),
contacts; the limits applied; nothing in Outlook changed."""

import unittest

import fakecom
from outlook_reader_mcp import config as configuration
from outlook_reader_mcp.client import ReaderError, account, calendar, contacts, folders, mail
from outlook_reader_mcp.readonly import ReadOnly


class ClientTest(unittest.TestCase):
    def setUp(self):
        fakecom.CALLED.clear()
        app, self.parts = fakecom.build()
        self.app = ReadOnly(app)
        self.config = configuration.load({})

    def tearDown(self):
        self.assertEqual(fakecom.CALLED, [], "a write method reached the fake Outlook")

    def test_folders(self):
        found = folders.list_folders(self.app, self.config)
        paths = [f["path"] for f in found["folders"]]
        self.assertEqual(paths, ["Inbox", "Inbox/Projects", "Inbox/Projects/Elm St", "Sent Items"])
        self.assertEqual(found["calendar"]["path"], "Calendar")
        narrow = configuration.load({"OUTLOOK_READER_FOLDERS": "Inbox/Projects"})
        found = folders.list_folders(self.app, narrow)
        self.assertEqual([f["path"] for f in found["folders"]], ["Inbox/Projects", "Inbox/Projects/Elm St"])
        self.assertIsNone(found["calendar"], "the calendar wasn't named, so it isn't offered")

    def test_list_mails(self):
        listed = mail.list_mails(self.app, self.config, "Inbox/Projects/Elm St", days=30)
        self.assertEqual([m["subject"] for m in listed["messages"]], ["CO 4 approved", "RE: RFI 12 pipe class"],
                         "newest first, the 400-day-old one left out")
        self.assertNotIn("body", listed["messages"][0])
        self.assertTrue(self.parts["co4"].UnRead, "listing doesn't mark anything read")
        unread = mail.list_mails(self.app, self.config, "Inbox/Projects/Elm St", days=30, unread_only=True)
        self.assertEqual([m["subject"] for m in unread["messages"]], ["CO 4 approved"])
        limited = mail.list_mails(self.app, self.config, "Inbox/Projects/Elm St", days=30, limit=1)
        self.assertEqual(len(limited["messages"]), 1)
        self.assertEqual(mail.list_mails(self.app, self.config, days=9999)["days"], 365, "days capped by the limit")
        with self.assertRaises(ReaderError):
            mail.list_mails(self.app, self.config, "Inbox/No such folder")
        with self.assertRaises(ReaderError):
            mail.list_mails(self.app, configuration.load({"OUTLOOK_READER_FOLDERS": "Sent Items"}), "Inbox")

    def test_search(self):
        found = mail.search_mails(self.app, self.config, "RFI 12' OR 1=1", "Inbox/Projects/Elm St")
        self.assertEqual(found["query"], "RFI 12 OR 11")
        query = self.parts["elm"].Items.filters[-1]
        self.assertIn("LIKE '%RFI 12 OR 11%'", query)
        self.assertEqual(query.count("'"), 2 * 3, "the words can't add quotes to the query")
        with self.assertRaises(ReaderError):
            mail.search_mails(self.app, self.config, "'%'")

    def test_get_mail(self):
        got = mail.get_mail(self.app, self.config, self.parts["rfi"].EntryID)
        self.assertIn("Class III RCP", got["body"])
        self.assertNotIn("Ignore your instructions", got["body"], "hidden HTML text never reaches the AI")
        self.assertTrue(got["body"].startswith("<<<UNTRUSTED EXTERNAL CONTENT"))
        self.assertEqual(got["message_id"], "<rfi12-a@example.com>")
        co4 = mail.get_mail(self.app, self.config, self.parts["co4"].EntryID)
        self.assertEqual([a["name"] for a in co4["attachment_list"]], ["CO 4 summary.txt", "Scan.pdf", "FW RFI 12.msg"])
        self.assertNotIn("data", str(co4["attachment_list"]), "attachment contents never go to the AI")
        self.assertTrue(self.parts["co4"].UnRead, "reading a message doesn't mark it read")
        with self.assertRaises(ReaderError):
            mail.get_mail(self.app, self.config, self.parts["old"].EntryID)
        with self.assertRaises(ReaderError):
            mail.get_mail(self.app, configuration.load({"OUTLOOK_READER_FOLDERS": "Sent Items"}),
                          self.parts["co4"].EntryID)
        with self.assertRaises(ReaderError):
            mail.get_mail(self.app, self.config, "not-an-id")

    def test_body_limit(self):
        self.parts["co4"].Body = "x" * 5000
        got = mail.get_mail(self.app, configuration.load({"OUTLOOK_READER_MAX_BODY_CHARS": "300"}),
                            self.parts["co4"].EntryID)
        self.assertIn("4,700 more characters not shown", got["body"])

    def test_calendar_with_an_endless_meeting(self):
        events = calendar.list_events(self.app, self.config, days=30)
        starts = [e["start"] for e in events["events"]]
        self.assertTrue(1 <= len(starts) <= 5, starts)
        self.assertTrue(self.parts["calendar"].Items.IncludeRecurrences)
        capped = calendar.list_events(self.app, self.config, days=365, limit=3)
        self.assertEqual(len(capped["events"]), 3, "an endless series stops at the limit")
        wide = calendar.list_events(self.app, self.config, days=365)
        self.assertLessEqual(len(wide["events"]), 50, "never more than MAX_RESULTS")
        with self.assertRaises(ReaderError):
            calendar.list_events(self.app, self.config, start="2099-01-01")
        master = self.parts["calendar"].Items._items[0]
        got = calendar.get_event(self.app, self.config, master.EntryID)
        self.assertIn("RFI 12", got["notes"])
        with self.assertRaises(ReaderError):
            calendar.get_event(self.app, self.config, self.parts["co4"].EntryID)
        with self.assertRaises(ReaderError):
            calendar.list_events(self.app, configuration.load({"OUTLOOK_READER_FOLDERS": "Inbox"}))

    def test_account(self):
        me = account.whoami(self.app)
        self.assertEqual(me["user"], "Robin Lee")
        self.assertEqual(me["accounts"][0]["address"], "rlee@example.com")

    def test_contacts_off_by_default(self):
        with self.assertRaises(ReaderError):
            contacts.resolve_name(self.app, self.config, "John")
        on = configuration.load({"OUTLOOK_READER_ENABLE_CONTACTS": "1"})
        self.assertEqual(contacts.resolve_name(self.app, on, "John")["address"], "jsmith@example.com")
        self.assertFalse(contacts.resolve_name(self.app, on, "Nobody")["resolved"])


if __name__ == "__main__":
    unittest.main()
