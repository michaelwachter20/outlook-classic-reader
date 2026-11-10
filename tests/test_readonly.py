"""The read-only proxy: writes and assignments refused before Outlook is asked; reads pass; results stay wrapped."""

import unittest

import fakecom
from outlook_reader_mcp.readonly import (PROPERTIES, ReadOnly, ReadOnlyError, allow_recurrences, contacts_enabled,
                                         plain)


class ProxyTest(unittest.TestCase):
    def setUp(self):
        fakecom.CALLED.clear()
        app, self.parts = fakecom.build()
        self.app = ReadOnly(app)
        self.ns = self.app.GetNamespace("MAPI")
        self.mail = self.ns.GetItemFromID(self.parts["co4"].EntryID)

    def tearDown(self):
        self.assertEqual(fakecom.CALLED, [], "a write method reached the fake Outlook")

    def test_writes_refused(self):
        """Write methods (Send, Delete, SaveAsFile, CreateItem, SetProperty...) can't even be looked up."""
        for name in ("Send", "Delete", "Move", "Copy", "Save", "SaveAs", "Display", "Reply", "Forward"):
            with self.assertRaises(ReadOnlyError, msg=name):
                getattr(self.mail, name)
        att = self.mail.Attachments.Item(1)
        with self.assertRaises(ReadOnlyError):
            att.SaveAsFile
        with self.assertRaises(ReadOnlyError):
            self.app.CreateItem
        with self.assertRaises(ReadOnlyError):
            self.mail.PropertyAccessor.SetProperty

    def test_assignments_refused(self):
        """Setting or deleting a property is refused and the item stays as it was (still unread)."""
        with self.assertRaises(ReadOnlyError):
            self.mail.UnRead = False
        with self.assertRaises(ReadOnlyError):
            self.mail.Subject = "changed"
        with self.assertRaises(ReadOnlyError):
            del self.mail.Subject
        self.assertTrue(self.parts["co4"].UnRead)
        self.assertEqual(self.parts["co4"].Subject, "CO 4 approved")

    def test_include_recurrences_only_inside_its_context(self):
        """The one assignment passes only as IncludeRecurrences = True, and only inside allow_recurrences()."""
        items = self.ns.GetDefaultFolder(9).Items
        with self.assertRaises(ReadOnlyError):
            items.IncludeRecurrences = True
        with allow_recurrences():
            with self.assertRaises(ReadOnlyError):
                items.IncludeRecurrences = False   # only True, only that name
            with self.assertRaises(ReadOnlyError):
                items.Sort = "x"
            items.IncludeRecurrences = True
        self.assertTrue(self.parts["calendar"].Items.IncludeRecurrences)
        with self.assertRaises(ReadOnlyError):
            items.IncludeRecurrences = True

    def test_arguments_checked(self):
        """GetNamespace takes only "MAPI", GetProperty only the listed MAPI properties."""
        with self.assertRaises(ReadOnlyError):
            self.app.GetNamespace("Other")
        with self.assertRaises(ReadOnlyError):
            self.mail.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x0E1D001F")
        self.assertEqual(self.mail.PropertyAccessor.GetProperty(PROPERTIES["message_id"]), "<co4@example.com>")

    def test_results_stay_wrapped(self):
        """Objects that come back are proxies too; plain values and bytes come back as they are."""
        self.assertIsInstance(self.mail.Attachments, ReadOnly)
        self.assertIsInstance(self.mail.Parent, ReadOnly)
        self.assertIsInstance(self.mail.Attachments.Item(1), ReadOnly)
        self.assertEqual(self.mail.Subject, "CO 4 approved")
        data = self.mail.Attachments.Item(1).PropertyAccessor.GetProperty(PROPERTIES["attach_data"])
        self.assertIsInstance(data, bytes)
        self.assertEqual(plain((1, "a", object()))[:2], (1, "a"))
        self.assertIsInstance(plain([object()])[0], ReadOnly)

    def test_no_way_round(self):
        """No side door: iterating, calling, unlisted names, copying and pickling a proxy are all refused."""
        with self.assertRaises(ReadOnlyError):
            iter(self.mail.Attachments)
        with self.assertRaises(ReadOnlyError):
            self.mail()
        with self.assertRaises(ReadOnlyError):
            self.mail.__reduce__()
        with self.assertRaises(ReadOnlyError):
            self.mail.NotAProperty
        import copy
        import pickle
        for attempt in (lambda: self.mail.__getstate__(), lambda: copy.copy(self.mail),
                        lambda: copy.deepcopy(self.mail), lambda: pickle.dumps(self.mail)):
            with self.assertRaises(ReadOnlyError):
                attempt()

    def test_contacts_only_when_on(self):
        """Contact methods pass the proxy only inside contacts_enabled(True)."""
        with self.assertRaises(ReadOnlyError):
            self.ns.CreateRecipient
        with contacts_enabled(False):
            with self.assertRaises(ReadOnlyError):
                self.ns.CreateRecipient
        with contacts_enabled(True):
            self.assertTrue(callable(self.ns.CreateRecipient))


if __name__ == "__main__":
    unittest.main()
