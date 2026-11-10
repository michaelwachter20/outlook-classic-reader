"""Project Analyzer's pages: plain text, the exit codes it expects, and never a traceback on its page."""

import io
import os
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest import mock

import fakecom
from outlook_reader_mcp import bridge, outlook_process, pages
from outlook_reader_mcp.client import ReaderError
from outlook_reader_mcp.readonly import ReadOnly


class PagesTest(unittest.TestCase):
    def setUp(self):
        fakecom.CALLED.clear()
        self.raw, _ = fakecom.build()

    def tearDown(self):
        self.assertEqual(fakecom.CALLED, [], "a write method reached the fake Outlook")

    def run_page(self, *argv, status=None):
        """pages.main with the fake Outlook (running or not as `status` says) and an audit log in a temporary folder:
        (exit code, what it printed)."""
        out = io.StringIO()
        status = status or outlook_process.Status("ok")
        raw = self.raw

        class Here(bridge.Bridge):
            """The bridge with the fake Outlook."""

            def __init__(self):
                super().__init__(check=lambda: status)

            def attach(self):
                return ReadOnly(raw)

        with tempfile.TemporaryDirectory() as home:
            env = {"OUTLOOK_READER_AUDIT_LOG": str(Path(home) / "audit.log")}
            with mock.patch.dict(os.environ, env), mock.patch.object(pages, "Bridge", Here), redirect_stdout(out):
                code = pages.main(list(argv))
        return code, out.getvalue()

    def test_pages_answer(self):
        """check and folders print plain text and exit 0; an unknown page exits 2."""
        code, text = self.run_page("check")
        self.assertEqual(code, 0)
        self.assertIn("Outlook Classic is open", text)
        code, text = self.run_page("folders")
        self.assertEqual(code, 0)
        self.assertIn("Inbox/Projects/Elm St", text)
        self.assertEqual(self.run_page("nothing")[0], 2)

    def test_outlook_closed(self):
        """Outlook closed is one plain line and exit 3."""
        closed = outlook_process.Status("not_running", outlook_process.MESSAGES["not_running"])
        code, text = self.run_page("check", status=closed)
        self.assertEqual((code, len(text.splitlines())), (3, 1))

    def test_other_failures_are_one_plain_line(self):
        """A reader error or a COM error is one plain line and exit 1: Project Analyzer shows the last line printed,
        and would call a traceback "something went wrong inside Project Analyzer"."""
        for error in (ReaderError("That folder isn't there."), RuntimeError("The operation failed.\nSecond line"),
                      ValueError()):
            with self.subTest(error=type(error).__name__), \
                    mock.patch.object(pages.folders, "list_folders", side_effect=error):
                code, text = self.run_page("folders")
                self.assertEqual(code, 1)
                self.assertEqual(len(text.splitlines()), 1, text)
                self.assertNotIn("Traceback", text)
                self.assertTrue(text.startswith("Outlook couldn't be read: "), text)


if __name__ == "__main__":
    unittest.main()
