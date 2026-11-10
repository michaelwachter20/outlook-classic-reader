"""The server: only the read tools are there, each marked read-only; the views call only those; the views put no mail
text into the page as HTML. The server tests need the `mcp` package (the reader's own Python); the view tests don't."""

import ast
import asyncio
import re
import unittest
from pathlib import Path

import fakecom
from outlook_reader_mcp import config as configuration
from outlook_reader_mcp.outlook_process import Status
from outlook_reader_mcp.readonly import ReadOnly

SOURCE = Path(__file__).resolve().parent.parent / "src" / "outlook_reader_mcp"
WRITE_WORDS = re.compile(r"send|reply|forward|move|delete|mark|flag|save|create|update|respond|complete|toggle|set_",
                         re.I)

try:
    import mcp  # noqa: F401
    HAVE_MCP = True
except ImportError:
    HAVE_MCP = False


def read_tools() -> set[str]:
    """The tool names in server.py's READ_TOOLS and CONTACT_TOOLS, read from the source (needs no mcp)."""
    tree = ast.parse((SOURCE / "server.py").read_text(encoding="utf-8"))
    found = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Assign) and getattr(node.targets[0], "id", "") in ("READ_TOOLS", "CONTACT_TOOLS"):
            found |= {e.value for e in node.value.elts}
    return found


class ViewTest(unittest.TestCase):
    def test_views_call_only_read_tools(self):
        """The ui/*.html views name only read tools, put no text in as HTML, make no links, have no action buttons."""
        tools = read_tools()
        self.assertTrue(tools and not any(WRITE_WORDS.search(t) for t in tools), tools)
        for page in (SOURCE / "ui").glob("*.html"):
            text = page.read_text(encoding="utf-8")
            named = set(re.findall(r"outlook_[a-z_]+", text))
            self.assertTrue(named <= tools, f"{page.name} names {named - tools}")
            self.assertNotIn("innerHTML", text, f"{page.name} puts text in as HTML")
            self.assertNotIn("outerHTML", text)
            self.assertNotIn("insertAdjacentHTML", text)
            self.assertNotRegex(text, r"\bhref\s*=|\.href\b|window\.open|location\s*=",
                                f"{page.name} makes no links from mail")
            self.assertNotRegex(text, r"<button[^>]*>\s*(Delete|Move|Mark|Flag|Send|Reply|Forward|Save)",
                                f"{page.name} has no action buttons")


@unittest.skipUnless(HAVE_MCP, "needs the mcp package (the reader's own Python)")
class ServerTest(unittest.TestCase):
    def setUp(self):
        fakecom.CALLED.clear()

    def tearDown(self):
        self.assertEqual(fakecom.CALLED, [], "a write method reached the fake Outlook")

    def build(self, environ=None):
        """The server over a Bridge attached to the fake Outlook."""
        from outlook_reader_mcp.bridge import Bridge
        from outlook_reader_mcp.server import build

        raw, self.parts = fakecom.build()
        bridge = Bridge(check=lambda: Status("ok"))
        bridge.attach = lambda: ReadOnly(raw)
        self.addCleanup(bridge.close)
        return build(configuration.load(environ or {"OUTLOOK_READER_AUDIT_LOG": ""}), bridge)

    def test_only_read_tools(self):
        """Exactly the seven read tools (plus the contact two when on), each annotated read-only and not destructive."""
        server = self.build()
        tools = asyncio.run(server.list_tools())
        names = {t.name for t in tools}
        self.assertEqual(names, {"outlook_whoami", "outlook_list_folders", "outlook_list_mails",
                                 "outlook_search_mails", "outlook_get_mail", "outlook_list_events",
                                 "outlook_get_event"})
        for tool in tools:
            self.assertTrue(tool.annotations.readOnlyHint, tool.name)
            self.assertFalse(tool.annotations.destructiveHint, tool.name)
        with_contacts = self.build({"OUTLOOK_READER_ENABLE_CONTACTS": "1"})
        names = {t.name for t in asyncio.run(with_contacts.list_tools())}
        self.assertIn("outlook_resolve_name", names)

    def test_a_call(self):
        """A tool call through the server reads the fake Outlook and calls no write method."""
        server = self.build()
        fakecom.CALLED.clear()
        result = asyncio.run(server.call_tool("outlook_list_mails", {"folder": "Inbox/Projects/Elm St", "days": 30}))
        text = str(result)
        self.assertIn("CO 4 approved", text)
        self.assertEqual(fakecom.CALLED, [])

    def test_views_are_served(self):
        """The three views are resources, served with the shared part put in."""
        server = self.build()
        resources = asyncio.run(server.list_resources())
        self.assertEqual(len(resources), 3)
        page = asyncio.run(server.read_resource("ui://outlook-reader/mail-list.html"))
        self.assertIn("READ_TOOLS", str(page))


if __name__ == "__main__":
    unittest.main()
