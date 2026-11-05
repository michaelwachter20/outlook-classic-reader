# Changelog

## v0.1.0 (2026-11-05)

First version.

- A strictly read-only MCP server for the Outlook Classic open on this computer: whoami, folders, list and search mail,
  read one message, list and read meetings; contacts when turned on. Views (MCP Apps) that only show and refresh.
- Read-only by construction: no write code, a read-only proxy around every Outlook object, and a test that reads the
  source for write calls, assignments, networking and file writes.
- Attaches only to a running, Microsoft-signed Outlook Classic in your session; never starts it.
- Mail text cleaned (hidden HTML dropped, invisible characters removed) and marked as untrusted content.
- Limits by environment variable that can only narrow; an audit log of every call without mail content.
- The mail source for Project Analyzer (`export.py`): a folder's messages as JSON lines, attachments read in memory.
- Project Analyzer plug-in: `plugin.json` with two pages (check the reader, Outlook's folders).
