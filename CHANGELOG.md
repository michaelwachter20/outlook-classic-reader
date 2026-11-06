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

From a review before the first use:
- The export sends what Project Analyzer hasn't got, by Message-ID (`--known-stdin`), not what arrived after a date:
  mail filed into a job's folder late is read, and a message that couldn't be read comes again.
- An item Outlook won't give (or an undeliverable report, or a meeting item without To and Cc) no longer stops a
  folder: properties an item hasn't got read as empty, and a message whose body can't be read is skipped and named.
- Recurring meetings: `outlook_get_event` reads one occurrence by its start; a series begun over a year ago that still
  runs isn't refused.
- HTML mail is turned into text from its HTML (Outlook's plain version keeps hidden text); more ways of hiding text are
  caught; Unicode tag characters and look-alike markers are removed.
- Folder limits name a mailbox: plain paths mean your own; other mailboxes' items open with their store id.
- The signature check pins Microsoft's own root certificates.
- The export caps attachment bytes per message, has a stall watchdog instead of a 4-hour limit, and counts the mail
  older than the day limit.

From the first run on a real Outlook Classic (a test data file, made-up mail):
- Times were 5 hours off in New York: pywin32 312 gives Outlook's dates with their time zone, correctly, and they were
  taken as local wall time. They are converted now, and one occurrence of a recurring meeting is found by its moment
  (it was never found before).
