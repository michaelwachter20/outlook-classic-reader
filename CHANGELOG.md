# Changelog

## v0.1.2 (2026-12-24)

From a full review of the code. Nothing new to learn: the same tools, reading more reliably.

- **Text a person sees is no longer dropped as hidden.** `border-width:0`, `line-height:0` and the like were taken for a
  zero-size box; a newsletter's columns (text of size 0 around, its own size inside) and what a style hides only on a
  phone or on paper went too. Text moved off the page, and text of `0em`, are now dropped, as they should have been.
- **Outlook closing while a message is read never stores a blank one.** Every value read "" from then on. The reading
  now ends, or goes on once Outlook is back, without sending again what already went out.
- **Folders with a "/" in their name** ("CO 4/5") are found.
- Search takes an apostrophe: "O'Brien" is found, typed with a straight or a curly one.
- A message whose text Outlook won't give says so in `outlook_get_mail`, instead of looking empty. In the export, an item
  that won't even say what kind it is counts as skipped, instead of being left out without a word.
- The sender's address and the Message-ID are cleaned like the other short fields (no look-alike marker gets through).
- The calendar keeps to OUTLOOK_READER_MAX_DAYS when the start is near its end, and for a series that begins after it;
  a window over the night the clocks change starts and ends at midnight.
- Message-IDs handed to the export are read as UTF-8.
- OUTLOOK_READER_EXIT_WITH_OUTLOOK also works when New Outlook stays open. A page that couldn't reach Outlook is in the
  audit log too.
- The views show a refusal as an error (they showed an empty list), and Refresh keeps "unread only".
- `Install.bat` picks the newest Project Analyzer by version (v0.10.0 over v0.9.0).

## v0.1.1 (2026-12-18)

- **Outlook closing or restarting during a read is told plainly.** pywin32 often hides the disconnect behind a bare
  `AttributeError` ("GetNamespace.GetDefaultFolder"), which reached the caller as that; only the next read recovered.
  After any failed read the bridge now asks the connection a cheap question (Outlook's name): when it doesn't answer,
  the connection is dropped, and the caller hears "Outlook Classic is not running" if Outlook is closed, or, if it was
  restarted, gets its answer from the read done once more on a fresh connection (a read changes nothing). A mistake
  while Outlook is fine still reaches the caller as it is, read once. The same fix was made in outlook-classic-mcp,
  which this reader's tools are modelled on.

- **`Install.bat`**: double-click to install the reader into Project Analyzer, with no commands to type. It finds
  Project Analyzer beside this folder (or asks where it is), asks first, then runs Project Analyzer's own `plugins
  install`, `plugins setup` and, if wanted, `plugins claude`. Running it again updates the plug-in. `--check` only
  says what it would do. `install.py` holds the steps; `tests/test_install.py` tests them.
- Search finds a message only by text `outlook_get_mail` shows (subject, sender, visible body), not by hidden HTML text.
- `export.py messages`: `older_not_read` is Outlook's count of the folder's items older than OUTLOOK_READER_MAX_DAYS,
  the same with or without `--since` (it was only counted on a first read).
- `export.py folders` keeps the stall watch fed during a long folder walk.
- A Project Analyzer page shows a one-line message when Outlook can't be read, instead of a traceback.
- The OUTLOOK_READER_EXIT_WITH_OUTLOOK watcher survives a failed check and keeps watching (with backoff).
- Narrower read-only allow-list: unused recipient and address-book reads removed.
- Tests: every class that touches the fake Outlook checks no write method was called; the signature test asserts.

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
- **Job folders only:** `OUTLOOK_READER_FOLDERS_FILE` limits the reader to the folders linked to jobs in Project
  Analyzer, a list it keeps; read again whenever it changes; missing or broken, nothing is readable. Project
  Analyzer sets it when it adds the reader to Claude (`job_folders_env` in `plugin.json`). The two pages go under
  the window's Outlook group.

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

For Project Analyzer's subfolders as parts of a job:
- With `--known-stdin`, each message the caller already has is named with where it is now ({"seen", "folder"}), so
  a message moved from one subfolder to another moves part in the job.

From the first run on a real Outlook Classic (a test data file, made-up mail):
- One occurrence of a recurring meeting was never found: pywin32 turns a time without a zone into UTC before Outlook
  gets it, and Outlook reads what arrives as local time (9:00 was looked for at 14:00 in New York). Times handed to
  Outlook are now its local wall time labelled UTC (client.to_outlook), which pywin32 passes through.
- Reading stays as it was: Outlook's dates are local wall time, which pywin32 labels UTC without converting (checked
  against Outlook's own StartUTC and UTCToLocalTime). A first fix that converted them on reading put every time 5
  hours off and was taken back. The tests' made-up Outlook now behaves exactly like pywin32 312 both ways, and a test
  checks the times shown are Outlook's own.
