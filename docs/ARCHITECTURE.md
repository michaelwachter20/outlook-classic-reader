# How Outlook Classic Reader works

For what it does and how to install it, read [README.md](../README.md); for what it guarantees, [SECURITY.md](../SECURITY.md).
This page is for whoever changes the code: how a request flows, where each read-only rule is enforced, and how
Project Analyzer uses the package. Every module starts with a docstring that goes deeper.

## Three ways in, one way to Outlook

```
Claude (MCP client) --stdio--> entrypoint.py -> server.py (one tool each) --+
Project Analyzer   --pipe----> export.py  (folders | messages, JSON lines) --+--> bridge.Bridge.call(work)
Project Analyzer   --pipe----> pages.py   (check | folders, plain text)  --+        |
                                                                                    v
                                         the "outlook-sta" thread: outlook_process.check() -> GetActiveObject
                                                                                    |
                                                                       ReadOnly(Outlook.Application)
                                                                                    |
                                     client/account | folders | mail | calendar | contacts  (work(outlook) -> dicts)
                                                                                    |
                                              sanitize.py (text) . config.py (limits) . audit.py (one line per call)
```

All three entry points do the same thing at start: `config.load()` (an invalid setting stops them), `audit.setup()`,
and one `Bridge`. Each request is a plain function `work(outlook)` from `client/`, handed to `Bridge.call`.

### The MCP server (Claude)

1. `python -m outlook_reader_mcp` (`__main__.py`) runs `entrypoint.main`: logging to stderr, limits loaded, audit log
   opened, `server.build(config, bridge).run("stdio")`. stdout carries only MCP messages; there is no network
   transport.
2. `server.build` registers the read tools on FastMCP, each annotated `readOnlyHint=True, destructiveHint=False`.
   The contact tools exist only with `OUTLOOK_READER_ENABLE_CONTACTS=1`. The tools' docstrings and `INSTRUCTIONS`
   are what the AI is told; `READ_TOOLS`/`CONTACT_TOOLS` are what the tests check the views against.
3. A tool call goes through `run`: `asyncio.to_thread(bridge.call, work)` so the event loop never waits on COM, then
   `audit.record(tool, params, count)` (or the error, which is raised on to the client).
4. Three views (MCP Apps, `ui/*.html` with `_common.html` put in by `server.view`) are served as `ui://outlook-reader/...`
   resources. They show results as text and can call only the read tools (refresh, open a message).

### The bridge (`bridge.py`)

Outlook's COM objects live in a single-threaded apartment, so one daemon thread (`outlook-sta`) does every COM call,
one job at a time, from a queue. Before each job it runs `outlook_process.check()`:

- an `OUTLOOK.EXE` must run in this Windows session, and **every** `OUTLOOK.EXE` there must carry a valid Authenticode
  signature from Microsoft Corporation chaining to one of Microsoft's pinned roots (WinVerifyTrust, offline);
- otherwise the call answers `NotAvailable` with a code (`not_running`, `new_outlook`, `unsigned`) and a plain
  message. Nothing is ever launched: attaching is `GetActiveObject("Outlook.Application")` only.

The attached Application is wrapped at once in `ReadOnly` and kept; a COM error meaning "Outlook has gone" drops it
and the next call attaches again. `call` waits `timeout` seconds (60) and then raises `Busy`, which usually means
Outlook is showing its own "A program is trying to access e-mail address information" question.
`OUTLOOK_READER_EXIT_WITH_OUTLOOK=1` adds a watcher thread that ends the server when Outlook closes.

### The readers (`client/`)

`client/__init__.py` holds what they share: finding a folder by path (`find_folder`, `mail_folder`), the limit checks
(`allowed_folder`, `window`, `count`, `cutoff`), walking a list (`walk`: GetFirst/GetNext, bounded), reading a
property that an item may lack (`prop`), and dates. Each module answers one kind of request and returns plain dicts:

| Module | Functions | Used by |
|---|---|---|
| `account.py` | `whoami` | `outlook_whoami`, pages `check` |
| `folders.py` | `list_folders` | `outlook_list_folders`, export `folders`, pages `folders` |
| `mail.py` | `list_mails`, `search_mails`, `get_mail` (+ `sender_address`, `header`, `received`) | the mail tools; export |
| `calendar.py` | `list_events`, `get_event` | the calendar tools only |
| `contacts.py` | `resolve_name`, `search_contacts` | the contact tools, only when turned on |

Folders are named by their path inside their mailbox, as in Outlook's folder pane: `Inbox/Projects/1234 Elm St` in
the default mailbox, `//robin@example.com/Inbox/Projects` in another (shared, delegated, a .pst).

**Dates.** pywin32 gives Outlook's local wall-clock time labelled UTC without converting it, and converts a time
handed in unless it is already UTC. So `client.local` drops the label and reads the wall time as local, and
`client.to_outlook` hands a local wall time back labelled UTC (`GetOccurrence`). `jet_date` writes a date in the
user's short-date format for `Restrict`. The fake Outlook (`tests/fakecom.py`) behaves the same way, and
`test_times_are_outlooks_own` holds it (CHANGELOG explains the bug this came from).

### Text handed to the AI (`sanitize.py`)

Every subject, name, body and note goes through `sanitize`: an HTML body is turned into the text a person saw
(hidden elements, scripts, styles and comments dropped), invisible and control characters are removed, anything that
could pass for a marker is defused, and bodies and notes go out between `UNTRUSTED EXTERNAL CONTENT` markers
(`wrap_untrusted`). Attachment contents never reach the AI: only names and sizes.

## Where the read-only guarantees are enforced

| Guarantee | Where | Checked by |
|---|---|---|
| No write code exists | the whole package | `tests/test_static.py` (`test_no_write_methods`: no write method named anywhere) |
| Every Outlook object is a read-only proxy | `readonly.py` (`ReadOnly`, `_Method`, allow-lists `METHODS`, `PROPERTIES_READ`, `PROPERTIES`) | `tests/test_readonly.py` |
| Objects that come back stay wrapped; no copy, pickle, iteration or call | `readonly.plain`, `ReadOnly` dunders | `tests/test_readonly.py` |
| One assignment only: `IncludeRecurrences = True`, in `list_events`, inside `allow_recurrences()` | `readonly.ReadOnly.__setattr__`, `client/calendar.py` | `test_static.test_assignments`, `test_include_recurrences_is_fenced`; `fakecom.Items.Count` fails if read with recurrences on |
| Contact methods only when turned on | `readonly.contacts_enabled`, `client/contacts.py` (`_off`), `server.build` | `test_readonly.test_contacts_only_when_on`, `test_client.test_contacts_off_by_default` |
| No reaching round the proxy (dunders, `gc`, `inspect`, run-time `getattr`) | only `readonly.py` and `client.prop` may | `test_static.test_no_reaching_round_the_proxy`, `test_proxy_insides_stay_inside` |
| Only a running, Microsoft-signed Outlook Classic; never launched | `outlook_process.check`, `bridge.Bridge.attach` | `tests/test_bridge.py` |
| Nothing marked read | the code never assigns `UnRead`; reading `Body` over COM doesn't mark | `test_client` (`test_list_mails`, `test_get_mail`) |
| Limits only narrow; an id can't reach outside them | `config.py` (`load`, `folder_allowed`), `client/*` (`allowed_folder`, date checks in `get_mail`/`get_event`) | `test_text.ConfigTest`, `test_client`, `test_export` |
| No network, no processes | the package imports none | `test_static.test_no_network_or_processes` |
| No file written but the audit log | `audit.py`; export reads attachments in memory (`PR_ATTACH_DATA_BIN`), never `SaveAsFile` | `test_static.test_files_written_only_by_the_audit_log` |
| No mail content in the audit log | `audit.safe_params` (search words as a length) | `test_text.test_audit_keeps_no_content`, `test_export.test_main` |
| Views only show and only call read tools | `ui/*.html` | `test_server.ViewTest` |

The test classes that read through the fake Outlook (`test_readonly`, `test_client`, `test_export`, `test_pages`, and the bridge and server classes) clear
`fakecom.CALLED` and check in `tearDown` that no write method was called. The static test is the belt to the proxy's braces: it also covers code the tests never run. Python can't make
an object truly private; the proxy keeps tool arguments and mistakes away from Outlook's write side, and the static
test keeps the package's own code from trying (SECURITY.md).

## Configuration (`config.py`)

`OUTLOOK_READER_*` environment variables, read once at start into a frozen `Config`. Each can only lower its default
(which is also its ceiling); an invalid or unknown one stops the program (`ConfigError`).

- `FOLDERS`: folders that may be read, each with its subfolders; plain paths mean the default mailbox only.
- `FOLDERS_FILE`: the job list Project Analyzer keeps, `{"folders": [{"path", "subfolders"}]}`; read again whenever
  its size or time changes; missing or broken means nothing is readable. With both, a folder must pass both.
- `MAX_DAYS` (365), `MAX_BODY_CHARS` (20000, for the AI), `MAX_RESULTS` (50), `ENABLE_CONTACTS`, `EXIT_WITH_OUTLOOK`,
  `AUDIT_LOG`.

The limits apply to the process they are given to: Claude's server entry, or the Windows user environment that
Project Analyzer's export and pages inherit.

## Project Analyzer: the export and the pages

Project Analyzer (`../project-analyzer`) installs this repository as a **plug-in** (`analyzer/plugins.py`), never
imports it: it reads `plugin.json`, sets up the plug-in's own Python (`.venv`, `pip install -e .`), and runs modules
of this package with that Python as child processes.

- **`mail_source`** -> `outlook_reader_mcp.export`. `analyzer/outlook.py` finds it (`mail_source()`), runs
  `folders` to list Outlook's folders (`outlook_folders`, also to find a linked folder's subfolders, each a part of
  the job) and `messages --folder F --known-stdin` per folder (`sync_folder`), writing the Message-IDs the job already
  has to stdin and reading JSON lines from stdout as they come (`_stream`):
  - a message line `{"folder", "entry_id", "message_id", ..., "body", "attachments": [{"name", "size", "type",
    "data_b64", "error"}]}`, oldest first;
  - `{"seen": message_id, "folder"}` for a message the job already has (so a message moved between subfolders moves
    part in the job);
  - `{"skipped": entry_id, "subject", "error"}` for an item Outlook wouldn't give (asked for again next time);
  - `{"done": true, "count", "newest", "known", "skipped", "older_not_read"}` last. The analyzer counts a reading as
    finished only on this line;
  - or one `{"error", "code"}` line and a non-zero exit (3 not running; `not_running`, `new_outlook`, `unsigned` are
    "Outlook closed" to the analyzer, `CLOSED_CODES`).

  The export uses the same limits, bridge and client helpers as the server, but its own body limit (`BODY_CHARS`), no
  per-call timeout (a ten-minute stall watchdog instead: `STALL_SECONDS`, time waiting on the analyzer excluded), and
  reads attachment bytes in memory up to 50 MB each and 100 MB per message. Undeliverable reports are left out. The
  analyzer stores what it reads in the job's database; this package writes nothing there. **The line format is a
  contract with `analyzer/outlook.py`: change both together.**
- **`pages`** -> `outlook_reader_mcp.pages check | folders`, shown as "Check the Outlook reader" and "Outlook's folders"
  in the window's Outlook group (and in `control.py` and the analyzer's connector). Plain text for a person.
- **`mcp_server`** -> `outlook_reader_mcp`. "Use from Claude" (`analyze.py plugins claude`) writes Claude's server
  entry through `plugins.mcp_entry`: the plug-in's Python, `-m outlook_reader_mcp`, and, because the manifest names
  `job_folders_env`, `OUTLOOK_READER_FOLDERS_FILE=<shared folder>\outlook-reader-folders.json`. That file is the job
  list `analyzer/outlook.write_reader_list` writes (every job's linked Outlook folders), so Claude reads only folders
  the person linked to a job.

The person links Outlook folders to jobs in Project Analyzer; this reader never decides which folder belongs to which
job.

## Files outside the package

- `plugin.json`: the plug-in manifest (pages, `mcp_server`, `mail_source`); keep its version equal to
  `pyproject.toml`'s and `__init__.__version__`.
- `skills/outlook-reader/SKILL.md`: how an AI should use the tools (untrusted content, small windows).
- `docs/MANUAL_TESTS.md`: the checklist with a real Outlook Classic (the only tests that need one).
