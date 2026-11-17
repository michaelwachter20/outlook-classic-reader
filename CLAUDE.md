# Working on Outlook Classic Reader (guide for AI assistants and developers)

This file is for whoever changes this repository: an AI coding assistant or a person. It says how the code is laid
out, how to check a change, and the rules that keep it read-only. For what the tool does for its users, read
[README.md](README.md); for what it guarantees, [SECURITY.md](SECURITY.md); for how it works inside,
[docs/ARCHITECTURE.md](docs/ARCHITECTURE.md). Every module starts with a docstring that goes deeper.

## What this is

A strictly **read-only** MCP server (Python 3.12, `mcp` + `pywin32`) for the Outlook Classic already running on this
Windows computer, and the mail source Project Analyzer reads each job's Outlook folders through.

```
Claude --stdio--> server.py ----+
Project Analyzer --> export.py -+--> bridge.py (one STA thread, attach-only, signature check)
Project Analyzer --> pages.py --+        --> ReadOnly(Outlook) --> client/*.py --> plain dicts (sanitize, config, audit)
```

It can't send, reply, move, delete, mark, flag, save an attachment or change anything in Outlook: that code doesn't
exist, every Outlook object is held through a read-only proxy, and a test reads the source to prove it.

## Where things are

| Path | What |
|---|---|
| `src/outlook_reader_mcp/__main__.py`, `entrypoint.py` | `python -m outlook_reader_mcp`: load the limits, open the audit log, run the server over stdio |
| `server.py` | The MCP tools (`outlook_*`, all read-only), their descriptions and `INSTRUCTIONS` for the AI, the views as resources |
| `bridge.py` | The one STA thread that talks to Outlook; attaches with GetActiveObject only, never launches; `Busy` / `NotAvailable` |
| `outlook_process.py` | Before every attach: OUTLOOK.EXE running in this session and signed by Microsoft (WinVerifyTrust, pinned roots) |
| `readonly.py` | The read-only wall: `ReadOnly` proxy and its allow-lists of methods, properties and MAPI properties |
| `client/__init__.py` | Shared reading: folders by path, limit checks, `walk`, `prop`, Outlook dates (`local`, `to_outlook`, `jet_date`) |
| `client/account.py`, `folders.py`, `mail.py`, `calendar.py`, `contacts.py` | One kind of request each; the only code that reads Outlook |
| `sanitize.py` | Mail text made safe for an AI: HTML to visible text, invisible characters out, UNTRUSTED markers |
| `config.py` | `OUTLOOK_READER_*` limits (only narrowing), the job list (`OUTLOOK_READER_FOLDERS_FILE`) |
| `audit.py` | One line per call to the audit log and stderr, never mail content; the only file the package writes |
| `export.py` | Project Analyzer's mail source: `folders` / `messages --known-stdin` as JSON lines (a contract with `analyzer/outlook.py`) |
| `pages.py` | Project Analyzer's two pages: `check`, `folders` |
| `ui/*.html` | The MCP App views: show results as text, call only read tools |
| `plugin.json` | The Project Analyzer plug-in manifest: pages, `mcp_server` (with `job_folders_env`), `mail_source` |
| `skills/outlook-reader/SKILL.md` | How an AI should use the tools |
| `Install.bat`, `install.py` | The double-click installer: finds Project Analyzer and runs its `plugins install / setup / claude` after asking. Outside the package, never touches Outlook; standard library only |
| `tests/` | `fakecom.py` (a made-up Outlook in memory that records any write call) and the unit tests |
| `docs/MANUAL_TESTS.md` | The checklist with a real Outlook Classic, for a person |

## Checking a change

From the repository root, with `src` and `tests` on the path:

```powershell
$env:PYTHONPATH = "src;tests"; python -m unittest discover -s tests -t tests
```

All must pass. Without the `mcp` package the three server tests are skipped; to run them too, use the plug-in's own
Python (a `.venv` made with `pip install -e .`). The doctests in the modules are part of the checks:

```powershell
$env:PYTHONPATH = "src"; python -c "import doctest, importlib; [print(m, doctest.testmod(importlib.import_module(m))) for m in ['outlook_reader_mcp.config', 'outlook_reader_mcp.sanitize', 'outlook_reader_mcp.audit', 'outlook_reader_mcp.client', 'outlook_reader_mcp.client.mail']]"
```

The tests never touch a real Outlook: the bridge's `check` and `attach` are replaced with the fake. **Never start
Outlook** from a test or a session; `docs/MANUAL_TESTS.md` is for a person at a computer with Outlook open.

## Rules

1. **Read only, by construction.** Add no tool, function or view that writes to Outlook, and no "off by default"
   write code: it must not exist. Every Outlook object stays a `ReadOnly` proxy; only `bridge.py` ever holds the raw
   Application, and only to wrap it.
2. **`tests/test_static.py` is the contract.** It fails on any write method named (Send, Delete, Move, SaveAsFile,
   Dispatch...), any attribute assignment but `IncludeRecurrences = True` in `list_events`, `setattr`, reaching round
   the proxy, network or process imports, and file writes outside `audit.py`. Don't weaken it to make a change pass.
   A new read Outlook needs goes on `readonly.py`'s allow-lists, as narrowly as possible, and in SECURITY.md.
3. **Never launch Outlook, never trust an unsigned one.** Attach with GetActiveObject only, after
   `outlook_process.check`. No Dispatch, no relaunching.
4. **Mail is someone else's words.** Every subject, name, body and note goes through `sanitize`; bodies and notes go
   to the AI between UNTRUSTED markers; attachment contents never go to the AI. Don't change `INSTRUCTIONS` or the
   tool docstrings lightly: they are what the AI is told.
5. **Limits only narrow.** A new setting has a default that is also its ceiling; an invalid value stops the program.
   Every mail and calendar read checks the folder and date limits, including reads by id.
6. **Nothing left behind.** No network, no files but the audit log, no settings or scheduled tasks. The audit log
   never holds mail content (search words only as a length).
7. **The export is a contract with Project Analyzer** (`analyzer/outlook.py` `_stream` / `sync_folder`): its
   arguments, its JSON lines, the `done` line and the error codes. Change both repositories together, and keep
   `plugin.json` in step with `analyzer/plugins.py`'s manifest checks.
8. **No job data in the repository.** Examples and test data are made up ("Elm Street Drainage", "1234 Elm St",
   "RFI 12", "CO 4", John Smith, Robin Lee, `robin@example.com`).
9. **Comments say why**, in plain words. Every module, class and non-trivial function has a docstring; keep them true
   when the code changes. Docstrings must not add `>>>` examples (the existing doctests are tests).
10. Keep the version the same in `pyproject.toml`, `plugin.json` and `src/outlook_reader_mcp/__init__.py`, and say
    what changed in [CHANGELOG.md](CHANGELOG.md).

## How this fits the suite

This is one of four programs that live side by side in `Documents\GitHub\`; the map of how they relate is
[../project-analyzer/docs/SUITE-MAP.md](../project-analyzer/docs/SUITE-MAP.md).

- **Project Analyzer** (the hub) installs this repository as a plug-in (`analyzer/plugins.py`) and never imports it:
  it runs `outlook_reader_mcp.export` with the plug-in's own Python to bring a job's Outlook mail and attachments into
  the job's database (`analyzer/outlook.py`), shows `outlook_reader_mcp.pages` in its window, and adds this MCP server
  to Claude limited to the Outlook folders linked to jobs (`OUTLOOK_READER_FOLDERS_FILE`, the list it writes in the
  shared folder).
- This reader never opens a job's database or a job folder, and writes nothing anywhere but its audit log.
- Civil 3D MCP and TBC MCP don't use it directly; they see the mail through the job database Project Analyzer fills.
