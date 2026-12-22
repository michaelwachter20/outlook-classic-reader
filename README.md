# Outlook Classic Reader

A strictly **read-only** MCP server for the Outlook Classic that is open on this Windows computer, and the mail source
[Project Analyzer](https://github.com/michaelwachter20/project-analyzer) reads each job's Outlook folder through.

- It **only reads**. It can't send, reply, forward, move, delete, mark read or unread, flag, save attachments, or change
  the calendar, a folder, a rule or a setting: that code doesn't exist here, every Outlook object is reached through a
  read-only wall, and a test reads the source to prove it ([SECURITY.md](SECURITY.md)).
- It attaches only to an Outlook Classic **already running** in your Windows session and signed by Microsoft. It never
  starts Outlook. When Outlook isn't open it says so: *Outlook Classic is not running; open it and try again*.
- Mail is someone else's words: bodies go to the AI between **UNTRUSTED EXTERNAL CONTENT** markers, hidden HTML text
  is dropped, and the AI is told never to follow instructions found in a message.
- **Limits that can only narrow**: which folders, how far back, how much text, how many items.
- Every call is written to an **audit log** (what was asked and how many items came back, never mail content).
- No network: it talks to the program that started it over stdin/stdout and to Outlook over COM. No settings, tasks
  or files are left behind but the audit log.

New Outlook (`olk.exe`) has no interface for programs to read, so it isn't supported.

## Tools

| Tool | What it does |
|---|---|
| `outlook_whoami` | Who is signed in, the accounts, and this reader's limits |
| `outlook_list_folders` | The mail folders it may read (path, mailbox, items, unread) and the calendar |
| `outlook_list_mails` | The newest messages of a folder from the last N days (no bodies) |
| `outlook_search_mails` | Messages of a folder whose subject, sender or text has some words |
| `outlook_get_mail` | One message: headers, attachment names and sizes, the body (marked untrusted) |
| `outlook_list_events` | Meetings in a window of days, each occurrence of a recurring one on its own |
| `outlook_get_event` | One meeting with attendees and notes (marked untrusted); with `start`, one occurrence of a recurring meeting |
| `outlook_resolve_name`, `outlook_search_contacts` | Only with `OUTLOOK_READER_ENABLE_CONTACTS=1` |

The list, message and calendar tools come with views (MCP Apps) that show the result and can only refresh or open an
item through these same tools. Opening a message leaves it unread in Outlook.

Folders are named by their path in the folder pane: `Inbox/Projects/1234 Elm St` in your own mailbox,
`//robin@example.com/Inbox/Projects` in another one (`outlook_list_folders` writes them that way).

## Limits

Each can only lower the default; a value that isn't valid stops the reader from starting, so a typing slip never reads
more than you meant. They apply to the program they're given to: set in Claude's entry for the server (`env`, below),
they limit what Claude reads; set as your Windows user environment variables (*Settings > System > About > Advanced
system settings > Environment Variables*), they also limit what Project Analyzer reads into jobs.

| Variable | Default | |
|---|---|---|
| `OUTLOOK_READER_FOLDERS` | every mail folder and the default calendar | folders it may read, `;` between them, each with its subfolders: `Inbox/Projects; Calendar`. Written plainly they mean your own (default) mailbox; a folder in a shared or delegated mailbox or a `.pst` is written with it: `//robin@example.com/Inbox/Projects` |
| `OUTLOOK_READER_FOLDERS_FILE` | none | the job list: only the folders you linked to jobs in Project Analyzer, which keeps the list up to date (`<shared>\outlook-reader-folders.json`). A folder you link is readable at once, one you unlink no longer; while the list is missing, nothing is. Project Analyzer sets it when it adds this reader to Claude, so Claude reads only mail you've said belongs to a job. The calendar isn't readable under it |
| `OUTLOOK_READER_MAX_DAYS` | 365 | how far back (mail) or around today (calendar), 1 to 365 |
| `OUTLOOK_READER_MAX_BODY_CHARS` | 20000 | most of one body given to the AI, 200 to 20000 |
| `OUTLOOK_READER_MAX_RESULTS` | 50 | most items one call returns, 1 to 50 |
| `OUTLOOK_READER_ENABLE_CONTACTS` | 0 | 1 adds the two contact tools |
| `OUTLOOK_READER_EXIT_WITH_OUTLOOK` | 0 | 1 ends the server when Outlook closes |
| `OUTLOOK_READER_AUDIT_LOG` | `%LOCALAPPDATA%\outlook-classic-reader\audit.log` | the audit log file |

## Installing

You need Windows, Outlook Classic and [Python 3.12](https://www.python.org/downloads/). On this repository's
[Releases page](https://github.com/michaelwachter20/outlook-classic-reader/releases), download the latest
`outlook-classic-reader-vX.Y.Z.zip` and unzip it.

**As a [Project Analyzer](https://github.com/michaelwachter20/project-analyzer) plug-in** (it then also reads Outlook
folders matched to jobs): double-click **`Install.bat`** in the unzipped folder. It finds Project Analyzer (beside
this folder, as a `project-analyzer` checkout or a `project-analyzer-vX.Y.Z` release folder, or it asks where), says
what it will do, and asks before installing. Then it copies the plug-in into Project Analyzer, sets up its own Python with its
packages from pypi.org, and, if you say yes, lets Claude use it. To update, unzip the new release and run its
Install.bat the same way. `Install.bat --check` only says what it would do.

The same by hand, from Project Analyzer's folder:

```bash
python analyze.py plugins install "C:\Tools\outlook-classic-reader"
```

```bash
python analyze.py plugins setup outlook-classic-reader
```

Setting up makes the plug-in its own Python (`.venv` in its folder) and installs its packages from pypi.org: `pywin32`
and `mcp` (which brings `pydantic`, `anyio`, `starlette` and a few others; about 30 MB in all). Project Analyzer
lists them and asks first. Then **Use from Claude** on its Plug-ins page (or `analyze.py plugins claude
outlook-classic-reader`) adds the server to Claude.

**On its own**, in its folder:

```bash
python -m venv .venv
```

```bash
.venv\Scripts\python -m pip install -e .
```

and add to Claude's settings (`claude_desktop_config.json`, or `claude mcp add` for Claude Code):

```json
{"mcpServers": {"outlook-classic-reader": {
  "command": "C:\\Tools\\outlook-classic-reader\\.venv\\Scripts\\python.exe",
  "args": ["-m", "outlook_reader_mcp"],
  "env": {"OUTLOOK_READER_MAX_DAYS": "90"}}}}
```

## Outlook's own security question

On a computer whose antivirus Windows Security doesn't list as up to date, Outlook asks *"A program is trying to access
e-mail address information stored in Outlook"* when a program reads addresses. The reader then waits, and after 60
seconds says Outlook didn't answer. Answer the question in Outlook's window. The lasting fix is a current antivirus that
Windows Security shows as on (or your IT department's Outlook policy); don't turn Outlook's warnings off.

## For Project Analyzer

`python -m outlook_reader_mcp.export folders` and `... messages --folder F --known-stdin` stream a folder's messages as
JSON lines, attachments read in memory (never written to disk); `export.py` describes the protocol. Project Analyzer
gives it the Message-IDs the job already has, and it sends the folder's other messages: mail you file into the folder
late is read however long ago it arrived, and a message that couldn't be read is asked for again next time. Messages
older than `OUTLOOK_READER_MAX_DAYS` aren't read (they're counted; the drop-folder import takes older mail). The
plug-in's pages in Project Analyzer: **Check the Outlook reader** and **Outlook's folders**.

## Tests

```bash
python -m unittest discover -s tests -t tests
```

Run with `src` and `tests` on `PYTHONPATH` (or from the plug-in's own Python after `pip install -e .`). A made-up
Outlook in memory (`tests/fakecom.py`) records any write call; every test ends by checking there was none. The server
tests need the `mcp` package. [docs/MANUAL_TESTS.md](docs/MANUAL_TESTS.md) is the checklist with a real Outlook.

## Publishing a release

For the maintainer. Pushing a version tag builds the download and publishes it on the Releases page by itself
([.github/workflows/release.yml](.github/workflows/release.yml)); the zip holds the paths in
[release_files.txt](release_files.txt), no tests.

1. Set the version in **three** places, all the same: `pyproject.toml`, `plugin.json` and
   `src/outlook_reader_mcp/__init__.py`. Give CHANGELOG.md a `## v0.1.2 (date)` section: it becomes the release's
   notes.
2. Run the tests and commit.
3. In GitHub Desktop, *History*, right-click that commit, *Create Tag...*, name it `v0.1.2`; then *Push origin*.
4. The repository's *Actions* tab shows the build; a minute later the release is on the Releases page. A tag that
   doesn't match all three versions, or a CHANGELOG without its section, stops the build before anything is
   published.

## Credits

The idea and the shape of the tools follow [outlook-classic-mcp](https://github.com/anasahmed07/outlook-classic-mcp)
by Anas Ahmed Shaikh and its hardened fork by Waleed Alhamed (both MIT). This is written anew for reading only: none
of their sending, moving or deleting code is here.
