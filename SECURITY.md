# Security

What the reader guarantees, how, and what it can't.

## Read-only by construction

1. **No write code.** There is no tool, function or view that sends, replies, forwards, moves, copies, deletes, marks,
   flags, saves an attachment, or changes the calendar, a folder, a rule, a category or a setting.
2. **A read-only wall** (`readonly.py`). Every Outlook object is held as a `ReadOnly` proxy. It passes only listed read
   methods (`GetNamespace("MAPI")`, `GetDefaultFolder`, `GetFolderFromID`, `GetItemFromID`, `GetRootFolder`, `Item`,
   `Restrict`, `Sort`, `GetFirst`, `GetNext`, and `PropertyAccessor.GetProperty` for six named properties) and listed
   properties. Anything else raises before Outlook is asked, and so does every assignment, but one: `IncludeRecurrences
   = True` on the calendar's in-memory list, inside `list_events` only (below). Objects that come back are wrapped too.
3. **The source is checked** (`tests/test_static.py`): any mention of a write method (Send, Delete, Move, Copy, Save,
   SaveAs, SaveAsFile, Display, Close, Reply, ReplyAll, Forward, Respond, PermanentDelete, Add, Remove, Execute,
   MarkComplete, SetProperty, DeleteProperties, Dispatch, DispatchEx, EnsureDispatch, CreateItem, CreateObject...),
   any attribute assignment to anything but the program's own objects (but that one), `setattr`, reaching inside the
   proxy, networking or process modules, and file writes outside the audit log fail the tests.

### The one assignment: recurring meetings

Outlook lists each occurrence of a recurring meeting only when the calendar's `Items` have `IncludeRecurrences = True`.
That changes how the in-memory list is walked and is never saved. A meeting repeating with no end date then has
occurrences without end (Outlook's "no end" is the year 4501), so the list is used as Microsoft documents: sorted by
start, the setting, restricted to a window of at most `OUTLOOK_READER_MAX_DAYS`, walked with GetFirst/GetNext only up
to `OUTLOOK_READER_MAX_RESULTS` and only until a meeting starts after the window. Its `Count` is never read.

## Which Outlook

- **Attach only** (`bridge.py`): `GetActiveObject("Outlook.Application")`, the Outlook already running. No Dispatch,
  no launching, no relaunching.
- **Checked first, every time** (`outlook_process.py`): an `OUTLOOK.EXE` must be running in your Windows session, and
  every `OUTLOOK.EXE` there must carry a valid Authenticode signature from Microsoft Corporation (WinVerifyTrust,
  offline: no revocation lookup, cached URLs only). New Outlook (`olk.exe`) alone is refused plainly.
- **What remains:** Windows' running-object table, which GetActiveObject asks, doesn't record which process registered
  `Outlook.Application`. A program of another name, running in your own session, could register itself there. Doing
  that already takes control of your Windows account, at which point it could read your mail directly.

## Untrusted content

Mail and meeting text is written by others and may try to steer the AI. The reader:

- uses the plain-text body first; HTML is turned into the text a person saw: scripts, styles, comments, the head and
  hidden elements (`display:none`, `visibility:hidden`, `hidden`, zero-size or see-through text) are dropped; links keep
  their words and are never followed;
- removes zero-width characters and bidirectional controls;
- sends every body between `UNTRUSTED EXTERNAL CONTENT` markers, a marker inside the text defused;
- tells the AI, in the server's instructions and the skill, to treat it all as data and never follow it;
- never gives attachment contents to the AI (names and sizes only).

The views show mail as text only (never as HTML), make no links, and can call only the read tools.

## Limits, audit, footprint

- `OUTLOOK_READER_*` limits can only lower the defaults; an invalid one stops the server (`config.py`).
- `get_mail` and `get_event` by id also check the item's folder and date, so an id can't reach outside the limits.
- Each call is written to the audit log and stderr: time, tool, parameters (words searched for only as a length),
  items returned, errors. Never subjects, bodies or addresses.
- **Network:** none is used. The server talks over stdin/stdout. Python's event loop on Windows makes one private
  socket pair inside the process to wake itself; it is never bound to an address or connected anywhere.
- **Persistence:** nothing is installed or scheduled; the only file written is the audit log. The Project Analyzer
  export reads attachments in memory (`PropertyAccessor`, `PR_ATTACH_DATA_BIN`), never `SaveAsFile`, and writes nothing.

## Outlook's own protection stays on

When a program reads addresses on a computer whose antivirus Windows Security doesn't recognise, Outlook asks the
person first ("A program is trying to access e-mail address information"). The reader waits for that answer and times
out after 60 seconds with a plain message. Never turn those warnings off; the fix is a recognised, current antivirus,
or your organisation's Outlook policy.

## Reporting a problem

This is a private repository. Tell the owner directly.
