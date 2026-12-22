# Security

What the reader guarantees, how, and what it can't.

## Read-only by construction

1. **No write code.** There is no tool, function or view that sends, replies, forwards, moves, copies, deletes, marks,
   flags, saves an attachment, or changes the calendar, a folder, a rule, a category or a setting.
2. **A read-only wall** (`readonly.py`). Every Outlook object is held as a `ReadOnly` proxy. It passes only listed read
   methods (`GetNamespace("MAPI")`, `GetDefaultFolder`, `GetFolderFromID`, `GetItemFromID`, `GetRootFolder`, `Item`,
   `Restrict`, `Sort`, `GetFirst`, `GetNext`, a recurring meeting's `GetRecurrencePattern` and `GetOccurrence`, and
   `PropertyAccessor.GetProperty` for five named properties) and listed properties. Anything else raises before Outlook
   is asked, and so does every assignment, but one: `IncludeRecurrences = True` on the calendar's in-memory list,
   inside `list_events` only (below). With contacts turned on, resolving a name (`CreateRecipient`, `Resolve`, in
   memory, never saved) and the address book (`GetExchangeUser`) are on the list too. Objects that come back are wrapped too, and a proxy can't be copied or pickled.
3. **The source is checked** (`tests/test_static.py`): any mention of a write method (Send, Delete, Move, Copy, Save,
   SaveAs, SaveAsFile, Display, Close, Reply, ReplyAll, Forward, Respond, PermanentDelete, Add, Remove, Execute,
   MarkComplete, SetProperty, DeleteProperties, Dispatch, DispatchEx, EnsureDispatch, CreateItem, CreateObject...),
   any attribute assignment to anything but the program's own objects (but that one; `for` and `with` targets
   included), `setattr`, reaching inside the proxy or round it (`__self__`, `__getstate__`, `__dict__`,
   `object.__setattr__`, the `gc` module, `getattr` with a name made at run time outside the one safe getter),
   networking or process modules, and file writes outside the audit log fail the tests.

   Python can't make an object truly private: code inside the package could still dig the raw object out. The
   proxy keeps mistakes and tool arguments from reaching Outlook's write side; the static test keeps the package's
   own code from trying. Nothing from a tool's arguments is ever used as an attribute name.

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
  offline: no revocation lookup, cached URLs only) whose chain ends at one of Microsoft's own code-signing roots
  (Microsoft Root Certificate Authority 2011, 2010 and the two before them, pinned by thumbprint). A certificate a
  person or program added to the computer's trusted roots can't vouch for an "Outlook". New Outlook (`olk.exe`) alone
  is refused plainly. Should Microsoft sign Outlook through a new root one day, the reader refuses until it's updated
  with that root: it fails closed.
- **What remains:** Windows' running-object table, which GetActiveObject asks, doesn't record which process registered
  `Outlook.Application`. A program of another name, running in your own session, could register itself there. Doing
  that already takes control of your Windows account, at which point it could read your mail directly.

## Untrusted content

Mail and meeting text is written by others and may try to steer the AI. The reader:

- turns an HTML mail into text itself, from the HTML (Outlook's own plain-text version keeps text the sender hid):
  scripts, styles, comments, the head and hidden elements are dropped, hidden by their own style or by a class a
  `<style>` block hides (`display:none`, `visibility:hidden`, `mso-hide:all`, `hidden`, text of 1px or less, zero-size
  or see-through boxes, text or boxes pushed off the page; not what a style hides only on a phone or on paper); an element left unclosed doesn't hide what follows it; links keep
  their words and are never followed. A mail without HTML uses its plain body;
- removes zero-width characters, bidirectional controls, Unicode tag characters and variation selectors (which can
  carry text a person doesn't see);
- sends every body between `UNTRUSTED EXTERNAL CONTENT` markers; anything that could pass for a marker (`<<<`, `>>>`
  or their full-width look-alikes) is defused in bodies and in subjects, names, addresses and other short fields;
- says with every list that subjects and names are the senders' words too;
- tells the AI, in the server's instructions and the skill, to treat it all as data and never follow it;
- never gives attachment contents to the AI (names and sizes only).

The views show mail as text only (never as HTML), make no links, and can call only the read tools.

## Limits, audit, footprint

- `OUTLOOK_READER_*` limits can only lower the defaults; an invalid one stops the server (`config.py`). A folder limit
  written plainly covers your own mailbox only, so `Inbox/Projects` doesn't also open a shared mailbox's
  `Inbox/Projects`. The limits apply to the process they're given to (Claude's entry, or your Windows environment
  for Project Analyzer's readings too).
- `get_mail` and `get_event` by id also check the item's folder and date, so an id can't reach outside the limits.
- The Project Analyzer export holds at most 50 MB of one attachment and 100 MB of one message's attachments in memory;
  the rest are named with why. A reading has no overall time limit, but ten minutes without Outlook answering (time
  spent waiting on Project Analyzer doesn't count) ends it with an error.
- Each call is written to the audit log and stderr: time, tool, parameters (words searched for only as a length),
  items returned, errors. Never subjects, bodies or addresses.
- **Network:** none is used. The server talks over stdin/stdout. Python's event loop on Windows makes one private
  socket pair inside the process to wake itself; it is never bound to an address or connected anywhere.
- **Persistence:** nothing is installed or scheduled; the only file written is the audit log. The Project Analyzer
  export reads attachments in memory (`PropertyAccessor`, `PR_ATTACH_DATA_BIN`), never `SaveAsFile`, and writes nothing.
- **The installer** (`Install.bat`, `install.py`, outside the package) never touches Outlook. It only runs Project
  Analyzer's own `analyze.py plugins install / setup / claude` after asking: those copy the plug-in into Project
  Analyzer's plug-ins folder, make its `.venv` with packages from pypi.org, and add it to Claude's settings.

## Outlook's own protection stays on

When a program reads addresses on a computer whose antivirus Windows Security doesn't recognise, Outlook asks the
person first ("A program is trying to access e-mail address information"). The reader waits for that answer and times
out after 60 seconds with a plain message. Never turn those warnings off; the fix is a recognised, current antivirus,
or your organisation's Outlook policy.

## Reporting a problem

Tell the owner of this repository. Leave real mail out of it: no message text, names or addresses.
