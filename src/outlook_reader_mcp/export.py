"""The mail source for Project Analyzer: one Outlook folder's messages as JSON lines on stdout. Not an MCP tool.

    python -m outlook_reader_mcp.export folders
    python -m outlook_reader_mcp.export messages --folder "Inbox/Projects/1234 Elm St" [--since ISO] [--known-stdin]

`folders` prints one line per mail folder the limits allow: {"path", "store", "count"}. `messages` prints one line
per message in the folder, oldest first, received within OUTLOOK_READER_MAX_DAYS (and at or after `--since`):

    {"folder", "entry_id", "message_id", "conversation_id", "in_reply_to", "references", "subject", "from_name",
     "from_address", "to", "cc", "date", "received", "body",
     "attachments": [{"name", "size", "type", "data_b64", "error"}]}

With `--known-stdin`, the Message-IDs the caller already has are read from stdin first (one per line), and those
messages aren't sent. That is how Project Analyzer asks for "what I haven't got": by Message-ID, not by date, because
a message filed into the folder today may have arrived weeks ago, and a message that couldn't be stored last time
must come again. For each of those it sends {"seen": message_id, "folder"} instead (a few bytes), so a message the
person moved from one subfolder of a job to another is known to have moved.

An item that can't be read (Outlook refuses one property of it) is one line {"skipped": entry_id, "subject",
"error"}; the others still come. Undeliverable reports are left out. The last line is {"done": true, "count",
"newest", "known", "skipped", "older_not_read"} (how many weren't sent because they were known, couldn't be read,
or are older than OUTLOOK_READER_MAX_DAYS: Outlook's count of the folder's older items, the same with or without
--since). Project Analyzer takes a reading as finished only on that line. An error
is one line {"error": "...", "code": "not_running" | "new_outlook" | "unsigned" | "no_folder" | "failed"} and a
non-zero exit code (3 when Outlook isn't running).

Attachments are read in memory through PropertyAccessor (PR_ATTACH_DATA_BIN) and sent base64 in the line; nothing is
written to disk, and SaveAsFile is never called. One Outlook can't give that way (over MAX_ATTACHMENT_BYTES, or the
message's attachments over MAX_MESSAGE_BYTES together, an attached email, a link) comes with its name, size and
`error` instead.

There is no limit on how long a whole reading takes (a first reading of a big folder takes hours while Project
Analyzer reads each attachment), but there is one on Outlook not answering: STALL_SECONDS without Outlook answering
a single call (time spent waiting for Project Analyzer to take a line doesn't count) ends the reading with an error.
Every reading is in the audit log.

Who calls it: Project Analyzer, never Claude. plugin.json's `mail_source` names this module; the analyzer runs it
with the plug-in's own Python as a child process (analyzer/outlook.py: mail_source, _stream, outlook_folders for
`folders`, sync_folder for `messages ... --known-stdin`) and stores what it reads in the job's database. This
module writes nothing but stdout and the audit log. It reads Outlook through bridge.py and the client/ helpers
(folders, dates, prop, header) under the same limits (config.py) as the MCP server. A change to the line format
is a change to the contract with analyzer/outlook.py: change both together.
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import sys
import threading
import time
from datetime import datetime, timedelta

from . import audit, config as configuration, sanitize
from .bridge import Bridge, Busy, NotAvailable, connection_lost
from .client import KINDS, ReaderError, cutoff, gone, iso, jet_date, mail_folder, namespace, prop, walk
from .client.folders import list_folders
from .client.mail import header, received, sender_address
from .readonly import PROPERTIES, ReadOnly

MAX_ATTACHMENT_BYTES = 50 * 1024 * 1024    # most of one attachment held in memory
MAX_MESSAGE_BYTES = 100 * 1024 * 1024      # most of one message's attachments together
BODY_CHARS = 2_000_000                     # the analyzer's body limit (not OUTLOOK_READER_MAX_BODY_CHARS, the AI's)
STALL_SECONDS = 600
MOST_MESSAGES = 1_000_000                  # a bound on one folder's walk when --limit isn't given
BY_VALUE, EMBEDDED = 1, 5                  # OlAttachmentType: a file, an attached Outlook item
REPORT = 46   # an undeliverable report: no sender, nothing of the job's in it
SENT = {k for k, v in KINDS.items() if v == "mail" or v.startswith("meeting")}


class _Progress:
    """When Outlook last answered, and whether a line is being handed over (that wait isn't Outlook's)."""

    def __init__(self):
        self.lock = threading.Lock()
        self.at = time.monotonic()
        self.writing = False

    def tick(self) -> None:
        """Outlook just answered (an item or attachment was read)."""
        with self.lock:
            self.at = time.monotonic()

    def stalled(self, seconds: float) -> bool:
        """True when Outlook hasn't answered for `seconds` and no line is being handed over."""
        with self.lock:
            return not self.writing and time.monotonic() - self.at > seconds

    def handing_over(self, on: bool) -> None:
        """A line is being written to stdout (`on`), or has been: a slow reader on the other end isn't a stall."""
        with self.lock:
            self.writing = on
            self.at = time.monotonic()


progress = _Progress()


def emit(data: dict) -> None:
    """Write one JSON line to stdout and flush it, so Project Analyzer reads it at once. Blocks while the analyzer
    isn't reading (the pipe is full); that wait is kept out of the stall watch."""
    progress.handing_over(True)
    try:
        sys.stdout.write(json.dumps(data) + "\n")
        sys.stdout.flush()
    finally:
        progress.handing_over(False)


def attachment(att: ReadOnly, room: int) -> dict:
    """One attachment, its bytes read in memory when Outlook can give them and the message has `room` left."""
    name = sanitize.field(prop(att, "FileName"), 260) or "attachment"
    size, kind = int(prop(att, "Size", 0) or 0), int(prop(att, "Type", 0) or 0)
    out = {"name": name, "size": size, "type": kind, "data_b64": None, "error": None}
    if kind == EMBEDDED:
        out["error"] = "an attached email: open it in Outlook"
    elif kind != BY_VALUE:
        out["error"] = "a link to a file, not the file"
    elif size > MAX_ATTACHMENT_BYTES:
        out["error"] = f"too big to read from Outlook ({size / 1024 / 1024:.0f} MB)"
    elif size > room:
        out["error"] = "the message's attachments are too big together to read from Outlook"
    else:
        try:
            data = att.PropertyAccessor.GetProperty(PROPERTIES["attach_data"])
            out["data_b64"] = base64.b64encode(bytes(data)).decode("ascii")
        except Exception as error:  # noqa: BLE001 - noted, the others still come
            out["error"] = f"Outlook couldn't give it ({str(error)[:120]})"
    return out


def message(item: ReadOnly, folder: str) -> dict:
    """One message as a line. Every property through prop(): a meeting item has no Cc, and that's no failure."""
    atts = prop(item, "Attachments", None)
    found, room = [], MAX_MESSAGE_BYTES
    for i in range(1, (int(prop(atts, "Count", 0, strict=True)) if atts is not None else 0) + 1):
        found.append(attachment(atts.Item(i), room))
        progress.tick()
        if found[-1]["data_b64"]:
            room -= found[-1]["size"]
    return {
        "folder": folder, "entry_id": str(item.EntryID), "message_id": header(item, "message_id"),
        "conversation_id": str(prop(item, "ConversationID")), "in_reply_to": header(item, "in_reply_to"),
        "references": header(item, "references"), "subject": sanitize.field(prop(item, "Subject"), 1000),
        "from_name": sanitize.field(prop(item, "SenderName"), 300),
        "from_address": sanitize.field(sender_address(item), 320),
        "to": sanitize.field(prop(item, "To"), 5000), "cc": sanitize.field(prop(item, "CC"), 5000),
        "date": iso(prop(item, "SentOn", None)),
        "received": (received(item) or datetime.now().astimezone()).isoformat(),
        "body": sanitize.limit(sanitize.body_text(prop(item, "Body", strict=True), prop(item, "HTMLBody", strict=True)),
                               BODY_CHARS),
        "attachments": found,
    }


def since_time(text: str | None, config: configuration.Config) -> datetime:
    """The earliest time to read from: `--since`, but never before OUTLOOK_READER_MAX_DAYS ago."""
    floor = cutoff(config.max_days)
    if not text:
        return floor
    try:
        when = datetime.fromisoformat(str(text).strip())
    except ValueError:
        raise ReaderError(f"--since is an ISO time like 2026-10-07T14:02:05-04:00, not {text!r}.") from None
    when = when if when.tzinfo else when.astimezone()
    return max(when, floor)


def count_older(target: ReadOnly, floor: datetime) -> int:
    """How many items in the folder were received before `floor`, the OUTLOOK_READER_MAX_DAYS limit, and so are
    never read. The same whether or not --since is given. Outlook's own count of a restricted list: it costs one
    call however big the folder is (walking the old items to keep mail only would run on every sync), so it can
    include the odd report or meeting item, and Outlook compares to the minute."""
    return int(target.Items.Restrict(f"[ReceivedTime] < '{jet_date(floor)}'").Count or 0)


def messages(outlook: ReadOnly, config: configuration.Config, folder: str, since: str | None, limit: int | None,
             known: set[str] | None = None, sent: dict | None = None) -> dict:
    """Print the folder's messages, oldest first: those from `since` on, less those whose Message-ID is in `known`.
    `sent` ({entry id: when received}) is filled as messages go out: the bridge runs this again from the start when
    Outlook was restarted meanwhile, and what went out the first time isn't sent twice, but is counted.
    Returns the "done" line's counts; `older_not_read` is the folder's items older than
    OUTLOOK_READER_MAX_DAYS (never read), counted the same with or without `since`."""
    ns = namespace(outlook)
    target, path = mail_folder(ns, config, folder)
    start = since_time(since, config)
    floor = cutoff(config.max_days)
    # Outlook compares to the minute: a minute early, then exactly here.
    items = target.Items.Restrict(f"[ReceivedTime] >= '{jet_date(start - timedelta(minutes=1))}'")
    older = count_older(target, floor)
    items.Sort("[ReceivedTime]", False)
    known, sent = known or set(), {} if sent is None else sent
    done = {"count": len(sent), "newest": max(sent.values(), default=None), "known": 0, "skipped": 0,
            "older_not_read": older}
    for item in walk(items, limit or MOST_MESSAGES):
        progress.tick()
        entry_id = str(prop(item, "EntryID"))
        try:
            if entry_id and entry_id in sent:
                continue
            kind = int(prop(item, "Class", 0, strict=True) or 0)   # refused: skipped and counted, not left out
            if kind not in SENT or kind == REPORT:
                continue
            when = received(item)
            if when is not None and (when < start or when < floor):
                continue
            message_id = header(item, "message_id")
            if message_id and message_id.lower() in known:
                done["known"] += 1
                # Where a message already had is now: one filed into another subfolder moves part in the job.
                emit({"seen": message_id.lower(), "folder": path})
                continue
            line = message(item, path)
        except Exception as error:  # noqa: BLE001 - one item Outlook won't give stops nothing
            if connection_lost(error) or gone(item):
                raise   # Outlook went away, not this item: the bridge says so, or reads on once it's back
            done["skipped"] += 1
            emit({"skipped": entry_id, "subject": sanitize.field(prop(item, "Subject"), 200),
                  "error": str(error)[:300] or type(error).__name__})
            continue
        emit(line)
        sent[entry_id or f"message {len(sent)}"] = line["received"]
        done["count"] += 1
        done["newest"] = max(done["newest"] or line["received"], line["received"])
    return done


def read_known() -> set[str]:
    """The Message-IDs the caller has, from stdin, one per line, compared in lower case. UTF-8, as Project Analyzer
    writes them, whatever this Windows' own code page is: an id with a letter outside it never matched otherwise."""
    lines = (raw.decode("utf-8", "replace") for raw in sys.stdin.buffer) if hasattr(sys.stdin, "buffer") else sys.stdin
    return {line.strip().lower() for line in lines if line.strip()}


def _watch_for_stall(seconds: float) -> None:
    """End the reading with an error when Outlook hasn't answered a call for `seconds` (a question of its own
    waiting in its window, say)."""
    def watch():
        while True:
            time.sleep(min(10.0, seconds / 4))
            if progress.stalled(seconds):
                emit({"error": f"Outlook didn't answer for {seconds / 60:.0f} minutes. It may be showing a question "
                               "of its own (\"A program is trying to access e-mail address information\"): look at "
                               "Outlook's window.", "code": "failed"})
                audit.record("export", {}, error="stalled")
                os._exit(1)

    threading.Thread(target=watch, name="outlook-stall-watch", daemon=True).start()


def main(argv: list[str] | None = None) -> int:
    """`folders` or `messages`: load the limits, open the audit log, read on the bridge's STA thread (no per-call
    timeout; the stall watch instead), print the lines and the "done" line. Once the arguments are parsed (argparse
    itself rejects bad ones), every failure is one error line, never a traceback. Exit codes: 0 done; 1 failed or a
    bad setting; 2 a ReaderError (no such folder, one outside the limits, a bad --since; code "no_folder"); 3 Outlook
    not running; 4 New Outlook only or an unsigned OUTLOOK.EXE."""
    parser = argparse.ArgumentParser(prog="python -m outlook_reader_mcp.export", description=__doc__.split("\n")[0])
    sub = parser.add_subparsers(dest="verb", required=True)
    sub.add_parser("folders")
    p = sub.add_parser("messages")
    p.add_argument("--folder", required=True)
    p.add_argument("--since")
    p.add_argument("--limit", type=int)
    p.add_argument("--known-stdin", action="store_true", help="read the Message-IDs already had from stdin")
    args = parser.parse_args(argv)
    try:
        config = configuration.load()
    except configuration.ConfigError as error:
        emit({"error": str(error), "code": "failed"})
        return 1
    audit.setup(config.audit_log)
    known = read_known() if getattr(args, "known_stdin", False) else None
    params = {"folder": args.folder, "since": args.since, "known": len(known or ())} if args.verb == "messages" else {}
    bridge = Bridge(timeout=None)
    _watch_for_stall(STALL_SECONDS)
    try:
        if args.verb == "folders":
            progress.tick()
            found = bridge.call(lambda outlook: list_folders(outlook, config, progress.tick))["folders"]
            for folder in found:
                emit({"path": folder["path"], "store": folder["store"], "count": folder["count"]})
            emit({"done": True, "count": len(found)})
            audit.record("export.folders", params, len(found))
            return 0
        sent: dict = {}
        done = bridge.call(lambda outlook: messages(outlook, config, args.folder, args.since, args.limit, known, sent))
        emit({"done": True, **done})
        audit.record("export.messages", params, done["count"])
        return 0
    except NotAvailable as error:
        emit({"error": str(error), "code": error.code})
        audit.record(f"export.{args.verb}", params, error=str(error))
        return 3 if error.code == "not_running" else 4
    except ReaderError as error:
        emit({"error": str(error), "code": "no_folder"})
        audit.record(f"export.{args.verb}", params, error=str(error))
        return 2
    except (Busy, Exception) as error:  # noqa: BLE001 - said on the protocol, not as a traceback
        emit({"error": str(error)[:500] or type(error).__name__, "code": "failed"})
        audit.record(f"export.{args.verb}", params, error=str(error))
        return 1
    finally:
        bridge.close()
        audit.close()


if __name__ == "__main__":
    sys.exit(main())
