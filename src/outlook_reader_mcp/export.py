"""The mail source for Project Analyzer: one Outlook folder's messages as JSON lines on stdout. Not an MCP tool.

    python -m outlook_reader_mcp.export folders
    python -m outlook_reader_mcp.export messages --folder "Inbox/Projects/1234 Elm St" [--since ISO] [--limit N]

`folders` prints one line per mail folder the limits allow: {"path", "store", "count"}. `messages` prints one line
per message received at or after `--since` (all of them without), oldest first:

    {"folder", "entry_id", "message_id", "conversation_id", "in_reply_to", "references", "subject", "from_name",
     "from_address", "to", "cc", "date", "received", "body",
     "attachments": [{"name", "size", "type", "data_b64", "error"}]}

then {"done": true, "count": N, "newest": the newest "received"}. Project Analyzer takes a reading as finished only
on that last line. An error is one line {"error": "...", "code": "not_running" | "new_outlook" | "unsigned" |
"no_folder" | "failed"} and a non-zero exit code (3 when Outlook isn't running).

Attachments are read in memory through PropertyAccessor (PR_ATTACH_DATA_BIN) and sent base64 in the line; nothing is
written to disk, and SaveAsFile is never called. One Outlook can't give that way (bigger than MAX_ATTACHMENT_BYTES, an
attached email, a link) comes with its name, size and `error` instead.

The same limits as the MCP server apply (config.py): only allowed folders, nothing older than
OUTLOOK_READER_MAX_DAYS. Every reading is in the audit log.
"""

from __future__ import annotations

import argparse
import base64
import json
import sys
from datetime import datetime, timedelta

from . import audit, config as configuration, sanitize
from .bridge import Bridge, Busy, NotAvailable
from .client import KINDS, ReaderError, cutoff, iso, jet_date, mail_folder, namespace, walk
from .client.folders import list_folders
from .client.mail import header, received, sender_address
from .readonly import PROPERTIES, ReadOnly

MAX_ATTACHMENT_BYTES = 50 * 1024 * 1024
BODY_CHARS = 2_000_000
EXPORT_TIMEOUT = 4 * 3600
MOST_MESSAGES = 1_000_000
BY_VALUE, EMBEDDED = 1, 5


def emit(data: dict) -> None:
    sys.stdout.write(json.dumps(data) + "\n")
    sys.stdout.flush()


def attachment(att: ReadOnly) -> dict:
    """One attachment, its bytes read in memory when Outlook can give them."""
    name, size, kind = sanitize.field(att.FileName, 260) or "attachment", int(att.Size or 0), int(att.Type or 0)
    out = {"name": name, "size": size, "type": kind, "data_b64": None, "error": None}
    if kind == EMBEDDED:
        out["error"] = "an attached email: open it in Outlook"
    elif kind != BY_VALUE:
        out["error"] = "a link to a file, not the file"
    elif size > MAX_ATTACHMENT_BYTES:
        out["error"] = f"too big to read from Outlook ({size / 1024 / 1024:.0f} MB)"
    else:
        try:
            data = att.PropertyAccessor.GetProperty(PROPERTIES["attach_data"])
            out["data_b64"] = base64.b64encode(bytes(data)).decode("ascii")
        except Exception as error:  # noqa: BLE001 - noted, the others still come
            out["error"] = f"Outlook couldn't give it ({str(error)[:120]})"
    return out


def message(item: ReadOnly, folder: str) -> dict:
    atts = item.Attachments
    return {
        "folder": folder, "entry_id": str(item.EntryID), "message_id": header(item, "message_id"),
        "conversation_id": str(item.ConversationID or ""), "in_reply_to": header(item, "in_reply_to"),
        "references": header(item, "references"), "subject": sanitize.field(item.Subject, 1000),
        "from_name": sanitize.field(item.SenderName, 300), "from_address": sender_address(item),
        "to": sanitize.field(item.To, 5000), "cc": sanitize.field(item.CC, 5000), "date": iso(item.SentOn),
        "received": (received(item) or datetime.now().astimezone()).isoformat(),
        "body": sanitize.limit(sanitize.body_text(item.Body or "", item.HTMLBody or ""), BODY_CHARS),
        "attachments": [attachment(atts.Item(i)) for i in range(1, atts.Count + 1)],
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


def messages(outlook: ReadOnly, config: configuration.Config, folder: str, since: str | None,
             limit: int | None) -> tuple[int, str | None]:
    """Print the folder's messages from `since` on, oldest first. Returns (how many, the newest received)."""
    ns = namespace(outlook)
    target, path = mail_folder(ns, config, folder)
    start = since_time(since, config)
    # Outlook compares to the minute: a minute early, then exactly here (Project Analyzer drops a duplicate).
    items = target.Items.Restrict(f"[ReceivedTime] >= '{jet_date(start - timedelta(minutes=1))}'")
    items.Sort("[ReceivedTime]", False)
    sent, newest = 0, None
    for item in walk(items, limit or MOST_MESSAGES):
        if int(item.Class or 0) not in KINDS or KINDS[int(item.Class)] in ("appointment", "contact"):
            continue
        when = received(item)
        if when is not None and when < start:
            continue
        line = message(item, path)
        emit(line)
        sent += 1
        newest = max(newest or line["received"], line["received"])
    return sent, newest


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="python -m outlook_reader_mcp.export", description=__doc__.split("\n")[0])
    sub = parser.add_subparsers(dest="verb", required=True)
    sub.add_parser("folders")
    p = sub.add_parser("messages")
    p.add_argument("--folder", required=True)
    p.add_argument("--since")
    p.add_argument("--limit", type=int)
    args = parser.parse_args(argv)
    try:
        config = configuration.load()
    except configuration.ConfigError as error:
        emit({"error": str(error), "code": "failed"})
        return 1
    audit.setup(config.audit_log)
    params = {"folder": getattr(args, "folder", None), "since": getattr(args, "since", None)}
    bridge = Bridge(timeout=EXPORT_TIMEOUT)
    try:
        if args.verb == "folders":
            found = bridge.call(lambda outlook: list_folders(outlook, config))["folders"]
            for folder in found:
                emit({"path": folder["path"], "store": folder["store"], "count": folder["count"]})
            emit({"done": True, "count": len(found)})
            audit.record("export.folders", {}, len(found))
            return 0
        count, newest = bridge.call(lambda outlook: messages(outlook, config, args.folder, args.since, args.limit))
        emit({"done": True, "count": count, "newest": newest})
        audit.record("export.messages", params, count)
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
