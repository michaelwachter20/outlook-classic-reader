"""Mail: list a folder, search it, read one message. Only reads; nothing is marked read or changed.

Reading a message's Body through COM doesn't mark it read (only opening it in Outlook's window does), and this
module never touches UnRead but to report it.
"""

from __future__ import annotations

import re

from .. import sanitize
from ..config import Config
from ..readonly import PROPERTIES, ReadOnly
from . import (KINDS, ReaderError, allowed_folder, check_entry_id, count, cutoff, iso, jet_date, local, mail_folder,
               namespace, relative_path, walk, window)

# Words searched for: letters, digits, spaces and a few marks, at most 100 characters. Quotes and the LIKE wildcards
# can't get through, so the words can't change the shape of Outlook's query.
_SEARCH = re.compile(r"[^\w\s\-.@#&/,:+]", re.UNICODE)
SEARCH_CHARS = 100
LOOK_FACTOR = 4   # look at most this many times `limit` items, so a filter that matches little can't run on


def sender_address(item: ReadOnly) -> str:
    """The sender's address: SMTP for Exchange senders too (PR_SENDER_SMTP_ADDRESS); "" when Outlook won't say."""
    try:
        if str(item.SenderEmailType or "").upper() == "EX":
            return str(item.PropertyAccessor.GetProperty(PROPERTIES["sender_smtp"]) or "")
        return str(item.SenderEmailAddress or "")
    except Exception:  # noqa: BLE001 - an address Outlook won't give is left out
        return ""


def header(item: ReadOnly, name: str) -> str:
    """One internet header id (message_id, in_reply_to, references), "" when the message has none."""
    try:
        return str(item.PropertyAccessor.GetProperty(PROPERTIES[name]) or "").strip()
    except Exception:  # noqa: BLE001 - a message without it
        return ""


def received(item: ReadOnly):
    """When the item arrived (or was sent, or made, for items without a received time)."""
    for name in ("ReceivedTime", "SentOn", "CreationTime"):
        try:
            found = local(getattr(item, name))
        except Exception:  # noqa: BLE001 - an item without that property
            found = None
        if found:
            return found
    return None


def attachments(item: ReadOnly) -> list[dict]:
    """The attachments' names, sizes and kinds: never their contents."""
    found = []
    atts = item.Attachments
    for i in range(1, atts.Count + 1):
        att = atts.Item(i)
        found.append({"name": sanitize.field(att.FileName, 260), "size": int(att.Size or 0), "type": int(att.Type or 0)})
    return found


def summary(item: ReadOnly, folder: str) -> dict:
    """One line of a list: who, when, what, without the body."""
    kind = KINDS.get(int(item.Class or 0), "other")
    when = received(item)
    out = {"entry_id": str(item.EntryID), "kind": kind, "folder": folder,
           "subject": sanitize.field(item.Subject, 300), "from": sanitize.field(item.SenderName, 200),
           "received": when.isoformat() if when else None}
    if kind == "mail":
        out.update(unread=bool(item.UnRead), flagged=int(item.FlagStatus or 0) == 2,
                   importance=["low", "normal", "high"][max(0, min(2, int(item.Importance or 1)))],
                   categories=sanitize.field(item.Categories, 200), attachments=int(item.Attachments.Count or 0))
    return out


def list_mails(outlook: ReadOnly, config: Config, folder: str | None = None, days: int | None = None,
               limit: int | None = None, unread_only: bool = False) -> dict:
    """The newest messages of a folder (default the Inbox), received in the last `days` days."""
    ns = namespace(outlook)
    target, path = mail_folder(ns, config, folder)
    days, limit = window(days, config, 7), count(limit, config)
    since = cutoff(days)
    query = f"[ReceivedTime] >= '{jet_date(since)}'" + (" AND [UnRead] = True" if unread_only else "")
    items = target.Items.Restrict(query)
    items.Sort("[ReceivedTime]", True)
    found = []
    for item in walk(items, limit * LOOK_FACTOR):
        when = received(item)
        if when is not None and when < since:
            break   # newest first: the rest is older
        if unread_only and not bool(item.UnRead):
            continue
        found.append(summary(item, path))
        if len(found) >= limit:
            break
    return {"folder": path, "days": days, "messages": found}


def clean_query(query: str) -> str:
    """Words to search for, safe inside Outlook's query.

    >>> clean_query("RFI 12' OR 1=1 --%")
    'RFI 12 OR 11 --'
    """
    words = re.sub(r"\s+", " ", _SEARCH.sub("", sanitize.clean(str(query or "")))).strip()[:SEARCH_CHARS]
    if not words:
        raise ReaderError("Give some words to search for.")
    return words


def search_mails(outlook: ReadOnly, config: Config, query: str, folder: str | None = None, days: int | None = None,
                 limit: int | None = None) -> dict:
    """Messages of a folder (default the Inbox) from the last `days` days whose subject, sender or body has `query`."""
    words = clean_query(query)
    ns = namespace(outlook)
    target, path = mail_folder(ns, config, folder)
    days, limit = window(days, config, 30), count(limit, config)
    since = cutoff(days)
    recent = target.Items.Restrict(f"[ReceivedTime] >= '{jet_date(since)}'")
    fields = ("urn:schemas:httpmail:subject", "urn:schemas:httpmail:fromname", "urn:schemas:httpmail:textdescription")
    matching = recent.Restrict("@SQL=" + " OR ".join(f"\"{f}\" LIKE '%{words}%'" for f in fields))
    matching.Sort("[ReceivedTime]", True)
    found = []
    for item in walk(matching, limit * LOOK_FACTOR):
        when = received(item)
        if when is not None and when < since:
            break
        found.append(summary(item, path))
        if len(found) >= limit:
            break
    return {"folder": path, "days": days, "query": words, "messages": found}


def get_mail(outlook: ReadOnly, config: Config, entry_id: str) -> dict:
    """One message in full: headers, attachment names, the body (marked as the sender's words). Refused when it's in
    a folder outside the limits or older than OUTLOOK_READER_MAX_DAYS."""
    ns = namespace(outlook)
    item = ns.GetItemFromID(check_entry_id(entry_id))
    path = allowed_folder(config, item.Parent)
    when = received(item)
    if when is not None and when < cutoff(config.max_days):
        raise ReaderError(f"That message is older than {config.max_days} days (OUTLOOK_READER_MAX_DAYS).")
    out = summary(item, path)
    body = sanitize.limit(sanitize.body_text(item.Body or "", item.HTMLBody or ""), config.max_body_chars)
    out.update(
        from_address=sender_address(item), to=sanitize.field(item.To, 2000), cc=sanitize.field(item.CC, 2000),
        sent=iso(item.SentOn), conversation_id=str(item.ConversationID or ""), message_id=header(item, "message_id"),
        attachment_list=attachments(item), body=sanitize.wrap_untrusted(body, "email body"))
    return out


def folder_of(item: ReadOnly) -> str:
    return relative_path(item.Parent)[0]
