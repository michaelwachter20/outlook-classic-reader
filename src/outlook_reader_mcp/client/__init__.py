"""Reading Outlook, through the read-only proxy only. Shared here: finding folders, dates, walking lists.

Folders are named by their path inside their mailbox, with "/" ("Inbox/Projects/1234 Elm St"), as a person reads
them in Outlook's folder pane. The default mailbox is looked in first, then the others in Outlook's order; a path
written as Outlook's own FolderPath ("\\\\john@example.com\\Inbox\\Projects") names its mailbox.

Lists are walked with GetFirst/GetNext (or Count/Item for folders), at most `limit` items and a bounded number of
looks, so no list can make a call run on.
"""

from __future__ import annotations

import ctypes
import re
import sys
from datetime import datetime, timedelta
from typing import Iterator

from ..config import Config, folder_key
from ..readonly import ReadOnly

# Outlook's numbers (OlDefaultFolders, OlItemType, OlObjectClass).
INBOX, SENT, CALENDAR, CONTACTS = 6, 5, 9, 10
MAIL_ITEM_TYPE, APPOINTMENT_ITEM_TYPE, CONTACT_ITEM_TYPE = 0, 1, 2
KINDS = {43: "mail", 46: "report", 53: "meeting request", 54: "meeting cancellation", 55: "meeting response",
         56: "meeting response", 57: "meeting response", 26: "appointment", 40: "contact"}
ENTRY_ID = re.compile(r"[0-9A-Fa-f]{16,1024}")
MAX_DEPTH = 10


class ReaderError(ValueError):
    """A request the reader refuses or can't answer (a folder outside the limits, an id that isn't one...)."""


def namespace(outlook: ReadOnly) -> ReadOnly:
    return outlook.GetNamespace("MAPI")


def children(folder: ReadOnly) -> Iterator[ReadOnly]:
    """A folder's subfolders."""
    subfolders = folder.Folders
    for i in range(1, subfolders.Count + 1):
        yield subfolders.Item(i)


def relative_path(folder: ReadOnly) -> tuple[str, str]:
    """(the folder's path inside its mailbox "Inbox/Projects", the mailbox's name), from Outlook's FolderPath."""
    parts = [p for p in str(folder.FolderPath or "").split("\\") if p]
    return "/".join(parts[1:]), (parts[0] if parts else "")


def roots(ns: ReadOnly) -> list[ReadOnly]:
    """Each mailbox's top folder, the default mailbox's first."""
    found = [ns.Folders.Item(i) for i in range(1, ns.Folders.Count + 1)]
    try:
        default_store = relative_path(ns.GetDefaultFolder(INBOX))[1]
    except Exception:  # noqa: BLE001 - no default mailbox: Outlook's order
        return found
    return sorted(found, key=lambda f: relative_path(f)[1] != default_store)


def find_folder(ns: ReadOnly, path: str) -> ReadOnly:
    """The folder at `path`. Raises ReaderError when there is none."""
    text = str(path or "").strip()
    store = None
    if text.startswith("\\\\"):
        parts = [p for p in text.split("\\") if p]
        store, text = (parts[0], "/".join(parts[1:])) if parts else (None, "")
    parts = [p for p in folder_key(text).split("/") if p]
    if not parts:
        raise ReaderError("Name a folder, like \"Inbox/Projects/1234 Elm St\".")
    for root in roots(ns):
        if store is not None and relative_path(root)[1].lower() != store.lower():
            continue
        here = root
        for part in parts:
            here = next((f for f in children(here) if str(f.Name).strip().lower() == part), None)
            if here is None:
                break
        if here is not None:
            return here
    raise ReaderError(f"Outlook has no folder {path!r}. outlook_list_folders shows the folders the reader may read.")


def allowed_folder(config: Config, folder: ReadOnly) -> str:
    """The folder's path when the limits allow reading it; ReaderError otherwise."""
    path, _store = relative_path(folder)
    if not config.folder_allowed(path):
        raise ReaderError(f"The folder {path} is outside the folders this reader may read (OUTLOOK_READER_FOLDERS).")
    return path


def mail_folder(ns: ReadOnly, config: Config, path: str | None) -> tuple[ReadOnly, str]:
    """A mail folder by path (default: the Inbox), checked against the limits."""
    folder = find_folder(ns, path) if path else ns.GetDefaultFolder(INBOX)
    if folder.DefaultItemType != MAIL_ITEM_TYPE:
        raise ReaderError(f"{relative_path(folder)[0]} isn't a mail folder.")
    return folder, allowed_folder(config, folder)


def check_entry_id(entry_id: str) -> str:
    """An Outlook item id as given by this reader: hexadecimal. ReaderError otherwise."""
    entry_id = str(entry_id or "").strip()
    if not ENTRY_ID.fullmatch(entry_id):
        raise ReaderError("That isn't an Outlook item id: use the entry_id a list or search gave.")
    return entry_id


def local(value) -> datetime | None:
    """An Outlook date as an aware local time. pywin32 labels Outlook's local times as UTC; the wall-clock values are
    what counts, so they are read as local."""
    if value is None:
        return None
    try:
        naive = datetime(value.year, value.month, value.day, value.hour, value.minute, value.second)
    except (AttributeError, ValueError):
        return None
    if naive.year >= 4500:   # Outlook's "no date"
        return None
    return naive.astimezone()


def iso(value) -> str | None:
    found = local(value)
    return found.isoformat() if found else None


def jet_date(when: datetime) -> str:
    """A date as Outlook's Restrict wants it in its own syntax: this Windows user's short date, then "h:mm AM/PM"
    (Microsoft's documented "ddddd h:nn AMPM"). The local time is used, as Outlook compares local times."""
    when = when.astimezone() if when.tzinfo else when
    if sys.platform == "win32":
        class SYSTEMTIME(ctypes.Structure):
            _fields_ = [(n, ctypes.c_ushort) for n in ("wYear", "wMonth", "wDayOfWeek", "wDay", "wHour", "wMinute",
                                                      "wSecond", "wMilliseconds")]

        moment = SYSTEMTIME(when.year, when.month, 0, when.day, when.hour, when.minute, 0, 0)
        day, time = ctypes.create_unicode_buffer(80), ctypes.create_unicode_buffer(80)
        kernel = ctypes.windll.kernel32
        if (kernel.GetDateFormatEx(None, 1, ctypes.byref(moment), None, day, 80, None)       # DATE_SHORTDATE
                and kernel.GetTimeFormatEx(None, 0, ctypes.byref(moment), "h:mm tt", time, 80)):
            return f"{day.value} {time.value}"
    return when.strftime("%m/%d/%Y %I:%M %p")


def window(days: int | None, config: Config, default: int) -> int:
    """A number of days, at least 1 and at most the configured limit."""
    try:
        days = int(days) if days is not None else default
    except (TypeError, ValueError):
        raise ReaderError("days must be a whole number.") from None
    return max(1, min(days, config.max_days))


def count(limit: int | None, config: Config) -> int:
    """How many items to return: at least 1, at most OUTLOOK_READER_MAX_RESULTS."""
    try:
        limit = int(limit) if limit is not None else config.max_results
    except (TypeError, ValueError):
        raise ReaderError("limit must be a whole number.") from None
    return max(1, min(limit, config.max_results))


def walk(items: ReadOnly, most: int) -> Iterator[ReadOnly]:
    """At most `most` items of a list, by GetFirst/GetNext (never Count: on a calendar with recurrences it's endless)."""
    item = items.GetFirst()
    seen = 0
    while item is not None and seen < most:
        yield item
        seen += 1
        item = items.GetNext()


def cutoff(days: int) -> datetime:
    return datetime.now().astimezone() - timedelta(days=days)
