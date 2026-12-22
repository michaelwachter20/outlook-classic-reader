"""Reading Outlook, through the read-only proxy only. Shared here: finding folders, dates, walking lists.

Folders are named by their path inside their mailbox, with "/" ("Inbox/Projects/1234 Elm St"), as a person reads
them in Outlook's folder pane: in the default mailbox plainly, in another (shared, delegated, a .pst) with the mailbox
first, "//robin@example.com/Inbox/Projects" (display_path). The limits read them the same way (config.py).

Properties some kinds of item don't have (an undeliverable report has no sender, a meeting item no Cc) are read with
prop(), which gives "" instead of failing, so one odd item never stops a list.

Lists are walked with GetFirst/GetNext (or Count/Item for folders), at most `limit` items and a bounded number of
looks, so no list can make a call run on.

How it fits: the modules here (account, folders, mail, calendar, contacts) are the only code that reads Outlook.
Each public function takes the ReadOnly Outlook as its first argument and is run on the bridge's STA thread by
server.py (one tool each), export.py or pages.py; it returns plain dicts and lists, never a proxy. Every mail
folder, message and meeting is checked against config.py's limits (allowed_folder, window, count, cutoff) before it
is read; contacts are gated by OUTLOOK_READER_ENABLE_CONTACTS instead.
Dates: Outlook's local wall time comes from pywin32 labelled UTC (`local` reads it, `to_outlook` hands one back).
`prop` is the one place a property name is looked up at run time (tests/test_static.py allows it here only).
"""

from __future__ import annotations

import ctypes
import re
import sys
from datetime import datetime, timedelta, timezone
from typing import Iterator

from ..bridge import connection_lost
from ..config import Config, folder_key, split_mailbox
from ..readonly import ReadOnly

# Outlook's numbers (OlDefaultFolders, OlItemType, OlObjectClass).
INBOX, SENT, CALENDAR, CONTACTS = 6, 5, 9, 10
MAIL_ITEM_TYPE, APPOINTMENT_ITEM_TYPE, CONTACT_ITEM_TYPE = 0, 1, 2
KINDS = {43: "mail", 46: "report", 53: "meeting request", 54: "meeting cancellation", 55: "meeting response",
         56: "meeting response", 57: "meeting response", 26: "appointment", 40: "contact"}
ENTRY_ID = re.compile(r"[0-9A-Fa-f]{16,4096}")
MAX_DEPTH = 10


class ReaderError(ValueError):
    """A request the reader refuses or can't answer (a folder outside the limits, an id that isn't one...)."""


def namespace(outlook: ReadOnly) -> ReadOnly:
    """Outlook's MAPI namespace: where folders, items and accounts are found."""
    return outlook.GetNamespace("MAPI")


def prop(item: ReadOnly, name: str, default="", strict: bool = False):
    """A property of an item, or `default` when this kind of item hasn't got it (pywin32 says so with AttributeError).
    Outlook failing to give one it has (a COM error) is also `default`, unless `strict`: then it is raised, for what a
    message can't do without (its body), so the message is skipped and asked for again rather than kept without it.
    Outlook gone away under the read is always raised: every value would be "" from then on."""
    try:
        value = getattr(item, name)
    except AttributeError:
        if gone(item):   # pywin32 often says a lost connection this way too
            raise
        return default
    except Exception as error:  # noqa: BLE001 - Outlook failing on one property
        if strict or connection_lost(error):
            raise
        return default
    return default if value is None else value


def gone(item: ReadOnly) -> bool:
    """True when an item answers nothing any more (every Outlook object has a Class): Outlook closed or restarted."""
    try:
        item.Class
        return False
    except Exception:  # noqa: BLE001 - whatever it says, it doesn't answer
        return True


def children(folder: ReadOnly) -> Iterator[ReadOnly]:
    """A folder's subfolders."""
    subfolders = folder.Folders
    for i in range(1, subfolders.Count + 1):
        yield subfolders.Item(i)


def relative_path(folder: ReadOnly) -> tuple[str, str]:
    """(the folder's path inside its mailbox "Inbox/Projects", the mailbox's name), from Outlook's FolderPath."""
    parts = [p for p in str(folder.FolderPath or "").split("\\") if p]
    return "/".join(parts[1:]), (parts[0] if parts else "")


def default_store(ns: ReadOnly) -> str:
    """The default mailbox's name ("" when Outlook has none)."""
    try:
        return relative_path(ns.GetDefaultFolder(INBOX))[1]
    except Exception:  # noqa: BLE001 - a profile without a default mailbox
        return ""


def display_path(path: str, store: str, default: str) -> str:
    """A folder as the reader names it: plainly in the default mailbox, with its mailbox in another.

    >>> display_path("Inbox/Projects", "rlee@example.com", "rlee@example.com"), display_path("Inbox", "Shared", "me")
    ('Inbox/Projects', '//Shared/Inbox')
    """
    return path if store.lower() == default.lower() else f"//{store}/{path}"


def roots(ns: ReadOnly) -> list[ReadOnly]:
    """Each mailbox's top folder, the default mailbox's first."""
    found = [ns.Folders.Item(i) for i in range(1, ns.Folders.Count + 1)]
    default = default_store(ns).lower()
    return sorted(found, key=lambda f: relative_path(f)[1].lower() != default)


def find_folder(ns: ReadOnly, path: str) -> ReadOnly:
    """The folder at `path`: plainly in the default mailbox, or "//mailbox/path" in another. ReaderError when there
    is none. Names are matched without case, part by part. It only finds the folder: the caller checks the limits
    (mail_folder, allowed_folder)."""
    store, text = split_mailbox(path)
    parts = [p for p in folder_key(text).split("/") if p]
    if not parts:
        raise ReaderError("Name a folder, like \"Inbox/Projects/1234 Elm St\".")
    wanted = (store or default_store(ns)).lower()
    for root in roots(ns):
        if relative_path(root)[1].lower() != wanted and (store or wanted):
            continue
        here = _inside(root, parts)
        if here is not None:
            return here
    raise ReaderError(f"Outlook has no folder {path!r}. outlook_list_folders shows the folders the reader may read.")


def _inside(folder: ReadOnly, parts: list[str]) -> ReadOnly | None:
    """The folder `parts` (lower case) lead to inside `folder`, or None. A folder's own name can hold a "/" ("CO 4/5"),
    which its path shows as it is or as Outlook writes it there ("CO 4%2F5"): it takes as many parts as its name has."""
    for sub in children(folder):
        name = str(sub.Name)
        names = [folder_key(name)]
        if re.search(r"[/\\%]", name):
            names.append(folder_key(str(sub.FolderPath or "").rsplit("\\", 1)[-1]))
        for wanted in names:
            own = wanted.split("/")
            if parts[:len(own)] != own:
                continue
            if len(own) == len(parts):
                return sub
            found = _inside(sub, parts[len(own):])
            if found is not None:
                return found
    return None


def allowed_folder(config: Config, folder: ReadOnly, ns: ReadOnly) -> str:
    """The folder's name (display_path) when the limits allow reading it; ReaderError otherwise."""
    path, store = relative_path(folder)
    default = default_store(ns)
    shown = display_path(path, store, default)
    if not config.folder_allowed(path, store, store.lower() == default.lower()):
        raise ReaderError(f"The folder {shown} is outside the folders this reader may read: "
                          f"{config.folders_text()}. A job's folder is linked in Project Analyzer, by the person.")
    return shown


def mail_folder(ns: ReadOnly, config: Config, path: str | None) -> tuple[ReadOnly, str]:
    """A mail folder by path (default: the Inbox), checked against the limits."""
    folder = find_folder(ns, path) if path else ns.GetDefaultFolder(INBOX)
    if folder.DefaultItemType != MAIL_ITEM_TYPE:
        raise ReaderError(f"{relative_path(folder)[0]} isn't a mail folder.")
    return folder, allowed_folder(config, folder, ns)


def check_entry_id(entry_id: str, what: str = "item") -> str:
    """An Outlook item or mailbox id as given by this reader: hexadecimal. ReaderError otherwise."""
    entry_id = str(entry_id or "").strip()
    if not ENTRY_ID.fullmatch(entry_id):
        raise ReaderError(f"That isn't an Outlook {what} id: use the one a list or search gave.")
    return entry_id


def item_by_id(ns: ReadOnly, entry_id: str, store_id: str | None = None) -> ReadOnly:
    """An item by its entry_id, in the mailbox `store_id` names (needed for an item outside the default mailbox)."""
    entry_id = check_entry_id(entry_id)
    if store_id:
        return ns.GetItemFromID(entry_id, check_entry_id(store_id, "mailbox"))
    return ns.GetItemFromID(entry_id)


def local(value) -> datetime | None:
    """An Outlook date as an aware local time. Outlook gives its dates in local time, and pywin32 (300 and later)
    labels that wall-clock time as UTC without converting it: on a real Outlook in New York, its own
    PropertyAccessor.UTCToLocalTime(12:00 UTC) comes back as "07:00 UTC". So the label is dropped and the wall time
    read as local.

    >>> from datetime import timezone
    >>> local(datetime(2026, 11, 6, 7, 0, tzinfo=timezone.utc)).strftime("%H:%M")
    '07:00'
    """
    if value is None or not hasattr(value, "year"):
        return None
    if value.year >= 4500:   # Outlook's "no date" (4501-01-01)
        return None
    try:
        return datetime(value.year, value.month, value.day, value.hour, value.minute, value.second).astimezone()
    except (AttributeError, ValueError, OverflowError, OSError):
        return None


def to_outlook(when: datetime) -> datetime:
    """A time to hand to Outlook (GetOccurrence): its local wall-clock time, labelled UTC. pywin32 passes a UTC time
    through as it is, but turns one without a time zone (taken as local) or in another zone into UTC first, and
    Outlook reads what arrives as local time: a 9:00 meeting asked for as a plain 9:00 would be looked for at 14:00 in
    New York.

    >>> to_outlook(datetime(2026, 11, 24, 9, 0))   # 9:00 here, whatever this computer's zone
    datetime.datetime(2026, 11, 24, 9, 0, tzinfo=datetime.timezone.utc)
    >>> to_outlook(local(datetime(2026, 11, 24, 9, 0))) == to_outlook(datetime(2026, 11, 24, 9, 0))
    True
    """
    return when.astimezone().replace(tzinfo=timezone.utc)


def iso(value) -> str | None:
    """An Outlook date as ISO text in local time (see `local`), or None for no date."""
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
    """The aware local time `days` days ago: the oldest a message may be."""
    return datetime.now().astimezone() - timedelta(days=days)
