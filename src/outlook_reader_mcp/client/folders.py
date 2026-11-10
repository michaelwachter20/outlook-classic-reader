"""The folders the reader may read, with how many items and unread messages each holds.

Used by server.py (outlook_list_folders), export.py (`folders`: Project Analyzer's list of Outlook folders to link
to jobs, and of the subfolders it reads as a job's parts) and pages.py (`folders`). Folders outside the limits
(config.folder_allowed) are left out, not refused; the walk is bounded by MAX_DEPTH and MOST_FOLDERS.
"""

from __future__ import annotations

from typing import Callable

from ..config import Config
from ..readonly import ReadOnly
from . import (CALENDAR, MAIL_ITEM_TYPE, MAX_DEPTH, children, default_store, display_path, namespace, prop,
               relative_path, roots)

MOST_FOLDERS = 2000


def list_folders(outlook: ReadOnly, config: Config, tick: Callable[[], None] | None = None) -> dict:
    """Every mail folder the limits allow, in every mailbox (the default one first, named plainly; others as
    "//mailbox/path"), and the default calendar: {"folders": [{"path", "store", "count", "unread"}], "calendar":
    {"path", "store"} or None when the limits leave it out or the profile has none}. `tick`, when given, is called
    after each folder Outlook answered for (export.py's stall watch: a long walk of a big mailbox isn't a stall)."""
    ns = namespace(outlook)
    default = default_store(ns)
    found: list[dict] = []

    def visit(folder: ReadOnly, depth: int) -> None:
        # Every subfolder is walked into, allowed or not: an allowed folder can sit inside one that isn't.
        if depth > MAX_DEPTH or len(found) >= MOST_FOLDERS:
            return
        for sub in children(folder):
            path, store = relative_path(sub)
            mine = store.lower() == default.lower()
            if prop(sub, "DefaultItemType", -1) == MAIL_ITEM_TYPE and config.folder_allowed(path, store, mine):
                found.append({"path": display_path(path, store, default), "store": store,
                              "count": int(sub.Items.Count or 0), "unread": int(prop(sub, "UnReadItemCount", 0) or 0)})
            if tick is not None:
                tick()
            visit(sub, depth + 1)

    for root in roots(ns):
        visit(root, 1)
    calendar = None
    try:
        folder = ns.GetDefaultFolder(CALENDAR)
        path, store = relative_path(folder)
        if config.folder_allowed(path, store, store.lower() == default.lower()):
            calendar = {"path": display_path(path, store, default), "store": store}
    except Exception:  # noqa: BLE001 - a profile without a calendar
        pass
    return {"folders": found, "calendar": calendar}
