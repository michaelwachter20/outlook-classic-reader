"""The folders the reader may read, with how many items and unread messages each holds."""

from __future__ import annotations

from ..config import Config
from ..readonly import ReadOnly
from . import CALENDAR, MAIL_ITEM_TYPE, MAX_DEPTH, children, namespace, relative_path, roots

MOST_FOLDERS = 2000


def list_folders(outlook: ReadOnly, config: Config) -> dict:
    """Every mail folder the limits allow, in every mailbox (the default one first), and the default calendar."""
    ns = namespace(outlook)
    found: list[dict] = []

    def visit(folder: ReadOnly, depth: int) -> None:
        if depth > MAX_DEPTH or len(found) >= MOST_FOLDERS:
            return
        for sub in children(folder):
            path, store = relative_path(sub)
            if sub.DefaultItemType == MAIL_ITEM_TYPE and config.folder_allowed(path):
                found.append({"path": path, "store": store, "count": int(sub.Items.Count or 0),
                              "unread": int(sub.UnReadItemCount or 0)})
            visit(sub, depth + 1)

    for root in roots(ns):
        visit(root, 1)
    calendar = None
    try:
        folder = ns.GetDefaultFolder(CALENDAR)
        path, store = relative_path(folder)
        if config.folder_allowed(path):
            calendar = {"path": path, "store": store}
    except Exception:  # noqa: BLE001 - a profile without a calendar
        pass
    return {"folders": found, "calendar": calendar}
