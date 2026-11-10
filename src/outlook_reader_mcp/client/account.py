"""Who is signed in to Outlook, and which accounts it has.

Used by server.py (outlook_whoami, which adds the limits) and pages.py (`check`, Project Analyzer's "Check the Outlook
reader" page). Reads only names and addresses, each through sanitize.field.
"""

from __future__ import annotations

from .. import sanitize
from ..readonly import ReadOnly
from . import namespace

ACCOUNT_TYPES = {0: "Exchange", 1: "IMAP", 2: "POP3", 3: "HTTP", 4: "EAS", 5: "other"}


def whoami(outlook: ReadOnly) -> dict:
    """{"user": the signed-in name, "accounts": [{"name", "address", "type"}]}. Needs no limits: it reads no mail."""
    ns = namespace(outlook)
    accounts = []
    listed = ns.Accounts
    for i in range(1, listed.Count + 1):
        account = listed.Item(i)
        accounts.append({"name": sanitize.field(account.DisplayName, 200),
                         "address": sanitize.field(account.SmtpAddress, 200),
                         "type": ACCOUNT_TYPES.get(int(account.AccountType or 5), "other")})
    return {"user": sanitize.field(ns.CurrentUser.Name, 200), "accounts": accounts}
