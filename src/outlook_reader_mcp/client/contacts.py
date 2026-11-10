"""Contacts, only when OUTLOOK_READER_ENABLE_CONTACTS=1: resolve a name, search the contacts folder.

Resolving makes a recipient in memory (CreateRecipient + Resolve), the way Outlook checks a name typed in To; it is
never added to a message or saved. Reading addresses may raise Outlook's "A program is trying to access e-mail
address information" prompt on a computer whose antivirus Windows doesn't recognise; the call then waits on it.

Used by server.py only, whose two contact tools exist only with contacts on. Each function also checks the setting
itself (`_off`), and opens readonly.contacts_enabled so the contact methods and properties pass the proxy only for
the length of the call.
"""

from __future__ import annotations

from .. import sanitize
from ..config import Config
from ..readonly import ReadOnly, contacts_enabled
from . import CONTACTS, ReaderError, count, namespace, walk
from .mail import clean_query

LOOK_FACTOR = 4


def _off(config: Config) -> None:
    """ReaderError unless OUTLOOK_READER_ENABLE_CONTACTS=1."""
    if not config.enable_contacts:
        raise ReaderError("Contacts are off (OUTLOOK_READER_ENABLE_CONTACTS=1 turns them on).")


def resolve_name(outlook: ReadOnly, config: Config, name: str) -> dict:
    """The person or list a name resolves to, as Outlook's own name check finds it: {"name", "resolved", "address"},
    plus title, company, department and phone for an Exchange user. The name is cleaned like search words."""
    _off(config)
    words = clean_query(name)
    with contacts_enabled(True):
        recipient = namespace(outlook).CreateRecipient(words)
        if not recipient.Resolve():
            return {"name": words, "resolved": False}
        entry = recipient.AddressEntry
        out = {"name": sanitize.field(entry.Name, 200), "resolved": True, "address": sanitize.field(entry.Address, 300)}
        try:
            user = entry.GetExchangeUser()
        except Exception:  # noqa: BLE001 - not an Exchange user
            user = None
        if user is not None:
            out.update(address=sanitize.field(user.PrimarySmtpAddress, 300), title=sanitize.field(user.JobTitle, 200),
                       company=sanitize.field(user.CompanyName, 200), department=sanitize.field(user.Department, 200),
                       phone=sanitize.field(user.BusinessTelephoneNumber, 60))
        return out


def search_contacts(outlook: ReadOnly, config: Config, query: str, limit: int | None = None) -> dict:
    """Contacts in the default contacts folder whose name, company or address has `query`."""
    _off(config)
    words, limit = clean_query(query), count(limit, config)
    with contacts_enabled(True):
        items = namespace(outlook).GetDefaultFolder(CONTACTS).Items
        fields = ("urn:schemas:contacts:cn", "urn:schemas:contacts:o", "urn:schemas:contacts:email1")
        matching = items.Restrict("@SQL=" + " OR ".join(f"\"{f}\" LIKE '%{words}%'" for f in fields))
        found = []
        for item in walk(matching, limit * LOOK_FACTOR):
            if int(item.Class or 0) != 40:
                continue
            found.append({"name": sanitize.field(item.FullName, 200), "company": sanitize.field(item.CompanyName, 200),
                          "title": sanitize.field(item.JobTitle, 200), "email": sanitize.field(item.Email1Address, 300),
                          "phone": sanitize.field(item.BusinessTelephoneNumber, 60),
                          "mobile": sanitize.field(item.MobileTelephoneNumber, 60)})
            if len(found) >= limit:
                break
    return {"query": words, "contacts": found}
