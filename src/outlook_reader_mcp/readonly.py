"""The read-only wall around Outlook's COM objects.

Every Outlook object the rest of the package touches is a `ReadOnly` proxy, never the COM object itself. The proxy
lets through only the methods and properties named below, all of them reads. Anything else raises `ReadOnlyError`
before Outlook is asked: a write method (Send, Delete, Move, Save, SaveAsFile...), a property not listed, and every
attribute assignment but one. Objects that come back (a folder's Items, a mail's Attachments) are wrapped again, all
the way down, so no path leads from a proxy to a raw COM object.

The one assignment allowed is `IncludeRecurrences = True` on a calendar's Items, and only inside
`allow_recurrences()` (client/calendar.py's list_events). It tells Outlook to list each occurrence of a recurring
meeting while the list is walked; it lives in memory and is never saved. A recurring meeting with no end date then
has occurrences forever (the year 4500 and on), so list_events walks that list only within a bounded window, stops
at MAX_RESULTS, and never reads its Count. tests/test_static.py checks the source for exactly that.

`GetProperty` (PropertyAccessor) reads only the MAPI properties in PROPERTIES: the attachment's bytes, the internet
headers' ids, the sender's and a recipient's SMTP address. Never a write (SetProperty, DeleteProperties).

Who uses it: bridge.py wraps the attached Outlook.Application in `ReadOnly` (the only raw COM object the package ever
sees), so client/*.py, export.py and pages.py only ever hold proxies. client/calendar.py opens `allow_recurrences`,
client/contacts.py opens `contacts_enabled`. It imports nothing of the package. tests/test_readonly.py tries every
way through; tests/test_static.py keeps `_ro_target` and setattr out of every other file.
"""

from __future__ import annotations

import contextlib
import contextvars
import datetime as _dt
from typing import Any, Iterator

MAPI = "http://schemas.microsoft.com/mapi/proptag/"
# MAPI properties GetProperty may read (by their schema names): what the job import and get_mail need.
PROPERTIES = {
    "attach_data": MAPI + "0x37010102",         # PR_ATTACH_DATA_BIN: an attachment's bytes, read in memory
    "message_id": MAPI + "0x1035001F",          # PR_INTERNET_MESSAGE_ID
    "in_reply_to": MAPI + "0x1042001F",         # PR_IN_REPLY_TO_ID
    "references": MAPI + "0x1039001F",          # PR_INTERNET_REFERENCES
    "sender_smtp": MAPI + "0x5D01001F",         # PR_SENDER_SMTP_ADDRESS (an Exchange sender's SMTP address)
    "smtp_address": MAPI + "0x39FE001F",        # PR_SMTP_ADDRESS (a recipient's)
}

# Methods that only read. GetNamespace takes only "MAPI"; GetProperty only PROPERTIES.
METHODS = frozenset({
    "GetNamespace", "GetDefaultFolder", "GetFolderFromID", "GetItemFromID", "GetRootFolder", "Item", "Restrict",
    "Sort", "GetFirst", "GetNext", "GetProperty",
    # A recurring meeting's pattern, and one occurrence of it by its start: both read, neither saves anything.
    "GetRecurrencePattern", "GetOccurrence",
})
# With contacts on (OUTLOOK_READER_ENABLE_CONTACTS=1): resolving a name in memory (never saved) and the address book.
CONTACT_METHODS = frozenset({"CreateRecipient", "Resolve", "GetExchangeUser", "GetGlobalAddressList"})

# Properties that may be read.
PROPERTIES_READ = frozenset({
    "Session", "CurrentUser", "Name", "Accounts", "DisplayName", "SmtpAddress", "UserName", "AccountType", "Stores",
    "Folders", "Parent", "FolderPath", "EntryID", "StoreID", "Items", "Count", "DefaultItemType", "UnReadItemCount",
    "Class", "Subject", "SenderName", "SenderEmailAddress", "SenderEmailType", "To", "CC", "BCC", "ReceivedTime",
    "SentOn", "UnRead", "FlagStatus", "Importance", "Categories", "ConversationID", "Body", "HTMLBody", "Attachments",
    "FileName", "Size", "Type", "Recipients", "Address", "MeetingResponseStatus", "Start", "End", "Location",
    "Organizer", "AllDayEvent", "RecurrenceState", "IsRecurring", "ReminderMinutesBeforeStart", "PropertyAccessor",
    "Store", "IsDataFileStore", "ExchangeStoreType", "CreationTime", "LastModificationTime", "RequiredAttendees",
    "OptionalAttendees", "Duration", "PatternStartDate", "PatternEndDate", "RecurrenceType",
})
CONTACT_PROPERTIES = frozenset({
    "Resolved", "AddressEntry", "PrimarySmtpAddress", "JobTitle", "CompanyName", "Department", "OfficeLocation",
    "BusinessTelephoneNumber", "MobileTelephoneNumber", "FullName", "Email1Address", "AddressEntries",
})

# What may be assigned, and where: (attribute, the context that must be open).
ASSIGNABLE = "IncludeRecurrences"
_recurrences = contextvars.ContextVar("outlook_reader_recurrences", default=False)
_contacts = contextvars.ContextVar("outlook_reader_contacts", default=False)

# Values handed back as they are: they carry no way back into Outlook.
_PLAIN = (str, int, float, bool, bytes, type(None), _dt.datetime, _dt.date, _dt.time, _dt.timedelta)


class ReadOnlyError(PermissionError):
    """Something not on the read-only list was asked of Outlook. Nothing was sent to Outlook."""


@contextlib.contextmanager
def allow_recurrences() -> Iterator[None]:
    """Let one `IncludeRecurrences = True` through (list_events only)."""
    token = _recurrences.set(True)
    try:
        yield
    finally:
        _recurrences.reset(token)


@contextlib.contextmanager
def contacts_enabled(on: bool) -> Iterator[None]:
    """Let the contact methods and properties through, when the configuration turned contacts on."""
    token = _contacts.set(bool(on))
    try:
        yield
    finally:
        _contacts.reset(token)


def plain(value: Any) -> Any:
    """A value Outlook gave, as something that can't reach back into Outlook: plain values as they are (a
    memoryview of bytes as bytes), sequences item by item, anything else wrapped in ReadOnly."""
    if isinstance(value, _PLAIN):
        return value
    if isinstance(value, (memoryview, bytearray)):
        return bytes(value)
    if isinstance(value, (tuple, list)):
        return type(value)(plain(v) for v in value)
    if isinstance(value, ReadOnly):
        return value
    return ReadOnly(value)


class ReadOnly:
    """A COM object seen through the read-only list. `ReadOnly(app)` is the only way the package holds Outlook."""

    __slots__ = ("_ro_target",)

    def __init__(self, target: Any):
        # object.__setattr__: the proxy's own __setattr__ refuses every assignment, its own slot included.
        object.__setattr__(self, "_ro_target", target)

    def __getattr__(self, name: str) -> Any:
        """A listed method as a checked `_Method`, a listed property's value through `plain` (wrapped again when it is
        an Outlook object); anything else raises ReadOnlyError without touching the COM object. The contact lists
        count only inside `contacts_enabled(True)`."""
        contacts = _contacts.get()
        if name in METHODS or (contacts and name in CONTACT_METHODS):
            method = getattr(object.__getattribute__(self, "_ro_target"), name)
            return _Method(name, method)
        if name in PROPERTIES_READ or (contacts and name in CONTACT_PROPERTIES):
            return plain(getattr(object.__getattribute__(self, "_ro_target"), name))
        raise ReadOnlyError(f"{name} isn't on the read-only list: the Outlook reader only reads.")

    def __setattr__(self, name: str, value: Any) -> None:
        """Refuses every assignment but `IncludeRecurrences = True` inside `allow_recurrences()` (list_events)."""
        if name == ASSIGNABLE and value is True and _recurrences.get():
            setattr(object.__getattribute__(self, "_ro_target"), name, True)
            return
        raise ReadOnlyError(f"Setting {name} is refused: the Outlook reader changes nothing in Outlook.")

    # The rest close the side doors: calling, iterating (which would ask COM for an enumerator), and copying or
    # pickling, any of which could hand out the raw object or a copy outside the wall.

    def __delattr__(self, name: str) -> None:
        raise ReadOnlyError(f"Deleting {name} is refused: the Outlook reader changes nothing in Outlook.")

    def __call__(self, *args, **kwargs):
        raise ReadOnlyError("An Outlook object can't be called directly through the reader.")

    def __iter__(self):
        raise ReadOnlyError("Walk Outlook lists with Count and Item, or GetFirst and GetNext.")

    def __repr__(self) -> str:
        return "<ReadOnly Outlook object>"

    def __reduce__(self):
        raise ReadOnlyError("An Outlook object can't be copied out of the reader.")

    def __reduce_ex__(self, protocol):
        raise ReadOnlyError("An Outlook object can't be copied out of the reader.")

    def __getstate__(self):
        raise ReadOnlyError("An Outlook object can't be copied out of the reader.")

    def __copy__(self):
        raise ReadOnlyError("An Outlook object can't be copied out of the reader.")

    def __deepcopy__(self, memo):
        raise ReadOnlyError("An Outlook object can't be copied out of the reader.")


class _Method:
    """One allowed method, its arguments checked, its result wrapped."""

    __slots__ = ("_name", "_method")

    def __init__(self, name: str, method):
        self._name, self._method = name, method

    def __call__(self, *args):
        """Call the COM method after checking its arguments (positional only): GetNamespace only "MAPI", GetProperty
        only a PROPERTIES schema name, Restrict/Sort only text or flags, the *FromID lookups only text ids. The result
        comes back through `plain`. Raises ReadOnlyError before Outlook is asked when an argument doesn't fit."""
        name = self._name
        if name == "GetNamespace" and args != ("MAPI",):
            raise ReadOnlyError("GetNamespace takes only \"MAPI\".")
        if name == "GetProperty" and (len(args) != 1 or args[0] not in PROPERTIES.values()):
            raise ReadOnlyError("That property isn't one the reader reads.")
        if name in ("Restrict", "Sort") and not all(isinstance(a, (str, bool)) for a in args):
            raise ReadOnlyError(f"{name} takes text.")
        if name in ("GetItemFromID", "GetFolderFromID") and not all(isinstance(a, str) for a in args):
            raise ReadOnlyError(f"{name} takes ids as text.")
        return plain(self._method(*args))

    def __repr__(self) -> str:
        return f"<read-only method {self._name}>"
