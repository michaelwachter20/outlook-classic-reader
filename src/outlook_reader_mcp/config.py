"""The reader's limits, from OUTLOOK_READER_* environment variables. They can only narrow what it reads.

    OUTLOOK_READER_FOLDERS          folders it may read, separated by ";" ("Inbox/Projects; Calendar"); each with
                                    its subfolders, in the default mailbox; one in another mailbox is written with it
                                    ("//robin@example.com/Inbox"). Default: every mail folder of every mailbox and
                                    the default calendar.
    OUTLOOK_READER_MAX_DAYS         how far back (mail) or around today (calendar) it reads: 1 to 365 (default 365)
    OUTLOOK_READER_MAX_BODY_CHARS   the most of one body handed to the AI: 200 to 20000 (default 20000)
    OUTLOOK_READER_MAX_RESULTS      the most items one call returns: 1 to 50 (default 50)
    OUTLOOK_READER_ENABLE_CONTACTS  1 adds resolve_name and search_contacts (default 0: off)
    OUTLOOK_READER_EXIT_WITH_OUTLOOK 1 ends the server when Outlook closes (default 0)
    OUTLOOK_READER_AUDIT_LOG        the audit log file (default %LOCALAPPDATA%\\outlook-classic-reader\\audit.log)

A value that isn't valid, or would widen a limit past its default, stops the server from starting (ConfigError), so a
typing slip never quietly reads more than you meant.
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from typing import Mapping

PREFIX = "OUTLOOK_READER_"
# The defaults are also the ceilings: a setting may lower them, never raise them.
MAX_DAYS, MAX_BODY_CHARS, MAX_RESULTS = 365, 20_000, 50
MIN_BODY_CHARS = 200
KNOWN = {"FOLDERS", "MAX_DAYS", "MAX_BODY_CHARS", "MAX_RESULTS", "ENABLE_CONTACTS", "EXIT_WITH_OUTLOOK", "AUDIT_LOG"}


class ConfigError(ValueError):
    """A setting that isn't valid or would widen a limit: the server doesn't start."""


@dataclass(frozen=True)
class Config:
    folders: tuple[str, ...] | None = None      # None: every mail folder and the default calendar
    max_days: int = MAX_DAYS
    max_body_chars: int = MAX_BODY_CHARS
    max_results: int = MAX_RESULTS
    enable_contacts: bool = False
    exit_with_outlook: bool = False
    audit_log: Path | None = None

    def folder_allowed(self, path: str, store: str = "", default_store: bool = True) -> bool:
        """True when the folder `path` ("Inbox/Projects/1234 Elm St") of the mailbox `store` is one of `folders` or
        inside one. A folder written plainly ("Inbox/Projects") means the default mailbox only; one in another mailbox
        (shared, delegated, a .pst) is named with it: "//robin@example.com/Inbox/Projects".

        >>> Config(folders=("Inbox/Projects",)).folder_allowed("inbox/projects/1234 Elm St")
        True
        >>> Config(folders=("Inbox/Projects",)).folder_allowed("Inbox/Projects old")
        False
        >>> Config(folders=("Inbox/Projects",)).folder_allowed("Inbox/Projects", "Shared", default_store=False)
        False
        >>> Config(folders=("//Shared/Inbox",)).folder_allowed("Inbox/Projects", "shared", default_store=False)
        True
        >>> Config().folder_allowed("Sent Items")
        True
        """
        if self.folders is None:
            return True
        key = folder_key(path)
        for entry in self.folders:
            mailbox, folder = split_mailbox(entry)
            if (mailbox.lower() == str(store).lower()) if mailbox else default_store:
                wanted = folder_key(folder)
                if key == wanted or key.startswith(wanted + "/"):
                    return True
        return False


def split_mailbox(entry: str) -> tuple[str, str]:
    """("the mailbox", "the folder") of a folder written with its mailbox ("//robin@example.com/Inbox" or
    "\\\\\\\\robin@example.com\\\\Inbox"); ("", the folder) for one written plainly.

    >>> split_mailbox("//robin@example.com/Inbox/Projects"), split_mailbox("Inbox")
    (('robin@example.com', 'Inbox/Projects'), ('', 'Inbox'))
    """
    text = str(entry).strip().replace("\\", "/")
    if not text.startswith("//"):
        return "", text
    mailbox, _, folder = text[2:].partition("/")
    return mailbox.strip(), folder


def folder_key(path: str) -> str:
    """A folder path as compared: parts trimmed, joined with "/", lower case.

    >>> folder_key(" Inbox \\\\ Projects/ ")
    'inbox/projects'
    """
    return "/".join(p.strip() for p in str(path).replace("\\", "/").split("/") if p.strip()).lower()


def default_audit_log() -> Path:
    """%LOCALAPPDATA%\\outlook-classic-reader\\audit.log (the home folder's AppData\\Local when that isn't set)."""
    base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    return Path(base) / "outlook-classic-reader" / "audit.log"


def _number(environ: Mapping[str, str], name: str, low: int, high: int) -> int:
    raw = environ.get(PREFIX + name)
    if raw is None or raw.strip() == "":
        return high
    try:
        value = int(raw.strip())
    except ValueError:
        raise ConfigError(f"{PREFIX}{name} must be a whole number from {low} to {high}, not {raw!r}.") from None
    if not low <= value <= high:
        raise ConfigError(f"{PREFIX}{name} must be from {low} to {high} (it can only lower the limit), not {value}.")
    return value


def _switch(environ: Mapping[str, str], name: str) -> bool:
    raw = (environ.get(PREFIX + name) or "0").strip()
    if raw not in ("0", "1"):
        raise ConfigError(f"{PREFIX}{name} must be 0 or 1, not {raw!r}.")
    return raw == "1"


def load(environ: Mapping[str, str] | None = None) -> Config:
    """The configuration from `environ` (default os.environ). Raises ConfigError.

    >>> load({}).max_results, load({"OUTLOOK_READER_MAX_RESULTS": "10"}).max_results
    (50, 10)
    >>> try:
    ...     load({"OUTLOOK_READER_MAX_RESULTS": "500"})
    ... except ConfigError as error:
    ...     print(error)
    OUTLOOK_READER_MAX_RESULTS must be from 1 to 50 (it can only lower the limit), not 500.
    """
    environ = os.environ if environ is None else environ
    unknown = sorted(k for k in environ if k.startswith(PREFIX) and k[len(PREFIX):] not in KNOWN)
    if unknown:
        raise ConfigError(f"Unknown setting {', '.join(unknown)}: the known ones are "
                          + ", ".join(PREFIX + k for k in sorted(KNOWN)) + ".")
    folders = None
    raw = environ.get(PREFIX + "FOLDERS")
    if raw is not None and raw.strip():
        parts = [p.strip() for p in raw.split(";") if p.strip()]
        if not parts or any(not folder_key(p) for p in parts):
            raise ConfigError(f"{PREFIX}FOLDERS: folder paths separated by \";\", like \"Inbox/Projects; Calendar\".")
        folders = tuple(parts)
    log = environ.get(PREFIX + "AUDIT_LOG")
    return Config(
        folders=folders,
        max_days=_number(environ, "MAX_DAYS", 1, MAX_DAYS),
        max_body_chars=_number(environ, "MAX_BODY_CHARS", MIN_BODY_CHARS, MAX_BODY_CHARS),
        max_results=_number(environ, "MAX_RESULTS", 1, MAX_RESULTS),
        enable_contacts=_switch(environ, "ENABLE_CONTACTS"),
        exit_with_outlook=_switch(environ, "EXIT_WITH_OUTLOOK"),
        audit_log=Path(log.strip()) if log and log.strip() else default_audit_log(),
    )
