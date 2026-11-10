"""One line for every call: when, which tool, its parameters without content, how many items came back.

Written to the audit log file (config.audit_log, appended, UTF-8) and to stderr, never to stdout (that is the MCP
channel). Nothing of a mail's content is logged: not bodies, not subjects, not the words searched for (only how long
they were), so the log can be kept and shown without leaking mail.

Who uses it: entrypoint.py, export.py and pages.py call `setup` once (export and pages `close` at their end);
server.py records each tool call, export.py and pages.py each reading. This is the one file in the package that may
write a file (tests/test_static.py allows file writes here only), and it holds no Outlook object.
"""

from __future__ import annotations

import json
import logging
import sys
from datetime import datetime, timezone
from pathlib import Path

log = logging.getLogger("outlook_reader.audit")
# Parameters whose value is content: only their length is logged.
CONTENT = {"query", "name"}


def setup(path: Path | None) -> None:
    """Send audit lines to `path` (its folder made when missing) and to stderr. Called once at start."""
    log.setLevel(logging.INFO)
    log.propagate = False
    for handler in list(log.handlers):
        log.removeHandler(handler)
        handler.close()
    form = logging.Formatter("%(message)s")
    err = logging.StreamHandler(sys.stderr)
    err.setFormatter(form)
    log.addHandler(err)
    if path is not None:
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        file = logging.FileHandler(path, mode="a", encoding="utf-8")
        file.setFormatter(form)
        log.addHandler(file)


def close() -> None:
    """Close the audit log file (a one-off reading, at its end)."""
    for handler in list(log.handlers):
        log.removeHandler(handler)
        handler.close()


def safe_params(params: dict) -> dict:
    """The parameters as logged: content replaced by its length.

    >>> safe_params({"query": "pipe class", "limit": 5})
    {'query_chars': 10, 'limit': 5}
    """
    out = {}
    for key, value in params.items():
        if key in CONTENT:
            out[f"{key}_chars"] = len(str(value or ""))
        else:
            out[key] = value if isinstance(value, (int, float, bool, type(None))) else str(value)[:300]
    return out


def record(tool: str, params: dict, returned: int | None = None, error: str | None = None) -> None:
    """Log one call as a JSON line: UTC time, `tool`, the parameters through `safe_params`, how many items came back
    (`returned`) or the `error` (cut to 300 characters)."""
    entry = {"time": datetime.now(timezone.utc).isoformat(timespec="seconds"), "tool": tool,
             "params": safe_params(params)}
    if returned is not None:
        entry["returned"] = returned
    if error:
        entry["error"] = str(error)[:300]
    log.info(json.dumps(entry, ensure_ascii=False))
