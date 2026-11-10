"""Starting the server: the limits read (a bad one stops it), the audit log opened, stdio only.

stdout carries only the MCP messages; everything else (logging, the audit lines) goes to stderr. There is no network
transport: the server talks to the program that started it over stdin and stdout, and to Outlook over COM.

Who calls it: `python -m outlook_reader_mcp` (__main__.py), the `outlook-classic-reader` script (pyproject.toml), and
so Claude, through the server entry a person writes or Project Analyzer adds (analyzer/plugins.py mcp_entry).
"""

from __future__ import annotations

import logging
import os
import sys

from . import audit, config as configuration


def main() -> int:
    """Run the MCP server until the client closes stdin. Returns 2 (and starts nothing) when a setting isn't valid.
    The bridge and server are imported only after the settings are checked. With OUTLOOK_READER_EXIT_WITH_OUTLOOK=1 the
    process ends at once (os._exit) when Outlook closes."""
    logging.basicConfig(stream=sys.stderr, level=logging.WARNING, format="%(levelname)s %(name)s: %(message)s")
    try:
        config = configuration.load()
    except configuration.ConfigError as error:
        print(f"outlook-classic-reader won't start: {error}", file=sys.stderr)
        return 2
    audit.setup(config.audit_log)
    from .bridge import Bridge
    from .server import build

    bridge = Bridge()
    if config.exit_with_outlook:
        bridge.watch_outlook(lambda: os._exit(0))
    audit.record("start", {"folders": ";".join(config.folders or ()), "max_days": config.max_days,
                           "job_list": str(config.folders_file or ""),
                           "contacts": config.enable_contacts})
    build(config, bridge).run("stdio")
    return 0
