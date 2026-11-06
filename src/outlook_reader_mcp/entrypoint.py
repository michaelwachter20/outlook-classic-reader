"""Starting the server: the limits read (a bad one stops it), the audit log opened, stdio only.

stdout carries only the MCP messages; everything else (logging, the audit lines) goes to stderr. There is no network
transport: the server talks to the program that started it over stdin and stdout, and to Outlook over COM.
"""

from __future__ import annotations

import logging
import os
import sys

from . import audit, config as configuration


def main() -> int:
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
