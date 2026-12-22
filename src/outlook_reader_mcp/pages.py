"""Project Analyzer's pages for this plug-in (plugin.json), in plain words:

    python -m outlook_reader_mcp.pages check      is Outlook Classic open, Microsoft's, who's signed in, the limits
    python -m outlook_reader_mcp.pages folders    the folders that can be matched to jobs, with how many messages

Who calls it: Project Analyzer. plugin.json lists the two pages ("Check the Outlook reader", "Outlook's folders",
group "Outlook"); analyzer/plugins.py turns each into a page of its window, control.py and its connector, run as
`<the plug-in's .venv python> -m outlook_reader_mcp.pages <command>` in a process of its own, and shows what it
prints. Reads only, through bridge.py and client/account.py / client/folders.py under the limits of config.py; each
run is in the audit log. Plain text for a person, not JSON (export.py is the machine-readable side).
"""

from __future__ import annotations

import sys

from . import audit, config as configuration
from .bridge import Bridge, Busy, NotAvailable
from .client import account, folders


def main(argv: list[str] | None = None) -> int:
    """Run the page named by argv[0] ("check" or "folders") and print its answer. Exit codes: 0 done, 1 a bad setting
    or Outlook busy or any other failure (one plain line, no traceback), 2 no such page, 3 Outlook can't be read
    (closed, New Outlook only, or not Microsoft's)."""
    argv = sys.argv[1:] if argv is None else argv
    verb = argv[0] if argv else ""
    if verb not in ("check", "folders"):
        print("Say check or folders.")
        return 2
    try:
        config = configuration.load()
    except configuration.ConfigError as error:
        print(f"The reader's settings aren't valid: {error}")
        return 1
    audit.setup(config.audit_log)
    bridge = Bridge()
    try:
        if verb == "check":
            me = bridge.call(account.whoami)
            print(f"Outlook Classic is open and signed by Microsoft. Signed in: {me['user']}.")
            for item in me["accounts"]:
                print(f"  account: {item['name']} ({item['type']})")
            print(f"Reads: {config.folders_text()}, "
                  f"at most {config.max_days} days back. It only reads: nothing in Outlook is ever changed.")
            audit.record("page.check", {}, len(me["accounts"]))
        else:
            found = bridge.call(lambda outlook: folders.list_folders(outlook, config))["folders"]
            print("Outlook's folders (match one to a job by its path, as written here):")
            for folder in found:
                print(f"  {folder['path']}    {folder['count']:,} items, {folder['unread']:,} unread    "
                      f"[{folder['store']}]")
            audit.record("page.folders", {}, len(found))
        return 0
    except NotAvailable as error:
        print(f"{error}.")
        audit.record(f"page.{verb}", {}, error=str(error))
        return 3
    except Busy as error:
        print(str(error))
        audit.record(f"page.{verb}", {}, error=str(error))
        return 1
    except Exception as error:  # noqa: BLE001 - a plain line for the page, never a traceback (ReaderError included)
        # Project Analyzer shows the last line printed when the exit code isn't 0, and a traceback as "something went
        # wrong inside Project Analyzer": so one sentence, on one line.
        reason = " ".join(str(error).split())[:300] or type(error).__name__
        print(f"Outlook couldn't be read: {reason}")
        audit.record(f"page.{verb}", {}, error=reason)
        return 1
    finally:
        bridge.close()
        audit.close()


if __name__ == "__main__":
    sys.exit(main())
