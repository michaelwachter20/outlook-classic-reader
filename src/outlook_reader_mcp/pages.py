"""Project Analyzer's pages for this plug-in (plugin.json), in plain words:

    python -m outlook_reader_mcp.pages check      is Outlook Classic open, Microsoft's, who's signed in, the limits
    python -m outlook_reader_mcp.pages folders    the folders that can be matched to jobs, with how many messages
"""

from __future__ import annotations

import sys

from . import audit, config as configuration
from .bridge import Bridge, Busy, NotAvailable
from .client import account, folders


def main(argv: list[str] | None = None) -> int:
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
            print(f"Reads: {'; '.join(config.folders) if config.folders else 'every mail folder and the calendar'}, "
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
        return 3
    except Busy as error:
        print(str(error))
        return 1
    finally:
        bridge.close()
        audit.close()


if __name__ == "__main__":
    sys.exit(main())
