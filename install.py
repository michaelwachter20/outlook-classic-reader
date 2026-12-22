"""The installer: double-click `Install.bat` (which runs this) to install Outlook Classic Reader into Project Analyzer.

It does what a person would otherwise type, or ask an AI to type, in three steps, all through Project Analyzer's own
commands (analyze.py plugins, in Project Analyzer's analyzer/plugins.py), so the plug-in is installed exactly as the
window's own Plug-ins pages install it:

1. `analyze.py plugins install <this folder>`: copies this folder into Project Analyzer's plug-ins folder
   (%LOCALAPPDATA%\\Project Analyzer\\plug-ins). An older copy goes to the Recycle Bin.
2. `analyze.py plugins setup outlook-classic-reader --yes`: makes the copy's own Python (.venv) and downloads its
   packages from pypi.org (pywin32, mcp and what they need, about 30 MB). Asked first, here.
3. `analyze.py plugins claude outlook-classic-reader`: adds the reader to Claude, limited to the Outlook folders linked
   to jobs. Asked first, here; with Claude open, Project Analyzer adds it once Claude has quit.

Project Analyzer is looked for next to this folder (`..\\project-analyzer`, or a release folder `..\\project-analyzer-*`),
or given as the first argument; otherwise a window asks where it is. Its Python is the one Project Analyzer's window
uses (its window.json), else this Python when it is 3.12 or newer, else the Python launcher's 3.12.

`--check` says what would be done and changes nothing.

This file is outside the package (src/outlook_reader_mcp): it never touches Outlook, and the reader's read-only rules
(tests/test_static.py) are about the package. Standard library only, since it runs before anything is installed.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
NAME = "outlook-classic-reader"
NEEDED = (3, 12)


def is_analyzer(folder: Path) -> bool:
    """True when `folder` holds Project Analyzer with plug-ins (analyze.py and analyzer/plugins.py)."""
    return (folder / "analyze.py").is_file() and (folder / "analyzer" / "plugins.py").is_file()


def candidates(here: Path = HERE) -> list[Path]:
    """Where Project Analyzer usually is, relative to this folder: the checkout beside it, then release folders beside
    it (`project-analyzer-v0.3.5`), the newest version first (v0.10.0 before v0.9.0)."""
    def version(folder: Path) -> list[int]:
        return [int(n) for n in re.findall(r"\d+", folder.name)]

    parent = here.parent
    found = [parent / "project-analyzer"]
    found += sorted((p for p in parent.glob("project-analyzer-*") if p.is_dir()), key=lambda p: (version(p), p.name), reverse=True)
    return found


def find_analyzer(given: str | None, here: Path = HERE) -> Path | None:
    """Project Analyzer's folder: the one given (or the folder of a given analyze.py), else the first of candidates()
    that holds it. None when none does."""
    if given:
        folder = Path(given).expanduser()
        folder = folder.parent if folder.name.lower() == "analyze.py" else folder
        return folder.resolve() if is_analyzer(folder) else None
    return next((folder.resolve() for folder in candidates(here) if is_analyzer(folder)), None)


def ask_for_analyzer() -> Path | None:
    """A folder window asking where Project Analyzer is; None if it's closed or tkinter isn't there."""
    try:
        import tkinter
        from tkinter import filedialog
    except ImportError:
        return None
    root = tkinter.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    chosen = filedialog.askdirectory(parent=root, mustexist=True,
                                     title="Where is Project Analyzer? (the folder with Project Analyzer.pyw)")
    root.destroy()
    return Path(chosen) if chosen else None


def settings_folder() -> Path:
    """Project Analyzer's settings folder, as its actions.SETTINGS_FOLDER works it out."""
    if os.environ.get("PROJECT_ANALYZER_SETTINGS"):
        return Path(os.environ["PROJECT_ANALYZER_SETTINGS"])
    return Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "Project Analyzer"


def analyzer_python(settings: Path | None = None) -> str | None:
    """The Python to run analyze.py with: the one Project Analyzer's window uses (window.json, "python"), else this
    one when it's 3.12 or newer, else the Python launcher's 3.12 or newer. None when there's none."""
    try:
        saved = json.loads(((settings or settings_folder()) / "window.json").read_text(encoding="utf-8")).get("python")
    except (OSError, ValueError, AttributeError):
        saved = None
    if isinstance(saved, str) and Path(saved).is_file():
        return saved
    if sys.version_info >= NEEDED:
        # A double-click runs the windowed pythonw.exe; the console one shows pip's progress and can ask questions.
        console = Path(sys.executable).with_name("python.exe")
        return str(console if console.is_file() else sys.executable)
    launcher = shutil.which("py")
    if launcher:
        done = subprocess.run([launcher, f"-{NEEDED[0]}.{NEEDED[1]}", "-c", "import sys; print(sys.executable)"],
                              capture_output=True, text=True)
        if done.returncode == 0 and done.stdout.strip():
            return done.stdout.strip()
    return None


def steps(python: str, analyzer: Path, source: Path = HERE, claude: bool = True) -> list[list[str]]:
    """The analyze.py commands that install this plug-in, set up its Python and (with `claude`) add it to Claude."""
    analyze = str(analyzer / "analyze.py")
    commands = [[python, analyze, "plugins", "install", str(source)],
                [python, analyze, "plugins", "setup", NAME, "--yes"]]
    if claude:
        commands.append([python, analyze, "plugins", "claude", NAME])
    return commands


def yes(question: str) -> bool:
    """A yes/no question on the console; only "y" or "yes" is yes, and no input at all is no."""
    try:
        return input(f"{question} [y/N] ").strip().lower() in ("y", "yes")
    except EOFError:
        return False


def finish(code: int) -> int:
    """Keeps the window open until Enter, so a double-click shows how it went; returns `code`."""
    try:
        input("\nPress Enter to close this window.")
    except EOFError:
        pass
    return code


def main(argv: list[str]) -> int:
    """Find Project Analyzer, say what will happen, ask, then run the steps one by one, stopping at the first that
    fails. Returns 0 when all went well."""
    check = "--check" in argv
    given = next((a for a in argv if not a.startswith("--")), None)
    manifest = json.loads((HERE / "plugin.json").read_text(encoding="utf-8"))
    print(f"Outlook Classic Reader {manifest['version']}: installer for Project Analyzer\n")

    analyzer = find_analyzer(given)
    if analyzer is None and given:
        print(f"Project Analyzer isn't in {given} (no analyze.py there).")
        return 1 if check else finish(1)
    if analyzer is None and not check:
        print("Project Analyzer isn't next to this folder. A window asks where it is.")
        chosen = ask_for_analyzer()
        analyzer = find_analyzer(str(chosen)) if chosen else None
    if analyzer is None:
        print("Project Analyzer wasn't found, so nothing was installed. Install Project Analyzer first, or run\n"
              "Install.bat again and choose its folder (the one with Project Analyzer.pyw).")
        return 1 if check else finish(1)

    python = analyzer_python()
    if python is None:
        print("No Python 3.12 or newer was found. Install Python 3.12 (python.org) and run this again.")
        return 1 if check else finish(1)

    print(f"Project Analyzer: {analyzer}")
    print(f"Python:           {python}\n")
    print("This will:")
    print(f"  1. copy this plug-in into {settings_folder() / 'plug-ins' / NAME}")
    print("     (an older copy goes to the Recycle Bin);")
    print("  2. make it a Python of its own and download its packages from pypi.org:")
    print("     pywin32 and mcp, with what they need (about 30 MB);")
    print("  3. if you say so, let Claude use it, reading only the Outlook folders you linked to jobs.")
    print("It never changes anything in Outlook: the reader can only read.\n")

    if check:
        for command in steps(python, analyzer):
            print("  > " + subprocess.list2cmdline(command))
        print("\n--check: nothing was changed.")
        return 0

    if not yes("Install it?"):
        print("Nothing was installed.")
        return finish(1)
    claude = yes("Let Claude use it too (the Outlook folders linked to jobs only)?")

    said = {"install": "copying the plug-in", "setup": "its own Python and packages (this takes a minute or two)",
            "claude": "letting Claude use it"}
    for number, command in enumerate(steps(python, analyzer, claude=claude), 1):
        print(f"\n--- Step {number}: {said[command[3]]} ---", flush=True)
        if subprocess.run(command, cwd=analyzer).returncode != 0:
            print(f"\nStep {number} didn't work (what it said is above), so the installer stopped there.")
            return finish(1)

    print("\nOutlook Classic Reader is installed. In Project Analyzer, its pages are under Outlook in the list:")
    print("'Check the Outlook reader' and 'Outlook's folders'. If the window was open, close it and open it again.")
    if claude:
        print("Claude reads it after Claude is closed completely and opened again.")
    return finish(0)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
