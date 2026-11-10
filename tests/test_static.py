"""The source, read as code: nothing in it can write to Outlook, reach the network, or write files but the audit log.

A belt to the proxy's braces: even code the tests never run is checked. Fails on
- a call or mention of any Outlook write method (Send, Delete, Move, SaveAsFile, Dispatch...);
- any attribute assignment to something other than `self`, but `items.IncludeRecurrences = True` exactly once, in
  client/calendar.py's list_events;
- setattr, or reaching inside the proxy (_ro_target, _method), outside readonly.py;
- dunders that reach round the proxy (__self__, __dict__, __getattribute__...), gc/inspect/ctypes imports outside the
  two files that need ctypes, and getattr/hasattr/vars with a name made at run time outside client.prop;
- imports of networking or process modules (socket, http, urllib, requests, subprocess...);
- opening files for writing, or Path.write_*, anywhere but audit.py.

It reads src/outlook_reader_mcp only (not the tests, whose fake Outlook has write methods on purpose). A new file or
a new read the package needs may mean widening a list here: do that only with the same care as readonly.py's lists.
"""

import ast
import unittest
from pathlib import Path

SOURCE = Path(__file__).resolve().parent.parent / "src" / "outlook_reader_mcp"
FORBIDDEN = {
    "Send", "Delete", "Move", "Copy", "Save", "SaveAs", "SaveAsFile", "Display", "Close", "Reply", "ReplyAll",
    "Forward", "Respond", "PermanentDelete", "Add", "Remove", "Execute", "ClearConversationIndex", "MarkComplete",
    "SetProperty", "SetProperties", "DeleteProperties", "Dispatch", "DispatchEx", "EnsureDispatch", "CreateItem",
    "CreateObject", "CreateItemFromTemplate", "AddStore", "RemoveStore", "Logon", "Logoff", "SendAndReceive",
    "CopyFile", "MoveTo", "ShowCategoriesDialog", "Quit",
}
NETWORK = {"socket", "ssl", "http", "urllib", "urllib3", "requests", "httpx", "aiohttp", "ftplib", "smtplib", "imaplib",
           "poplib", "telnetlib", "xmlrpc", "websockets", "subprocess", "multiprocessing", "webbrowser", "winreg"}
PROXY_INSIDES = {"_ro_target", "_method"}
# Files that never hold an Outlook object, so their assignments (ctypes structures, the logger) can't reach Outlook;
# test_no_outlook_in_plain_files checks they don't import the proxy or the bridge.
NO_OUTLOOK = {"outlook_process.py", "audit.py", "config.py", "sanitize.py"}


def sources():
    """Every .py file of the package."""
    return sorted(SOURCE.rglob("*.py"))


def enclosing_functions(tree):
    """{node: the name of the function it's in}."""
    found = {}

    def visit(node, function):
        for child in ast.iter_child_nodes(node):
            name = child.name if isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef)) else function
            found[child] = name
            visit(child, name)

    visit(tree, None)
    return found


class StaticTest(unittest.TestCase):
    def test_there_is_source(self):
        """The checks below read real files (a wrong SOURCE path would pass them all)."""
        self.assertGreater(len(sources()), 10)

    def test_no_write_methods(self):
        """No Outlook write method is named anywhere, as an attribute, a name or a string."""
        bad = []
        for path in sources():
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
                name = node.attr if isinstance(node, ast.Attribute) else node.id if isinstance(node, ast.Name) else None
                if name in FORBIDDEN:
                    bad.append(f"{path.name}:{node.lineno} {name}")
                if isinstance(node, ast.Constant) and isinstance(node.value, str) and node.value in FORBIDDEN:
                    bad.append(f"{path.name}:{node.lineno} {node.value!r}")
        self.assertEqual(bad, [])

    def test_assignments(self):
        """No attribute assignment but to self/cls, and IncludeRecurrences once in list_events; no setattr outside
        readonly.py."""
        allowed, bad = [], []
        for path in sources():
            tree = ast.parse(path.read_text(encoding="utf-8"))
            where = enclosing_functions(tree)
            for node in ast.walk(tree):
                targets = []
                if isinstance(node, (ast.Assign, ast.AugAssign, ast.AnnAssign, ast.Delete)):
                    targets = node.targets if isinstance(node, (ast.Assign, ast.Delete)) else [node.target]
                elif isinstance(node, (ast.For, ast.AsyncFor, ast.comprehension, ast.NamedExpr)):
                    targets = [node.target]   # "for item.Subject in ...": an assignment too
                elif isinstance(node, ast.withitem) and node.optional_vars is not None:
                    targets = [node.optional_vars]
                for target in targets:
                    for part in ast.walk(target):
                        if not isinstance(part, ast.Attribute):
                            continue
                        if isinstance(part.value, ast.Name) and part.value.id in ("self", "cls"):
                            continue
                        if path.name in NO_OUTLOOK:
                            continue
                        spot = (path.relative_to(SOURCE).as_posix(), where.get(node), part.attr)
                        (allowed if spot == ("client/calendar.py", "list_events", "IncludeRecurrences") else bad).append(
                            f"{spot} line {node.lineno}")
            for node in ast.walk(tree):
                if isinstance(node, ast.Call) and getattr(node.func, "id", "") in ("setattr", "delattr") \
                        and path.name != "readonly.py":
                    bad.append(f"{path.name}:{node.lineno} {node.func.id}")
        self.assertEqual(bad, [])
        self.assertEqual(len(allowed), 1, "IncludeRecurrences is set exactly once, in list_events")

    def test_no_reaching_round_the_proxy(self):
        """What could reach the raw object or set something by another road: object.__setattr__ and friends, the
        proxy's state, a method's __self__, the garbage collector's lists, and getattr with a name made at run time
        (only the one safe getter, client.prop, takes a name, and it only reads through the proxy)."""
        dunders = {"__self__", "__getstate__", "__dict__", "__reduce__", "__reduce_ex__", "__closure__", "__globals__",
                   "__getattribute__", "__setattr__", "__delattr__", "__class__", "__func__", "__wrapped__"}
        bad = []
        for path in sources():
            name = path.relative_to(SOURCE).as_posix()
            tree = ast.parse(path.read_text(encoding="utf-8"))
            where = enclosing_functions(tree)
            for node in ast.walk(tree):
                if name != "readonly.py" and isinstance(node, ast.Attribute) and node.attr in dunders:
                    bad.append(f"{name}:{node.lineno} {node.attr}")
                if isinstance(node, (ast.Import, ast.ImportFrom)):
                    modules = [a.name for a in node.names] if isinstance(node, ast.Import) else [node.module or ""]
                    bad += [f"{name}:{node.lineno} import {m}" for m in modules if m.split(".")[0] in
                            ("gc", "inspect", "ctypes") and name not in ("outlook_process.py", "client/__init__.py")]
                if isinstance(node, ast.Call) and getattr(node.func, "id", "") in ("getattr", "hasattr", "vars"):
                    computed = len(node.args) < 2 or not isinstance(node.args[1], ast.Constant)
                    if computed and name != "readonly.py" and (name, where.get(node)) != ("client/__init__.py", "prop"):
                        bad.append(f"{name}:{node.lineno} {node.func.id} with a name made at run time")
        self.assertEqual(bad, [])

    def test_no_outlook_in_plain_files(self):
        """The files exempt from the assignment check import neither the proxy, the bridge, the client nor COM."""
        for name in NO_OUTLOOK:
            tree = ast.parse((SOURCE / name).read_text(encoding="utf-8"))
            imported = {a.name for n in ast.walk(tree) if isinstance(n, ast.ImportFrom) for a in n.names}
            modules = {n.module for n in ast.walk(tree) if isinstance(n, ast.ImportFrom)}
            self.assertFalse(imported & {"ReadOnly", "Bridge", "bridge", "readonly", "client"}, name)
            self.assertFalse({m for m in modules if m and m.split(".")[0] in ("win32com", "pythoncom")}, name)

    def test_include_recurrences_is_fenced(self):
        """list_events sorts, sets IncludeRecurrences inside allow_recurrences, then restricts; it never reads Count."""
        tree = ast.parse((SOURCE / "client" / "calendar.py").read_text(encoding="utf-8"))
        function = next(n for n in ast.walk(tree) if isinstance(n, ast.FunctionDef) and n.name == "list_events")
        text = ast.unparse(function)
        self.assertIn("with allow_recurrences():\n        items.IncludeRecurrences = True", text)
        self.assertLess(text.index("items.Sort('[Start]')"), text.index("IncludeRecurrences"))
        self.assertLess(text.index("IncludeRecurrences"), text.index("items.Restrict("))
        self.assertNotIn(".Count", text, "never Count on the list with recurrences")
        self.assertIn("walk(occurrences, limit", text)

    def test_proxy_insides_stay_inside(self):
        """No file but readonly.py names the proxy's own slots (_ro_target, _method)."""
        bad = []
        for path in sources():
            if path.name == "readonly.py":
                continue
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
                if isinstance(node, ast.Attribute) and node.attr in PROXY_INSIDES:
                    bad.append(f"{path.name}:{node.lineno}")
                if isinstance(node, ast.Constant) and node.value in PROXY_INSIDES:
                    bad.append(f"{path.name}:{node.lineno}")
        self.assertEqual(bad, [])

    def test_no_network_or_processes(self):
        """No networking, process or registry module is imported, and nothing starts a program."""
        bad = []
        for path in sources():
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
                names = []
                if isinstance(node, ast.Import):
                    names = [a.name for a in node.names]
                elif isinstance(node, ast.ImportFrom) and node.module and node.level == 0:
                    names = [node.module]
                bad += [f"{path.name}:{node.lineno} {n}" for n in names if n.split(".")[0] in NETWORK]
                if isinstance(node, ast.Attribute) and node.attr in ("system", "popen", "startfile", "spawnl",
                                                                     "execv", "ShellExecute", "ShellExecuteW"):
                    bad.append(f"{path.name}:{node.lineno} {node.attr}")
        self.assertEqual(bad, [])

    def test_files_written_only_by_the_audit_log(self):
        """No file is opened for writing, written, moved or deleted anywhere but audit.py."""
        bad = []
        for path in sources():
            if path.name == "audit.py":
                continue
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
                if isinstance(node, ast.Attribute) and node.attr in ("write_text", "write_bytes", "unlink", "rmdir",
                                                                     "rename", "mkdir", "touch", "rmtree"):
                    bad.append(f"{path.name}:{node.lineno} {node.attr}")
                if isinstance(node, ast.Call) and getattr(node.func, "id", "") == "open":
                    mode = node.args[1].value if len(node.args) > 1 and isinstance(node.args[1], ast.Constant) else "r"
                    for keyword in node.keywords:
                        if keyword.arg == "mode" and isinstance(keyword.value, ast.Constant):
                            mode = keyword.value.value
                    if set(str(mode)) & set("wax+"):
                        bad.append(f"{path.name}:{node.lineno} open {mode}")
        self.assertEqual(bad, [])


if __name__ == "__main__":
    unittest.main()
