"""Tests for the installer (install.py at the repository root, run by Install.bat).

They check how it finds Project Analyzer and its Python and which analyze.py commands it runs, on made-up folders in a
temporary directory. Nothing is installed and no command is run: `main` is only run with --check.
"""

import contextlib
import importlib.util
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
_spec = importlib.util.spec_from_file_location("installer", ROOT / "install.py")
installer = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(installer)


def make_analyzer(folder: Path) -> Path:
    """A made-up Project Analyzer folder: analyze.py and analyzer/plugins.py, empty."""
    (folder / "analyzer").mkdir(parents=True)
    (folder / "analyze.py").write_text("", encoding="utf-8")
    (folder / "analyzer" / "plugins.py").write_text("", encoding="utf-8")
    return folder


class FindAnalyzer(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.home = Path(self.temp.name)
        self.reader = self.home / "outlook-classic-reader"
        self.reader.mkdir()

    def tearDown(self):
        self.temp.cleanup()

    def test_checkout_beside_it(self):
        make_analyzer(self.home / "project-analyzer")
        self.assertEqual(installer.find_analyzer(None, self.reader), (self.home / "project-analyzer").resolve())

    def test_newest_release_folder_beside_it(self):
        make_analyzer(self.home / "project-analyzer-v0.3.4")
        make_analyzer(self.home / "project-analyzer-v0.3.5")
        self.assertEqual(installer.find_analyzer(None, self.reader).name, "project-analyzer-v0.3.5")
        make_analyzer(self.home / "project-analyzer-v0.10.0")
        self.assertEqual(installer.find_analyzer(None, self.reader).name, "project-analyzer-v0.10.0")

    def test_a_folder_without_plugins_is_not_it(self):
        (self.home / "project-analyzer").mkdir()
        (self.home / "project-analyzer" / "analyze.py").write_text("", encoding="utf-8")
        self.assertIsNone(installer.find_analyzer(None, self.reader))

    def test_given_folder_or_its_analyze_py(self):
        folder = make_analyzer(self.home / "Tools" / "Project Analyzer")
        self.assertEqual(installer.find_analyzer(str(folder), self.reader), folder.resolve())
        self.assertEqual(installer.find_analyzer(str(folder / "analyze.py"), self.reader), folder.resolve())
        self.assertIsNone(installer.find_analyzer(str(self.home / "nowhere"), self.reader))


class Python(unittest.TestCase):
    def test_the_windows_python_first(self):
        with tempfile.TemporaryDirectory() as temp:
            settings = Path(temp)
            python = settings / "python.exe"
            python.write_text("", encoding="utf-8")
            (settings / "window.json").write_text(json.dumps({"python": str(python)}), encoding="utf-8")
            self.assertEqual(installer.analyzer_python(settings), str(python))

    def test_a_missing_or_damaged_setting_falls_back(self):
        with tempfile.TemporaryDirectory() as temp:
            settings = Path(temp)
            (settings / "window.json").write_text("{not json", encoding="utf-8")
            found = installer.analyzer_python(settings)
            if sys.version_info >= installer.NEEDED:
                self.assertTrue(found and Path(found).is_file())


class Steps(unittest.TestCase):
    def test_install_setup_then_claude(self):
        analyzer, source = Path(r"C:\Tools\project-analyzer"), Path(r"C:\Tools\outlook-classic-reader")
        commands = installer.steps("py.exe", analyzer, source)
        self.assertEqual([c[2:] for c in commands], [
            ["plugins", "install", str(source)],
            ["plugins", "setup", "outlook-classic-reader", "--yes"],
            ["plugins", "claude", "outlook-classic-reader"]])
        self.assertTrue(all(c[0] == "py.exe" and c[1] == str(analyzer / "analyze.py") for c in commands))

    def test_without_claude(self):
        commands = installer.steps("py.exe", Path("pa"), Path("reader"), claude=False)
        self.assertEqual([c[3] for c in commands], ["install", "setup"])

    def test_the_name_is_the_manifests(self):
        manifest = json.loads((ROOT / "plugin.json").read_text(encoding="utf-8"))
        self.assertEqual(installer.NAME, manifest["name"])


class Check(unittest.TestCase):
    def test_check_changes_nothing_and_says_the_commands(self):
        with tempfile.TemporaryDirectory() as temp:
            analyzer = make_analyzer(Path(temp) / "project-analyzer")
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                code = installer.main(["--check", str(analyzer)])
            if installer.analyzer_python() is None:
                self.assertEqual(code, 1)
                return
            self.assertEqual(code, 0)
            self.assertIn("plugins install", out.getvalue())
            self.assertIn("nothing was changed", out.getvalue())

    def test_check_with_a_wrong_folder_fails(self):
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            self.assertEqual(installer.main(["--check", r"C:\no such folder"]), 1)


if __name__ == "__main__":
    unittest.main()
