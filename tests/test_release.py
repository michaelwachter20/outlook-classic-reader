"""The release package (.github/workflows/release.yml): what goes in the zip, and the version a tag must match."""

import json
import re
import unittest
from pathlib import Path

import outlook_reader_mcp

ROOT = Path(__file__).resolve().parents[1]


def listed() -> list[str]:
    """release_files.txt's paths, without its comments and blank lines (as the workflow reads it)."""
    return [line.strip() for line in (ROOT / "release_files.txt").read_text(encoding="utf-8").splitlines()
            if line.strip() and not line.strip().startswith("#")]


class ReleaseTest(unittest.TestCase):
    def test_every_listed_path_is_there(self):
        for path in listed():
            self.assertTrue((ROOT / path).exists(), f"{path} is listed but isn't in the repository")

    def test_what_installing_needs_is_in_the_zip(self):
        """A person double-clicks Install.bat in the unzipped folder: it, install.py, the manifest, the package and the
        licence must all be in it; the tests and developer guides stay out."""
        paths = listed()
        for needed in ("Install.bat", "install.py", "plugin.json", "pyproject.toml", "src", "README.md", "SECURITY.md",
                       "LICENSE"):
            self.assertIn(needed, paths)
        for left_out in ("tests", "CLAUDE.md", "docs"):
            self.assertNotIn(left_out, paths)

    def test_the_version_is_the_same_everywhere_and_has_its_changelog(self):
        """The workflow releases a tag only when it is v + the version in all three places, and its notes are the
        CHANGELOG's section for it."""
        pyproject = re.search(r'^version = "(.+)"$', (ROOT / "pyproject.toml").read_text(encoding="utf-8"), re.M)[1]
        manifest = json.loads((ROOT / "plugin.json").read_text(encoding="utf-8"))
        self.assertEqual({pyproject, manifest["version"], outlook_reader_mcp.__version__}, {pyproject})
        self.assertRegex((ROOT / "CHANGELOG.md").read_text(encoding="utf-8"), rf"(?m)^## v{re.escape(pyproject)} ")


if __name__ == "__main__":
    unittest.main()
