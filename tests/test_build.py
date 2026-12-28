"""构建链冒烟测试。"""

from __future__ import annotations

import ast
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TOOLS_DIR = ROOT / "tools"
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import build_single_file  # noqa: E402
import merge_excel  # noqa: E402
import merge_organizer  # noqa: E402


class BuildTests(unittest.TestCase):
    def test_sections_build_without_collision(self):
        excel, _ = merge_excel.build_section()
        organizer, organizer_defs = merge_organizer.build_section()
        collisions = build_single_file._top_level_defs(excel) & organizer_defs
        self.assertEqual(collisions, set())
        self.assertIn("main", organizer_defs)
        self.assertIn("format_file", build_single_file._top_level_defs(excel))

    def test_single_file_is_valid_python(self):
        path = ROOT / "底稿资料整理.py"
        tree = ast.parse(path.read_text(encoding="utf-8"))
        names = build_single_file._top_level_defs(path.read_text(encoding="utf-8"))
        self.assertIn("main", names)
        self.assertTrue(tree.body)


if __name__ == "__main__":
    unittest.main()
