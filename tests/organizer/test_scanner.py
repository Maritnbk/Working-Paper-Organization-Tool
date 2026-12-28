"""扫描与输出规划测试。"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from organizer.scanner import plan_target


class ScannerTests(unittest.TestCase):
    def _make_tree(self, root: Path) -> None:
        (root / "2 附件").mkdir(parents=True)
        (root / "10 其他").mkdir(parents=True)
        (root / "2 附件" / "b.xlsx").write_bytes(b"x")
        (root / "2 附件" / "a.png").write_bytes(b"x")
        (root / "2 附件" / "c.pdf").write_bytes(b"x")
        (root / "2 附件" / "d.docx").write_bytes(b"x")
        (root / "2 附件" / "e.txt").write_text("x", encoding="utf-8")
        (root / "2 附件" / "~$temp.xlsx").write_bytes(b"x")
        (root / "2 附件" / "old-已排版.xlsx").write_bytes(b"x")
        (root / "10 其他" / "z.xlsx").write_bytes(b"x")

    def test_plan_target_preserves_structure_and_names(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td) / "input"
            self._make_tree(root)
            reserved: set[Path] = set()
            output_root, tasks = plan_target(root, None, reserved)
            self.assertEqual(output_root, Path(td) / "input-已排版")
            by_name = {t.source.name: t for t in tasks}
            self.assertNotIn("~$temp.xlsx", by_name)
            self.assertNotIn("old-已排版.xlsx", by_name)
            self.assertEqual(by_name["e.txt"].kind, "skip")
            self.assertEqual(by_name["b.xlsx"].kind, "excel")
            self.assertEqual(by_name["b.xlsx"].output.name, "b-已排版.xlsx")
            self.assertEqual(by_name["a.png"].kind, "image")
            self.assertEqual(by_name["a.png"].output.name, "a-已排版.pdf")
            self.assertEqual(by_name["c.pdf"].kind, "pdf")
            self.assertEqual(by_name["c.pdf"].output.name, "c-已排版.pdf")
            self.assertEqual(by_name["d.docx"].kind, "word")
            self.assertEqual(by_name["d.docx"].output.name, "d.docx")
            self.assertEqual(by_name["b.xlsx"].output.parent.name, "2 附件")
            self.assertEqual(by_name["z.xlsx"].output.parent.name, "10 其他")
            # 自然排序：2 附件 在 10 其他 之前
            self.assertLess(
                next(i for i, t in enumerate(tasks) if t.rel_dir.name == "2 附件"),
                next(i for i, t in enumerate(tasks) if t.rel_dir.name == "10 其他"),
            )

    def test_output_dir_inside_input_is_skipped(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td) / "input"
            self._make_tree(root)
            out = root / "已排版"
            out.mkdir()
            (out / "should_skip.xlsx").write_bytes(b"x")
            reserved: set[Path] = set()
            output_root, tasks = plan_target(root, str(out), reserved)
            self.assertEqual(output_root, out)
            names = {t.source.name for t in tasks}
            self.assertNotIn("should_skip.xlsx", names)

    def test_single_file_target(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td) / "input"
            root.mkdir()
            f = root / "a.png"
            f.write_bytes(b"x")
            reserved: set[Path] = set()
            output_root, tasks = plan_target(f, None, reserved)
            self.assertEqual(output_root, Path(td) / "input-已排版")
            self.assertEqual(len(tasks), 1)
            self.assertEqual(tasks[0].rel_dir, Path("."))
            self.assertEqual(tasks[0].output.name, "a-已排版.pdf")


if __name__ == "__main__":
    unittest.main()
