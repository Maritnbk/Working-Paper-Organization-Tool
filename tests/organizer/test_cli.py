"""命令行入口测试。"""

from __future__ import annotations

import contextlib
import io
import tempfile
import unittest
from pathlib import Path

from PIL import Image

from organizer.cli import main


class CliTests(unittest.TestCase):
    def _run(self, argv):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = main(argv)
        return code, out.getvalue(), err.getvalue()

    def test_full_run(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td) / "input"
            sub = root / "2 附件"
            sub.mkdir(parents=True)
            Image.new("RGB", (200, 100), "white").save(sub / "pic.png")
            (sub / "note.docx").write_bytes(b"word")
            (sub / "skip.txt").write_text("x", encoding="utf-8")
            out = Path(td) / "out"
            code, stdout, stderr = self._run([str(root), "-o", str(out)])
            self.assertEqual(code, 0, stderr)
            self.assertTrue((out / "2 附件" / "pic-已排版.pdf").is_file())
            self.assertTrue((out / "2 附件" / "note.docx").is_file())
            self.assertFalse((out / "2 附件" / "skip.txt").exists())
            self.assertIn("图片 1 个", stdout)
            self.assertIn("Word 复制 1 个", stdout)
            self.assertIn("跳过 1 个", stdout)

    def test_dry_run_writes_nothing(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td) / "input"
            root.mkdir()
            Image.new("RGB", (100, 100), "white").save(root / "pic.png")
            out = Path(td) / "out"
            code, stdout, _ = self._run([str(root), "-o", str(out), "--dry-run"])
            self.assertEqual(code, 0)
            self.assertIn("计划处理 1 个文件", stdout)
            self.assertFalse(out.exists())

    def test_missing_target_returns_2(self):
        code, _, stderr = self._run(["/nonexistent/path/for/test"])
        self.assertEqual(code, 2)
        self.assertIn("目标不存在", stderr)


if __name__ == "__main__":
    unittest.main()
