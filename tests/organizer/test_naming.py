"""命名与自然排序测试。"""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from organizer.naming import is_output_name, natural_key, unique_output_path


class NamingTests(unittest.TestCase):
    def test_natural_key_orders_numbers(self):
        names = ["10 其他", "2 附件", "1 主表", "a10", "a2"]
        self.assertEqual(
            sorted(names, key=natural_key),
            ["1 主表", "2 附件", "10 其他", "a2", "a10"],
        )

    def test_is_output_name(self):
        self.assertTrue(is_output_name("客户-已排版.xlsx"))
        self.assertTrue(is_output_name("客户-已排版_2.pdf"))
        self.assertFalse(is_output_name("客户.xlsx"))
        self.assertFalse(is_output_name("已排版.xlsx"))

    def test_unique_output_path_avoids_reserved_and_existing(self):
        with tempfile.TemporaryDirectory() as td:
            out = Path(td)
            (out / "a.pdf").write_bytes(b"x")
            reserved: set[Path] = set()
            p1 = unique_output_path(out, "a", ".pdf", reserved)
            p2 = unique_output_path(out, "a", ".pdf", reserved)
            self.assertEqual(p1.name, "a_2.pdf")
            self.assertEqual(p2.name, "a_3.pdf")
            self.assertIn(p1, reserved)
            self.assertIn(p2, reserved)


if __name__ == "__main__":
    unittest.main()
