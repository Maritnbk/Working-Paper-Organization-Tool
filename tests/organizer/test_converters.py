"""转换器测试（图片/PDF/Excel）。"""

from __future__ import annotations

import stat
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook
from PIL import Image
import pymupdf

from organizer.config import A4_H, A4_W
from organizer.converters.excel import convert_excel_file
from organizer.converters.image import convert_image_file
from organizer.converters.pdf import PdfConfig, convert_pdf_file


class ConverterTests(unittest.TestCase):
    def test_image_landscape_rotated_to_a4_portrait(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            src = root / "landscape.png"
            Image.new("RGB", (600, 300), "white").save(src)
            dst = root / "out.pdf"
            convert_image_file(src, dst, PdfConfig(max_image_px=1000), rotate_landscape=True)
            doc = pymupdf.open(str(dst))
            try:
                self.assertEqual(doc.page_count, 1)
                page = doc[0]
                self.assertAlmostEqual(page.rect.width, A4_W, places=2)
                self.assertAlmostEqual(page.rect.height, A4_H, places=2)
                self.assertEqual(page.rotation, 0)
                self.assertEqual(len(page.get_images(full=True)), 1)
            finally:
                doc.close()
            self.assertEqual(stat.S_IMODE(dst.stat().st_mode), 0o644)

    def test_pdf_pages_placed_on_a4_and_text_preserved(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            src = root / "scan.pdf"
            doc = pymupdf.open()
            p1 = doc.new_page(width=595, height=842)
            p1.insert_text((72, 72), "Portrait page")
            p2 = doc.new_page(width=842, height=595)
            p2.insert_text((72, 72), "Landscape page")
            doc.save(str(src))
            doc.close()
            dst = root / "out.pdf"
            count = convert_pdf_file(src, dst, PdfConfig(), rotate_landscape=True)
            self.assertEqual(count, 2)
            out = pymupdf.open(str(dst))
            try:
                self.assertEqual(out.page_count, 2)
                for page in out:
                    self.assertAlmostEqual(page.rect.width, A4_W, places=2)
                    self.assertAlmostEqual(page.rect.height, A4_H, places=2)
                    self.assertEqual(page.rotation, 0)
                self.assertIn("Portrait page", out[0].get_text())
                self.assertIn("Landscape page", out[1].get_text())
            finally:
                out.close()

    def test_excel_converter_writes_xlsx(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            src = root / "book.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "数据"
            ws["A1"] = "标题"
            ws["A2"] = "内容"
            wb.save(src)
            wb.close()
            dst = root / "book-已排版.xlsx"
            result = convert_excel_file(src, dst)
            self.assertTrue(dst.is_file())
            self.assertEqual(result.sheet_count, 1)
            out = load_workbook(dst)
            try:
                self.assertEqual(out.sheetnames, ["数据"])
                self.assertEqual(out["数据"]["A1"].value, "标题")
            finally:
                out.close()

    def test_xls_extension_with_xlsx_content(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            src = root / "book.xls"
            wb = Workbook()
            wb.active["A1"] = "标题"
            wb.save(src)
            wb.close()
            dst = root / "book-已排版.xlsx"
            result = convert_excel_file(src, dst)
            self.assertTrue(dst.is_file())
            self.assertEqual(result.sheet_count, 1)
            out = load_workbook(dst)
            try:
                self.assertEqual(out.active["A1"].value, "标题")
            finally:
                out.close()


if __name__ == "__main__":
    unittest.main()
