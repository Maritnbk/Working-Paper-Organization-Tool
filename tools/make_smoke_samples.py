#!/usr/bin/env python3
"""生成打包版冒烟测试样本（xlsx/xls/png/webp/pdf）。"""
from __future__ import annotations

import argparse
import zipfile
from pathlib import Path


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out", type=Path, help="输出目录")
    args = parser.parse_args()
    out = args.out
    out.mkdir(parents=True, exist_ok=True)

    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "审计底稿目录"
    sheet["A1"] = "科目"
    sheet["B1"] = "金额"
    sheet["A2"] = "货币资金"
    sheet["B2"] = 100
    hidden = workbook.create_sheet("隐藏表")
    hidden["A1"] = "隐藏"
    hidden.sheet_state = "hidden"
    workbook.save(out / "sample.xlsx")

    import xlwt

    book = xlwt.Workbook()
    old_sheet = book.add_sheet("旧版表")
    old_sheet.write(0, 0, "科目")
    old_sheet.write(0, 1, "金额")
    old_sheet.write(1, 0, "货币资金")
    old_sheet.write(1, 1, 100)
    book.save(str(out / "sample.xls"))

    from PIL import Image, ImageDraw

    image = Image.new("RGB", (1200, 800), (240, 244, 248))
    draw = ImageDraw.Draw(image)
    draw.rectangle((80, 80, 1120, 720), fill=(30, 90, 150))
    image.save(out / "sample.png")
    image.save(out / "sample.webp")

    import pymupdf

    document = pymupdf.open()
    page = document.new_page(width=842, height=595)
    page.insert_text((72, 72), "Stage 1 smoke test PDF", fontsize=20)
    document.save(out / "sample.pdf")
    document.close()

    with zipfile.ZipFile(out / "sample.docx", "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>",
        )
        archive.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/>'
            "</Relationships>",
        )
        archive.writestr(
            "word/document.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            "<w:body><w:p><w:r><w:t>Stage 1 smoke test Word</w:t></w:r></w:p></w:body>"
            "</w:document>",
        )

    print(f"samples written: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
