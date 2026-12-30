#!/usr/bin/env python3
"""检查打包版冒烟测试输出（xlsx 内容与隐藏表、PDF 页面尺寸/图片数）。"""
from __future__ import annotations

import argparse
from pathlib import Path


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    output = args.output

    from openpyxl import load_workbook

    print("--- xlsx ---")
    for path in sorted(output.glob("*.xlsx")):
        workbook = load_workbook(path)
        sheets = []
        for sheet in workbook.worksheets:
            sheets.append(
                (
                    sheet.title,
                    sheet.sheet_state,
                    sheet["A1"].value,
                    sheet["B1"].value,
                    sheet["A2"].value,
                    sheet["B2"].value,
                )
            )
        print(path.name, sheets)

    import pymupdf

    print("--- pdf ---")
    for path in sorted(output.glob("*.pdf")):
        document = pymupdf.open(path)
        page = document[0]
        print(
            path.name,
            "pages",
            document.page_count,
            "size",
            tuple(round(value, 1) for value in page.rect),
            "images",
            len(page.get_images(full=True)),
        )
        document.close()

    import zipfile

    print("--- word ---")
    for path in sorted(output.glob("*.docx")):
        print(path.name, "size", path.stat().st_size, "zip", zipfile.is_zipfile(path))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
