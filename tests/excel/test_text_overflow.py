"""横向遮挡测试：文字比列宽、右邻又有内容时先拓列、再换行。"""

from __future__ import annotations

import unittest

from lxml import etree

from excel_formatter import rules, text_overflow
from excel_formatter.ooxml import qn

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

_STYLES = f"""<styleSheet xmlns="{_NS}">
  <fonts count="1"><font><sz val="9"/><name val="宋体"/></font></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="2">
    <xf fontId="0" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf fontId="0" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>"""


def _styles() -> etree._Element:
    return etree.fromstring(_STYLES.encode("utf-8"))


def _cell(ref: str, text: str = "", style: int = 0) -> str:
    if not text:
        return f'<c r="{ref}" s="{style}"/>'
    return (
        f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'
    )


def _sheet(rows: str, cols: str) -> etree._Element:
    body = f"""<worksheet xmlns="{_NS}">
  <sheetFormatPr defaultRowHeight="15"/>
  {cols}
  <sheetData>{rows}</sheetData>
</worksheet>"""
    return etree.fromstring(body.encode("utf-8"))


def _cols(width: float, first: int = 1, last: int = 10) -> str:
    return f'<cols><col min="{first}" max="{last}" width="{width}" customWidth="1"/></cols>'


def _width(root: etree._Element, column: int) -> float:
    for element in root.iter(qn("col")):
        if int(element.get("min")) <= column <= int(element.get("max")):
            return float(element.get("width"))
    return 8.43


class TextOverflowTests(unittest.TestCase):
    def test_widens_column_to_fit_text(self) -> None:
        root = _sheet(f'<row r="1">{_cell("B1", "客户名称")}{_cell("C1", "金额")}</row>', _cols(6.0))
        stats = text_overflow.fit_overflowing_text(root, [], _styles())
        self.assertEqual(stats.columns_widened, 1)
        # 「客户名称」占 8 个字符宽，加上 0.5 的内边距，列宽拓到 8.5。
        self.assertAlmostEqual(_width(root, 2), 8.5, places=2)
        self.assertEqual(stats.cells_wrapped, 0)

    def test_caps_width_and_wraps_remainder(self) -> None:
        long_text = "\\应收账款\\客户:" + "很长很长很长" * 8
        root = _sheet(f'<row r="1">{_cell("B1", long_text)}{_cell("C1", "1")}</row>', _cols(6.0))
        stats = text_overflow.fit_overflowing_text(root, [], _styles())
        self.assertEqual(stats.columns_widened, 1)
        self.assertLessEqual(_width(root, 2), rules.COLUMN_TEXT_WIDTH_CAP + 0.01)
        self.assertGreaterEqual(_width(root, 2), rules.COLUMN_TEXT_WIDTH_CAP - 0.01)
        self.assertEqual(stats.cells_wrapped, 1)
        cell = root.find(qn("sheetData")).find(qn("row")).find(qn("c"))
        self.assertNotEqual(cell.get("s"), "0")

    def test_leaves_overflow_into_empty_neighbour(self) -> None:
        root = _sheet(f'<row r="1">{_cell("B1", "客户名称很长很长")}{_cell("C1")}</row>', _cols(6.0))
        stats = text_overflow.fit_overflowing_text(root, [], _styles())
        self.assertEqual((stats.columns_widened, stats.cells_wrapped), (0, 0))
        self.assertEqual(_width(root, 2), 6.0)

    def test_widens_when_overflow_clipped_by_print_edge(self) -> None:
        root = _sheet(f'<row r="1">{_cell("B1", "客户名称很长很长")}{_cell("C1")}</row>', _cols(6.0))
        stats = text_overflow.fit_overflowing_text(root, [], _styles(), right_boundary=2)
        self.assertEqual(stats.columns_widened, 1)
        self.assertEqual(stats.cells_wrapped, 0)
        self.assertEqual(_width(root, 2), 16.5)

    def test_skips_wrapped_cells(self) -> None:
        root = _sheet(
            f'<row r="1">{_cell("B1", "客户", style=1)}{_cell("C1", "金额")}</row>', _cols(6.0)
        )
        stats = text_overflow.fit_overflowing_text(root, [], _styles())
        self.assertEqual((stats.columns_widened, stats.cells_wrapped), (0, 0))

    def test_skips_numeric_text(self) -> None:
        root = _sheet(
            f'<row r="1">{_cell("B1", "532006.80000000005")}{_cell("C1", "1")}</row>', _cols(6.0)
        )
        stats = text_overflow.fit_overflowing_text(root, [], _styles())
        self.assertEqual((stats.columns_widened, stats.cells_wrapped), (0, 0))

    def test_skips_hidden_column(self) -> None:
        rows = f'<row r="1">{_cell("B1", "客户名称很长很长")}{_cell("C1", "1")}</row>'
        cols = '<cols><col min="2" max="2" width="0" hidden="1" customWidth="1"/>' \
               '<col min="3" max="10" width="8" customWidth="1"/></cols>'
        root = _sheet(rows, cols)
        stats = text_overflow.fit_overflowing_text(root, [], _styles())
        self.assertEqual((stats.columns_widened, stats.cells_wrapped), (0, 0))

    def test_reuses_existing_wrap_style(self) -> None:
        styles = _styles()
        long_text = "很长的客户名称" * 8
        root = _sheet(
            f'<row r="1">{_cell("B1", long_text)}{_cell("C1", "1")}</row>', _cols(6.0)
        )
        text_overflow.fit_overflowing_text(root, [], styles)
        cell = root.find(qn("sheetData")).find(qn("row")).find(qn("c"))
        self.assertEqual(cell.get("s"), "1")
        self.assertEqual(styles.find(qn("cellXfs")).get("count"), "2")


if __name__ == "__main__":
    unittest.main()
