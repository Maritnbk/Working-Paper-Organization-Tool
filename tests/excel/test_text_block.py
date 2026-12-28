"""说明块排版测试：合并区里的长文本不再被行高遮住。"""

from __future__ import annotations

import unittest

from lxml import etree

from excel_formatter import row_height, text_block
from excel_formatter.ooxml import qn

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

_STYLES = f"""<styleSheet xmlns="{_NS}">
  <fonts count="1"><font><sz val="9"/><name val="宋体"/></font></fonts>
  <fills count="1"><fill/></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf fontId="0" applyAlignment="1">
    <alignment vertical="top" wrapText="1"/>
  </xf></cellXfs>
</styleSheet>"""


def _styles() -> etree._Element:
    return etree.fromstring(_STYLES.encode("utf-8"))


def _long_text(segments: int, length: int = 50) -> str:
    return "\n".join(("贷：" + "x" * (length - 2)) for _ in range(segments))


def _cell(ref: str, text: str, style: int = 0) -> str:
    return (
        f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'
    )


def _sheet(rows: str, merges: str = "", cols: str = "") -> etree._Element:
    body = f"""<worksheet xmlns="{_NS}">
  <sheetFormatPr defaultRowHeight="15"/>
  {cols}
  <sheetData>{rows}</sheetData>
  {merges}
</worksheet>"""
    return etree.fromstring(body.encode("utf-8"))


def _cols(width: float, first: int = 2, last: int = 26) -> str:
    return (
        f'<cols><col min="{first}" max="{last}" width="{width}" customWidth="1"/></cols>'
    )


def _heights(root: etree._Element) -> dict[int, float]:
    result: dict[int, float] = {}
    previous = 0
    for row in root.iter(qn("row")):
        previous = int(row.get("r") or previous + 1)
        result[previous] = float(row.get("ht") or 15)
    return result


class ExistingMergeTests(unittest.TestCase):
    """4104 审定表 B26:Z30 的形态：合并区早已存在，只是太矮。"""

    def setUp(self) -> None:
        rows = "".join(
            f'<row r="{index}" ht="15" customHeight="1">'
            + (_cell(f"B{index}", _long_text(12 if index == 26 else 0)) if index == 26 else "")
            + "</row>"
            for index in range(26, 31)
        )
        self.root = _sheet(
            rows,
            '<mergeCells count="1"><mergeCell ref="B26:Z30"/></mergeCells>',
            _cols(8.43),
        )

    def test_raises_height_without_touching_merge(self) -> None:
        before = _heights(self.root)
        stats = text_block.fit_text_blocks(self.root, [], _styles())

        self.assertEqual(stats.blocks_adjusted, 1)
        after = _heights(self.root)
        for index in range(26, 31):
            self.assertGreaterEqual(after[index], before[index], f"第 {index} 行被压低了")

        merge_cells = self.root.find(qn("mergeCells"))
        self.assertEqual(len(merge_cells.findall(qn("mergeCell"))), 1)
        self.assertEqual(merge_cells.find(qn("mergeCell")).get("ref"), "B26:Z30")

    def test_total_height_covers_the_text(self) -> None:
        text_block.fit_text_blocks(self.root, [], _styles())
        after = _heights(self.root)
        total = sum(after[index] for index in range(26, 31))

        widths = row_height._read_column_widths(self.root, 8.43)
        available = text_block._merged_width(2, 26, widths, 8.43)
        needed = row_height._count_lines(_long_text(12), available - 0.5) * 9 * 1.35

        self.assertGreaterEqual(total + 1.0, needed)

    def test_already_tall_block_is_left_alone(self) -> None:
        for row in self.root.iter(qn("row")):
            row.set("ht", "200")
        stats = text_block.fit_text_blocks(self.root, [], _styles())
        self.assertEqual(stats.blocks_adjusted, 0)


class UnmergedTextTests(unittest.TestCase):
    """未合并的窄列：先合并到右侧、必要时向下扩展。"""

    def test_creates_merge_and_grows(self) -> None:
        rows = "".join(
            f'<row r="{index}" ht="15">'
            + (_cell(f"B{index}", _long_text(60)) if index == 5 else "")
            + "</row>"
            for index in range(5, 13)
        )
        root = _sheet(rows, "", _cols(8.43))

        stats = text_block.fit_text_blocks(root, [], _styles())

        self.assertEqual(stats.blocks_adjusted, 1)
        merge_cells = root.find(qn("mergeCells"))
        self.assertIsNotNone(merge_cells)
        self.assertEqual(merge_cells.get("count"), "1")
        self.assertEqual(merge_cells.find(qn("mergeCell")).get("ref"), "B5:Z6")
        heights = _heights(root)
        self.assertLessEqual(heights[5], 409)
        self.assertGreater(sum(heights[index] for index in (5, 6)), 600)

    def test_single_column_without_merge_is_skipped(self) -> None:
        rows = f'<row r="5" ht="15">{_cell("B5", _long_text(40))}</row>'
        root = _sheet(rows, "", _cols(40, 2, 2))

        stats = text_block.fit_text_blocks(root, [], _styles())

        self.assertEqual(stats.blocks_adjusted, 0)
        self.assertIsNone(root.find(qn("mergeCells")))

    def test_without_wrap_is_skipped(self) -> None:
        styles = _styles()
        cell_xfs = styles.find(qn("cellXfs"))
        cell_xfs.find(qn("xf")).remove(cell_xfs.find(qn("xf")).find(qn("alignment")))
        rows = "".join(
            f'<row r="{index}" ht="15">'
            + (_cell(f"B{index}", _long_text(20)) if index == 5 else "")
            + "</row>"
            for index in range(5, 9)
        )
        root = _sheet(rows, "", _cols(8.43))

        self.assertEqual(text_block.fit_text_blocks(root, [], styles).blocks_adjusted, 0)

    def test_short_text_is_skipped(self) -> None:
        rows = "".join(
            f'<row r="{index}" ht="15">'
            + (_cell(f"B{index}", "贷：应收账款") if index == 5 else "")
            + "</row>"
            for index in range(5, 9)
        )
        root = _sheet(rows, "", _cols(8.43))
        self.assertEqual(text_block.fit_text_blocks(root, [], _styles()).blocks_adjusted, 0)

    def test_does_not_swallow_rows_with_content(self) -> None:
        rows = "".join(
            f'<row r="{index}" ht="15">'
            + (_cell(f"B{index}", _long_text(60) if index == 5 else "下一条记录"))
            + "</row>"
            for index in range(5, 9)
        )
        root = _sheet(rows, "", _cols(8.43))

        text_block.fit_text_blocks(root, [], _styles())

        # 第 6 行有内容，不能被并入 B5 的合并区；容量不足时整块跳过。
        self.assertIsNone(root.find(qn("mergeCells")))
        self.assertEqual(_heights(root)[5], 15)


if __name__ == "__main__":  # pragma: no cover
    unittest.main()
