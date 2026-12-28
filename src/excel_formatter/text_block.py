"""把「一格塞进几十行文字」的说明块铺开成合适大小的区域。

审定表这类底稿常在 B 列（宽约 9.9 个字符）的一格里塞进几十行说明文字，
同一行右侧几十列全是空白。常见两种形态：

* 格子已经合并成 ``B26:Z30`` 这种大块，但每行仍是默认 15pt，五行的总高
  只有 75pt，而文字要 800pt——于是被行线切成几截，看上去就是「没显示全」；
* 格子没合并，只有 B 列那点宽度，右侧空间全浪费。

``row_height.autofit_rows`` 只能把单行增高到 409pt，遇到上面两种情况都会
放弃（差额远超上限），所以单独在这里处理：

1. 若格子已是跨行合并的锚点，就在这个合并区里按行数均分高度，每行不超过
   409pt——合并区本来就是预留的版面，不会挤动其他内容；
2. 若格子没合并，先横向铺到本行表格右边框（该行 ``spans`` 的末列），宽度
   够用后换行数下降；仍超过 409pt 时，再向下吃掉紧邻的空行合并。

只处理「独占整行、列很窄、换行很多」的格子。审计程序表那种一行里本来
就有多个单元格的正文行不动——那些 ``autofit_rows`` 已按合并宽度算过行高。
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Set, Tuple

from lxml import etree

from . import ooxml
from .ooxml import qn
from .row_height import (
    _LINE_HEIGHT_RATIO,
    _cell_font_size,
    _count_lines,
    _format_height,
    _float_or_none,
    _has_wrap,
    _read_column_widths,
    _read_default_column_width,
    _read_default_row_height,
    _read_font_sizes,
    _read_merges,
    MAX_ROW_HEIGHT,
    display_width,
)

# 少于这么多行就不算「说明块」，交给常规行高逻辑。
MIN_LINE_COUNT = 5
# 合并区最多铺到第几列，防止 spans 异常时横跨上万列。
MAX_MERGE_COLUMN = 255

_HEIGHT_TOLERANCE = 0.5


@dataclass
class TextBlockStats:
    """说明块调整统计。"""

    __slots__ = ("blocks_adjusted", "rows_used")

    blocks_adjusted: int
    rows_used: int


@dataclass
class _RowInfo:
    __slots__ = ("index", "element", "height", "hidden", "has_text")

    index: int
    element: etree._Element
    height: float
    hidden: bool
    has_text: bool


def _letters(reference: str) -> str:
    letters = []
    for char in reference:
        if char.isalpha():
            letters.append(char)
        else:
            break
    return "".join(letters)


def _cell_text(cell: etree._Element, shared_strings: Sequence[str]) -> str:
    kind = cell.get("t")
    if kind == "s":
        value = cell.find(qn("v"))
        if value is None or value.text is None:
            return ""
        try:
            index = int(value.text)
        except ValueError:
            return ""
        return shared_strings[index] if 0 <= index < len(shared_strings) else ""
    if kind == "inlineStr":
        node = cell.find(qn("is"))
        return ooxml.read_rich_text(node) if node is not None else ""
    value = cell.find(qn("v"))
    return (value.text or "") if value is not None else ""


def _row_span_end(row: etree._Element) -> Optional[int]:
    """读取 ``spans="1:26"`` 的末列，失败返回 None。"""
    spans = row.get("spans")
    if not spans or ":" not in spans:
        return None
    try:
        _, end = spans.split(":", 1)
        value = int(end)
    except (TypeError, ValueError):
        return None
    if value <= 0:
        return None
    return min(value, MAX_MERGE_COLUMN)


def _row_has_text(row: etree._Element, shared_strings: Sequence[str]) -> bool:
    for cell in ooxml.enumerate_analysis_cells(row):
        if _cell_text(cell, shared_strings).strip():
            return True
    return False


def _merged_width(
    column: int, last_column: int, column_widths: Dict[int, float], default_width: float
) -> float:
    return sum(
        column_widths.get(index, default_width)
        for index in range(column, last_column + 1)
    )


def _max_line_width(text: str) -> float:
    return max((display_width(line) for line in text.split("\n")), default=0.0)


def _append_merge(worksheet_root: etree._Element, ref: str) -> None:
    node = worksheet_root.find(qn("mergeCells"))
    if node is None:
        node = etree.SubElement(worksheet_root, qn("mergeCells"))
    existing = {
        child.get("ref") for child in node.findall(qn("mergeCell")) if child.get("ref")
    }
    if ref in existing:
        return
    element = etree.SubElement(node, qn("mergeCell"))
    element.set("ref", ref)
    node.set("count", str(len(node.findall(qn("mergeCell")))))


def _drop_cell(row: etree._Element, column: int) -> None:
    """删掉合并区里除锚点外的空单元格，避免 Excel 打开时报错。"""
    for cell in list(ooxml.enumerate_analysis_cells(row)):
        reference = cell.get("r")
        if not reference:
            continue
        if ooxml.column_name_to_index(_letters(reference)) == column:
            row.remove(cell)
            return


def _overlaps_merge(
    anchors: Dict[Tuple[int, int], Tuple[int, int]],
    first_row: int,
    last_row: int,
    first_column: int,
    last_column: int,
) -> bool:
    for anchor_row in range(first_row, last_row + 1):
        for anchor_column in range(first_column, last_column + 1):
            if (anchor_row, anchor_column) in anchors:
                return True
    return False


def fit_text_blocks(
    worksheet_root: etree._Element,
    shared_strings: Sequence[str],
    styles_root: Optional[etree._Element] = None,
) -> TextBlockStats:
    default_width = _read_default_column_width(worksheet_root)
    default_width = default_width if 0 < default_width <= 255.0 else 8.43
    default_height = _read_default_row_height(worksheet_root)
    column_widths = _read_column_widths(worksheet_root, default_width)
    anchors, covered = _read_merges(worksheet_root)
    sizes, font_ids = _read_font_sizes(styles_root) if styles_root is not None else ([], [])

    rows: List[_RowInfo] = []
    lookup: Dict[int, _RowInfo] = {}
    previous_row = 0
    for row in ooxml.enumerate_analysis_rows(worksheet_root):
        previous_row = ooxml.resolve_row_index(row, previous_row)
        height = _float_or_none(row.get("ht"))
        if height is None or not ooxml.is_true_attribute(row, "customHeight"):
            height = default_height
        info = _RowInfo(
            index=previous_row,
            element=row,
            height=height,
            hidden=ooxml.is_true_attribute(row, "hidden"),
            has_text=_row_has_text(row, shared_strings),
        )
        rows.append(info)
        lookup[previous_row] = info

    adjusted = 0
    used_rows = 0
    # 有些写入器不写 spans，退而用整张表最靠右的列（含 cols 定义）当表格宽度。
    sheet_last_column = max(column_widths) if column_widths else 0
    for info in rows:
        for cell in ooxml.enumerate_analysis_cells(info.element):
            reference = cell.get("r")
            if reference:
                sheet_last_column = max(
                    sheet_last_column, ooxml.column_name_to_index(_letters(reference))
                )
    sheet_last_column = min(sheet_last_column, MAX_MERGE_COLUMN)
    # 自下而上处理，向下吃空行时不会波及尚未分析的块。
    for info in reversed(rows):
        if info.hidden:
            continue
        cells = [
            cell
            for cell in ooxml.enumerate_analysis_cells(info.element)
            if _cell_text(cell, shared_strings).strip()
        ]
        if len(cells) != 1:
            continue
        cell = cells[0]
        reference = cell.get("r")
        if not reference:
            continue
        text = _cell_text(cell, shared_strings)
        if text.count("\n") + 1 < MIN_LINE_COUNT:
            continue
        column = ooxml.column_name_to_index(_letters(reference))
        if not _has_wrap(cell, styles_root):
            continue

        anchor = anchors.get((info.index, column))
        if anchor is not None:
            # 已是跨行合并的锚点：只在既有合并区里重新分配高度。
            last_row, last_column = anchor
            if (info.index, column) in covered:
                continue
            if _merged_width(column, last_column, column_widths, default_width) <= 0:
                continue
        else:
            if (info.index, column) in covered:
                continue
            last_row = info.index
            span_end = _row_span_end(info.element) or sheet_last_column or column
            last_column = max(span_end, column)
            if last_column == column:
                continue
            if _overlaps_merge(anchors, info.index, info.index, column, last_column):
                continue

        width = _merged_width(column, last_column, column_widths, default_width)
        if width <= 0:
            continue
        font_size = _cell_font_size(cell, sizes, font_ids)
        line_height = font_size * _LINE_HEIGHT_RATIO
        usable_width = max(width - 0.5, 1.0)
        lines = _count_lines(text, usable_width)
        needed = lines * line_height

        target_rows = [lookup.get(index) for index in range(info.index, last_row + 1)]
        if any(target is None for target in target_rows):
            continue
        current = sum(target.height for target in target_rows)
        if needed <= current + _HEIGHT_TOLERANCE:
            continue

        if anchor is not None:
            row_count = last_row - info.index + 1
        else:
            # 需要几行才放得下：最少行数均分，每行不超过 Excel 上限。
            row_count = max(1, int(math.ceil(needed / MAX_ROW_HEIGHT)))
            available = 0
            for offset in range(1, row_count):
                following = lookup.get(info.index + offset)
                if following is None or following.hidden or following.has_text:
                    break
                if _overlaps_merge(
                    anchors, following.index, following.index, column, last_column
                ):
                    break
                available += 1
            row_count = min(row_count, 1 + available)
            last_row = info.index + row_count - 1
            target_rows = [lookup[index] for index in range(info.index, last_row + 1)]

        # 只增不减：把差额补到还有余量的行上，绝不压低原作者调过的行高。
        deficit = needed - current
        capacity = sum(
            max(0.0, MAX_ROW_HEIGHT - target.height) for target in target_rows
        )
        if deficit > capacity + _HEIGHT_TOLERANCE:
            # 行数不够（例如合并区只有两三行却要塞上千 pt），无解，保持原样。
            continue

        if anchor is None:
            ref = "%s%d:%s%d" % (
                ooxml.index_to_column_name(column),
                info.index,
                ooxml.index_to_column_name(last_column),
                last_row,
            )
            _append_merge(worksheet_root, ref)
            for offset in range(1, row_count):
                _drop_cell(lookup[info.index + offset].element, column)

        for target in target_rows:
            if deficit <= _HEIGHT_TOLERANCE:
                break
            cap = MAX_ROW_HEIGHT - target.height
            if cap <= 0:
                continue
            add = min(cap, deficit)
            target.height += add
            deficit -= add
            target.element.set("ht", _format_height(target.height))
            target.element.set("customHeight", "1")
        # 未改动的行也可能需要打上 customHeight，保证 Excel 不按默认值重算。
        for target in target_rows:
            if target.element.get("customHeight") != "1":
                target.element.set("ht", _format_height(target.height))
                target.element.set("customHeight", "1")

        adjusted += 1
        used_rows += row_count

    return TextBlockStats(blocks_adjusted=adjusted, rows_used=used_rows)
