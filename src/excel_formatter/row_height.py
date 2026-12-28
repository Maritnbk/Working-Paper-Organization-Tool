"""按换行后的实际行数自动调高行高，避免文字被上下截断。

Excel 只在行的 customHeight 为假时才自动适应内容高度；底稿里大量行被固定成
14.25，一旦单元格开了 wrapText 且文字超出一行，就会像 4103「检查情况表」
G13 那样被相邻行遮住。参考项目不处理行高，这里补上。

只增不减：已足够高的行一律不动，保证不会压缩原有版面。
"""

from __future__ import annotations

import math
from typing import Dict, List, Optional, Sequence, Set, Tuple

from lxml import etree

from . import ooxml
from .ooxml import qn

DEFAULT_COLUMN_WIDTH = 8.43
DEFAULT_ROW_HEIGHT = 14.25
MAX_ROW_HEIGHT = 409.0

# 单行文字高度相对字号的倍数。Excel 对 11pt 的默认行高是 14.25，比值约 1.30；
# 取 1.35 留一点余量，宁可略松也不要再被遮。
_LINE_HEIGHT_RATIO = 1.35

# 列宽换算成可用字符数时扣掉的边距，Excel 实际可写宽度略小于 width。
_CELL_PADDING = 0.5

# 判定"已经够高"的容差，避免浮点误差导致的反复微调。
_HEIGHT_TOLERANCE = 0.5

_TRUE_VALUES = frozenset({"1", "true", "on", "yes"})


class RowHeightStats:
    """行高调整的统计结果。"""

    __slots__ = ("rows_raised", "cells_measured")

    def __init__(self, rows_raised: int = 0, cells_measured: int = 0) -> None:
        self.rows_raised = rows_raised
        self.cells_measured = cells_measured


def _is_wide(code_point: int) -> bool:
    """全角字符按两个字符宽度计。"""
    return (
        0x2E80 <= code_point <= 0xA4CF
        or 0xAC00 <= code_point <= 0xD7AF
        or 0xF900 <= code_point <= 0xFAFF
        or 0xFF01 <= code_point <= 0xFF60
        or 0xFFE0 <= code_point <= 0xFFE6
        or 0x20000 <= code_point <= 0x323AF
    )


def display_width(text: str) -> float:
    """文本占用的字符宽度，全角算 2。"""
    total = 0.0
    for character in text:
        total += 2.0 if _is_wide(ord(character)) else 1.0
    return total


def _float_or_none(value: Optional[str]) -> Optional[float]:
    if value is None or value == "":
        return None
    try:
        return float(value)
    except ValueError:
        return None


def _int_or_none(value: Optional[str]) -> Optional[int]:
    if value is None or value == "":
        return None
    try:
        return int(value)
    except ValueError:
        return None


# ---------------------------------------------------------------- 列宽与字号
def _read_column_widths(worksheet_root: etree._Element, default_width: float) -> Dict[int, float]:
    """展开 cols 定义，返回列号 -> 字符宽度（隐藏列为 0）。"""
    widths: Dict[int, float] = {}
    cols = worksheet_root.find(qn("cols"))
    if cols is None:
        return widths

    for col in cols.findall(qn("col")):
        minimum = _int_or_none(col.get("min"))
        maximum = _int_or_none(col.get("max"))
        if minimum is None or maximum is None:
            continue

        if ooxml.is_true_attribute(col, "hidden"):
            width = 0.0
        else:
            declared = _float_or_none(col.get("width"))
            width = declared if declared is not None and declared > 0 else default_width

        for column in range(max(minimum, 1), min(maximum, 16384) + 1):
            widths[column] = width

    return widths


def _read_default_column_width(worksheet_root: etree._Element) -> float:
    sheet_format = worksheet_root.find(qn("sheetFormatPr"))
    if sheet_format is not None:
        declared = _float_or_none(sheet_format.get("defaultColWidth"))
        if declared is not None and declared > 0:
            return declared
    return DEFAULT_COLUMN_WIDTH


def _read_default_row_height(worksheet_root: etree._Element) -> float:
    sheet_format = worksheet_root.find(qn("sheetFormatPr"))
    if sheet_format is not None:
        declared = _float_or_none(sheet_format.get("defaultRowHeight"))
        if declared is not None and declared > 0:
            return declared
    return DEFAULT_ROW_HEIGHT


def _read_font_sizes(styles_root: Optional[etree._Element]) -> Tuple[List[float], List[int]]:
    """返回 (字号表, cellXfs 的 fontId 表)。样式缺失时按 11pt 兜底。"""
    sizes: List[float] = []
    font_ids: List[int] = []
    if styles_root is None:
        return sizes, font_ids

    fonts = styles_root.find(qn("fonts"))
    if fonts is not None:
        for font in fonts.findall(qn("font")):
            size_element = font.find(qn("sz"))
            value = _float_or_none(size_element.get("val")) if size_element is not None else None
            sizes.append(value if value is not None and value > 0 else 11.0)

    cell_xfs = styles_root.find(qn("cellXfs"))
    if cell_xfs is not None:
        for xf in cell_xfs.findall(qn("xf")):
            font_ids.append(_int_or_none(xf.get("fontId")) or 0)

    return sizes, font_ids


def _cell_font_size(
    cell: etree._Element, font_sizes: Sequence[float], font_ids: Sequence[int]
) -> float:
    style_index = _int_or_none(cell.get("s")) or 0
    if 0 <= style_index < len(font_ids):
        font_id = font_ids[style_index]
        if 0 <= font_id < len(font_sizes):
            return font_sizes[font_id]
    return 11.0


# ---------------------------------------------------------------- 文本与换行
def _cell_text(cell: etree._Element, shared_strings: Sequence[str]) -> str:
    inline = cell.find(qn("is"))
    if inline is not None:
        return ooxml.read_rich_text(inline)

    value_element = cell.find(qn("v"))
    if value_element is None or value_element.text is None:
        return ""

    if cell.get("t") == "s":
        index = _int_or_none(value_element.text)
        if index is None or not (0 <= index < len(shared_strings)):
            return ""
        return shared_strings[index]

    return value_element.text


def _has_wrap(cell: etree._Element, styles_root: Optional[etree._Element]) -> bool:
    """单元格是否开启自动换行。"""
    if styles_root is None:
        return False

    cell_xfs = styles_root.find(qn("cellXfs"))
    if cell_xfs is None:
        return False

    style_index = _int_or_none(cell.get("s")) or 0
    entries = cell_xfs.findall(qn("xf"))
    if not (0 <= style_index < len(entries)):
        return False

    alignment = entries[style_index].find(qn("alignment"))
    if alignment is None:
        return False
    return (alignment.get("wrapText") or "").strip().lower() in _TRUE_VALUES


def _count_lines(text: str, width_in_characters: float) -> int:
    """估算文本在给定列宽下占用的行数。

    尊重文本里已有的换行符，逐段计算。
    """
    usable = max(1.0, width_in_characters - _CELL_PADDING)
    lines = 0
    for segment in text.split("\n"):
        if not segment:
            lines += 1
            continue
        lines += max(1, int(math.ceil(display_width(segment) / usable)))
    return max(1, lines)


# ---------------------------------------------------------------- 合并区
def _read_merges(worksheet_root: etree._Element) -> Tuple[Dict[Tuple[int, int], Tuple[int, int]], Set[Tuple[int, int]]]:
    """返回 (锚点 -> (末行,末列), 被合并覆盖的非锚点集合)。"""
    anchors: Dict[Tuple[int, int], Tuple[int, int]] = {}
    covered: Set[Tuple[int, int]] = set()

    merge_cells = worksheet_root.find(qn("mergeCells"))
    if merge_cells is None:
        return anchors, covered

    for merge in merge_cells.findall(qn("mergeCell")):
        reference = merge.get("ref")
        if not reference:
            continue
        try:
            first_row, first_column, last_row, last_column = ooxml.parse_range_reference(reference)
        except (ValueError, IndexError):
            continue

        anchors[(first_row, first_column)] = (last_row, last_column)
        for row in range(first_row, last_row + 1):
            for column in range(first_column, last_column + 1):
                if (row, column) != (first_row, first_column):
                    covered.add((row, column))

    return anchors, covered


# ---------------------------------------------------------------- 主流程
def autofit_rows(
    worksheet_root: etree._Element,
    shared_strings: Sequence[str],
    styles_root: Optional[etree._Element],
) -> RowHeightStats:
    """把被换行文字撑破的行调高，返回统计结果。"""
    default_width = _read_default_column_width(worksheet_root)
    default_height = _read_default_row_height(worksheet_root)
    column_widths = _read_column_widths(worksheet_root, default_width)
    font_sizes, font_ids = _read_font_sizes(styles_root)
    anchors, covered = _read_merges(worksheet_root)

    rows: List[etree._Element] = []
    heights: Dict[int, float] = {}
    index = 0
    for row in ooxml.enumerate_analysis_rows(worksheet_root):
        index = ooxml.resolve_row_index(row, index)
        declared = _float_or_none(row.get("ht"))
        heights[index] = declared if declared is not None else default_height
        rows.append(row)

    if not rows:
        return RowHeightStats()

    # 每行需要的高度：取该行所有换行单元格里的最大值。
    required: Dict[int, float] = {}
    measured = 0
    index = 0
    for row in rows:
        index = ooxml.resolve_row_index(row, index)
        if ooxml.is_true_attribute(row, "hidden"):
            continue

        column = 0
        for cell in ooxml.enumerate_analysis_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            if (index, column) in covered:
                continue  # 合并区由锚点统一处理
            if not _has_wrap(cell, styles_root):
                continue

            text = _cell_text(cell, shared_strings)
            if not text:
                continue

            measured += 1
            last_row, last_column = anchors.get((index, column), (index, column))

            width = 0.0
            for current in range(column, last_column + 1):
                width += column_widths.get(current, default_width)
            if width <= 0:
                continue  # 整段隐藏，无需撑高

            lines = _count_lines(text, width)
            line_height = _cell_font_size(cell, font_sizes, font_ids) * _LINE_HEIGHT_RATIO
            needed = lines * line_height

            if last_row > index:
                # 纵向合并：可用高度是多行之和，只补差额。
                available = sum(heights.get(r, default_height) for r in range(index, last_row + 1))
                if needed <= available + _HEIGHT_TOLERANCE:
                    continue
                deficit = needed - available
                target = heights.get(index, default_height) + deficit
            else:
                target = needed

            if target > MAX_ROW_HEIGHT + _HEIGHT_TOLERANCE:
                # 超过 Excel 单行高度上限，调高也无法让文字完整显示——多半是
                # 跨多行的批注/分录说明块（如审定表 B26 近三千字）。这类区域
                # 本就按"溢出"设计，硬撑到上限只会把后续内容挤下去、破坏分页，
                # 因此宁可不改，保持原件版面。
                continue

            required[index] = max(required.get(index, 0.0), target)

    raised = 0
    index = 0
    for row in rows:
        index = ooxml.resolve_row_index(row, index)
        needed = required.get(index)
        if needed is None:
            continue

        current = heights.get(index, default_height)
        if needed <= current + _HEIGHT_TOLERANCE:
            continue

        target = min(MAX_ROW_HEIGHT, needed)
        if target <= current + _HEIGHT_TOLERANCE:
            continue

        row.set("ht", _format_height(target))
        row.set("customHeight", "1")
        heights[index] = target
        raised += 1

    return RowHeightStats(raised, measured)


def _format_height(height: float) -> str:
    text = "%.2f" % height
    return text.rstrip("0").rstrip(".") if "." in text else text
