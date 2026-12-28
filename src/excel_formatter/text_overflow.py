"""处理「文字比列宽、右邻单元格又有内容」造成的横向遮挡。

Excel 的规则是：单元格不开自动换行时，文字可以向右溢出，但只要右邻单元格里有内容就会被截断。
底稿里经常出现「列被手工压窄 + 右邻是数据列」的组合，表现为客户名称、摘要之类被切成半截。

处理策略（折中，兼顾表宽和表高）：

1. 只针对会被截断的单元格（右邻有内容），先按内容把列拓宽；
2. 但列宽最多拓到 ``rules.COLUMN_TEXT_WIDTH_CAP`` 个字符，避免一个超长名称把整张表撑宽；
3. 拓到上限还放不下的，再给该单元格打开自动换行，交给 ``row_height.autofit_rows`` 加高行。

另外，当单元格位于打印区域右边界、右邻为空时，文字溢到打印区域外同样会被截断，
因此把打印区域右边界也视为遮挡边界（由调用方传入 ``right_boundary``）。
"""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Set

from lxml import etree

from . import layout, ooxml, rules
from .ooxml import qn
from .row_height import (
    _CELL_PADDING,
    _cell_text,
    _float_or_none,
    _has_wrap,
    _int_or_none,
    _read_column_widths,
    _read_default_column_width,
    _read_merges,
    display_width,
)

# 列宽最多拓到多少字符。超过这个宽度，表会明显变宽、A4 缩放变小，
# 不如留给自动换行。
_WIDEN_CAP = rules.COLUMN_TEXT_WIDTH_CAP

_WIDTH_TOLERANCE = 0.5

# 纯数字（含千分位、小数点、科学计数、百分号）不算"文字遮挡"：
# 这类内容属于数字格式的范畴，由 number_format 的列宽保护处理，不该为一行
# 未格式化的原始浮点串把整列撑宽。
_NUMERIC_TEXT = re.compile(r"^[-+]?[\d,]+(?:\.\d+)?(?:[eE][-+]?\d+)?%?$")


def _is_numeric_text(text: str) -> bool:
    return bool(_NUMERIC_TEXT.match(text.replace(" ", "")))


@dataclass
class OverflowStats:
    """统计结果，便于日志与测试断言。"""

    __slots__ = ("columns_widened", "cells_wrapped")

    columns_widened: int
    cells_wrapped: int


def _content_columns(row: etree._Element, shared_strings: Sequence[str]) -> Set[int]:
    """返回该行里「有文字」的列号，用来判断右邻是否占位。"""
    columns: Set[int] = set()
    position = 0
    for cell in ooxml.enumerate_analysis_cells(row):
        position = ooxml.resolve_column_index(cell, position)
        if _cell_text(cell, shared_strings).strip():
            columns.add(position)
    return columns


def _letters(reference: str) -> str:
    return "".join(character for character in reference if character.isalpha())


def _style_registry(styles_root: Optional[etree._Element]) -> Dict[bytes, int]:
    if styles_root is None:
        return {}
    xfs = styles_root.find(qn("cellXfs"))
    if xfs is None:
        return {}
    return {
        etree.tostring(xf, method="c14n"): index
        for index, xf in enumerate(xfs.findall(qn("xf")))
    }


def _enable_wrap(
    cell: etree._Element, styles_root: Optional[etree._Element], registry: Dict[bytes, int]
) -> bool:
    """给单元格打开自动换行；复用已存在的等价样式，避免样式表膨胀。"""
    if styles_root is None:
        return False
    xfs = styles_root.find(qn("cellXfs"))
    if xfs is None:
        return False

    styles = xfs.findall(qn("xf"))
    index = _int_or_none(cell.get("s")) or 0
    if not 0 <= index < len(styles):
        return False

    style = styles[index]
    alignment = style.find(qn("alignment"))
    if (
        alignment is not None
        and ooxml.is_true_attribute(alignment, "wrapText")
        and not ooxml.is_false_attribute(style, "applyAlignment")
    ):
        return False

    clone = copy.deepcopy(style)
    cloned_alignment = clone.find(qn("alignment"))
    if cloned_alignment is None:
        cloned_alignment = etree.Element(qn("alignment"))
        clone.insert(0, cloned_alignment)
    cloned_alignment.set("wrapText", "1")
    clone.set("applyAlignment", "1")

    signature = etree.tostring(clone, method="c14n")
    target = registry.get(signature)
    if target is None:
        target = len(styles)
        xfs.append(clone)
        xfs.set("count", str(target + 1))
        registry[signature] = target

    if target == index:
        return False
    cell.set("s", str(target))
    return True


def fit_overflowing_text(
    worksheet_root: etree._Element,
    shared_strings: Sequence[str],
    styles_root: Optional[etree._Element] = None,
    right_boundary: Optional[int] = None,
) -> OverflowStats:
    """先拓列、再换行，消除横向遮挡。"""
    default_width = min(_read_default_column_width(worksheet_root), 255.0)
    widths = _read_column_widths(worksheet_root, default_width)
    anchors, covered = _read_merges(worksheet_root)

    rows = list(ooxml.enumerate_analysis_rows(worksheet_root))
    if not rows:
        return OverflowStats(0, 0)

    required: Dict[int, float] = {}
    clipped: List[tuple] = []
    index = 0
    for row in rows:
        index = ooxml.resolve_row_index(row, index)
        if ooxml.is_true_attribute(row, "hidden"):
            continue
        filled = _content_columns(row, shared_strings)
        if not filled:
            continue

        for cell in ooxml.enumerate_analysis_cells(row):
            reference = cell.get("r")
            if not reference:
                continue
            column = ooxml.column_name_to_index(_letters(reference))
            # 合并区里的文字由 text_block 处理，这里只看独立单元格。
            if (index, column) in covered or (index, column) in anchors:
                continue

            text = _cell_text(cell, shared_strings).strip()
            if not text:
                continue
            if _has_wrap(cell, styles_root):
                # 已经开了自动换行的不用管：Excel 自己会折行，行高由 autofit_rows 负责。
                continue
            if _is_numeric_text(text):
                continue

            available = widths.get(column, default_width)
            if available <= 0:
                continue  # 隐藏列，看不到，不处理

            needed = display_width(max(text.split("\n"), key=display_width)) + _CELL_PADDING
            if needed <= available + _WIDTH_TOLERANCE:
                continue
            if (column + 1) not in filled:
                if right_boundary is None or column > right_boundary:
                    continue  # 右邻为空，Excel 允许溢出，不算遮挡
                # 右邻虽为空，但已到打印区域右边界：溢出到打印区外的文字会被截断。
                edge_width = sum(
                    widths.get(c, default_width)
                    for c in range(column, right_boundary + 1)
                )
                if needed <= edge_width + _WIDTH_TOLERANCE:
                    continue

            clipped.append((cell, column, needed))
            required[column] = max(required.get(column, 0.0), min(needed, _WIDEN_CAP))

    stats = OverflowStats(0, 0)
    if not clipped:
        return stats

    stats.columns_widened = layout.widen_columns(worksheet_root, required)
    widths = _read_column_widths(worksheet_root, default_width)
    registry = _style_registry(styles_root)

    for cell, column, needed in clipped:
        if needed <= widths.get(column, default_width) + _WIDTH_TOLERANCE:
            continue  # 拓列后已经放得下
        if _enable_wrap(cell, styles_root, registry):
            stats.cells_wrapped += 1

    return stats
