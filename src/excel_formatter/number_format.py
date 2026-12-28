"""数字格式改写：金额统一两位小数千分位、百分比统一两位小数。

对应参考项目 OpenXml/NumberFormatRewriter.cs。
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from enum import IntEnum
from typing import Dict, List, Optional, Sequence, Tuple

from lxml import etree

from . import ooxml, rules, styles
from .analysis import ColumnAnalysisResult, HeaderBlock
from .ooxml import qn

FIRST_CUSTOM_FORMAT_ID = 164
PERCENTAGE_FORMAT_ID = 10


class CellFormatAction(IntEnum):
    SKIP = 0
    PRESERVE_ALIGN = 1
    PERCENTAGE = 2
    AMOUNT = 3


@dataclass(frozen=True)
class CellFormatDecision:
    action: CellFormatAction
    number_format_id: int
    number_format_code: Optional[str]
    zero_padded: bool = False


def rewrite_worksheet(
    worksheet_root: etree._Element,
    styles_root: etree._Element,
    column_analysis: ColumnAnalysisResult,
    required_column_widths: Optional[Dict[int, float]] = None,
) -> int:
    formats = styles_root.find(qn("numFmts"))
    if formats is None:
        formats = etree.Element(qn("numFmts"))
        styles_root.insert(0, formats)

    format_codes: Dict[int, str] = {}
    for number_format in formats.findall(qn("numFmt")):
        format_codes[int(number_format.get("numFmtId"))] = number_format.get("formatCode")

    amount_code = rules.get_target_number_format()
    amount_id = 0
    for format_id, code in format_codes.items():
        if format_id >= FIRST_CUSTOM_FORMAT_ID and code == amount_code:
            amount_id = format_id
            break

    if amount_id == 0:
        amount_id = max(format_codes.keys(), default=FIRST_CUSTOM_FORMAT_ID - 1) + 1
        element = etree.SubElement(formats, qn("numFmt"))
        element.set("numFmtId", str(amount_id))
        element.set("formatCode", amount_code)

    formats.set("count", str(len(formats.findall(qn("numFmt")))))

    xfs = _ensure_cell_formats(styles_root)
    parent_styles = _children(styles_root.find(qn("cellStyleXfs")), qn("xf"))
    styles_by_index = list(xfs.findall(qn("xf")))
    existing: Dict[bytes, int] = {}
    for index, style in enumerate(styles_by_index):
        existing.setdefault(etree.tostring(style, method="c14n"), index)

    mapped_styles: Dict[Tuple[int, int], int] = {}
    format_decisions: Dict[int, CellFormatDecision] = {}
    formatted = 0
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        header_block = column_analysis.find_header_block(row_index)
        is_sub_header_row = (
            header_block is not None
            and header_block.start_row <= row_index <= header_block.end_row
        )
        excluded_columns = (
            header_block.excluded_columns if header_block is not None else column_analysis.excluded_columns
        )
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            styles.rewrite_rich_text(cell.findall(qn("is")))
            column = ooxml.resolve_column_index(cell, column)
            if row_index <= column_analysis.header_end_row or not _is_numeric(cell):
                continue

            index = int(cell.get("s") or 0)
            if index < 0 or index >= len(styles_by_index):
                if is_sub_header_row or column in excluded_columns:
                    continue
                raise ValueError("单元格样式索引 %d 超出范围。" % index)

            decision = format_decisions.get(index)
            if decision is None:
                decision = _resolve_decision(styles_by_index[index], parent_styles, format_codes)
                format_decisions[index] = decision

            if is_sub_header_row:
                continue

            # 隐藏格式一律原样保留（如负数区段留空的 000000;;000000）。
            action = decision.action
            if (
                action == CellFormatAction.SKIP
                and decision.zero_padded
                and not rules.is_hidden_number_format(decision.number_format_code)
                and _is_explicit_monetary_column(column_analysis, header_block, column)
            ):
                action = CellFormatAction.AMOUNT

            excluded = column in excluded_columns
            if action in (CellFormatAction.AMOUNT, CellFormatAction.PERCENTAGE):
                if not excluded:
                    _record_required_width(
                        required_column_widths,
                        column,
                        cell,
                        action == CellFormatAction.PERCENTAGE,
                        styles_by_index[index],
                        parent_styles,
                        styles_root,
                    )
            else:
                # 列宽检查与格式改写解耦：保留原格式的千元/百万元金额与日期列同样要防井号。
                _record_preserved_width(
                    required_column_widths,
                    column,
                    cell,
                    decision,
                    styles_by_index[index],
                    parent_styles,
                    styles_root,
                )

            if excluded:
                continue

            key = (index, int(action))
            target_index = mapped_styles.get(key)
            if target_index is None:
                target_index = index
                if action != CellFormatAction.SKIP:
                    style = styles_by_index[index]
                    clone = _clone(style)
                    if action == CellFormatAction.PRESERVE_ALIGN:
                        clone.set("numFmtId", str(_get_effective_number_format(style, parent_styles)))
                    elif action == CellFormatAction.PERCENTAGE:
                        clone.set("numFmtId", str(PERCENTAGE_FORMAT_ID))
                    else:
                        clone.set("numFmtId", str(amount_id))
                    clone.set("applyNumberFormat", "1")
                    clone.set("applyAlignment", "1")
                    alignment = clone.find(qn("alignment"))
                    if alignment is None or ooxml.is_false_attribute(style, "applyAlignment"):
                        parent_id = _int_or_none(style.get("xfId"))
                        if parent_id is not None and 0 <= parent_id < len(parent_styles):
                            inherited = parent_styles[parent_id].find(qn("alignment"))
                            if inherited is not None:
                                if alignment is not None:
                                    clone.remove(alignment)
                                alignment = _clone(inherited)
                                clone.insert(0, alignment)

                    if alignment is None:
                        alignment = etree.Element(qn("alignment"))
                        clone.insert(0, alignment)

                    alignment.set("horizontal", "right")
                    signature = etree.tostring(clone, method="c14n")
                    if signature in existing:
                        target_index = existing[signature]
                    else:
                        target_index = len(styles_by_index)
                        styles_by_index.append(clone)
                        xfs.append(clone)
                        existing[signature] = target_index

                mapped_styles[key] = target_index

            if target_index != index:
                cell.set("s", str(target_index))
                formatted += 1

    xfs.set("count", str(len(styles_by_index)))
    return formatted


def compact_cell_formats(
    styles_root: etree._Element, worksheet_roots: Sequence[etree._Element]
) -> None:
    xfs = styles_root.find(qn("cellXfs"))
    if xfs is None:
        return

    old_styles = list(xfs.findall(qn("xf")))
    if len(old_styles) <= 1:
        return

    used = {0}
    for worksheet_root in worksheet_roots:
        for row in ooxml.enumerate_all_rows(worksheet_root):
            row_style = _int_or_none(row.get("s"))
            if row_style is not None and 0 <= row_style < len(old_styles):
                used.add(row_style)
            for cell in ooxml.enumerate_all_cells(row):
                cell_style = _int_or_none(cell.get("s"))
                if cell_style is not None and 0 <= cell_style < len(old_styles):
                    used.add(cell_style)

        for col in worksheet_root.iter(qn("col")):
            col_style = _int_or_none(col.get("style"))
            if col_style is not None and 0 <= col_style < len(old_styles):
                used.add(col_style)

    new_styles: List[etree._Element] = []
    dedup: Dict[bytes, int] = {}
    remap: Dict[int, int] = {}
    for old_index in sorted(used):
        style = old_styles[old_index]
        signature = etree.tostring(style, method="c14n")
        new_index = dedup.get(signature)
        if new_index is None:
            new_index = len(new_styles)
            new_styles.append(style)
            dedup[signature] = new_index
        remap[old_index] = new_index

    if len(new_styles) == len(old_styles):
        return

    for child in list(xfs):
        xfs.remove(child)
    for style in new_styles:
        xfs.append(style)
    xfs.set("count", str(len(new_styles)))

    for worksheet_root in worksheet_roots:
        for row in ooxml.enumerate_all_rows(worksheet_root):
            row_style = _int_or_none(row.get("s"))
            if row_style is not None and row_style in remap:
                row.set("s", str(remap[row_style]))
            for cell in ooxml.enumerate_all_cells(row):
                cell_style = _int_or_none(cell.get("s"))
                if cell_style is not None and cell_style in remap:
                    cell.set("s", str(remap[cell_style]))

        for col in worksheet_root.iter(qn("col")):
            col_style = _int_or_none(col.get("style"))
            if col_style is not None and col_style in remap:
                col.set("style", str(remap[col_style]))


def record_preserved_widths(
    worksheet_root: etree._Element,
    styles_root: etree._Element,
    required_column_widths: Dict[int, float],
) -> None:
    """整本保留原数字格式时只做列宽检查。"""
    format_codes: Dict[int, str] = {}
    formats = styles_root.find(qn("numFmts"))
    if formats is not None:
        for number_format in formats.findall(qn("numFmt")):
            format_codes[int(number_format.get("numFmtId"))] = number_format.get("formatCode")

    xfs = styles_root.find(qn("cellXfs"))
    if xfs is None:
        return

    parent_styles = _children(styles_root.find(qn("cellStyleXfs")), qn("xf"))
    styles_by_index = list(xfs.findall(qn("xf")))
    decisions: Dict[int, CellFormatDecision] = {}
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            if not _is_numeric(cell):
                continue

            index = int(cell.get("s") or 0)
            if index < 0 or index >= len(styles_by_index):
                continue

            decision = decisions.get(index)
            if decision is None:
                decision = _resolve_decision(styles_by_index[index], parent_styles, format_codes)
                decisions[index] = decision

            _record_preserved_width(
                required_column_widths,
                column,
                cell,
                decision,
                styles_by_index[index],
                parent_styles,
                styles_root,
            )


# ---------------------------------------------------------------- 内部实现
def _resolve_decision(
    style: etree._Element, parent_styles: Sequence[etree._Element], format_codes: Dict[int, str]
) -> CellFormatDecision:
    number_format_id = _get_effective_number_format(style, parent_styles)
    code = format_codes.get(number_format_id)
    if _is_date_style(number_format_id, code):
        action = CellFormatAction.SKIP
    elif rules.is_hidden_number_format(code) or rules.is_zero_padded_number_format(code):
        action = CellFormatAction.SKIP
    elif rules.has_literal_percent_sign(code) or rules.has_unit_scaling_commas(code):
        action = CellFormatAction.PRESERVE_ALIGN
    elif rules.is_built_in_percentage_format_id(number_format_id) or rules.is_percentage_number_format(code):
        action = CellFormatAction.PERCENTAGE
    else:
        action = CellFormatAction.AMOUNT

    return CellFormatDecision(
        action, number_format_id, code, rules.is_zero_padded_number_format(code)
    )


def _is_explicit_monetary_column(
    column_analysis: ColumnAnalysisResult, header_block: Optional[HeaderBlock], column: int
) -> bool:
    headers = header_block.column_headers if header_block is not None else column_analysis.column_headers
    header_text = headers.get(column)
    return header_text is not None and rules.is_explicit_monetary_header_text(header_text)


def _record_required_width(
    required_column_widths: Optional[Dict[int, float]],
    column: int,
    cell: etree._Element,
    percentage: bool,
    style: etree._Element,
    parent_styles: Sequence[etree._Element],
    styles_root: etree._Element,
) -> None:
    if required_column_widths is None:
        return

    value = _read_number(cell)
    if value is not None:
        if percentage:
            text = "%.2f%%" % (value * 100)
        else:
            text = _format_amount(value)
        # 预留三个字符宽度，容纳粗体、分隔符及显示余量。
        width = max(
            9.0,
            (len(text) * 0.95 + 3 + _read_indent(style, parent_styles))
            * _read_font_scale(style, parent_styles, styles_root),
        )
    elif cell.find(qn("f")) is not None:
        # 公式尚无缓存值时按足以容纳常见九到十一位千分位金额的保守宽度预留。
        base_width = 10.0 if percentage else 16.5
        width = max(
            9.0,
            (base_width + _read_indent(style, parent_styles))
            * _read_font_scale(style, parent_styles, styles_root),
        )
    else:
        return

    required_column_widths[column] = max(required_column_widths.get(column, 0.0), width)


def _is_date_style(number_format_id: int, code: Optional[str]) -> bool:
    return (
        rules.is_built_in_date_format_id(number_format_id)
        or 27 <= number_format_id <= 36
        or 50 <= number_format_id <= 54
        or rules.is_date_number_format(code)
    )


def _record_preserved_width(
    required_column_widths: Optional[Dict[int, float]],
    column: int,
    cell: etree._Element,
    decision: CellFormatDecision,
    style: etree._Element,
    parent_styles: Sequence[etree._Element],
    styles_root: etree._Element,
) -> None:
    if required_column_widths is None:
        return

    is_date = _is_date_style(decision.number_format_id, decision.number_format_code)
    scaling_commas = rules.get_unit_scaling_comma_count(decision.number_format_code)
    if not is_date and scaling_commas == 0:
        return

    value = _read_number(cell)
    if value is not None:
        length = (
            _estimate_date_format_length(decision.number_format_code, decision.number_format_id)
            if is_date
            else _estimate_scaled_number_length(decision.number_format_code, value, scaling_commas)
        )
    elif cell.find(qn("f")) is not None:
        decimals, literal_width = _measure_number_format_text(decision.number_format_code)
        length = 12 if is_date else max(14, 10 + decimals + literal_width)
    else:
        return

    width = max(
        9.0,
        (length * 0.95 + 3 + _read_indent(style, parent_styles))
        * _read_font_scale(style, parent_styles, styles_root),
    )
    required_column_widths[column] = max(required_column_widths.get(column, 0.0), width)


def _estimate_scaled_number_length(format_code: Optional[str], value: float, scaling_commas: int) -> int:
    decimals, literal_width = _measure_number_format_text(format_code)
    scaled = value / (1000.0 ** scaling_commas)
    if decimals > 0:
        text = _format_grouped(scaled, decimals)
    else:
        text = _format_grouped(scaled, 0)
    return len(text) + literal_width


def _format_grouped(value: float, decimals: int) -> str:
    """等价于 .NET 的 ToString("N{decimals}")：千分位 + 固定小数位。"""
    return "{:,.{}f}".format(value, decimals)


def _format_amount(value: float) -> str:
    """等价于 ToString("#,##0.00;-#,##0.00")。"""
    if value < 0:
        return "-" + "{:,.2f}".format(abs(value))
    return "{:,.2f}".format(value)


def _measure_number_format_text(format_code: Optional[str]) -> Tuple[int, int]:
    """读取格式码中实际小数位数和可见字面文字宽度。"""
    if not format_code or not format_code.strip():
        return 2, 0

    max_decimals = 0
    max_literal_width = 0
    for section in rules.split_format_sections(format_code):
        decimals = 0
        literal_width = 0
        index = 0
        length = len(section)
        while index < length:
            character = section[index]
            if character == "\\":
                if index + 1 < length:
                    literal_width += _display_width(section[index + 1])
                index += 2
            elif character in ("_", "*"):
                index += 2
            elif character == '"':
                end = section.find('"', index + 1)
                if end < 0:
                    break
                for position in range(index + 1, end):
                    literal_width += _display_width(section[position])
                index = end + 1
            elif character == "[":
                end = section.find("]", index + 1)
                if end < 0:
                    break
                # 颜色和条件不显示；货币符号如 [$¥-804] 需要显示。
                token = section[index + 1 : end]
                if token.startswith("$"):
                    literal_width += max(1, len(token) - 1)
                index = end + 1
            elif character == ".":
                digits = 0
                while index + 1 + digits < length and section[index + 1 + digits] in "0#?":
                    digits += 1
                decimals = max(decimals, digits)
                index += 1
            elif character not in "0#?,; ":
                literal_width += _display_width(character)
                index += 1
            else:
                index += 1

        max_decimals = max(max_decimals, decimals)
        max_literal_width = max(max_literal_width, literal_width)

    return max_decimals, max_literal_width


def _display_width(character: str) -> int:
    return 1 if character.isascii() else 2


def _estimate_date_format_length(format_code: Optional[str], number_format_id: int) -> int:
    if not format_code or not format_code.strip():
        if number_format_id in (18, 19, 20, 21, 45, 46, 47):
            return 8
        if number_format_id in (22, 55):
            return 16
        return 10

    length = 0
    index = 0
    total = len(format_code)
    while index < total:
        character = format_code[index]
        if character in ("\\", "_", "*"):
            index += 2
            continue

        if character == '"':
            end = format_code.find('"', index + 1)
            if end < 0:
                break
            for position in range(index + 1, end):
                length += _display_width(format_code[position])
            index = end + 1
            continue

        if character == "[":
            end = format_code.find("]", index + 1)
            if end < 0:
                break
            token = format_code[index + 1 : end].lower()
            if token in ("h", "hh", "hhh"):
                length += 3
            elif token in ("m", "mm", "s", "ss"):
                length += 2
            index = end + 1
            continue

        if character.isascii() and character.isalpha():
            run = 1
            while index + run < total and format_code[index + run].lower() == character.lower():
                run += 1

            lowered = character.lower()
            if lowered in ("y", "d"):
                length += 4 if run >= 3 else 2
            elif lowered in ("m", "h", "s"):
                length += 2
            else:
                length += run
            index += run
            continue

        length += _display_width(character)
        index += 1

    return max(5, min(30, length))


def _read_indent(style: etree._Element, parents: Sequence[etree._Element]) -> float:
    alignment = style.find(qn("alignment"))
    if alignment is None or ooxml.is_false_attribute(style, "applyAlignment"):
        parent_id = _int_or_none(style.get("xfId"))
        if parent_id is not None and 0 <= parent_id < len(parents):
            inherited = parents[parent_id].find(qn("alignment"))
            if inherited is not None:
                alignment = inherited

    if alignment is None:
        return 0.0
    return _float_or_none(alignment.get("indent")) or 0.0


def _read_font_scale(
    style: etree._Element, parents: Sequence[etree._Element], styles_root: etree._Element
) -> float:
    font_id = _int_or_none(style.get("fontId"))
    if font_id is None or ooxml.is_false_attribute(style, "applyFont"):
        parent_id = _int_or_none(style.get("xfId"))
        if parent_id is not None and 0 <= parent_id < len(parents):
            inherited = _int_or_none(parents[parent_id].get("fontId"))
            if inherited is not None:
                font_id = inherited

    fonts = styles_root.find(qn("fonts"))
    font_elements = fonts.findall(qn("font")) if fonts is not None else []
    index = font_id if font_id is not None else 0
    font = font_elements[index] if 0 <= index < len(font_elements) else None
    size = 11.0
    if font is not None:
        size_element = font.find(qn("sz"))
        if size_element is not None:
            size = _float_or_none(size_element.get("val")) or 11.0
    return max(0.85, size / 10.0)


def _is_numeric(cell: etree._Element) -> bool:
    if cell.get("t") not in (None, "n"):
        return False
    if cell.find(qn("f")) is not None:
        return True
    return _read_number(cell) is not None


def _read_number(cell: etree._Element) -> Optional[float]:
    value_element = cell.find(qn("v"))
    if value_element is None or value_element.text is None:
        return None
    try:
        value = float(value_element.text.strip())
    except ValueError:
        return None
    return value if math.isfinite(value) else None


def _get_effective_number_format(
    style: etree._Element, parents: Sequence[etree._Element]
) -> int:
    number_format_id = _int_or_none(style.get("numFmtId"))
    if number_format_id is None or ooxml.is_false_attribute(style, "applyNumberFormat"):
        parent_id = _int_or_none(style.get("xfId"))
        if parent_id is not None and 0 <= parent_id < len(parents):
            return _int_or_none(parents[parent_id].get("numFmtId")) or 0
    return number_format_id or 0


def _ensure_cell_formats(styles_root: etree._Element) -> etree._Element:
    xfs = styles_root.find(qn("cellXfs"))
    if xfs is None:
        xfs = etree.Element(qn("cellXfs"))
        following = None
        for child in styles_root:
            if child.tag in (
                qn("cellStyles"),
                qn("dxfs"),
                qn("tableStyles"),
                qn("colors"),
                qn("extLst"),
            ):
                following = child
                break
        if following is None:
            styles_root.append(xfs)
        else:
            following.addprevious(xfs)

    if xfs.find(qn("xf")) is None:
        etree.SubElement(xfs, qn("xf"))

    return xfs


def _children(parent: Optional[etree._Element], tag: str) -> List[etree._Element]:
    return list(parent.findall(tag)) if parent is not None else []


def _clone(element: etree._Element) -> etree._Element:
    return etree.fromstring(etree.tostring(element))


def _int_or_none(text: Optional[str]) -> Optional[int]:
    if text is None:
        return None
    try:
        return int(text.strip())
    except ValueError:
        return None


def _float_or_none(text: Optional[str]) -> Optional[float]:
    if text is None:
        return None
    try:
        return float(text.strip())
    except ValueError:
        return None
