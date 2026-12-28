"""A4 打印版面分析与改写：方向、缩放、打印区、重复标题、页边距、页眉页脚。

对应参考项目 Analysis/A4PageLayoutAnalyzer.cs、Analysis/ColumnWidthProtector.cs
与 OpenXml/PrintLayoutRewriter.cs。
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from enum import Enum
from typing import Dict, List, Optional, Sequence, Tuple

from lxml import etree

from . import analysis, ooxml, rules
from .analysis import ColumnAnalysisResult
from .ooxml import SheetBounds, qn

PORTRAIT_USABLE_WIDTH = 510.24
PORTRAIT_USABLE_HEIGHT = 700.16
LANDSCAPE_USABLE_WIDTH = 756.85
LANDSCAPE_USABLE_HEIGHT = 453.55

DEFAULT_COLUMN_WIDTH = 8.43
MAX_COLUMN_WIDTH = 255.0

_HEADER_FOOTER_ORDER = [qn(name) for name in "oddHeader oddFooter evenHeader evenFooter firstHeader firstFooter".split()]
_HEADER_FOOTER_CONTROL_CODE = re.compile(r"&[A-Za-z]\d*|&\d+")

_MC_NS = ooxml.MARKUP_COMPATIBILITY_NS


class PageOrientation(Enum):
    PORTRAIT = "portrait"
    LANDSCAPE = "landscape"


@dataclass(frozen=True)
class A4PagePlan:
    orientation: PageOrientation
    fit_to_width: int
    fit_to_height: int
    estimated_content_width_points: float
    estimated_content_height_points: float
    portrait_scale_ratio: float
    print_area_formula: Optional[str]
    print_titles_formula: Optional[str]


# ---------------------------------------------------------------- 版面分析
def analyze_layout(
    sheet_name: str,
    worksheet_root: etree._Element,
    shared_strings: Sequence[str],
    column_analysis: ColumnAnalysisResult,
    existing_print_areas: Optional[Sequence[SheetBounds]] = None,
) -> A4PagePlan:
    active_areas = (
        [area for area in existing_print_areas if not area.is_empty]
        if existing_print_areas
        else ([] if column_analysis.bounds.is_empty else [column_analysis.bounds])
    )
    if not active_areas:
        return A4PagePlan(PageOrientation.PORTRAIT, 1, 0, 0.0, 0.0, 0.0, None, None)

    sheet_format = worksheet_root.find(qn("sheetFormatPr"))
    default_col_width = _float_or_none(sheet_format.get("defaultColWidth")) if sheet_format is not None else None
    valid_default_col_width = (
        min(default_col_width, 255.0) if default_col_width is not None and default_col_width > 0 else None
    )
    default_height = _float_or_none(sheet_format.get("defaultRowHeight")) if sheet_format is not None else None
    if default_height is None:
        default_height = 15.0
    zero_height = ooxml.is_true_attribute(sheet_format, "zeroHeight")
    implicit_height = 0.0 if zero_height else default_height

    max_area_width = 0.0
    total_height = 0.0
    for area in active_areas:
        area_width, area_height = _measure_area(
            worksheet_root,
            area,
            shared_strings,
            valid_default_col_width,
            default_height,
            implicit_height,
        )
        max_area_width = max(max_area_width, area_width)
        total_height += area_height

    scale_width = max(max_area_width, 1.0)
    portrait_ratio = PORTRAIT_USABLE_WIDTH / scale_width
    portrait = portrait_ratio >= rules.PORTRAIT_SCALE_THRESHOLD
    usable_width = PORTRAIT_USABLE_WIDTH if portrait else LANDSCAPE_USABLE_WIDTH
    usable_height = PORTRAIT_USABLE_HEIGHT if portrait else LANDSCAPE_USABLE_HEIGHT
    effective_scale = min(1.0, usable_width / scale_width)
    has_drawing = any(True for _ in worksheet_root.iter(qn("drawing")))
    # 含图表/图片/印章时保留默认打印范围（不按数据区裁图），且绝不按数据行数硬压一页高。
    keep_default_print_area = not existing_print_areas and has_drawing
    fit_height = (
        1
        if not has_drawing
        and len(active_areas) == 1
        and total_height * effective_scale <= usable_height * rules.SINGLE_PAGE_HEIGHT_TOLERANCE
        else 0
    )

    bounds = active_areas[0] if column_analysis.bounds.is_empty else column_analysis.bounds
    start = ooxml.index_to_column_name(bounds.min_column)
    end = ooxml.index_to_column_name(bounds.max_column)
    prefix = ooxml.format_sheet_prefix(sheet_name)
    header_start_row, header_end_row = _resolve_print_title_rows(
        worksheet_root, shared_strings, column_analysis, existing_print_areas, active_areas
    )
    return A4PagePlan(
        PageOrientation.PORTRAIT if portrait else PageOrientation.LANDSCAPE,
        1,
        fit_height,
        max_area_width,
        total_height,
        portrait_ratio,
        None
        if keep_default_print_area
        else "%s!$%s$%d:$%s$%d" % (prefix, start, bounds.min_row, end, bounds.max_row),
        _build_print_titles_formula(prefix, header_start_row, header_end_row, existing_print_areas, active_areas),
    )


def _resolve_print_title_rows(
    worksheet_root: etree._Element,
    shared_strings: Sequence[str],
    column_analysis: ColumnAnalysisResult,
    existing_print_areas: Optional[Sequence[SheetBounds]],
    active_areas: Sequence[SheetBounds],
) -> Tuple[int, int]:
    start = column_analysis.header_start_row
    end = column_analysis.header_end_row
    if not existing_print_areas or len(active_areas) != 1:
        return start, end

    area = active_areas[0]
    if area.min_row <= start <= area.max_row and end <= area.max_row and start > 0:
        return start, end

    rescanned = analysis.analyze(worksheet_root, shared_strings, area.min_row)
    return rescanned.header_start_row, rescanned.header_end_row


def _build_print_titles_formula(
    prefix: str,
    header_start_row: int,
    header_end_row: int,
    existing_print_areas: Optional[Sequence[SheetBounds]],
    active_areas: Sequence[SheetBounds],
) -> Optional[str]:
    if header_start_row <= 0 or header_end_row <= 0:
        return None

    if not existing_print_areas:
        return "%s!$1:$%d" % (prefix, header_end_row)

    if len(active_areas) != 1:
        return None

    area = active_areas[0]
    if header_start_row >= area.min_row and header_end_row <= area.max_row:
        return "%s!$%d:$%d" % (prefix, header_start_row, header_end_row)
    return None


def _measure_area(
    worksheet_root: etree._Element,
    bounds: SheetBounds,
    shared_strings: Sequence[str],
    valid_default_col_width: Optional[float],
    default_height: float,
    implicit_height: float,
) -> Tuple[float, float]:
    explicit_widths = _read_column_widths(worksheet_root, bounds)
    estimated_widths: Dict[int, float] = {}
    height = (bounds.max_row - bounds.min_row + 1) * implicit_height
    row_index = 0
    for row in ooxml.enumerate_analysis_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        if row_index < bounds.min_row or row_index > bounds.max_row:
            continue

        row_height = _float_or_none(row.get("ht"))
        if row_height is None:
            row_height = default_height
        height += (0.0 if ooxml.is_true_attribute(row, "hidden") else row_height) - implicit_height
        column = 0
        for cell in ooxml.enumerate_analysis_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            if bounds.min_column <= column <= bounds.max_column and explicit_widths.get(column) is None:
                text = _read_display_text(cell, shared_strings)
                width = 2
                for character in text:
                    width += 2 if _is_wide(ord(character)) else 1
                    if width >= 50:
                        break
                estimated_widths[column] = max(estimated_widths.get(column, 0.0), min(50, max(9, width)))

    width_in_characters = 0.0
    for column in range(bounds.min_column, bounds.max_column + 1):
        explicit = explicit_widths.get(column)
        if explicit is not None:
            width_in_characters += explicit
        elif valid_default_col_width is not None:
            width_in_characters += valid_default_col_width
        else:
            width_in_characters += max(estimated_widths.get(column, 0.0), 9.0)

    return width_in_characters * 5.6, height


def _is_wide(code_point: int) -> bool:
    return (
        0x2E80 <= code_point <= 0xA4CF
        or 0xAC00 <= code_point <= 0xD7AF
        or 0xF900 <= code_point <= 0xFAFF
        or 0xFF01 <= code_point <= 0xFF60
        or 0xFFE0 <= code_point <= 0xFFE6
        or 0x20000 <= code_point <= 0x323AF
    )


def _read_column_widths(worksheet_root: etree._Element, bounds: SheetBounds) -> Dict[int, Optional[float]]:
    widths: Dict[int, Optional[float]] = {}
    for col in worksheet_root.iter(qn("col")):
        min_text = col.get("min")
        max_text = col.get("max")
        if min_text is None or max_text is None:
            continue

        try:
            minimum = max(int(min_text), bounds.min_column)
            maximum = min(int(max_text), bounds.max_column)
        except ValueError:
            continue

        width = _float_or_none(col.get("width"))
        if ooxml.is_true_attribute(col, "hidden"):
            explicit: Optional[float] = 0.0
        elif width is not None and width > 0:
            explicit = min(width, 255.0)
        else:
            explicit = None

        for column in range(minimum, maximum + 1):
            widths[column] = explicit

    return widths


def _read_display_text(cell: etree._Element, shared_strings: Sequence[str]) -> str:
    value_element = cell.find(qn("v"))
    value = value_element.text if value_element is not None and value_element.text is not None else ""
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        return ooxml.read_rich_text(cell.find(qn("is")))
    if cell_type == "s":
        try:
            index = int(value.strip())
        except ValueError:
            return ""
        return shared_strings[index] if 0 <= index < len(shared_strings) else ""
    return value


# ---------------------------------------------------------------- 列宽保护
def widen_columns(worksheet_root: etree._Element, required_widths: Dict[int, float]) -> int:
    """按改写后数字的显示长度拓宽过窄列；只拓宽、不缩小。"""
    if not required_widths:
        return 0

    sheet_format = worksheet_root.find(qn("sheetFormatPr"))
    default_width = DEFAULT_COLUMN_WIDTH
    if sheet_format is not None:
        declared = _float_or_none(sheet_format.get("defaultColWidth"))
        if declared is not None and declared > 0:
            default_width = min(declared, MAX_COLUMN_WIDTH)

    cols = worksheet_root.find(qn("cols"))
    widened = 0
    if cols is not None:
        for col in list(cols.findall(qn("col"))):
            widened += _split_and_widen(col, required_widths, default_width)

    maximum = max(required_widths.keys())
    covered = [False] * (maximum + 1)
    if cols is not None:
        for col in cols.findall(qn("col")):
            try:
                minimum = int(col.get("min"))
                maximum_index = int(col.get("max"))
            except (TypeError, ValueError):
                continue
            for column in range(max(minimum, 1), min(maximum_index, len(covered) - 1) + 1):
                covered[column] = True

    for column in sorted(required_widths):
        required = required_widths[column]
        if column <= 0 or column >= len(covered) or covered[column] or required <= default_width:
            continue

        if cols is None:
            cols = etree.Element(qn("cols"))
            ooxml.insert_worksheet_element_in_order(worksheet_root, cols)

        target = min(MAX_COLUMN_WIDTH, max(default_width, required))
        element = etree.Element(qn("col"))
        element.set("min", str(column))
        element.set("max", str(column))
        element.set("width", _format_width(target))
        element.set("customWidth", "1")
        following = None
        for node in cols.findall(qn("col")):
            try:
                if int(node.get("min")) > column:
                    following = node
                    break
            except (TypeError, ValueError):
                continue
        if following is None:
            cols.append(element)
        else:
            following.addprevious(element)

        widened += 1

    return widened


def _split_and_widen(
    col: etree._Element, required_widths: Dict[int, float], default_width: float
) -> int:
    try:
        minimum = int(col.get("min"))
        maximum = int(col.get("max"))
    except (TypeError, ValueError):
        return 0

    width = _float_or_none(col.get("width"))
    explicit_width = min(width, MAX_COLUMN_WIDTH) if width is not None and width > 0 else None
    hidden = ooxml.is_true_attribute(col, "hidden")
    base_width = 0.0 if hidden else (explicit_width if explicit_width is not None else default_width)
    desired: List[Optional[float]] = [None] * (maximum - minimum + 1)
    widened = 0
    needs_split = False
    for column in range(minimum, maximum + 1):
        target_width = explicit_width
        if not hidden and column in required_widths:
            target = min(MAX_COLUMN_WIDTH, max(base_width, required_widths[column]))
            if target > base_width + 0.001:
                target_width = target
                widened += 1
                needs_split = True

        desired[column - minimum] = target_width

    if not needs_split:
        return 0

    replacements: List[etree._Element] = []
    run_start = minimum
    for column in range(minimum + 1, maximum + 2):
        if column <= maximum and desired[column - minimum] == desired[run_start - minimum]:
            continue

        clone = _clone(col)
        clone.set("min", str(run_start))
        clone.set("max", str(column - 1))
        run_width = desired[run_start - minimum]
        if run_width is not None:
            clone.set("width", _format_width(run_width))
            clone.set("customWidth", "1")
        else:
            for name in ("width", "customWidth"):
                if name in clone.attrib:
                    del clone.attrib[name]

        replacements.append(clone)
        run_start = column

    parent = col.getparent()
    position = parent.index(col)
    parent.remove(col)
    for offset, replacement in enumerate(replacements):
        parent.insert(position + offset, replacement)

    return widened


def _format_width(width: float) -> str:
    text = "%.2f" % width
    return text.rstrip("0").rstrip(".") if "." in text else text


# ---------------------------------------------------------------- 打印改写
def rewrite_worksheet(worksheet_root: etree._Element, plan: A4PagePlan) -> None:
    for properties in _ensure_worksheet_elements(worksheet_root, "sheetPr"):
        page_properties = properties.find(qn("pageSetUpPr"))
        if page_properties is None:
            page_properties = etree.SubElement(properties, qn("pageSetUpPr"))
        page_properties.set("fitToPage", "1")

    rewrite_views(worksheet_root, page_break_preview=True)

    for options in _ensure_worksheet_elements(worksheet_root, "printOptions"):
        options.set("horizontalCentered", "1")
        options.set("gridLines", "0")

    for margins in _ensure_worksheet_elements(worksheet_root, "pageMargins"):
        margins.set("left", _margin(rules.get_target_left_margin_inches()))
        margins.set("right", _margin(rules.get_target_right_margin_inches()))
        margins.set("top", _margin(rules.get_target_top_margin_inches()))
        margins.set("bottom", _margin(rules.get_target_bottom_margin_inches()))
        margins.set("header", _margin(rules.get_target_header_margin_inches()))
        margins.set("footer", _margin(rules.get_target_footer_margin_inches()))

    for setup in _ensure_worksheet_elements(worksheet_root, "pageSetup"):
        setup.set("paperSize", str(rules.A4_PAPER_SIZE))
        for name in ("paperWidth", "paperHeight", "scale"):
            if name in setup.attrib:
                del setup.attrib[name]
        setup.set(
            "orientation",
            "portrait" if plan.orientation == PageOrientation.PORTRAIT else "landscape",
        )
        setup.set("fitToWidth", "1")
        setup.set("fitToHeight", str(plan.fit_to_height))

    # 只清理已有的页眉页脚，不再自动补页码页脚。
    for header_footer in worksheet_root.findall(qn("headerFooter")):
        _clean_header_footer(header_footer)

    for breaks in worksheet_root.findall(qn("colBreaks")):
        worksheet_root.remove(breaks)


def rewrite_views(worksheet_root: etree._Element, page_break_preview: bool) -> None:
    for views in _ensure_worksheet_elements(worksheet_root, "sheetViews"):
        if views.find(qn("sheetView")) is None:
            view = etree.Element(qn("sheetView"))
            view.set("workbookViewId", "0")
            views.insert(0, view)

        for view in views.findall(qn("sheetView")):
            view.set("showZeros", "0")
            if page_break_preview:
                view.set("view", "pageBreakPreview")


def read_existing_print_areas(
    workbook_root: etree._Element, local_sheet_index: int, used_bounds: Optional[SheetBounds] = None
) -> List[SheetBounds]:
    defined = None
    for container in _find_defined_name_containers(workbook_root):
        for node in container.findall(qn("definedName")):
            if _int_or_none(node.get("localSheetId")) != local_sheet_index:
                continue
            if (node.get("name") or "").lower() != "_xlnm.print_area":
                continue
            defined = node
            break
        if defined is not None:
            break

    formula = (defined.text or "").strip() if defined is not None else ""
    if not formula:
        return []

    fallback = (
        used_bounds
        if used_bounds is not None and not used_bounds.is_empty
        else SheetBounds(1, 1, 1, 1, False)
    )
    areas: List[SheetBounds] = []
    for segment in split_print_areas(formula):
        bang = segment.rfind("!")
        range_text = segment[bang + 1 :].strip() if bang >= 0 else segment
        area = _try_parse_print_area_range(range_text, fallback)
        if area is None:
            return []
        areas.append(area)

    return areas


def _try_parse_print_area_range(range_text: str, fallback: SheetBounds) -> Optional[SheetBounds]:
    text = range_text.strip()
    separator = text.find(":")
    first = text[:separator] if separator >= 0 else text
    second = text[separator + 1 :] if separator >= 0 else text
    start = _try_parse_print_area_endpoint(first)
    end = _try_parse_print_area_endpoint(second)
    if start is None or end is None:
        return None

    start_row, start_column = start
    end_row, end_column = end
    if (start_row is None) != (end_row is None) or (start_column is None) != (end_column is None):
        return None

    min_row = start_row if start_row is not None else fallback.min_row
    max_row = end_row if end_row is not None else fallback.max_row
    min_column = start_column if start_column is not None else fallback.min_column
    max_column = end_column if end_column is not None else fallback.max_column
    return SheetBounds(
        min(min_row, max_row),
        max(min_row, max_row),
        min(min_column, max_column),
        max(min_column, max_column),
        False,
    )


def _try_parse_print_area_endpoint(token: str) -> Optional[Tuple[Optional[int], Optional[int]]]:
    text = token.replace("$", "").strip()
    if not text:
        return None

    if text.isdigit():
        value = int(text)
        return (value, None) if value >= 1 else None

    if text.isascii() and text.isalpha():
        try:
            return None, ooxml.column_name_to_index(text)
        except ooxml.WorkbookFormatError:
            return None

    try:
        row, column = ooxml.parse_cell_reference(token)
    except ooxml.WorkbookFormatError:
        return None
    return row, column


def split_print_areas(formula: str) -> List[str]:
    """只在单引号工作表名之外按逗号拆分多个打印区域。"""
    segments: List[str] = []
    start = 0
    in_quote = False
    index = 0
    length = len(formula)
    while index < length:
        character = formula[index]
        if character == "'":
            if in_quote and index + 1 < length and formula[index + 1] == "'":
                index += 2
                continue
            in_quote = not in_quote
        elif character == "," and not in_quote:
            _add_segment(segments, formula[start:index])
            start = index + 1
        index += 1

    _add_segment(segments, formula[start:])
    return segments


def _add_segment(segments: List[str], segment: str) -> None:
    trimmed = segment.strip()
    if trimmed:
        segments.append(trimmed)


def ensure_defined_names(
    workbook_root: etree._Element, local_sheet_index: int, plan: A4PagePlan
) -> None:
    entries: List[Tuple[str, str]] = []
    if plan.print_area_formula:
        entries.append(("_xlnm.Print_Area", plan.print_area_formula))
    if plan.print_titles_formula:
        entries.append(("_xlnm.Print_Titles", plan.print_titles_formula))
    if not entries:
        return

    containers = _ensure_defined_name_containers(workbook_root)
    for name, formula in entries:
        for container in containers:
            existing = None
            for node in container.findall(qn("definedName")):
                if _int_or_none(node.get("localSheetId")) != local_sheet_index:
                    continue
                if (node.get("name") or "").lower() == name.lower():
                    existing = node
                    break

            if existing is None:
                element = etree.SubElement(container, qn("definedName"))
                element.set("name", name)
                element.set("localSheetId", str(local_sheet_index))
                element.text = formula
            elif name == "_xlnm.Print_Titles":
                _merge_print_titles(existing, formula)


def _merge_print_titles(existing: etree._Element, row_formula: str) -> None:
    current = (existing.text or "").strip()
    if not current:
        existing.text = row_formula
        return

    for segment in split_print_areas(current):
        bang = segment.rfind("!")
        range_text = (segment[bang + 1 :] if bang >= 0 else segment).strip()
        # 含数字即表示已覆盖具体行（整行区域或单元格区域），无需再补重复行。
        if any(character.isdigit() for character in range_text):
            return

    existing.text = current + "," + row_formula


def _ensure_defined_name_containers(workbook_root: etree._Element) -> List[etree._Element]:
    direct = workbook_root.find(qn("definedNames"))
    if direct is not None:
        return [direct]

    # 兼容分支已有定义名时，只在对应分支内补齐，绝不在根节点再造第二个容器。
    alternates = [
        alternate
        for alternate in workbook_root.findall("{%s}AlternateContent" % _MC_NS)
        if any(
            branch.tag in ("{%s}Choice" % _MC_NS, "{%s}Fallback" % _MC_NS)
            and branch.find(qn("definedNames")) is not None
            for branch in alternate
        )
    ]
    if alternates:
        containers: List[etree._Element] = []
        for alternate in alternates:
            for branch in alternate:
                if branch.tag not in ("{%s}Choice" % _MC_NS, "{%s}Fallback" % _MC_NS):
                    continue
                names = branch.find(qn("definedNames"))
                if names is None:
                    names = etree.Element(qn("definedNames"))
                    ooxml.insert_workbook_element_in_order(branch, names)
                containers.append(names)
        return containers

    created = etree.Element(qn("definedNames"))
    ooxml.insert_workbook_element_in_order(workbook_root, created)
    return [created]


def _find_defined_name_containers(workbook_root: etree._Element):
    direct = workbook_root.find(qn("definedNames"))
    if direct is not None:
        yield direct
        return

    for alternate in workbook_root.findall("{%s}AlternateContent" % _MC_NS):
        for branch in alternate:
            if branch.tag not in ("{%s}Choice" % _MC_NS, "{%s}Fallback" % _MC_NS):
                continue
            for names in branch.findall(qn("definedNames")):
                yield names


def _ensure_worksheet_elements(worksheet_root: etree._Element, name: str) -> List[etree._Element]:
    target = qn(name)
    existing = list(worksheet_root.findall(target))
    for alternate in worksheet_root.findall("{%s}AlternateContent" % _MC_NS):
        for branch in alternate:
            if branch.tag in ("{%s}Choice" % _MC_NS, "{%s}Fallback" % _MC_NS):
                existing.extend(branch.findall(target))

    if existing:
        return existing

    element = etree.Element(target)
    ooxml.insert_worksheet_element_in_order(worksheet_root, element)
    return [element]


def _clean_header_footer(header_footer: etree._Element) -> None:
    for name in _HEADER_FOOTER_ORDER:
        for slot in header_footer.findall(name):
            original = slot.text or ""
            cleaned = clean_header_footer_text(original)
            if cleaned != original:
                slot.text = cleaned


def clean_header_footer_text(text: str) -> str:
    """保留已有页眉页脚文字、位置与页码字段，只移除颜色代码并把西文字体统一为新罗马。"""
    if not text:
        return text

    result: List[str] = []
    section_has_font = False
    section_has_text = False
    position = 0
    length = len(text)

    def append_text(value: str) -> None:
        nonlocal section_has_font, section_has_text
        if not section_has_text and not value.isspace():
            if not section_has_font:
                result.append('&"%s,Regular"' % rules.get_target_western_font_name())
                section_has_font = True
            section_has_text = True
        result.append(value)

    while position < length:
        character = text[position]
        if character != "&":
            append_text(character)
            position += 1
            continue

        if position + 1 >= length:
            append_text(character)
            position += 1
            continue

        following = text[position + 1]
        if following == "&":
            append_text("&")
            append_text("&")
            position += 2
            continue

        if following in "LCRlcr":
            result.append("&" + following)
            section_has_font = False
            section_has_text = False
            position += 2
            continue

        if following in "Kk" and position + 7 < length:
            token = text[position + 2 : position + 8]
            if _is_hex_color(token) or _is_theme_color(token):
                position += 8
                continue

        if following == '"':
            closing = text.find('"', position + 2)
            if closing > position:
                result.append(_normalize_header_footer_font(text[position + 2 : closing]))
                section_has_font = True
                position = closing + 1
                continue

        if following.isascii() and following.isalnum():
            control = _HEADER_FOOTER_CONTROL_CODE.match(text, position)
            if control is not None:
                # 页码、总页数、工作表名等字段代码原样保留，且不作为普通文字触发字体前缀。
                result.append(control.group(0))
                position = control.end()
                continue

        result.append(character)
        position += 1

    return "".join(result)


def _is_hex_color(value: str) -> bool:
    return len(value) == 6 and all(character in "0123456789abcdefABCDEF" for character in value)


def _is_theme_color(value: str) -> bool:
    """Excel 主题色格式：两位十进制主题色索引 + 加号或减号 + 三位十进制明暗偏移。"""
    return (
        len(value) == 6
        and value[0].isdigit()
        and value[1].isdigit()
        and value[2] in "+-"
        and value[3:].isdigit()
    )


def _normalize_header_footer_font(font_spec: str) -> str:
    comma = font_spec.find(",")
    style = font_spec[comma + 1 :] if comma >= 0 else ""
    bold = "bold" in style.lower() or "加粗" in style or "粗体" in style
    italic = "italic" in style.lower() or "倾斜" in style or "斜体" in style
    style_name = "Bold Italic" if bold and italic else "Bold" if bold else "Italic" if italic else "Regular"
    return '&"%s,%s"' % (rules.get_target_western_font_name(), style_name)


def _margin(inches: float) -> str:
    return "%.4f" % inches


def _clone(element: etree._Element) -> etree._Element:
    return etree.fromstring(etree.tostring(element))


def _float_or_none(text: Optional[str]) -> Optional[float]:
    if text is None:
        return None
    try:
        return float(text.strip())
    except ValueError:
        return None


def _int_or_none(text: Optional[str]) -> Optional[int]:
    if text is None:
        return None
    try:
        return int(text.strip())
    except ValueError:
        return None
