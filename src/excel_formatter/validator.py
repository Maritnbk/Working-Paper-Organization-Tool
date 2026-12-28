"""成品完整性校验：确保改写只动了样式与版式，未破坏结构、值、公式与合并区。

对应参考项目 OpenXml/WorkbookIntegrityValidator.cs。
"""

from __future__ import annotations

import zipfile
from dataclasses import dataclass
from typing import Dict, Iterable, Iterator, List, Optional, Sequence, Set, Tuple

from lxml import etree

from . import ooxml, printer_settings, rules, styles
from .ooxml import SheetBounds, qn, rel_qn
from .package import Package

MAX_EXCEL_CELL_FORMATS = 65490

_SINGLETON_WORKSHEET_ELEMENTS = {
    qn(name)
    for name in (
        "sheetPr dimension sheetViews sheetFormatPr sheetData mergeCells printOptions "
        "pageMargins pageSetup headerFooter"
    ).split()
}

_CONTENT_TYPES_NS = ooxml.CONTENT_TYPES_NS
_MC_NS = ooxml.MARKUP_COMPATIBILITY_NS
_DRAWING_NS = ooxml.DRAWING_NS


class WorkbookIntegrityError(Exception):
    """成品与源工作簿在结构、值或格式上出现不允许的差异。"""


@dataclass(frozen=True)
class _FormulaSignature:
    text: str
    type: Optional[str]
    shared_index: Optional[str]
    reference: Optional[str]


@dataclass(frozen=True)
class _CellSignature:
    row: int
    column: int
    type: Optional[str]
    value: Optional[str]
    formula: Optional[_FormulaSignature]


# ---------------------------------------------------------------- 入口
def validate(source_path: str, output_path: str) -> None:
    try:
        with zipfile.ZipFile(source_path) as source, zipfile.ZipFile(output_path) as output:
            source_book, source_styles, source_strings = _read_workbook(source, require_styles=False)
            output_book, output_styles, output_strings = _read_workbook(output, require_styles=True)
            source_sheets = ooxml.read_worksheet_parts(source)
            output_sheets = ooxml.read_worksheet_parts(output)
            if _read_sheet_identities(source_book) != _read_sheet_identities(output_book) or (
                _sheet_signature(source_sheets) != _sheet_signature(output_sheets)
            ):
                raise WorkbookIntegrityError("工作表清单、顺序、标识或状态与源工作簿不一致。")

            _validate_workbook_structure(output_book)
            style_count, dxf_count = _validate_styles(output_styles)
            _validate_table_parts(output, dxf_count)

            precision_as_displayed = ooxml.is_precision_as_displayed(
                output_book
            ) or ooxml.is_precision_as_displayed(source_book)
            contains_format_dependent_formula = ooxml.contains_format_dependent_defined_name(
                source_book
            ) or any(
                ooxml.contains_format_dependent_formula(
                    _read_root(source, sheet.entry_path, qn("worksheet"))
                )
                for sheet in source_sheets
            )
            if contains_format_dependent_formula and (
                _read_differential_number_formats(source_styles)
                != _read_differential_number_formats(output_styles)
            ):
                raise WorkbookIntegrityError("工作簿包含依赖显示格式的公式，成品更改了差异样式的数字格式。")

            preserve_number_formats = precision_as_displayed or contains_format_dependent_formula
            if precision_as_displayed and contains_format_dependent_formula:
                preserve_reason = "以显示精度为准或依赖显示格式的公式"
            elif contains_format_dependent_formula:
                preserve_reason = "依赖显示格式的公式"
            else:
                preserve_reason = "以显示精度为准"

            for sheet in source_sheets:
                source_sheet = _read_root(source, sheet.entry_path, qn("worksheet"))
                output_sheet = _read_root(output, sheet.entry_path, qn("worksheet"))
                _validate_worksheet_structure(sheet.name, output_sheet)
                _validate_style_references(sheet.name, output_sheet, style_count, dxf_count)
                if _read_merge_references(source_sheet) != _read_merge_references(output_sheet):
                    raise WorkbookIntegrityError(
                        "工作表“%s”的合并单元格与源工作簿不一致。" % sheet.name
                    )

                _compare_cells(
                    sheet.name,
                    _read_cells(source_sheet, source_strings, None),
                    _read_cells(output_sheet, output_strings, style_count),
                )
                _validate_printer_orientation(sheet.name, output, sheet.entry_path, output_sheet)
                if preserve_number_formats:
                    _validate_number_formats_preserved(
                        sheet.name,
                        source_sheet,
                        source_styles,
                        output_sheet,
                        output_styles,
                        preserve_reason,
                        contains_format_dependent_formula,
                    )
    except WorkbookIntegrityError:
        raise
    except (etree.XMLSyntaxError, zipfile.BadZipFile, ValueError, OverflowError) as error:
        raise WorkbookIntegrityError("工作簿 XML 或压缩包校验失败：%s" % error) from error


# ---------------------------------------------------------------- 包读取
def _validate_printer_orientation(
    sheet_name: str, archive, entry_path: str, worksheet_root: etree._Element
) -> None:
    """确认 printerSettings 的 DEVMODE 方向与 pageSetup 一致。

    Excel 打印与分页预览以 DEVMODE 为准，两边不一致时宽表会被按错误方向
    分页，表现为内容被切断或整表竖向。
    """
    setup = worksheet_root.find(qn("pageSetup"))
    if setup is None:
        return

    path = printer_settings.resolve_printer_settings_path(archive, entry_path, worksheet_root)
    if path is None:
        return

    layout = printer_settings.read_devmode(archive.read(path))
    if layout is None:
        return

    declared = setup.get("orientation") or "portrait"
    expected = 2 if declared == "landscape" else 1
    if layout.orientation == expected:
        return

    raise WorkbookIntegrityError(
        "工作表“%s”的页面方向与打印设置不一致：pageSetup 为 %s，"
        "printerSettings 的 DEVMODE 为 %s。"
        % (sheet_name, declared, "纵向" if layout.orientation == 1 else "横向")
    )


def _read_root(archive, path: str, expected_tag: str) -> etree._Element:
    try:
        root = ooxml.load_xml_entry(archive, path)
    except ooxml.WorkbookFormatError as error:
        raise WorkbookIntegrityError(str(error)) from error
    if root.tag != expected_tag:
        raise WorkbookIntegrityError("工作簿部件 %s 的 XML 根节点无效。" % path)
    return root


def _read_workbook(archive, require_styles: bool):
    _read_root(
        archive,
        "[Content_Types].xml",
        "{%s}Types" % _CONTENT_TYPES_NS,
    )
    _read_root(archive, "_rels/.rels", "{%s}Relationships" % ooxml.PACKAGE_REL_NS)
    workbook_path = ooxml.resolve_workbook_part_path(archive)
    workbook_rels_path = ooxml.get_part_rels_path(workbook_path)
    if workbook_rels_path in set(archive.namelist()):
        _read_root(archive, workbook_rels_path, "{%s}Relationships" % ooxml.PACKAGE_REL_NS)

    styles_path = ooxml.find_workbook_relationship_target(archive, "/styles")
    if styles_path is None:
        candidate = ooxml.combine_part_path(workbook_path, "styles.xml")
        styles_path = candidate if candidate in set(archive.namelist()) else None
    if styles_path is not None:
        styles_root = _read_root(archive, styles_path, qn("styleSheet"))
    elif require_styles:
        raise WorkbookIntegrityError("工作簿缺少样式部件。")
    else:
        styles_root = None

    shared_strings_path = ooxml.find_workbook_relationship_target(archive, "/sharedStrings")
    if shared_strings_path is None:
        candidate = ooxml.combine_part_path(workbook_path, "sharedStrings.xml")
        shared_strings_path = candidate if candidate in set(archive.namelist()) else None
    strings_root = (
        _read_root(archive, shared_strings_path, qn("sst")) if shared_strings_path is not None else None
    )

    theme_path = ooxml.find_workbook_relationship_target(archive, "/theme")
    if theme_path is None:
        candidate = ooxml.combine_part_path(workbook_path, "theme/theme1.xml")
        theme_path = candidate if candidate in set(archive.namelist()) else None
    if theme_path is not None:
        _read_root(archive, theme_path, "{%s}theme" % _DRAWING_NS)

    return (
        _read_root(archive, workbook_path, qn("workbook")),
        styles_root,
        styles.read_shared_string_values(strings_root),
    )


def _sheet_signature(parts) -> List[Tuple[int, str, str, str, str]]:
    return [
        (part.local_sheet_index, part.sheet_id, part.name, part.state, part.entry_path)
        for part in parts
    ]


def _read_sheet_identities(workbook_root: etree._Element) -> List[Tuple[Optional[str], Optional[str], str]]:
    sheets = workbook_root.find(qn("sheets"))
    identities: List[Tuple[Optional[str], Optional[str], str]] = []
    for sheet in sheets if sheets is not None else []:
        identities.append((sheet.get("name"), sheet.get("sheetId"), sheet.get("state") or "visible"))
    return identities


# ---------------------------------------------------------------- 结构校验
def _workbook_order_index(tag: str) -> int:
    try:
        return ooxml.WORKBOOK_ORDER.index(tag)
    except ValueError:
        return -1


def _worksheet_order_index(tag: str) -> int:
    try:
        return ooxml.WORKSHEET_ORDER.index(tag)
    except ValueError:
        return -1


def _validate_workbook_structure(workbook_root: etree._Element) -> None:
    seen: Set[str] = set()
    last_order_index = -1
    has_direct_defined_names = False
    alternate_defined_names = 0
    alternate_tag = "{%s}AlternateContent" % _MC_NS

    for child in workbook_root:
        if child.tag == alternate_tag:
            contains_defined_names = False
            for branch in child:
                if branch.tag not in ("{%s}Choice" % _MC_NS, "{%s}Fallback" % _MC_NS):
                    continue
                branch_seen: Set[str] = set()
                branch_order_index = -1
                for inner in branch:
                    inner_order_index = _workbook_order_index(inner.tag)
                    if inner_order_index >= 0:
                        if inner_order_index < branch_order_index:
                            raise WorkbookIntegrityError(
                                "工作簿兼容分支节点顺序不符合 OpenXML 规范：%s。" % _local(inner.tag)
                            )
                        branch_order_index = inner_order_index
                        if inner.tag in branch_seen:
                            raise WorkbookIntegrityError(
                                "工作簿兼容分支内存在重复的结构节点：%s。" % _local(inner.tag)
                            )
                        branch_seen.add(inner.tag)

                    if inner.tag == qn("definedNames"):
                        contains_defined_names = True

            if contains_defined_names:
                alternate_defined_names += 1

            minimum, maximum = ooxml.get_element_order_span(child, ooxml.WORKBOOK_ORDER)
            if maximum >= 0:
                if minimum < last_order_index:
                    raise WorkbookIntegrityError("工作簿兼容分支节点顺序不符合 OpenXML 规范。")
                last_order_index = max(last_order_index, maximum)
            continue

        order_index = _workbook_order_index(child.tag)
        if order_index >= 0 and child.tag in seen:
            raise WorkbookIntegrityError("工作簿存在重复的结构节点：%s。" % _local(child.tag))
        seen.add(child.tag)

        if child.tag == qn("definedNames"):
            has_direct_defined_names = True

        if order_index >= 0:
            if order_index < last_order_index:
                raise WorkbookIntegrityError(
                    "工作簿节点顺序不符合 OpenXML 规范：%s。" % _local(child.tag)
                )
            last_order_index = order_index

    if has_direct_defined_names and alternate_defined_names > 0:
        raise WorkbookIntegrityError(
            "工作簿根节点与兼容分支同时存在定义名容器，展开后会出现重复的 definedNames。"
        )
    if alternate_defined_names > 1:
        raise WorkbookIntegrityError(
            "工作簿多个兼容分支同时定义了定义名容器，展开后会出现重复的 definedNames。"
        )


def _validate_worksheet_structure(sheet_name: str, worksheet_root: etree._Element) -> None:
    for cols in worksheet_root.findall(qn("cols")):
        if not cols.findall(qn("col")):
            raise WorkbookIntegrityError(
                "工作表“%s”的列宽容器不含任何列定义，不符合 OpenXML 规范。" % sheet_name
            )

    seen: Set[str] = set()
    last_order_index = -1
    alternate_tag = "{%s}AlternateContent" % _MC_NS
    for child in worksheet_root:
        if child.tag == alternate_tag:
            branch_singletons: Set[str] = set()
            for branch in child:
                if branch.tag not in ("{%s}Choice" % _MC_NS, "{%s}Fallback" % _MC_NS):
                    continue
                for inner in branch:
                    if inner.tag in _SINGLETON_WORKSHEET_ELEMENTS:
                        branch_singletons.add(inner.tag)

            for singleton in branch_singletons:
                if singleton in seen:
                    raise WorkbookIntegrityError(
                        "工作表“%s”存在重复的结构节点：%s。" % (sheet_name, _local(singleton))
                    )
                seen.add(singleton)

            minimum, maximum = ooxml.get_element_order_span(child, ooxml.WORKSHEET_ORDER)
            if maximum >= 0:
                if minimum < last_order_index:
                    raise WorkbookIntegrityError(
                        "工作表“%s”兼容分支节点顺序不符合 OpenXML 规范。" % sheet_name
                    )
                last_order_index = max(last_order_index, maximum)
            continue

        if child.tag in _SINGLETON_WORKSHEET_ELEMENTS:
            if child.tag in seen:
                raise WorkbookIntegrityError(
                    "工作表“%s”存在重复的结构节点：%s。" % (sheet_name, _local(child.tag))
                )
            seen.add(child.tag)

        order_index = _worksheet_order_index(child.tag)
        if order_index >= 0:
            if order_index < last_order_index:
                raise WorkbookIntegrityError(
                    "工作表“%s”节点顺序不符合 OpenXML 规范：%s。" % (sheet_name, _local(child.tag))
                )
            last_order_index = order_index


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


# ---------------------------------------------------------------- 样式校验
def _validate_styles(styles_root: Optional[etree._Element]) -> Tuple[int, int]:
    if styles_root is None:
        raise WorkbookIntegrityError("工作簿缺少样式部件。")

    font_count = len(styles_root.findall("%s/%s" % (qn("fonts"), qn("font"))))
    fill_count = len(styles_root.findall("%s/%s" % (qn("fills"), qn("fill"))))
    border_count = len(styles_root.findall("%s/%s" % (qn("borders"), qn("border"))))
    if fill_count < 2:
        raise WorkbookIntegrityError("成品样式表缺少两项基础填充。")

    cell_style_count = 0
    for table_name in ("cellXfs", "cellStyleXfs"):
        table = styles_root.find(qn(table_name))
        if table is None:
            continue
        for xf in table.findall(qn("xf")):
            _check_index(xf, "fontId", font_count, "字体索引")
            _check_index(xf, "fillId", fill_count, "填充索引")
            _check_index(xf, "borderId", border_count, "边框索引")
            if table_name == "cellXfs":
                cell_style_count += 1

    if cell_style_count > MAX_EXCEL_CELL_FORMATS:
        raise WorkbookIntegrityError(
            "成品单元格样式数量（%d）超过 Excel 上限（%d）。" % (cell_style_count, MAX_EXCEL_CELL_FORMATS)
        )

    dxfs = styles_root.find(qn("dxfs"))
    dxf_count = len(dxfs.findall(qn("dxf"))) if dxfs is not None else 0
    return cell_style_count, dxf_count


def _check_index(element: etree._Element, attribute: str, count: int, description: str) -> None:
    raw = element.get(attribute)
    if raw is None:
        return
    index = _int_or_none(raw)
    if index is None or index < 0 or index >= count:
        raise WorkbookIntegrityError(
            "成品%s %s=%s 超出表中 %d 项的范围。" % (description, attribute, raw, count)
        )


def _validate_style_references(
    sheet_name: str, worksheet_root: etree._Element, cell_style_count: int, dxf_count: int
) -> None:
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        _check_index(row, "s", cell_style_count, "工作表“%s”的行样式索引" % sheet_name)
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            _check_index(
                cell,
                "s",
                cell_style_count,
                "工作表“%s”的单元格 %s%d 样式索引" % (sheet_name, ooxml.index_to_column_name(column), row_index),
            )

    for col in worksheet_root.iter(qn("col")):
        _check_index(col, "style", cell_style_count, "工作表“%s”的列样式索引" % sheet_name)

    for rule in worksheet_root.iter(qn("cfRule")):
        raw = rule.get("dxfId")
        if raw is None:
            continue
        dxf_id = _int_or_none(raw)
        if dxf_id is None or dxf_id < 0 or dxf_id >= dxf_count:
            raise WorkbookIntegrityError(
                "工作表“%s”的条件格式 dxfId=%s 超出成品 %d 项差异样式的范围。"
                % (sheet_name, raw, dxf_count)
            )


def _validate_table_parts(archive, dxf_count: int) -> None:
    for entry_path in _collect_table_entry_paths(archive):
        try:
            document = ooxml.load_xml_entry(archive, entry_path)
        except ooxml.WorkbookFormatError as error:
            raise WorkbookIntegrityError(str(error)) from error

        for element in document.iter():
            raw = element.get("dxfId")
            if raw is None:
                continue
            dxf_id = _int_or_none(raw)
            if dxf_id is None or dxf_id < 0 or dxf_id >= dxf_count:
                raise WorkbookIntegrityError(
                    "表格部件 %s 的差异样式 dxfId=%s 超出成品 %d 项范围。"
                    % (entry_path, raw, dxf_count)
                )

        for table_style in document.iter(qn("tableStyleInfo")):
            name = table_style.get("name")
            if name is not None and (not name.strip() or len(name) > 255):
                raise WorkbookIntegrityError(
                    "表格部件 %s 的 tableStyleInfo 名称不能为空白且长度不能超过 255。" % entry_path
                )
            for attribute_name in (
                "showFirstColumn",
                "showLastColumn",
                "showRowStripes",
                "showColumnStripes",
            ):
                value = table_style.get(attribute_name)
                if value is not None and value not in ("0", "1", "true", "false"):
                    raise WorkbookIntegrityError(
                        "表格部件 %s 的 tableStyleInfo %s 属性值“%s”不是合法的 OOXML 布尔值。"
                        % (entry_path, attribute_name, value)
                    )


def _collect_table_entry_paths(archive) -> List[str]:
    paths: Set[str] = set()
    names = set(archive.namelist())
    for sheet in ooxml.read_worksheet_parts(archive):
        rels_path = ooxml.get_part_rels_path(sheet.entry_path)
        if rels_path not in names:
            continue
        try:
            rels_root = ooxml.load_xml_entry(archive, rels_path)
        except ooxml.WorkbookFormatError:
            continue
        for relationship in rels_root.findall("{%s}Relationship" % ooxml.PACKAGE_REL_NS):
            rel_type = relationship.get("Type")
            if rel_type is None or not rel_type.lower().endswith("/table"):
                continue
            try:
                target = ooxml.resolve_part_path(
                    sheet.entry_path, relationship.get("Target") or "", relationship.get("TargetMode")
                )
            except ooxml.WorkbookFormatError:
                continue
            if target in names:
                paths.add(target)

    for name in names:
        lowered = name.lower()
        if lowered.startswith("xl/tables/") and lowered.endswith(".xml"):
            paths.add(name)

    return sorted(paths)


def _read_differential_number_formats(
    styles_root: Optional[etree._Element],
) -> List[Tuple[int, Optional[str], Optional[str]]]:
    if styles_root is None:
        return []
    dxfs = styles_root.find(qn("dxfs"))
    if dxfs is None:
        return []
    entries: List[Tuple[int, Optional[str], Optional[str]]] = []
    for index, dxf in enumerate(dxfs.findall(qn("dxf"))):
        for number_format in dxf.findall(qn("numFmt")):
            entries.append((index, number_format.get("numFmtId"), number_format.get("formatCode")))
    return entries


# ---------------------------------------------------------------- 值校验
def _read_merge_references(worksheet_root: etree._Element) -> List[str]:
    merges = worksheet_root.find(qn("mergeCells"))
    if merges is None:
        return []
    return sorted(merge.get("ref") or "" for merge in merges.findall(qn("mergeCell")))


def _read_cells(
    worksheet_root: etree._Element, shared_strings: Sequence[str], style_count: Optional[int]
) -> Iterator[_CellSignature]:
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            if style_count is not None:
                raw_style = cell.get("s")
                if raw_style is not None:
                    index = _int_or_none(raw_style)
                    if index is None or index < 0 or index >= style_count:
                        raise WorkbookIntegrityError(
                            "成品单元格 %s%d 样式索引 s=%s 超出表中 %d 项的范围。"
                            % (ooxml.index_to_column_name(column), row_index, raw_style, style_count)
                        )

            cell_type = cell.get("t") or "n"
            value_element = cell.find(qn("v"))
            value = value_element.text if value_element is not None else None
            if cell_type == "inlineStr":
                value = ooxml.read_rich_text(cell.find(qn("is")))
            elif cell_type == "s" and value:
                string_index = _int_or_none(value)
                if string_index is None or string_index < 0 or string_index >= len(shared_strings):
                    raise WorkbookIntegrityError("工作表单元格引用了无效的共享字符串索引 %s。" % value)
                value = shared_strings[string_index]

            formula_element = cell.find(qn("f"))
            formula = (
                _FormulaSignature(
                    formula_element.text or "",
                    formula_element.get("t"),
                    formula_element.get("si"),
                    formula_element.get("ref"),
                )
                if formula_element is not None
                else None
            )
            if formula is not None or value:
                yield _CellSignature(
                    row_index,
                    column,
                    cell_type if value else None,
                    value or None,
                    formula,
                )


def _compare_cells(
    sheet_name: str,
    source_cells: Iterable[_CellSignature],
    output_cells: Iterable[_CellSignature],
) -> None:
    source = list(source_cells)
    output = list(output_cells)
    for position in range(max(len(source), len(output))):
        left = source[position] if position < len(source) else None
        right = output[position] if position < len(output) else None
        if left == right:
            continue

        cell = left if left is not None else right
        if left is None or right is None:
            formula_changed = cell.formula is not None
        else:
            formula_changed = left.formula != right.formula
        subject = "公式" if formula_changed else "单元格值"
        raise WorkbookIntegrityError(
            "工作表“%s”的 %s%d %s与源工作簿不一致。"
            % (sheet_name, ooxml.index_to_column_name(cell.column), cell.row, subject)
        )


def _validate_number_formats_preserved(
    sheet_name: str,
    source_sheet: etree._Element,
    source_styles: Optional[etree._Element],
    output_sheet: etree._Element,
    output_styles: Optional[etree._Element],
    reason: str,
    preserve_format_colors: bool,
) -> None:
    source_formats = _read_numeric_number_formats(source_sheet, source_styles, preserve_format_colors)
    output_formats = _read_numeric_number_formats(output_sheet, output_styles, preserve_format_colors)
    for cell, source_format in source_formats.items():
        output_format = output_formats.get(cell)
        if output_format is not None and output_format != source_format:
            raise WorkbookIntegrityError(
                "工作簿%s，在工作表“%s”的 %s%d 改变了数字格式，可能影响公式重算结果。"
                % (
                    reason,
                    sheet_name,
                    ooxml.index_to_column_name(cell[1]),
                    cell[0],
                )
            )


def _read_numeric_number_formats(
    worksheet_root: etree._Element,
    styles_root: Optional[etree._Element],
    preserve_format_colors: bool,
) -> Dict[Tuple[int, int], str]:
    cell_styles = _children(_child(styles_root, "cellXfs"), "xf")
    parents = _children(_child(styles_root, "cellStyleXfs"), "xf")

    custom_formats: Dict[int, str] = {}
    for number_format in _children(_child(styles_root, "numFmts"), "numFmt"):
        format_id = _int_or_none(number_format.get("numFmtId"))
        code = number_format.get("formatCode")
        if format_id is None or code is None:
            continue
        custom_formats[format_id] = "code:" + (
            code if preserve_format_colors else rules.NUMBER_FORMAT_COLOR_TOKEN.sub("", code)
        )

    formats: Dict[Tuple[int, int], str] = {}
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            if not _is_numeric(cell) and not (preserve_format_colors and cell.find(qn("f")) is not None):
                continue

            style_index = _int_or_none(cell.get("s")) or 0
            if cell_styles and (style_index < 0 or style_index >= len(cell_styles)):
                formats[(row_index, column)] = "#invalid"
                continue

            format_id = (
                _effective_number_format(cell_styles[style_index], parents) if cell_styles else 0
            )
            formats[(row_index, column)] = custom_formats.get(format_id, "#%d" % format_id)

    return formats


def _child(parent: Optional[etree._Element], name: str) -> Optional[etree._Element]:
    return parent.find(qn(name)) if parent is not None else None


def _children(parent: Optional[etree._Element], name: str) -> List[etree._Element]:
    return list(parent.findall(qn(name))) if parent is not None else []


def _effective_number_format(xf: etree._Element, parents: Sequence[etree._Element]) -> int:
    """与参考项目 GetEffectiveNumberFormat 一致：未应用或未声明时回退到 xfId 指向的父样式。"""
    format_id = _int_or_none(xf.get("numFmtId"))
    if (format_id is None or ooxml.is_false_attribute(xf, "applyNumberFormat")) and parents:
        parent_id = _int_or_none(xf.get("xfId"))
        if parent_id is not None and 0 <= parent_id < len(parents):
            return _int_or_none(parents[parent_id].get("numFmtId")) or 0
    return format_id or 0


def _is_numeric(cell: etree._Element) -> bool:
    cell_type = cell.get("t")
    if cell_type not in (None, "n"):
        return False
    if cell.find(qn("f")) is not None:
        return True
    value_element = cell.find(qn("v"))
    text = value_element.text if value_element is not None else None
    if text is None:
        return False
    try:
        value = float(text)
    except ValueError:
        return False
    return value == value and value not in (float("inf"), float("-inf"))


def _int_or_none(text: Optional[str]) -> Optional[int]:
    if text is None:
        return None
    try:
        return int(text.strip())
    except (TypeError, ValueError):
        return None
