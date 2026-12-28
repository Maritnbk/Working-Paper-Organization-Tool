"""OOXML 包读写、命名空间、元素顺序与引用解析。

对应参考项目 Core/OpenXml/OpenXmlPackageHelper.cs。
"""

from __future__ import annotations

import io
import os
import posixpath
import re
import zipfile
from dataclasses import dataclass
from typing import Dict, Iterable, Iterator, List, Optional, Protocol, Sequence, Tuple

from lxml import etree

SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
STRICT_SPREADSHEET_NS = "http://purl.oclc.org/ooxml/spreadsheetml/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
MARKUP_COMPATIBILITY_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

DEFAULT_WORKBOOK_PATH = "xl/workbook.xml"
MAX_COLUMN = 16384
MAX_ROW = 1048576

UNSUPPORTED_CORE_ALTERNATE_CONTENT_MESSAGE = (
    "检测到工作簿核心结构位于特殊兼容分支，为避免损坏文件已自动跳过；"
    "建议在 Excel 中另存为标准工作簿后再处理"
)

_CELL_FUNCTION_CALL = re.compile(r'(?P<call>\bCELL\s*\()|"(?:[^"]|"")*"|\'(?:[^\']|\'\')*\'', re.IGNORECASE)

_OLE2_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def qn(tag: str) -> str:
    """把 'sheetPr' 转成 '{spreadsheet}sheetPr'。"""
    return "{%s}%s" % (SPREADSHEET_NS, tag)


def rel_qn(tag: str) -> str:
    return "{%s}%s" % (REL_NS, tag)


def _spreadsheet_order(names: str) -> List[str]:
    return [qn(name) for name in names.split()]


WORKSHEET_ORDER: List[str] = _spreadsheet_order(
    "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges "
    "scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting "
    "dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties "
    "cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects "
    "controls webPublishItems tableParts extLst"
)

_AC_ABS_PATH = "{http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac}absPath"

WORKBOOK_ORDER: List[str] = (
    _spreadsheet_order("fileVersion fileSharing workbookPr")
    + [_AC_ABS_PATH]
    + _spreadsheet_order(
        "workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr "
        "oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes webPublishing fileRecoveryPr "
        "webPublishObjects extLst"
    )
)

FONT_ORDER: List[str] = _spreadsheet_order(
    "b i strike condense extend outline shadow u vertAlign sz color name family charset scheme"
)


class PackageLike(Protocol):
    """xlsx 包的最小读写协议：zipfile.ZipFile 与 Package 都满足。"""

    def namelist(self) -> List[str]: ...

    def read(self, name: str) -> bytes: ...

    def writestr(self, name: str, data: bytes) -> None: ...


class UnsupportedWorkbookStructureError(Exception):
    """工作簿使用了当前无法安全改写的非标准底层结构。"""


class WorkbookFormatError(Exception):
    """工作簿格式不合法或部件损坏。"""


@dataclass(frozen=True)
class WorksheetPartInfo:
    local_sheet_index: int
    sheet_id: str
    name: str
    state: str
    entry_path: str


@dataclass(frozen=True)
class SheetBounds:
    min_row: int
    max_row: int
    min_column: int
    max_column: int
    is_empty: bool

    @staticmethod
    def empty() -> "SheetBounds":
        return SheetBounds(0, 0, 0, 0, True)


# ---------------------------------------------------------------- 文件校验
def is_ole2_encrypted_or_legacy_file(file_path: str) -> bool:
    try:
        with open(file_path, "rb") as stream:
            return stream.read(8) == _OLE2_SIGNATURE
    except OSError:
        return False


def ensure_valid_xlsx_file(file_path: str) -> None:
    if not os.path.exists(file_path):
        raise WorkbookFormatError("找不到工作簿。")

    if not file_path.lower().endswith(".xlsx"):
        raise WorkbookFormatError("仅支持 .xlsx 工作簿。")

    if os.path.basename(file_path).startswith("~$"):
        raise WorkbookFormatError("不能处理 Excel 临时锁定文件。")

    if is_ole2_encrypted_or_legacy_file(file_path):
        raise WorkbookFormatError("文件已加密或为旧版 Excel 格式，请另存为未加密的 .xlsx 工作簿。")

    try:
        archive = zipfile.ZipFile(file_path)
    except zipfile.BadZipFile as error:
        raise WorkbookFormatError("文件不是有效的 .xlsx 压缩包。") from error

    with archive:
        names = set(archive.namelist())
        workbook_path = resolve_workbook_part_path(archive)
        has_workbook = workbook_path in names
        is_strict = False
        try:
            if has_workbook:
                workbook = load_xml_entry(archive, workbook_path)
                is_strict = workbook.tag.startswith("{%s}" % STRICT_SPREADSHEET_NS)
                if not is_strict:
                    if contains_core_structure_in_alternate_content(workbook):
                        raise UnsupportedWorkbookStructureError(UNSUPPORTED_CORE_ALTERNATE_CONTENT_MESSAGE)

                    if get_part_rels_path(workbook_path) in names:
                        for part in read_worksheet_parts(archive):
                            if contains_core_structure_in_alternate_content(
                                load_xml_entry(archive, part.entry_path)
                            ):
                                raise UnsupportedWorkbookStructureError(
                                    UNSUPPORTED_CORE_ALTERNATE_CONTENT_MESSAGE
                                )
        except etree.XMLSyntaxError as error:
            raise WorkbookFormatError("工作簿内部 XML 结构已损坏。") from error

    if not has_workbook:
        raise WorkbookFormatError("文件缺少工作簿部件，不是有效的 .xlsx 文件。")

    if is_strict:
        raise WorkbookFormatError(
            "暂不支持 Strict Open XML（严格开放格式）工作簿，请在 Excel 中另存为常规 .xlsx 工作簿后再处理。"
        )


# ---------------------------------------------------------------- 部件定位
def _rels_relationships(root: etree._Element) -> List[etree._Element]:
    return root.findall("{%s}Relationship" % PACKAGE_REL_NS)


def _required_attribute(element: etree._Element, name: str) -> str:
    value = element.get(name)
    if value:
        return value
    raise WorkbookFormatError(
        "工作簿部件的 %s 缺少 %s 属性。" % (etree.QName(element).localname, etree.QName(name).localname)
    )


def resolve_workbook_part_path(archive: "PackageLike") -> str:
    """沿包级 officeDocument 关系定位真实工作簿主部件，缺失时回退标准路径。"""
    names = set(archive.namelist())
    if "_rels/.rels" in names:
        root = load_xml_entry(archive, "_rels/.rels")
        for relationship in _rels_relationships(root):
            rel_type = relationship.get("Type")
            if not rel_type or not rel_type.lower().endswith("/officedocument"):
                continue

            target = _required_attribute(relationship, "Target")
            entry_path = resolve_part_path("", target, relationship.get("TargetMode"))
            if entry_path in names:
                return entry_path

    return DEFAULT_WORKBOOK_PATH


def find_workbook_relationship_target(archive: "PackageLike", relationship_type_suffix: str) -> Optional[str]:
    workbook_path = resolve_workbook_part_path(archive)
    rels_path = get_part_rels_path(workbook_path)
    if rels_path not in set(archive.namelist()):
        return None

    names = set(archive.namelist())
    root = load_xml_entry(archive, rels_path)
    for relationship in _rels_relationships(root):
        rel_type = relationship.get("Type")
        if rel_type and rel_type.lower().endswith(relationship_type_suffix.lower()):
            target = _required_attribute(relationship, "Target")
            entry_path = resolve_part_path(workbook_path, target, relationship.get("TargetMode"))
            if entry_path in names:
                return entry_path

    return None


def ensure_styles_part(archive: "PackageLike") -> str:
    existing = find_workbook_relationship_target(archive, "/styles")
    if existing is not None:
        return existing

    workbook_path = resolve_workbook_part_path(archive)
    styles_path = combine_part_path(workbook_path, "styles.xml")
    if styles_path in set(archive.namelist()):
        return styles_path

    styles_doc = build_minimal_styles_document()
    save_xml_entry(archive, styles_path, styles_doc)

    rels_path = get_part_rels_path(workbook_path)
    names = set(archive.namelist())
    if rels_path in names:
        rels_doc = load_xml_entry(archive, rels_path)
        used_ids = {
            relationship.get("Id")
            for relationship in _rels_relationships(rels_doc)
            if relationship.get("Id")
        }
        id_number = 1
        while "rId%d" % id_number in used_ids:
            id_number += 1

        relationship = etree.SubElement(rels_doc, "{%s}Relationship" % PACKAGE_REL_NS)
        relationship.set("Id", "rId%d" % id_number)
        relationship.set("Type", REL_NS + "/styles")
        relationship.set("Target", posixpath.basename(styles_path))
        save_xml_entry(archive, rels_path, rels_doc)

    if "[Content_Types].xml" in names:
        content_types = load_xml_entry(archive, "[Content_Types].xml")
        part_name = "/" + styles_path
        has_override = any(
            (override.get("PartName") or "").lower() == part_name.lower()
            for override in content_types.findall("{%s}Override" % CONTENT_TYPES_NS)
        )
        if not has_override:
            override = etree.SubElement(content_types, "{%s}Override" % CONTENT_TYPES_NS)
            override.set("PartName", part_name)
            override.set(
                "ContentType",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
            )
            save_xml_entry(archive, "[Content_Types].xml", content_types)

    return styles_path


def build_minimal_styles_document() -> etree._Element:
    spreadsheet = "{%s}" % SPREADSHEET_NS
    root = etree.Element(spreadsheet + "styleSheet", nsmap={None: SPREADSHEET_NS})

    fonts = etree.SubElement(root, spreadsheet + "fonts")
    fonts.set("count", "1")
    font = etree.SubElement(fonts, spreadsheet + "font")
    size = etree.SubElement(font, spreadsheet + "sz")
    size.set("val", "11")
    color = etree.SubElement(font, spreadsheet + "color")
    color.set("rgb", "FF000000")
    name = etree.SubElement(font, spreadsheet + "name")
    name.set("val", "Times New Roman")

    fills = etree.SubElement(root, spreadsheet + "fills")
    fills.set("count", "2")
    fill = etree.SubElement(fills, spreadsheet + "fill")
    pattern = etree.SubElement(fill, spreadsheet + "patternFill")
    pattern.set("patternType", "none")
    fill = etree.SubElement(fills, spreadsheet + "fill")
    pattern = etree.SubElement(fill, spreadsheet + "patternFill")
    pattern.set("patternType", "gray125")

    borders = etree.SubElement(root, spreadsheet + "borders")
    borders.set("count", "1")
    border = etree.SubElement(borders, spreadsheet + "border")
    for side in ("left", "right", "top", "bottom", "diagonal"):
        etree.SubElement(border, spreadsheet + side)

    cell_style_xfs = etree.SubElement(root, spreadsheet + "cellStyleXfs")
    cell_style_xfs.set("count", "1")
    xf = etree.SubElement(cell_style_xfs, spreadsheet + "xf")
    xf.set("numFmtId", "0")
    xf.set("fontId", "0")
    xf.set("fillId", "0")
    xf.set("borderId", "0")

    cell_xfs = etree.SubElement(root, spreadsheet + "cellXfs")
    cell_xfs.set("count", "1")
    xf = etree.SubElement(cell_xfs, spreadsheet + "xf")
    xf.set("numFmtId", "0")
    xf.set("fontId", "0")
    xf.set("fillId", "0")
    xf.set("borderId", "0")
    xf.set("xfId", "0")

    return root


def resolve_part_path(base_part_path: str, target: str, target_mode: Optional[str]) -> str:
    """把相对目标解析为包内部件路径；targetMode 为 External 时拒绝。"""
    if (
        target_mode == "External"
        or target.startswith("//")
        or ":" in target
        or "\\" in target
        or "?" in target
        or "#" in target
    ):
        raise WorkbookFormatError("部件路径无效：%s" % target)

    base_dir = posixpath.dirname(base_part_path)
    if target.startswith("/"):
        resolved = target.lstrip("/")
    else:
        resolved = posixpath.normpath(posixpath.join(base_dir, target)) if base_dir else posixpath.normpath(target)
        if resolved.startswith("../") or resolved == "..":
            raise WorkbookFormatError("部件路径无效：%s" % target)

    return resolved.lstrip("/")


def get_part_rels_path(part_path: str) -> str:
    directory, file_name = posixpath.split(part_path)
    prefix = directory + "/" if directory else ""
    return prefix + "_rels/" + file_name + ".rels"


def combine_part_path(base_part_path: str, relative_path: str) -> str:
    directory = posixpath.dirname(base_part_path)
    if relative_path.startswith("/"):
        return relative_path.lstrip("/")
    return directory + "/" + relative_path if directory else relative_path


# ---------------------------------------------------------------- 布尔属性
_TRUE_LITERALS = frozenset({"1", "true", "on", "yes"})
_FALSE_LITERALS = frozenset({"0", "false", "off", "no"})


def is_true_attribute(element: Optional[etree._Element], name: str) -> bool:
    """等价于 C# 的 `(bool?)element.Attribute(name) == true`。

    OOXML 里布尔属性允许写 1/0 与 true/false，Excel 自己两种都会产出，
    只认 "1" 会漏掉 hidden="true" 这类写法。
    """
    if element is None:
        return False
    value = element.get(name)
    return value is not None and value.strip().lower() in _TRUE_LITERALS


def is_false_attribute(element: Optional[etree._Element], name: str) -> bool:
    """显式为假（0/false）；属性缺失不算假，调用方按继承处理。"""
    if element is None:
        return False
    value = element.get(name)
    return value is not None and value.strip().lower() in _FALSE_LITERALS


# ---------------------------------------------------------------- 精度与兼容结构
def is_precision_as_displayed(workbook_root: etree._Element) -> bool:
    """仅当 calcPr/@fullPrecision 显式为 0 或 false 时才算启用“以显示精度为准”。"""
    calc_pr = workbook_root.find(qn("calcPr"))
    if calc_pr is None:
        return False
    value = calc_pr.get("fullPrecision")
    return value is not None and value.lower() in ("0", "false")


def contains_core_structure_in_alternate_content(root: etree._Element) -> bool:
    """判断工作簿或工作表是否把核心结构放进了兼容分支。"""
    for alternate in root.iter("{%s}AlternateContent" % MARKUP_COMPATIBILITY_NS):
        if any(
            ancestor.tag == qn("extLst")
            for ancestor in alternate.iterancestors()
        ):
            continue

        for branch in alternate:
            if branch.tag not in (
                "{%s}Choice" % MARKUP_COMPATIBILITY_NS,
                "{%s}Fallback" % MARKUP_COMPATIBILITY_NS,
            ):
                continue

            for element in branch.iter():
                if _is_core_structure_element(element.tag):
                    return True

    return False


def _is_core_structure_element(tag: str) -> bool:
    if not tag.startswith("{%s}" % SPREADSHEET_NS):
        return False
    if tag == qn("extLst"):
        return False
    return tag in WORKBOOK_ORDER or tag in WORKSHEET_ORDER or tag in (qn("row"), qn("c"))


def contains_format_dependent_formula(worksheet_root: etree._Element) -> bool:
    """扫描工作表中的全部公式，判断是否存在依赖单元格显示格式的公式（如 CELL 函数）。"""
    return any(
        _contains_format_dependent_formula_text(formula.text)
        for formula in worksheet_root.iter(qn("f"))
    )


def contains_format_dependent_defined_name(workbook_root: etree._Element) -> bool:
    names = workbook_root.find(qn("definedNames"))
    if names is None:
        return False
    return any(
        _contains_format_dependent_formula_text(name.text)
        for name in names.findall(qn("definedName"))
    )


def _contains_format_dependent_formula_text(formula: Optional[str]) -> bool:
    if not formula:
        return False
    return any(match.group("call") for match in _CELL_FUNCTION_CALL.finditer(formula))


# ---------------------------------------------------------------- 行/列枚举
def resolve_row_index(row: etree._Element, previous_row: int) -> int:
    explicit = row.get("r")
    if explicit is not None:
        try:
            return int(explicit)
        except ValueError:
            return previous_row + 1

    first = row.find(qn("c"))
    if first is not None:
        address = first.get("r")
        if address:
            try:
                return parse_cell_reference(address)[0]
            except (ValueError, WorkbookFormatError):
                return previous_row + 1

    return previous_row + 1


def resolve_column_index(cell: etree._Element, previous_column: int) -> int:
    address = cell.get("r")
    if address:
        try:
            return parse_cell_reference(address)[1]
        except (ValueError, WorkbookFormatError):
            return previous_column + 1
    return previous_column + 1


def enumerate_all_rows(worksheet_root: etree._Element) -> Iterator[etree._Element]:
    """按文档顺序取得工作表全部行（含 mc:AlternateContent 各分支）。"""
    return worksheet_root.iter(qn("row"))


def enumerate_all_cells(row: etree._Element) -> Iterator[etree._Element]:
    """按文档顺序取得某行全部单元格（含 mc:AlternateContent 各分支）。"""
    return row.iter(qn("c"))


def enumerate_analysis_rows(worksheet_root: etree._Element) -> Iterator[etree._Element]:
    """分析场景只取兼容分支中第一个有效分支，避免 Choice 与 Fallback 重复计数。"""
    return _enumerate_analysis_elements(worksheet_root, qn("row"))


def enumerate_analysis_cells(row: etree._Element) -> Iterator[etree._Element]:
    return _enumerate_analysis_elements(row, qn("c"))


def _enumerate_analysis_elements(container: etree._Element, target: str) -> Iterator[etree._Element]:
    for child in container:
        if child.tag == "{%s}AlternateContent" % MARKUP_COMPATIBILITY_NS:
            branch = next(
                (
                    node
                    for node in child
                    if node.tag
                    in (
                        "{%s}Choice" % MARKUP_COMPATIBILITY_NS,
                        "{%s}Fallback" % MARKUP_COMPATIBILITY_NS,
                    )
                ),
                None,
            )
            if branch is not None:
                yield from _enumerate_analysis_elements(branch, target)
            continue

        if child.tag == target:
            yield child
            continue

        yield from _enumerate_analysis_elements(child, target)


# ---------------------------------------------------------------- XML 读写
def load_xml_entry(archive: "PackageLike", entry_path: str) -> etree._Element:
    if entry_path not in set(archive.namelist()):
        raise WorkbookFormatError("工作簿缺少部件：%s" % entry_path)

    parser = etree.XMLParser(remove_blank_text=False, huge_tree=True, resolve_entities=False)
    return etree.fromstring(archive.read(entry_path), parser=parser)


def serialize_xml(document: etree._Element) -> bytes:
    return etree.tostring(document, xml_declaration=True, encoding="UTF-8", standalone=True)


def save_xml_entry(archive: "PackageLike", entry_path: str, document: etree._Element) -> None:
    """先完成 XML 序列化，防止序列化失败时损坏现有部件。"""
    payload = serialize_xml(document)
    archive.writestr(entry_path, payload)


def read_worksheet_parts(archive: "PackageLike") -> List[WorksheetPartInfo]:
    workbook_path = resolve_workbook_part_path(archive)
    workbook = load_xml_entry(archive, workbook_path)
    rels_root = load_xml_entry(archive, get_part_rels_path(workbook_path))
    relationships = {
        _required_attribute(relationship, "Id"): relationship for relationship in _rels_relationships(rels_root)
    }

    sheets = workbook.find(qn("sheets"))
    parts: List[WorksheetPartInfo] = []
    local_sheet_index = 0
    for sheet in (sheets if sheets is not None else []):
        index = local_sheet_index
        local_sheet_index += 1
        relationship_id = _required_attribute(sheet, rel_qn("id"))
        relationship = relationships.get(relationship_id)
        if relationship is None:
            raise WorkbookFormatError("工作簿缺少工作表关系：%s" % relationship_id)

        rel_type = relationship.get("Type")
        if rel_type and rel_type != REL_NS + "/worksheet":
            continue

        target = _required_attribute(relationship, "Target")
        entry_path = resolve_part_path(workbook_path, target, relationship.get("TargetMode"))
        parts.append(
            WorksheetPartInfo(
                local_sheet_index=index,
                sheet_id=_required_attribute(sheet, "sheetId"),
                name=_required_attribute(sheet, "name"),
                state=sheet.get("state") or "visible",
                entry_path=entry_path,
            )
        )

    return parts


def read_shared_strings(archive: "PackageLike") -> List[str]:
    workbook_path = resolve_workbook_part_path(archive)
    shared_strings_path = find_workbook_relationship_target(archive, "/sharedStrings")
    if shared_strings_path is None:
        candidate = combine_part_path(workbook_path, "sharedStrings.xml")
        if candidate not in set(archive.namelist()):
            return []
        shared_strings_path = candidate

    root = load_xml_entry(archive, shared_strings_path)
    return [read_rich_text(item) for item in root.findall(qn("si"))]


def read_rich_text(content: Optional[etree._Element]) -> str:
    if content is None:
        return ""
    pieces: List[str] = []
    for child in content:
        if child.tag == qn("t"):
            pieces.append(child.text or "")
        elif child.tag == qn("r"):
            for text in child.findall(qn("t")):
                pieces.append(text.text or "")
    return "".join(pieces)


# ---------------------------------------------------------------- 引用解析
def column_name_to_index(column_name: str) -> int:
    if not column_name or len(column_name) > 3:
        raise WorkbookFormatError("无效的 Excel 列名：%s" % column_name)

    index = 0
    for character in column_name:
        if not character.isascii() or not character.isalpha():
            raise WorkbookFormatError("无效的 Excel 列名：%s" % column_name)
        index = index * 26 + ord(character.upper()) - ord("A") + 1

    if index > MAX_COLUMN:
        raise WorkbookFormatError("无效的 Excel 列名：%s" % column_name)
    return index


def index_to_column_name(column_index: int) -> str:
    if column_index < 1 or column_index > MAX_COLUMN:
        raise WorkbookFormatError("列号超出范围：%d" % column_index)

    letters: List[str] = []
    while column_index > 0:
        column_index -= 1
        letters.append(chr(ord("A") + column_index % 26))
        column_index //= 26
    return "".join(reversed(letters))


def parse_cell_reference(reference: str) -> Tuple[int, int]:
    """返回 (row, column)，均为 1-based。"""
    start = 1 if reference.startswith("$") else 0
    end = start
    while end < len(reference) and reference[end].isascii() and reference[end].isalpha():
        end += 1

    row_start = end + 1 if end < len(reference) and reference[end] == "$" else end
    row_text = reference[row_start:]
    if end == start or not row_text.isdigit():
        raise WorkbookFormatError("无效的 Excel 单元格引用：%s" % reference)

    row = int(row_text)
    if row < 1 or row > MAX_ROW:
        raise WorkbookFormatError("无效的 Excel 单元格引用：%s" % reference)

    return row, column_name_to_index(reference[start:end])


def parse_range_reference(range_reference: str) -> Tuple[int, int, int, int]:
    separator = range_reference.find(":")
    if separator == -1:
        row, column = parse_cell_reference(range_reference)
        return row, column, row, column

    start_row, start_column = parse_cell_reference(range_reference[:separator])
    end_row, end_column = parse_cell_reference(range_reference[separator + 1:])
    return start_row, start_column, end_row, end_column


def format_sheet_prefix(sheet_name: str) -> str:
    return "'%s'" % sheet_name.replace("'", "''")


# ---------------------------------------------------------------- 有序插入
def get_element_order_span(element: etree._Element, order: Sequence[str]) -> Tuple[int, int]:
    if element.tag == "{%s}AlternateContent" % MARKUP_COMPATIBILITY_NS:
        minimum = None
        maximum = -1
        for branch in element:
            if branch.tag not in (
                "{%s}Choice" % MARKUP_COMPATIBILITY_NS,
                "{%s}Fallback" % MARKUP_COMPATIBILITY_NS,
            ):
                continue
            for inner in branch:
                try:
                    index = order.index(inner.tag)
                except ValueError:
                    continue
                minimum = index if minimum is None else min(minimum, index)
                maximum = max(maximum, index)
        if maximum < 0:
            return -1, -1
        return (minimum if minimum is not None else -1), maximum

    try:
        index = order.index(element.tag)
    except ValueError:
        return -1, -1
    return index, index


def insert_worksheet_element_in_order(worksheet_root: etree._Element, element: etree._Element) -> None:
    try:
        position = WORKSHEET_ORDER.index(element.tag)
    except ValueError as error:
        raise ValueError("不支持插入节点：%s" % element.tag) from error

    for child in worksheet_root:
        minimum, _ = get_element_order_span(child, WORKSHEET_ORDER)
        if minimum > position:
            child.addprevious(element)
            return

    worksheet_root.append(element)


def insert_workbook_element_in_order(workbook_root: etree._Element, element: etree._Element) -> None:
    _insert_in_order(workbook_root, element, WORKBOOK_ORDER)


def insert_font_child_in_order(font_element: etree._Element, child: etree._Element) -> None:
    _insert_in_order(font_element, child, FONT_ORDER)


def _insert_in_order(parent: etree._Element, element: etree._Element, order: Sequence[str]) -> None:
    try:
        position = order.index(element.tag)
    except ValueError as error:
        raise ValueError("不支持插入节点：%s" % element.tag) from error

    for child in parent:
        try:
            child_index = order.index(child.tag)
        except ValueError:
            child_index = -1
        if child_index > position:
            child.addprevious(element)
            return

    parent.append(element)
