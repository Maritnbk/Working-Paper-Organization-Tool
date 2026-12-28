"""样式表全局改写：字体统一、填充清空、边框统一、富文本颜色清理。

对应参考项目 Core/OpenXml/StylesheetRewriter.cs。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, Iterable, Iterator, List, Optional, Sequence

from lxml import etree

from .ooxml import (
    PACKAGE_REL_NS,
    PackageLike,
    WorkbookFormatError,
    get_part_rels_path,
    insert_font_child_in_order,
    load_xml_entry,
    qn,
    read_rich_text,
    read_worksheet_parts,
    resolve_part_path,
    save_xml_entry,
)
from .rules import (
    NUMBER_FORMAT_COLOR_TOKEN,
    get_pure_black_hex,
    get_target_western_font_name,
)

_RICH_FONT_ORDER: List[str] = [
    qn(name)
    for name in (
        "rFont charset family b i strike outline shadow condense extend color sz u vertAlign scheme".split()
    )
]


@dataclass
class StylesheetRewriteStats:
    fonts_updated: int = 0
    fills_cleared: int = 0
    borders_updated: int = 0
    shared_string_runs_updated: int = 0


def rewrite_global_style(
    styles: etree._Element,
    shared_strings: Optional[etree._Element],
    rewrite_borders: bool,
    preserve_number_formats: bool,
) -> StylesheetRewriteStats:
    stats = StylesheetRewriteStats()

    fonts = styles.find(qn("fonts"))
    fonts_updated = 0
    if fonts is not None:
        for font in fonts.findall(qn("font")):
            _rewrite_font(font)
            fonts_updated += 1
        fonts.set("count", str(fonts_updated))
    stats.fonts_updated = fonts_updated

    # 依赖显示格式的公式可能读取数字格式中的颜色标记。
    if not preserve_number_formats:
        number_formats = styles.find(qn("numFmts"))
        if number_formats is not None:
            for number_format in number_formats.findall(qn("numFmt")):
                format_code = number_format.get("formatCode")
                if format_code is None:
                    continue
                cleaned = NUMBER_FORMAT_COLOR_TOKEN.sub("", format_code)
                if cleaned != format_code:
                    number_format.set("formatCode", cleaned if cleaned else "General")

    fills = styles.find(qn("fills"))
    if fills is None:
        fills = etree.Element(qn("fills"))
        anchor = fonts if fonts is not None else styles.find(qn("numFmts"))
        if anchor is not None:
            anchor.addnext(fills)
        else:
            styles.insert(0, fills)

    stats.fills_cleared = max(0, len(fills.findall(qn("fill"))) - 2)
    for child in list(fills):
        fills.remove(child)
    for pattern_type in ("none", "gray125"):
        fill = etree.SubElement(fills, qn("fill"))
        pattern = etree.SubElement(fill, qn("patternFill"))
        pattern.set("patternType", pattern_type)
    fills.set("count", "2")

    for xf in styles.iter(qn("xf")):
        xf.set("fillId", "0")

    borders = styles.find(qn("borders"))
    border_count = 0
    borders_updated = 0
    if borders is not None:
        for border in borders.findall(qn("border")):
            border_count += 1
            if rewrite_borders and _rewrite_border(border):
                borders_updated += 1
        borders.set("count", str(border_count))
    stats.borders_updated = borders_updated

    dxfs = styles.find(qn("dxfs"))
    if dxfs is not None:
        for dxf in dxfs.findall(qn("dxf")):
            for fill in dxf.findall(qn("fill")):
                dxf.remove(fill)

            if not preserve_number_formats:
                for number_format in dxf.findall(qn("numFmt")):
                    cleaned = NUMBER_FORMAT_COLOR_TOKEN.sub("", number_format.get("formatCode") or "")
                    if not cleaned.strip():
                        dxf.remove(number_format)
                        continue
                    number_format.set("formatCode", cleaned)

            font = dxf.find(qn("font"))
            if font is not None:
                _rewrite_font(font)

            border = dxf.find(qn("border"))
            if rewrite_borders and border is not None:
                _rewrite_border(border)

    stats.shared_string_runs_updated = rewrite_rich_text(
        shared_strings.findall(qn("si")) if shared_strings is not None else []
    )
    return stats


def strip_visual_color_rules(worksheet_root: etree._Element) -> None:
    for conditional in worksheet_root.findall(qn("conditionalFormatting")):
        for rule in conditional.findall(qn("cfRule")):
            if rule.get("type") in ("colorScale", "dataBar", "iconSet"):
                conditional.remove(rule)

        if conditional.find(qn("cfRule")) is None:
            worksheet_root.remove(conditional)


def clear_table_banding(archive: PackageLike) -> None:
    """清掉表格样式条纹（banding），避免打印出斑马纹底色。"""
    table_entries: List[str] = []
    seen = set()

    for sheet in read_worksheet_parts(archive):
        rels_path = get_part_rels_path(sheet.entry_path)
        if rels_path not in archive:
            continue

        relationships = load_xml_entry(archive, rels_path).findall("{%s}Relationship" % PACKAGE_REL_NS)
        for relationship in relationships:
            rel_type = relationship.get("Type")
            if not rel_type or not rel_type.lower().endswith("/table"):
                continue

            try:
                target = resolve_part_path(
                    sheet.entry_path,
                    relationship.get("Target") or "",
                    relationship.get("TargetMode"),
                )
            except WorkbookFormatError:
                # 无效的外部或越界表格关系不参与清理，避免误读包外资源。
                continue

            if target in archive and target not in seen:
                seen.add(target)
                table_entries.append(target)

    for name in archive.namelist():
        lowered = name.lower()
        if lowered.startswith("xl/tables/") and lowered.endswith(".xml") and name not in seen:
            seen.add(name)
            table_entries.append(name)

    for entry_path in table_entries:
        document = load_xml_entry(archive, entry_path)
        table_style = document.find(qn("tableStyleInfo"))
        if table_style is None:
            continue

        if "name" in table_style.attrib:
            del table_style.attrib["name"]
        table_style.set("showFirstColumn", "0")
        table_style.set("showLastColumn", "0")
        table_style.set("showRowStripes", "0")
        table_style.set("showColumnStripes", "0")
        save_xml_entry(archive, entry_path, document)


def rewrite_rich_text(strings: Iterable[etree._Element]) -> int:
    count = 0
    for text in strings:
        for run in text.findall(qn("r")):
            properties = run.find(qn("rPr"))
            if properties is None:
                continue

            _remove_font_overrides(properties, "rFont")
            properties.append(_font_name("rFont"))
            properties.append(_black_color())
            ordered = sorted(properties, key=_rich_font_sort_key)
            for child in list(properties):
                properties.remove(child)
            for child in ordered:
                properties.append(child)
            count += 1

    return count


def read_shared_string_values(shared_strings: Optional[etree._Element]) -> List[str]:
    if shared_strings is None:
        return []
    return [read_rich_text(item) for item in shared_strings.findall(qn("si"))]


def _rich_font_sort_key(element: etree._Element) -> int:
    try:
        return _RICH_FONT_ORDER.index(element.tag)
    except ValueError:
        return len(_RICH_FONT_ORDER)


def _rewrite_font(font: etree._Element) -> None:
    _remove_font_overrides(font, "name")
    insert_font_child_in_order(font, _black_color())
    insert_font_child_in_order(font, _font_name("name"))


def _remove_font_overrides(font: etree._Element, name: str) -> None:
    for tag in (qn(name), qn("color"), qn("scheme")):
        for child in font.findall(tag):
            font.remove(child)


def _rewrite_border(border: etree._Element) -> bool:
    """只统一已有边线为细实线纯黑，不新增任何边线。"""
    updated = False
    for edge in border:
        if not edge.tag.startswith("{%s}" % "http://schemas.openxmlformats.org/spreadsheetml/2006/main"):
            continue
        style = edge.get("style")
        if style is None or style == "" or style == "none":
            continue

        edge.set("style", "thin")
        for color in edge.findall(qn("color")):
            edge.remove(color)
        edge.append(_black_color())
        updated = True

    return updated


def _font_name(name: str) -> etree._Element:
    element = etree.Element(qn(name))
    element.set("val", get_target_western_font_name())
    return element


def _black_color() -> etree._Element:
    element = etree.Element(qn("color"))
    element.set("rgb", get_pure_black_hex())
    return element
