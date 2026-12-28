"""主题字体改写：把西文换成 Times New Roman、中文换成宋体。

对应参考项目 Core/OpenXml/ThemeFontRewriter.cs。
"""

from __future__ import annotations

from lxml import etree

from . import ooxml
from .ooxml import (
    DRAWING_NS,
    PackageLike,
    combine_part_path,
    find_workbook_relationship_target,
    load_xml_entry,
    resolve_workbook_part_path,
    save_xml_entry,
)
from .rules import get_target_chinese_font_name, get_target_western_font_name


def _ns_of(root: etree._Element) -> str:
    """取根元素的默认命名空间，缺省回退 DrawingML。"""
    qname = etree.QName(root)
    return qname.namespace or DRAWING_NS


def rewrite_theme_fonts(archive: PackageLike) -> bool:
    workbook_path = resolve_workbook_part_path(archive)
    theme_path = find_workbook_relationship_target(archive, "/theme")
    if theme_path is None:
        candidate = combine_part_path(workbook_path, "theme/theme1.xml")
        theme_path = candidate if candidate in archive else None

    if theme_path is None:
        return False

    theme = load_xml_entry(archive, theme_path)
    ns = _ns_of(theme)
    theme_elements = theme.find("{%s}themeElements" % ns)
    scheme = theme_elements.find("{%s}fontScheme" % ns) if theme_elements is not None else None
    if scheme is None:
        return False

    chinese = get_target_chinese_font_name()
    western = get_target_western_font_name()

    for name in ("majorFont", "minorFont"):
        fonts = scheme.find("{%s}%s" % (ns, name))
        if fonts is None:
            continue

        latin = fonts.find("{%s}latin" % ns)
        if latin is None:
            latin = etree.Element("{%s}latin" % ns)
            fonts.insert(0, latin)

        east_asian = fonts.find("{%s}ea" % ns)
        if east_asian is None:
            east_asian = etree.Element("{%s}ea" % ns)
            latin.addnext(east_asian)

        latin.set("typeface", western)
        east_asian.set("typeface", chinese)

        for script in ("Hans", "Hant"):
            found = False
            for font in fonts.findall("{%s}font" % ns):
                if font.get("script") == script:
                    font.set("typeface", chinese)
                    found = True

            if not found:
                font = etree.Element("{%s}font" % ns)
                font.set("script", script)
                font.set("typeface", chinese)
                extensions = fonts.find("{%s}extLst" % ns)
                if extensions is not None:
                    extensions.addprevious(font)
                else:
                    fonts.append(font)

    save_xml_entry(archive, theme_path, theme)
    return True
