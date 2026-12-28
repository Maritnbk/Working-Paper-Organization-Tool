"""旧版 .xls 支持：读取 .xls 转为 .xlsx，并保留显式 xlsx -> xls 转换。

排版引擎本身只处理 .xlsx。为了让旧版 .xls 也能复用同一套排版规则，
这里负责：

* .xls -> .xlsx：用 xlrd 读取单元格、样式、合并单元格、公式等，
  写出一个标准 .xlsx，再交给现有排版引擎；
* .xlsx -> .xls：保留显式指定 .xls 输出时的兼容转换（xlwt）；xls 输入
  排版后默认直接输出 .xlsx，不再走这一步。

依赖的 xlrd / xlwt 已随项目放在 vendor/ 目录，纯 Python，不依赖
openpyxl / Pillow / requests。
"""

from __future__ import annotations

import io
import math
import os
import re
import shutil
import struct
import sys
import zipfile
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

from lxml import etree


def _ensure_vendor_path() -> None:
    """源码方式运行时把项目自带 vendor 目录加入 sys.path。"""
    vendor = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "vendor")
    if os.path.isdir(vendor) and vendor not in sys.path:
        sys.path.insert(0, vendor)


_ensure_vendor_path()

try:
    import xlrd  # type: ignore
    import xlwt  # type: ignore
except ImportError as exc:  # pragma: no cover - 打包/安装异常时给出明确提示
    raise ImportError(
        "处理 .xls 文件需要 xlrd 和 xlwt；请确认项目 vendor/ 目录完整，"
        "或执行 pip install xlrd xlwt。"
    ) from exc

from . import ooxml

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

NS_MAP = {None: MAIN_NS, "r": REL_NS}


def qn(tag: str) -> str:
    if ":" in tag:
        prefix, local = tag.split(":", 1)
        return "{%s}%s" % (REL_NS if prefix == "r" else MAIN_NS, local)
    return "{%s}%s" % (MAIN_NS, tag)


class XlsConversionError(Exception):
    """xls 转换失败。"""


# ---------------------------------------------------------------------------
# 通用小工具
# ---------------------------------------------------------------------------

def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _child(element: Optional[etree._Element], name: str) -> Optional[etree._Element]:
    if element is None:
        return None
    for child in element:
        if _local(child.tag) == name:
            return child
    return None


def _children(element: Optional[etree._Element], name: str) -> List[etree._Element]:
    if element is None:
        return []
    return [child for child in element if _local(child.tag) == name]


def _attr_int(element: Optional[etree._Element], name: str, default: int = 0) -> int:
    if element is None:
        return default
    value = element.get(name)
    if value is None:
        return default
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return default


def _attr_float(element: Optional[etree._Element], name: str, default: float = 0.0) -> float:
    if element is None:
        return default
    value = element.get(name)
    if value is None:
        return default
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def _xml_bytes(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _cell_ref(row: int, col: int) -> str:
    return "%s%d" % (ooxml.index_to_column_name(col + 1), row + 1)


def _sheet_prefix(name: str) -> str:
    return ooxml.format_sheet_prefix(name)


def _format_number(value: float) -> str:
    if value != value or value in (float("inf"), float("-inf")):
        return "0"
    if value == int(value) and abs(value) < 1e15:
        return str(int(value))
    return repr(value)


def _read_xml(data: bytes) -> etree._Element:
    return etree.fromstring(data)


# ---------------------------------------------------------------------------
# .xls -> .xlsx
# ---------------------------------------------------------------------------

_BIFF_EOF = 0x000A
_BIFF_BOUNDSHEET = 0x0085
_BIFF_FORMULA = 0x0006
_BIFF_STRING = 0x0207
_BIFF_SHRFMLA = 0x04BC
_BIFF_ARRAY = 0x0221
_BIFF_HEADER = 0x0014
_BIFF_FOOTER = 0x0015
_BIFF_LEFTMARGIN = 0x0026
_BIFF_RIGHTMARGIN = 0x0027
_BIFF_TOPMARGIN = 0x0028
_BIFF_BOTTOMMARGIN = 0x0029
_BIFF_SETUP = 0x00A1
_BIFF_PRINTHEADERS = 0x002A
_BIFF_PRINTGRIDLINES = 0x002B
_BIFF_HCENTER = 0x0083
_BIFF_VCENTER = 0x0084
_BIFF_GRIDSET = 0x0082
_BIFF_WSBOOL = 0x0081
_BIFF_WINDOW2 = 0x023E


def _read_workbook_stream(path: str) -> bytes:
    with open(path, "rb") as handle:
        raw = handle.read()
    if raw[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        from xlrd.compdoc import CompDoc

        doc = CompDoc(raw, logfile=io.StringIO())
        mem, base, length = doc.locate_named_stream("Workbook")
        if mem is None:
            mem, base, length = doc.locate_named_stream("Book")
        if mem is None:
            raise XlsConversionError("无法在 .xls 文件中找到 Workbook 流。")
        return bytes(mem[base : base + length])
    return raw


def _iter_records(stream: bytes, start: int = 0) -> Iterable[Tuple[int, bytes, int]]:
    pos = start
    size = len(stream)
    while pos + 4 <= size:
        opcode, length = struct.unpack_from("<HH", stream, pos)
        data = stream[pos + 4 : pos + 4 + length]
        yield opcode, data, pos
        pos += 4 + length


def _parse_boundsheets(stream: bytes) -> List[Tuple[int, str]]:
    result: List[Tuple[int, str]] = []
    for opcode, data, _pos in _iter_records(stream):
        if opcode == _BIFF_EOF:
            break
        if opcode == _BIFF_BOUNDSHEET and len(data) >= 8:
            offset = struct.unpack_from("<i", data, 0)[0]
            sheet_type = data[5]
            if sheet_type != 0:
                continue
            try:
                from xlrd.biffh import unpack_unicode

                name = unpack_unicode(data, 6, lenlen=1)
            except Exception:
                name = "Sheet%d" % (len(result) + 1)
            result.append((offset, name))
    return result


def _decode_formula_result(book: Any, result: bytes) -> Tuple[Optional[str], Any]:
    """返回 (类型, 值)。类型: None/number/bool/error/str/empty。"""
    if len(result) < 8:
        return None, None
    if result[6:8] != b"\xFF\xFF":
        try:
            return "number", struct.unpack("<d", result)[0]
        except struct.error:
            return None, None
    kind = result[0]
    if kind == 0:
        return "str", None
    if kind == 1:
        return "bool", bool(result[2])
    if kind == 2:
        return "error", result[2]
    return "empty", None


_DECOMPILE_BASE = [None, None]


def _patch_xlrd_formula_decompiler() -> None:
    """修正 xlrd 2.0.2 解译三维区域/单个区域引用的两个缺陷。

    * ``tArea3d`` 分支没有把当前单元格作为相对引用基准传给
      ``get_cell_range_addr``，会导致相对的三维区域引用抛异常。
    * ``rangename2drel`` 对单个单元格也输出 ``A1:A1``。
    """
    from xlrd import formula as xlrd_formula

    if getattr(xlrd_formula, "_dsh_formula_patch", False):
        return

    original_range = xlrd_formula.get_cell_range_addr
    original_rangename2drel = xlrd_formula.rangename2drel

    def get_cell_range_addr(data, pos, bv, reldelta, browx=None, bcolx=None):
        if browx is None and bcolx is None and _DECOMPILE_BASE[0] is not None:
            browx, bcolx = _DECOMPILE_BASE
        return original_range(data, pos, bv, reldelta, browx, bcolx)

    def rangename2drel(coords, relflags, browx=None, bcolx=None, r1c1=0):
        rlo, rhi, clo, chi = coords
        if rhi == rlo + 1 and chi == clo + 1:
            return xlrd_formula.cellnamerel(
                rlo, clo, relflags[0], relflags[2], browx, bcolx, r1c1
            )
        return original_rangename2drel(coords, relflags, browx, bcolx, r1c1)

    xlrd_formula.get_cell_range_addr = get_cell_range_addr
    xlrd_formula.rangename2drel = rangename2drel
    xlrd_formula._dsh_formula_patch = True


def _extract_sheet_data(
    book: Any, stream: bytes, sheet_offset: int
) -> Tuple[Dict[Tuple[int, int], Dict[str, Any]], Dict[str, Any]]:
    """解析一个工作表的公式缓存与打印设置。"""
    formulas: Dict[Tuple[int, int], Dict[str, Any]] = {}
    shared_ranges: List[Tuple[int, int, int, int, bytes]] = []
    array_ranges: List[Tuple[int, int, int, int, bytes]] = []
    settings: Dict[str, Any] = {}
    pending_string: Optional[Dict[str, Any]] = None
    pos = sheet_offset
    size = len(stream)
    while pos + 4 <= size:
        opcode, length = struct.unpack_from("<HH", stream, pos)
        data = stream[pos + 4 : pos + 4 + length]
        pos += 4 + length
        if opcode == _BIFF_EOF:
            break
        try:
            if opcode == _BIFF_FORMULA and len(data) >= 22:
                row, col, _xf, result, flags = struct.unpack_from("<HHH8sH", data, 0)
                cce = struct.unpack_from("<H", data, 20)[0]
                tokens = data[22 : 22 + cce]
                kind, value = _decode_formula_result(book, result)
                info: Dict[str, Any] = {
                    "row": row,
                    "col": col,
                    "flags": flags,
                    "tokens": tokens,
                    "result_kind": kind,
                    "result_value": value,
                    "shared": bool(flags & 0x0008),
                    "array": bool(flags & 0x0010),
                }
                formulas[(row, col)] = info
                if kind == "str":
                    pending_string = info
            elif opcode == _BIFF_STRING and pending_string is not None:
                try:
                    from xlrd.biffh import unpack_unicode

                    pending_string["result_value"] = unpack_unicode(data, 0, lenlen=2)
                except Exception:
                    pending_string["result_value"] = ""
                pending_string = None
            elif opcode == _BIFF_SHRFMLA and len(data) >= 10:
                row1, row2, col1, col2, _nfmlas, tokslen = struct.unpack_from(
                    "<HHBBxBH", data, 0
                )
                shared_ranges.append(
                    (row1, row2, col1, col2, data[10 : 10 + tokslen])
                )
            elif opcode == _BIFF_ARRAY and len(data) >= 14:
                row1, row2, col1, col2, _flags, tokslen = struct.unpack_from(
                    "<HHBBBxxxxxH", data, 0
                )
                array_ranges.append(
                    (row1, row2, col1, col2, data[14 : 14 + tokslen])
                )
            elif opcode == _BIFF_HEADER:
                try:
                    from xlrd.biffh import unpack_unicode

                    settings["header"] = unpack_unicode(data, 0, lenlen=2)
                except Exception:
                    pass
            elif opcode == _BIFF_FOOTER:
                try:
                    from xlrd.biffh import unpack_unicode

                    settings["footer"] = unpack_unicode(data, 0, lenlen=2)
                except Exception:
                    pass
            elif opcode in (
                _BIFF_LEFTMARGIN,
                _BIFF_RIGHTMARGIN,
                _BIFF_TOPMARGIN,
                _BIFF_BOTTOMMARGIN,
            ):
                if len(data) >= 8:
                    value = struct.unpack_from("<d", data, 0)[0]
                    key = {
                        _BIFF_LEFTMARGIN: "left",
                        _BIFF_RIGHTMARGIN: "right",
                        _BIFF_TOPMARGIN: "top",
                        _BIFF_BOTTOMMARGIN: "bottom",
                    }[opcode]
                    settings[key] = value
            elif opcode == _BIFF_SETUP and len(data) >= 22:
                (
                    paper,
                    scale,
                    _start,
                    fit_width,
                    fit_height,
                    options,
                    _hres,
                    _vres,
                ) = struct.unpack_from("<HHHHHHHH", data, 0)
                settings["paper"] = paper
                settings["scale"] = scale
                settings["fit_width"] = fit_width
                settings["fit_height"] = fit_height
                settings["portrait"] = bool(options & 0x0002)
                settings["print_in_rows"] = bool(options & 0x0001)
                # BIFF8 的页眉/页脚边距是 8 字节 double（不是 2 字节整数）。
                if len(data) >= 34:
                    settings["header_margin"] = struct.unpack_from("<d", data, 16)[0]
                    settings["footer_margin"] = struct.unpack_from("<d", data, 24)[0]
            elif opcode == _BIFF_PRINTHEADERS and len(data) >= 2:
                settings["print_headers"] = bool(struct.unpack_from("<H", data, 0)[0])
            elif opcode == _BIFF_PRINTGRIDLINES and len(data) >= 2:
                settings["print_grid"] = bool(struct.unpack_from("<H", data, 0)[0])
            elif opcode == _BIFF_HCENTER and len(data) >= 2:
                settings["center_h"] = bool(struct.unpack_from("<H", data, 0)[0])
            elif opcode == _BIFF_VCENTER and len(data) >= 2:
                settings["center_v"] = bool(struct.unpack_from("<H", data, 0)[0])
            elif opcode == _BIFF_WSBOOL and len(data) >= 2:
                value = struct.unpack_from("<H", data, 0)[0]
                settings["fit_to_page"] = bool(value & 0x0100)
                settings["grid"] = bool(value & 0x0040)
        except Exception:
            # 单个记录损坏不影响整个文件。
            continue

    from xlrd.formula import (
        FMLA_TYPE_ARRAY,
        FMLA_TYPE_CELL,
        FMLA_TYPE_SHARED,
        decompile_formula,
    )

    _patch_xlrd_formula_decompiler()

    for (row, col), info in formulas.items():
        tokens = info["tokens"]
        fmla_type = FMLA_TYPE_CELL
        base_row, base_col = row, col
        if info["shared"]:
            # 共享公式：找到覆盖该单元格的 SHRFMLA 范围，使用其模板。
            chosen = None
            for r1, r2, c1, c2, toks in shared_ranges:
                if r1 <= row <= r2 and c1 <= col <= c2:
                    chosen = toks
                    break
            if chosen is not None:
                tokens = chosen
                fmla_type = FMLA_TYPE_SHARED
        elif info["array"]:
            for r1, r2, c1, c2, toks in array_ranges:
                if r1 <= row <= r2 and c1 <= col <= c2:
                    tokens = toks
                    fmla_type = FMLA_TYPE_ARRAY
                    base_row, base_col = r1, c1
                    break
        try:
            _DECOMPILE_BASE[0] = base_row
            _DECOMPILE_BASE[1] = base_col
            text = decompile_formula(
                book,
                tokens,
                len(tokens),
                fmla_type,
                browx=row if fmla_type == FMLA_TYPE_SHARED else base_row,
                bcolx=col if fmla_type == FMLA_TYPE_SHARED else base_col,
            )
        except Exception:
            text = ""
        finally:
            _DECOMPILE_BASE[0] = None
            _DECOMPILE_BASE[1] = None
        info["formula"] = text or ""

    return formulas, settings


def _rgb_hex(book: Any, colour_index: Optional[int]) -> Optional[str]:
    if colour_index is None:
        return None
    try:
        rgb = book.colour_map.get(int(colour_index))
    except Exception:
        return None
    if not rgb:
        return None
    return "FF%02X%02X%02X" % tuple(rgb)


_BORDER_STYLES = {
    0: None,
    1: "thin",
    2: "medium",
    3: "dashed",
    4: "dotted",
    5: "thick",
    6: "double",
    7: "hair",
    8: "mediumDashed",
    9: "dashDot",
    10: "mediumDashDot",
    11: "dashDotDot",
    12: "mediumDashDotDot",
    13: "slantDashDot",
}

_H_ALIGN = {
    0: "general",
    1: "left",
    2: "center",
    3: "right",
    4: "fill",
    5: "justify",
    6: "centerContinuous",
    7: "distributed",
}
_V_ALIGN = {
    0: "top",
    1: "center",
    2: "bottom",
    3: "justify",
    4: "distributed",
}


class _StyleBuilder:
    """把 xlrd 的 XF 转成 OOXML styles.xml。"""

    def __init__(self, book: Any) -> None:
        self.book = book
        self.fonts: List[etree._Element] = []
        self.fills: List[etree._Element] = []
        self.borders: List[etree._Element] = []
        self.xfs: List[etree._Element] = []
        self.num_fmts: Dict[int, str] = {}
        self._custom_fmt_id = 164
        self._font_cache: Dict[Tuple[Any, ...], int] = {}
        self._fill_cache: Dict[Tuple[Any, ...], int] = {}
        self._border_cache: Dict[Tuple[Any, ...], int] = {}
        # xlrd 的 XF 0 就是默认样式，直接映射到 OOXML 的 cellXfs[0]，
        # 避免给每一列/每一行都凭空生成一个重复的默认样式。
        self._xf_map: Dict[int, int] = {0: 0}
        self._init_defaults()

    def _init_defaults(self) -> None:
        # 字体 0：优先沿用原工作簿的默认字体，避免无样式单元格被改成 Calibri。
        font = etree.Element(qn("font"))
        default_name = "Calibri"
        default_size = 11.0
        try:
            default_xf = self.book.xf_list[0]
            default_font = self.book.font_list[default_xf.font_index]
            if getattr(default_font, "name", None):
                default_name = default_font.name
            if getattr(default_font, "height", 0):
                default_size = default_font.height / 20.0
        except Exception:
            pass
        etree.SubElement(font, qn("sz")).set("val", _format_number(default_size))
        etree.SubElement(font, qn("name")).set("val", default_name)
        self.fonts.append(font)
        # 填充 0/1
        fill0 = etree.Element(qn("fill"))
        etree.SubElement(fill0, qn("patternFill")).set("patternType", "none")
        self.fills.append(fill0)
        fill1 = etree.Element(qn("fill"))
        etree.SubElement(fill1, qn("patternFill")).set("patternType", "gray125")
        self.fills.append(fill1)
        # 边框 0
        border = etree.Element(qn("border"))
        for side in ("left", "right", "top", "bottom", "diagonal"):
            etree.SubElement(border, qn(side))
        self.borders.append(border)
        # 默认 cellXfs 0
        self.xfs.append(self._make_xf(0, 0, 0, 0, None, None, None))

    @staticmethod
    def _make_xf(
        num_fmt_id: int,
        font_id: int,
        fill_id: int,
        border_id: int,
        alignment: Optional[etree._Element],
        protection: Optional[etree._Element],
        xf_attrs: Optional[Dict[str, str]],
    ) -> etree._Element:
        xf = etree.Element(qn("xf"))
        xf.set("numFmtId", str(num_fmt_id))
        xf.set("fontId", str(font_id))
        xf.set("fillId", str(fill_id))
        xf.set("borderId", str(border_id))
        xf.set("xfId", "0")
        if num_fmt_id:
            xf.set("applyNumberFormat", "1")
        if font_id:
            xf.set("applyFont", "1")
        if fill_id:
            xf.set("applyFill", "1")
        if border_id:
            xf.set("applyBorder", "1")
        if alignment is not None:
            xf.set("applyAlignment", "1")
            xf.append(alignment)
        if protection is not None:
            xf.set("applyProtection", "1")
            xf.append(protection)
        return xf

    def style_index(self, xf_index: int) -> int:
        if xf_index in self._xf_map:
            return self._xf_map[xf_index]
        xf_list = self.book.xf_list
        if xf_index < 0 or xf_index >= len(xf_list):
            return 0
        xf = xf_list[xf_index]
        font_id = self._font_id(xf)
        fill_id = self._fill_id(xf)
        border_id = self._border_id(xf)
        num_fmt_id = self._num_fmt_id(xf)
        alignment = self._alignment(xf)
        protection = self._protection(xf)
        new_xf = self._make_xf(
            num_fmt_id, font_id, fill_id, border_id, alignment, protection, None
        )
        index = len(self.xfs)
        self.xfs.append(new_xf)
        self._xf_map[xf_index] = index
        return index

    def _font_id(self, xf: Any) -> int:
        try:
            font = self.book.font_list[xf.font_index]
        except Exception:
            return 0
        name = getattr(font, "name", "") or "Calibri"
        height = getattr(font, "height", 220) or 220
        bold = bool(getattr(font, "weight", 400) >= 700 or getattr(font, "bold", False))
        italic = bool(getattr(font, "italic", False))
        underline = bool(getattr(font, "underline_type", 0) or getattr(font, "underlined", 0))
        strike = bool(getattr(font, "struck_out", False))
        color = _rgb_hex(self.book, getattr(font, "colour_index", None))
        key = (name, height, bold, italic, underline, strike, color)
        if key in self._font_cache:
            return self._font_cache[key]
        font_el = etree.Element(qn("font"))
        if bold:
            etree.SubElement(font_el, qn("b"))
        if italic:
            etree.SubElement(font_el, qn("i"))
        if underline:
            etree.SubElement(font_el, qn("u"))
        if strike:
            etree.SubElement(font_el, qn("strike"))
        etree.SubElement(font_el, qn("sz")).set("val", _format_number(height / 20.0))
        color_el = etree.SubElement(font_el, qn("color"))
        if color:
            color_el.set("rgb", color)
        else:
            color_el.set("theme", "1")
        etree.SubElement(font_el, qn("name")).set("val", name)
        index = len(self.fonts)
        self.fonts.append(font_el)
        self._font_cache[key] = index
        return index

    def _fill_id(self, xf: Any) -> int:
        bg = getattr(xf, "background", None)
        if bg is None:
            return 0
        pattern = getattr(bg, "fill_pattern", 0) or 0
        if not pattern:
            return 0
        fg = _rgb_hex(self.book, getattr(bg, "pattern_colour_index", None))
        bk = _rgb_hex(self.book, getattr(bg, "background_colour_index", None))
        key = (fg, bk)
        if key in self._fill_cache:
            return self._fill_cache[key]
        fill = etree.Element(qn("fill"))
        pf = etree.SubElement(fill, qn("patternFill"))
        pf.set("patternType", "solid")
        if fg:
            etree.SubElement(pf, qn("fgColor")).set("rgb", fg)
        if bk:
            etree.SubElement(pf, qn("bgColor")).set("rgb", bk)
        index = len(self.fills)
        self.fills.append(fill)
        self._fill_cache[key] = index
        return index

    def _border_id(self, xf: Any) -> int:
        border = getattr(xf, "border", None)
        if border is None:
            return 0
        specs = []
        for side, style_attr, color_attr in (
            ("left", "left_line_style", "left_colour_index"),
            ("right", "right_line_style", "right_colour_index"),
            ("top", "top_line_style", "top_colour_index"),
            ("bottom", "bottom_line_style", "bottom_colour_index"),
            ("diagonal", "diag_line_style", "diag_colour_index"),
        ):
            specs.append(
                (
                    side,
                    getattr(border, style_attr, 0) or 0,
                    _rgb_hex(self.book, getattr(border, color_attr, None)),
                )
            )
        key = tuple(specs)
        if key in self._border_cache:
            return self._border_cache[key]
        border_el = etree.Element(qn("border"))
        for side, style, color in specs:
            child = etree.SubElement(border_el, qn(side))
            style_name = _BORDER_STYLES.get(style)
            if style_name:
                child.set("style", style_name)
                if color:
                    etree.SubElement(child, qn("color")).set("rgb", color)
        index = len(self.borders)
        self.borders.append(border_el)
        self._border_cache[key] = index
        return index

    def _num_fmt_id(self, xf: Any) -> int:
        try:
            fmt = self.book.format_map.get(xf.format_key)
            if fmt is None:
                return 0
            key = int(getattr(fmt, "format_key", xf.format_key))
            text = getattr(fmt, "format_str", "") or ""
        except Exception:
            return 0
        if text.strip().lower() == "general":
            return 0
        if key < 164:
            return key
        for fmt_id, fmt_text in self.num_fmts.items():
            if fmt_text == text:
                return fmt_id
        fmt_id = self._custom_fmt_id
        self._custom_fmt_id += 1
        self.num_fmts[fmt_id] = text
        return fmt_id

    def _alignment(self, xf: Any) -> Optional[etree._Element]:
        align = getattr(xf, "alignment", None)
        if align is None:
            return None
        attrs: Dict[str, str] = {}
        hor = _H_ALIGN.get(getattr(align, "hor_align", 0) or 0)
        ver = _V_ALIGN.get(getattr(align, "vert_align", 0) or 0)
        if hor and hor != "general":
            attrs["horizontal"] = hor
        if ver and ver != "bottom":
            attrs["vertical"] = ver
        if getattr(align, "text_wrapped", False):
            attrs["wrapText"] = "1"
        rotation = getattr(align, "rotation", 0) or 0
        if 0 < rotation <= 90:
            attrs["textRotation"] = str(rotation)
        elif rotation == 255:
            attrs["textRotation"] = "255"
        if getattr(align, "indent_level", 0):
            attrs["indent"] = str(int(align.indent_level))
        if getattr(align, "shrink_to_fit", False):
            attrs["shrinkToFit"] = "1"
        if not attrs:
            return None
        return etree.Element(qn("alignment"), **attrs)

    def _protection(self, xf: Any) -> Optional[etree._Element]:
        prot = getattr(xf, "protection", None)
        if prot is None:
            return None
        attrs: Dict[str, str] = {}
        if getattr(prot, "cell_locked", 1) == 0:
            attrs["locked"] = "0"
        if getattr(prot, "formula_hidden", 0):
            attrs["hidden"] = "1"
        if not attrs:
            return None
        return etree.Element(qn("protection"), **attrs)

    def build(self) -> etree._Element:
        root = etree.Element(qn("styleSheet"))
        if self.num_fmts:
            num_fmts = etree.SubElement(root, qn("numFmts"))
            num_fmts.set("count", str(len(self.num_fmts)))
            for fmt_id in sorted(self.num_fmts):
                el = etree.SubElement(num_fmts, qn("numFmt"))
                el.set("numFmtId", str(fmt_id))
                el.set("formatCode", self.num_fmts[fmt_id])
        fonts = etree.SubElement(root, qn("fonts"))
        fonts.set("count", str(len(self.fonts)))
        for font in self.fonts:
            fonts.append(font)
        fills = etree.SubElement(root, qn("fills"))
        fills.set("count", str(len(self.fills)))
        for fill in self.fills:
            fills.append(fill)
        borders = etree.SubElement(root, qn("borders"))
        borders.set("count", str(len(self.borders)))
        for border in self.borders:
            borders.append(border)
        style_xfs = etree.SubElement(root, qn("cellStyleXfs"))
        style_xfs.set("count", "1")
        style_xfs.append(self._make_xf(0, 0, 0, 0, None, None, None))
        cell_xfs = etree.SubElement(root, qn("cellXfs"))
        cell_xfs.set("count", str(len(self.xfs)))
        for xf in self.xfs:
            cell_xfs.append(xf)
        cell_styles = etree.SubElement(root, qn("cellStyles"))
        cell_styles.set("count", "1")
        style = etree.SubElement(cell_styles, qn("cellStyle"))
        style.set("name", "Normal")
        style.set("xfId", "0")
        style.set("builtinId", "0")
        etree.SubElement(root, qn("dxfs")).set("count", "0")
        table_styles = etree.SubElement(root, qn("tableStyles"))
        table_styles.set("count", "0")
        table_styles.set("defaultTableStyle", "TableStyleMedium2")
        table_styles.set("defaultPivotStyle", "PivotStyleLight16")
        return root


def _name_formula(book: Any, name_obj: Any, sheet_index: int, sheet_name: str) -> Optional[str]:
    """把 xlrd Name 的引用结果转成 xlsx definedName 公式文本。"""
    result = getattr(name_obj, "result", None)
    value = getattr(result, "value", None) if result is not None else None
    if value is None:
        return None
    refs = value if isinstance(value, (list, tuple)) else [value]
    parts: List[str] = []
    sheet_names = book.sheet_names()
    for ref in refs:
        coords = getattr(ref, "coords", None)
        if not coords:
            continue
        try:
            shtxlo, shtxhi, rowxlo, rowxhi, colxlo, colxhi = coords
        except Exception:
            continue
        target_index = shtxlo if 0 <= shtxlo < len(sheet_names) else sheet_index
        target_name = sheet_names[target_index] if 0 <= target_index < len(sheet_names) else sheet_name
        # 行标题 / 列标题的整行、整列范围。
        # xlrd 的 Ref3D 上界是“排他”的：行 0..rowxhi-1、列 0..colxhi-1。
        full_cols = rowxlo == 0 and rowxhi >= 65536
        full_rows = colxlo == 0 and colxhi >= 256
        if full_cols:
            text = "$%s:$%s" % (
                ooxml.index_to_column_name(colxlo + 1),
                ooxml.index_to_column_name(colxhi),
            )
        elif full_rows:
            text = "$%d:$%d" % (rowxlo + 1, rowxhi)
        else:
            text = "$%s$%d:$%s$%d" % (
                ooxml.index_to_column_name(colxlo + 1),
                rowxlo + 1,
                ooxml.index_to_column_name(colxhi),
                rowxhi,
            )
        parts.append("%s!%s" % (_sheet_prefix(target_name), text))
    if not parts:
        return None
    return ",".join(parts)


def _write_xlsx_package(
    book: Any,
    out_path: str,
    sheet_payloads: List[Dict[str, Any]],
    style_builder: _StyleBuilder,
    shared_strings: List[str],
) -> None:
    workbook = etree.Element(qn("workbook"), nsmap=NS_MAP)
    if getattr(book, "datemode", 0):
        etree.SubElement(workbook, qn("workbookPr")).set("date1904", "1")
    views = etree.SubElement(workbook, qn("bookViews"))
    view = etree.SubElement(views, qn("workbookView"))
    view.set("xWindow", "0")
    view.set("yWindow", "0")
    view.set("windowWidth", "20000")
    view.set("windowHeight", "12000")
    sheets_el = etree.SubElement(workbook, qn("sheets"))
    for index, payload in enumerate(sheet_payloads):
        sheet = etree.SubElement(sheets_el, qn("sheet"))
        sheet.set("name", payload["name"])
        sheet.set("sheetId", str(index + 1))
        sheet.set(qn("r:id"), "rId%d" % (index + 1))
        visibility = payload.get("visibility", 0)
        if visibility == 1:
            sheet.set("state", "hidden")
        elif visibility == 2:
            sheet.set("state", "veryHidden")
    defined_names = _build_defined_names(book, sheet_payloads)
    if defined_names:
        names_el = etree.SubElement(workbook, qn("definedNames"))
        for name, local_id, formula in defined_names:
            el = etree.SubElement(names_el, qn("definedName"))
            el.set("name", name)
            if local_id is not None:
                el.set("localSheetId", str(local_id))
            el.text = formula
    calc = etree.SubElement(workbook, qn("calcPr"))
    calc.set("calcId", "0")
    calc.set("fullCalcOnLoad", "1")

    rels = etree.Element("Relationships", nsmap={None: PKG_REL_NS})
    for index in range(len(sheet_payloads)):
        rel = etree.SubElement(rels, "Relationship")
        rel.set("Id", "rId%d" % (index + 1))
        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet")
        rel.set("Target", "worksheets/sheet%d.xml" % (index + 1))
    next_id = len(sheet_payloads) + 1
    rel = etree.SubElement(rels, "Relationship")
    rel.set("Id", "rId%d" % next_id)
    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles")
    rel.set("Target", "styles.xml")
    next_id += 1
    rel = etree.SubElement(rels, "Relationship")
    rel.set("Id", "rId%d" % next_id)
    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings")
    rel.set("Target", "sharedStrings.xml")

    root_rels = etree.Element("Relationships", nsmap={None: PKG_REL_NS})
    rel = etree.SubElement(root_rels, "Relationship")
    rel.set("Id", "rId1")
    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument")
    rel.set("Target", "xl/workbook.xml")

    content_types = etree.Element("Types", nsmap={None: CT_NS})
    default = etree.SubElement(content_types, "Default")
    default.set("Extension", "rels")
    default.set("ContentType", "application/vnd.openxmlformats-package.relationships+xml")
    default = etree.SubElement(content_types, "Default")
    default.set("Extension", "xml")
    default.set("ContentType", "application/xml")
    override = etree.SubElement(content_types, "Override")
    override.set("PartName", "/xl/workbook.xml")
    override.set("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
    for index in range(len(sheet_payloads)):
        override = etree.SubElement(content_types, "Override")
        override.set("PartName", "/xl/worksheets/sheet%d.xml" % (index + 1))
        override.set("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
    for part, content_type in (
        ("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"),
        ("/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"),
    ):
        override = etree.SubElement(content_types, "Override")
        override.set("PartName", part)
        override.set("ContentType", content_type)

    shared_root = etree.Element(qn("sst"), nsmap={None: MAIN_NS})
    shared_root.set("count", str(sum(p.get("string_count", 0) for p in sheet_payloads)))
    shared_root.set("uniqueCount", str(len(shared_strings)))
    for text in shared_strings:
        si = etree.SubElement(shared_root, qn("si"))
        t = etree.SubElement(si, qn("t"))
        if text.startswith(" ") or text.endswith(" ") or "\n" in text:
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", _xml_bytes(content_types))
        archive.writestr("_rels/.rels", _xml_bytes(root_rels))
        archive.writestr("xl/workbook.xml", _xml_bytes(workbook))
        archive.writestr("xl/_rels/workbook.xml.rels", _xml_bytes(rels))
        archive.writestr("xl/styles.xml", _xml_bytes(style_builder.build()))
        archive.writestr("xl/sharedStrings.xml", _xml_bytes(shared_root))
        for index, payload in enumerate(sheet_payloads):
            archive.writestr("xl/worksheets/sheet%d.xml" % (index + 1), _xml_bytes(payload["root"]))


def _build_defined_names(
    book: Any, sheet_payloads: List[Dict[str, Any]]
) -> List[Tuple[str, Optional[int], str]]:
    result: List[Tuple[str, Optional[int], str]] = []
    sheet_names = [payload["name"] for payload in sheet_payloads]
    first_sheet = sheet_names[0] if sheet_names else ""
    for name_obj in getattr(book, "name_obj_list", []) or []:
        name = getattr(name_obj, "name", "")
        scope = getattr(name_obj, "scope", -1)
        if scope != -1:
            continue
        formula = _name_formula(book, name_obj, 0, first_sheet)
        if not formula:
            continue
        if name == "Print_Area":
            result.append(("_xlnm.Print_Area", None, formula))
        elif name == "Print_Titles":
            result.append(("_xlnm.Print_Titles", None, formula))
        elif name and not name.startswith("_xlnm."):
            result.append((name, None, formula))
    for index, payload in enumerate(sheet_payloads):
        sheet = book.sheet_by_index(index)
        sheet_name = payload["name"]
        for name_obj in getattr(book, "name_obj_list", []) or []:
            name = getattr(name_obj, "name", "")
            scope = getattr(name_obj, "scope", -1)
            if scope != index:
                continue
            formula = _name_formula(book, name_obj, index, sheet_name)
            if not formula:
                continue
            if name == "Print_Area":
                result.append(("_xlnm.Print_Area", index, formula))
            elif name == "Print_Titles":
                result.append(("_xlnm.Print_Titles", index, formula))
            elif name and not name.startswith("_xlnm."):
                result.append((name, index, formula))
    return result


def _build_worksheet_root(
    book: Any,
    sheet_index: int,
    sheet: Any,
    formulas: Dict[Tuple[int, int], Dict[str, Any]],
    settings: Dict[str, Any],
    style_builder: _StyleBuilder,
    shared_index: Dict[str, int],
    shared_strings: List[str],
) -> Tuple[etree._Element, int]:
    max_row = max(1, getattr(sheet, "nrows", 0))
    max_col = max(1, getattr(sheet, "ncols", 0))
    for rlo, rhi, clo, chi in getattr(sheet, "merged_cells", []) or []:
        max_row = max(max_row, rhi)
        max_col = max(max_col, chi)
    for row, col in formulas:
        max_row = max(max_row, row + 1)
        max_col = max(max_col, col + 1)
    for row in getattr(sheet, "rowinfo_map", {}) or {}:
        max_row = max(max_row, row + 1)
    for col in getattr(sheet, "colinfo_map", {}) or {}:
        max_col = max(max_col, col + 1)

    root = etree.Element(qn("worksheet"), nsmap=NS_MAP)

    if settings.get("fit_to_page"):
        sheet_pr = etree.SubElement(root, qn("sheetPr"))
        page_setup_pr = etree.SubElement(sheet_pr, qn("pageSetUpPr"))
        page_setup_pr.set("fitToPage", "1")

    dimension = etree.SubElement(root, qn("dimension"))
    dimension.set("ref", "A1:%s" % _cell_ref(max_row - 1, max_col - 1))

    sheet_views = etree.SubElement(root, qn("sheetViews"))
    sheet_view = etree.SubElement(sheet_views, qn("sheetView"))
    sheet_view.set("workbookViewId", "0")
    if getattr(sheet, "show_grid_lines", True) is False:
        sheet_view.set("showGridLines", "0")
    if getattr(sheet, "show_sheet_headers", True) is False:
        sheet_view.set("showRowColHeaders", "0")
    if getattr(sheet, "show_zero_values", True) is False:
        sheet_view.set("showZeros", "0")
    if getattr(sheet, "sheet_selected", False):
        sheet_view.set("tabSelected", "1")
    zoom = getattr(sheet, "scl_mag_factor", None)
    if zoom and int(zoom) != 100:
        sheet_view.set("zoomScale", str(int(zoom)))
    if getattr(sheet, "panes_are_frozen", False):
        x_split = int(getattr(sheet, "vert_split_pos", 0) or 0)
        y_split = int(getattr(sheet, "horz_split_pos", 0) or 0)
        # xlwt/BIFF: horz_split_first_visible 是底部窗格首行，vert_split_first_visible 是右侧首列。
        top_row = int(getattr(sheet, "horz_split_first_visible", 0) or 0)
        top_col = int(getattr(sheet, "vert_split_first_visible", 0) or 0)
        if x_split or y_split:
            pane = etree.SubElement(sheet_view, qn("pane"))
            if x_split:
                pane.set("xSplit", str(x_split))
            if y_split:
                pane.set("ySplit", str(y_split))
            pane.set("topLeftCell", _cell_ref(top_row, top_col))
            if x_split and y_split:
                pane.set("activePane", "bottomRight")
            elif y_split:
                pane.set("activePane", "bottomLeft")
            else:
                pane.set("activePane", "topRight")
            pane.set("state", "frozen")

    fmt_pr = etree.SubElement(root, qn("sheetFormatPr"))
    default_height = getattr(sheet, "default_row_height", 0) or 0
    fmt_pr.set("defaultRowHeight", _format_number(default_height / 20.0) if default_height else "15")
    default_width = getattr(sheet, "defcolwidth", None)
    if default_width is None:
        standard_width = getattr(sheet, "standardwidth", 0) or 0
        default_width = standard_width / 256.0 if standard_width else 8.43
    fmt_pr.set("defaultColWidth", _format_number(float(default_width)))

    col_infos = getattr(sheet, "colinfo_map", {}) or {}
    if col_infos:
        cols_el = etree.SubElement(root, qn("cols"))
        for col in sorted(col_infos):
            info = col_infos[col]
            width = getattr(info, "width", 0) or 0
            hidden = bool(getattr(info, "hidden", False))
            xf_index = getattr(info, "xf_index", 0) or 0
            style_index = style_builder.style_index(xf_index) if xf_index else 0
            if not width and not hidden and not style_index:
                continue
            col_el = etree.SubElement(cols_el, qn("col"))
            col_el.set("min", str(col + 1))
            col_el.set("max", str(col + 1))
            if width:
                col_el.set("width", _format_number(width / 256.0))
                col_el.set("customWidth", "1")
            if hidden:
                col_el.set("hidden", "1")
            if style_index:
                col_el.set("style", str(style_index))
            level = getattr(info, "outline_level", 0) or 0
            if level:
                col_el.set("outlineLevel", str(level))
            if getattr(info, "collapsed", False):
                col_el.set("collapsed", "1")

    sheet_data = etree.SubElement(root, qn("sheetData"))
    string_count = 0
    row_infos = getattr(sheet, "rowinfo_map", {}) or {}
    for row in range(max_row):
        row_info = row_infos.get(row)
        cells: List[etree._Element] = []
        for col in range(max_col):
            formula_info = formulas.get((row, col))
            cell_type = 0
            cell_value: Any = None
            try:
                cell_type = sheet.cell_type(row, col)
                cell_value = sheet.cell_value(row, col)
            except Exception:
                cell_type = 0
            try:
                xf_index = sheet.cell_xf_index(row, col)
            except Exception:
                xf_index = 0
            style_index = style_builder.style_index(xf_index) if xf_index else 0
            if formula_info is not None and formula_info.get("formula"):
                cell = etree.Element(qn("c"))
                cell.set("r", _cell_ref(row, col))
                if style_index:
                    cell.set("s", str(style_index))
                f_el = etree.SubElement(cell, qn("f"))
                f_el.text = formula_info["formula"]
                kind = formula_info.get("result_kind")
                value = formula_info.get("result_value")
                if kind == "number" and value is not None:
                    etree.SubElement(cell, qn("v")).text = _format_number(float(value))
                elif kind == "bool":
                    cell.set("t", "b")
                    etree.SubElement(cell, qn("v")).text = "1" if value else "0"
                elif kind == "error":
                    cell.set("t", "e")
                    etree.SubElement(cell, qn("v")).text = xlrd.error_text_from_code.get(
                        int(value), "#VALUE!"
                    )
                elif kind == "str" and value is not None:
                    cell.set("t", "str")
                    etree.SubElement(cell, qn("v")).text = str(value)
                cells.append(cell)
                continue
            if cell_type == xlrd.XL_CELL_EMPTY or cell_type == xlrd.XL_CELL_BLANK:
                if style_index:
                    cell = etree.Element(qn("c"))
                    cell.set("r", _cell_ref(row, col))
                    cell.set("s", str(style_index))
                    cells.append(cell)
                continue
            cell = etree.Element(qn("c"))
            cell.set("r", _cell_ref(row, col))
            if style_index:
                cell.set("s", str(style_index))
            if cell_type == xlrd.XL_CELL_TEXT:
                text = "" if cell_value is None else str(cell_value)
                idx = shared_index.get(text)
                if idx is None:
                    idx = len(shared_strings)
                    shared_index[text] = idx
                    shared_strings.append(text)
                cell.set("t", "s")
                etree.SubElement(cell, qn("v")).text = str(idx)
                string_count += 1
            elif cell_type in (xlrd.XL_CELL_NUMBER, xlrd.XL_CELL_DATE):
                if isinstance(cell_value, (int, float)):
                    etree.SubElement(cell, qn("v")).text = _format_number(float(cell_value))
                else:
                    cell.set("t", "str")
                    etree.SubElement(cell, qn("v")).text = str(cell_value)
            elif cell_type == xlrd.XL_CELL_BOOLEAN:
                cell.set("t", "b")
                etree.SubElement(cell, qn("v")).text = "1" if cell_value else "0"
            elif cell_type == xlrd.XL_CELL_ERROR:
                cell.set("t", "e")
                etree.SubElement(cell, qn("v")).text = xlrd.error_text_from_code.get(
                    int(cell_value), "#VALUE!"
                )
            else:
                if cell_value is not None and str(cell_value) != "":
                    text = str(cell_value)
                    idx = shared_index.get(text)
                    if idx is None:
                        idx = len(shared_strings)
                        shared_index[text] = idx
                        shared_strings.append(text)
                    cell.set("t", "s")
                    etree.SubElement(cell, qn("v")).text = str(idx)
                    string_count += 1
                else:
                    continue
            cells.append(cell)

        if not cells and row_info is None:
            continue
        row_el = etree.SubElement(sheet_data, qn("row"))
        row_el.set("r", str(row + 1))
        if row_info is not None:
            height = getattr(row_info, "height", 0) or 0
            if height and (
                getattr(row_info, "height_mismatch", False)
                or getattr(row_info, "has_default_height", False)
                or height != (default_height or 255)
            ):
                row_el.set("ht", _format_number(height / 20.0))
                row_el.set("customHeight", "1")
            if getattr(row_info, "hidden", False):
                row_el.set("hidden", "1")
            xf_index = getattr(row_info, "xf_index", 0) or 0
            if xf_index:
                row_el.set("s", str(style_builder.style_index(xf_index)))
                row_el.set("customFormat", "1")
            level = getattr(row_info, "outline_level", 0) or 0
            if level:
                row_el.set("outlineLevel", str(level))
        for cell in cells:
            row_el.append(cell)

    merged = getattr(sheet, "merged_cells", []) or []
    if merged:
        merge_cells = etree.SubElement(root, qn("mergeCells"))
        merge_cells.set("count", str(len(merged)))
        for rlo, rhi, clo, chi in merged:
            merge_cell = etree.SubElement(merge_cells, qn("mergeCell"))
            merge_cell.set("ref", "%s:%s" % (_cell_ref(rlo, clo), _cell_ref(rhi - 1, chi - 1)))

    if any(k in settings for k in ("center_h", "center_v", "print_grid", "print_headers")):
        print_options = etree.SubElement(root, qn("printOptions"))
        if settings.get("center_h"):
            print_options.set("horizontalCentered", "1")
        if settings.get("center_v"):
            print_options.set("verticalCentered", "1")
        if settings.get("print_grid"):
            print_options.set("gridLines", "1")
            print_options.set("gridLinesSet", "1")
        if settings.get("print_headers"):
            print_options.set("headings", "1")

    margins = etree.SubElement(root, qn("pageMargins"))
    margins.set("left", _format_number(float(settings.get("left", 0.7))))
    margins.set("right", _format_number(float(settings.get("right", 0.7))))
    margins.set("top", _format_number(float(settings.get("top", 0.75))))
    margins.set("bottom", _format_number(float(settings.get("bottom", 0.75))))
    margins.set("header", _format_number(float(settings.get("header_margin", 0.3))))
    margins.set("footer", _format_number(float(settings.get("footer_margin", 0.3))))

    if "paper" in settings or "portrait" in settings or "fit_width" in settings:
        page_setup = etree.SubElement(root, qn("pageSetup"))
        if "paper" in settings and settings.get("paper"):
            page_setup.set("paperSize", str(int(settings["paper"])))
        page_setup.set("orientation", "portrait" if settings.get("portrait", True) else "landscape")
        if settings.get("fit_to_page"):
            page_setup.set("fitToWidth", str(int(settings.get("fit_width", 1) or 1)))
            page_setup.set("fitToHeight", str(int(settings.get("fit_height", 1) or 1)))
        elif settings.get("scale"):
            page_setup.set("scale", str(int(settings["scale"])))
        if settings.get("print_in_rows"):
            page_setup.set("pageOrder", "overThenDown")

    if settings.get("header") or settings.get("footer"):
        header_footer = etree.SubElement(root, qn("headerFooter"))
        if settings.get("header"):
            etree.SubElement(header_footer, qn("oddHeader")).text = settings["header"]
        if settings.get("footer"):
            etree.SubElement(header_footer, qn("oddFooter")).text = settings["footer"]

    return root, string_count


def convert_xls_to_xlsx(source_path: str, output_path: str) -> None:
    """把 .xls 转成 .xlsx，保留值、样式、合并、公式、打印区域等。"""
    # 有些文件扩展名为 .xls，实际内容却是 xlsx（ZIP 容器）。此时直接复制，
    # 交给后续 xlsx 排版流程处理，避免 xlrd 按 BIFF 解析失败。
    try:
        with open(source_path, "rb") as stream:
            head = stream.read(8)
    except OSError as exc:
        raise XlsConversionError("无法读取 .xls 文件：%s" % exc) from exc
    if head[:4] == b"PK\x03\x04":
        try:
            shutil.copyfile(source_path, output_path)
        except OSError as exc:
            raise XlsConversionError("无法复制 .xls（实为 xlsx）文件：%s" % exc) from exc
        return

    try:
        book = xlrd.open_workbook(source_path, formatting_info=True)
    except Exception as exc:
        raise XlsConversionError("无法读取 .xls 文件：%s" % exc) from exc

    try:
        stream = _read_workbook_stream(source_path)
        boundsheets = _parse_boundsheets(stream)
    except Exception:
        boundsheets = []
        stream = b""

    style_builder = _StyleBuilder(book)
    shared_index: Dict[str, int] = {}
    shared_strings: List[str] = []
    sheet_payloads: List[Dict[str, Any]] = []
    boundsheet_offsets = {name: offset for offset, name in boundsheets}
    for index in range(book.nsheets):
        sheet = book.sheet_by_index(index)
        offset = boundsheet_offsets.get(
            sheet.name, boundsheets[index][0] if index < len(boundsheets) else 0
        )
        formulas, settings = (
            _extract_sheet_data(book, stream, offset) if stream else ({}, {})
        )
        # 先遍历一次以登记样式，确保 styles.xml 中所有 cellXfs 都有定义。
        root, string_count = _build_worksheet_root(
            book,
            index,
            sheet,
            formulas,
            settings,
            style_builder,
            shared_index,
            shared_strings,
        )
        sheet_payloads.append(
            {
                "name": sheet.name,
                "root": root,
                "visibility": getattr(sheet, "visibility", 0),
                "string_count": string_count,
            }
        )

    _write_xlsx_package(book, output_path, sheet_payloads, style_builder, shared_strings)


# ---------------------------------------------------------------------------
# .xlsx -> .xls
# ---------------------------------------------------------------------------

_BUILTIN_NUM_FORMATS: Dict[int, str] = {}
try:
    _std = xlwt.Style.StyleCollection._std_num_fmt_list
    for _i in range(0, 23):
        _BUILTIN_NUM_FORMATS[_i] = _std[_i]
    for _i in range(37, 50):
        _BUILTIN_NUM_FORMATS[_i] = _std[23 + _i - 37]
except Exception:  # pragma: no cover
    pass

_XLWT_BORDER_NAMES = {
    "thin": 1,
    "medium": 2,
    "dashed": 3,
    "dotted": 4,
    "thick": 5,
    "double": 6,
    "hair": 7,
    "mediumDashed": 8,
    "dashDot": 9,
    "mediumDashDot": 10,
    "dashDotDot": 11,
    "mediumDashDotDot": 12,
    "slantDashDot": 13,
}

_XLWT_H_ALIGN = {
    "general": 0,
    "left": 1,
    "center": 2,
    "right": 3,
    "fill": 4,
    "justify": 5,
    "centerContinuous": 6,
    "distributed": 7,
}
_XLWT_V_ALIGN = {
    "top": 0,
    "center": 1,
    "bottom": 2,
    "justify": 3,
    "distributed": 4,
}

_XLS_ERROR_CODES = {
    "#NULL!": 0x00,
    "#DIV/0!": 0x07,
    "#VALUE!": 0x0F,
    "#REF!": 0x17,
    "#NAME?": 0x1D,
    "#NUM!": 0x24,
    "#N/A": 0x2A,
}

# theme 颜色中常用的 0..11（浅色/深色文字、背景）近似值，供缺少 rgb 时兜底。
_THEME_RGB = {
    0: "FFFFFF",
    1: "000000",
    2: "E7E6E6",
    3: "44546A",
    4: "4472C4",
    5: "ED7D31",
    6: "A5A5A5",
    7: "FFC000",
    8: "5B9BD5",
    9: "70AD47",
}


def _nearest_xlwt_colour(rgb: Optional[str], default: int = 8) -> int:
    if not rgb:
        return default
    rgb = rgb.strip().lstrip("#")
    if len(rgb) == 8:
        rgb = rgb[2:]
    if len(rgb) != 6:
        return default
    try:
        target = tuple(int(rgb[i : i + 2], 16) for i in (0, 2, 4))
    except ValueError:
        return default
    palette = getattr(xlwt.Style, "excel_default_palette_b8", None)
    if not palette:
        return default
    best_index = default
    best_distance = None
    for offset, entry in enumerate(palette):
        # xlwt 调色板项是 0xRRGGBB00 形式的整数。
        candidate = (
            (entry >> 24) & 0xFF,
            (entry >> 16) & 0xFF,
            (entry >> 8) & 0xFF,
        )
        distance = sum((a - b) ** 2 for a, b in zip(target, candidate))
        if best_distance is None or distance < best_distance:
            best_distance = distance
            best_index = offset + 8
    return best_index


def _xlsx_colour_index(color_el: Optional[etree._Element]) -> Optional[int]:
    if color_el is None:
        return None
    rgb = color_el.get("rgb")
    if rgb:
        return _nearest_xlwt_colour(rgb)
    theme = color_el.get("theme")
    if theme is not None:
        try:
            theme_index = int(theme)
        except ValueError:
            theme_index = 1
        return _nearest_xlwt_colour(_THEME_RGB.get(theme_index, "000000"))
    indexed = color_el.get("indexed")
    if indexed is not None:
        try:
            return int(indexed)
        except ValueError:
            pass
    return None


class _XlsxStyleReader:
    def __init__(self, styles_root: Optional[etree._Element]) -> None:
        self.num_fmts: Dict[int, str] = {}
        self.fonts: List[etree._Element] = []
        self.fills: List[etree._Element] = []
        self.borders: List[etree._Element] = []
        self.xfs: List[etree._Element] = []
        self._cache: Dict[int, Any] = {}
        if styles_root is None:
            return
        num_fmts = _child(styles_root, "numFmts")
        for fmt in _children(num_fmts, "numFmt"):
            fmt_id = _attr_int(fmt, "numFmtId", -1)
            code = fmt.get("formatCode")
            if fmt_id >= 0 and code is not None:
                self.num_fmts[fmt_id] = code
        self.fonts = _children(_child(styles_root, "fonts"), "font")
        self.fills = _children(_child(styles_root, "fills"), "fill")
        self.borders = _children(_child(styles_root, "borders"), "border")
        self.xfs = _children(_child(styles_root, "cellXfs"), "xf")

    def style(self, xf_index: int) -> Any:
        if xf_index in self._cache:
            return self._cache[xf_index]
        style = xlwt.XFStyle()
        if 0 <= xf_index < len(self.xfs):
            xf = self.xfs[xf_index]
            self._apply_font(style, _attr_int(xf, "fontId", 0))
            self._apply_fill(style, _attr_int(xf, "fillId", 0))
            self._apply_border(style, _attr_int(xf, "borderId", 0))
            self._apply_alignment(style, _child(xf, "alignment"))
            self._apply_protection(style, _child(xf, "protection"))
            num_fmt_id = _attr_int(xf, "numFmtId", 0)
            style.num_format_str = self.num_fmts.get(
                num_fmt_id, _BUILTIN_NUM_FORMATS.get(num_fmt_id, "General")
            )
        self._cache[xf_index] = style
        return style

    def _apply_font(self, style: Any, font_id: int) -> None:
        if not (0 <= font_id < len(self.fonts)):
            return
        el = self.fonts[font_id]
        font = style.font
        name_el = _child(el, "name")
        if name_el is not None and name_el.get("val"):
            font.name = name_el.get("val")
        sz_el = _child(el, "sz")
        if sz_el is not None:
            size = _attr_float(sz_el, "val", 11.0)
            font.height = int(round(size * 20))
        bold_el = _child(el, "b")
        if bold_el is not None:
            font.bold = bold_el.get("val") not in ("0", "false", "False")
        italic_el = _child(el, "i")
        if italic_el is not None:
            font.italic = italic_el.get("val") not in ("0", "false", "False")
        u_el = _child(el, "u")
        if u_el is not None:
            val = u_el.get("val")
            font.underline = 2 if val == "double" else 1
        strike_el = _child(el, "strike")
        if strike_el is not None:
            font.struck_out = strike_el.get("val") not in ("0", "false", "False")
        color = _xlsx_colour_index(_child(el, "color"))
        if color is not None:
            font.colour_index = color

    def _apply_fill(self, style: Any, fill_id: int) -> None:
        if not (0 <= fill_id < len(self.fills)):
            return
        pf = _child(self.fills[fill_id], "patternFill")
        if pf is None:
            return
        pattern_type = pf.get("patternType") or "none"
        if pattern_type in ("none", "gray125"):
            style.pattern.pattern = 0
            return
        style.pattern.pattern = 1
        fg = _xlsx_colour_index(_child(pf, "fgColor"))
        bg = _xlsx_colour_index(_child(pf, "bgColor"))
        if fg is not None:
            style.pattern.pattern_fore_colour = fg
        if bg is not None:
            style.pattern.pattern_back_colour = bg

    def _apply_border(self, style: Any, border_id: int) -> None:
        if not (0 <= border_id < len(self.borders)):
            return
        el = self.borders[border_id]
        borders = style.borders
        mapping = (
            ("left", "left", "left_colour"),
            ("right", "right", "right_colour"),
            ("top", "top", "top_colour"),
            ("bottom", "bottom", "bottom_colour"),
        )
        for tag, attr, colour_attr in mapping:
            side = _child(el, tag)
            if side is None:
                continue
            style_name = side.get("style") or "none"
            line = _XLWT_BORDER_NAMES.get(style_name, 0)
            setattr(borders, attr, line)
            color = _xlsx_colour_index(_child(side, "color"))
            if color is not None:
                setattr(borders, colour_attr, color)
        diag = _child(el, "diagonal")
        if diag is not None and (diag.get("style") or "none") != "none":
            borders.diag = _XLWT_BORDER_NAMES.get(diag.get("style") or "", 0)
            color = _xlsx_colour_index(_child(diag, "color"))
            if color is not None:
                borders.diag_colour = color
            borders.need_diag1 = 1

    def _apply_alignment(self, style: Any, align: Optional[etree._Element]) -> None:
        if align is None:
            return
        alignment = style.alignment
        horizontal = align.get("horizontal")
        if horizontal in _XLWT_H_ALIGN:
            alignment.horz = _XLWT_H_ALIGN[horizontal]
        vertical = align.get("vertical")
        if vertical in _XLWT_V_ALIGN:
            alignment.vert = _XLWT_V_ALIGN[vertical]
        if align.get("wrapText") in ("1", "true", "True"):
            alignment.wrap = 1
        rotation = _attr_int(align, "textRotation", 0)
        if rotation:
            alignment.rota = rotation
        indent = _attr_int(align, "indent", 0)
        if indent:
            alignment.inde = indent
        if align.get("shrinkToFit") in ("1", "true", "True"):
            alignment.shri = 1

    def _apply_protection(self, style: Any, protection: Optional[etree._Element]) -> None:
        if protection is None:
            return
        if protection.get("locked") in ("0", "false", "False"):
            style.protection.cell_locked = 0
        if protection.get("hidden") in ("1", "true", "True"):
            style.protection.formula_hidden = 1


def _read_zip_xml(archive: zipfile.ZipFile, name: str) -> Optional[etree._Element]:
    try:
        return _read_xml(archive.read(name))
    except KeyError:
        return None


def _parse_relationships(archive: zipfile.ZipFile, path: str) -> Dict[str, str]:
    rels_path = os.path.join(
        os.path.dirname(path), "_rels", os.path.basename(path) + ".rels"
    ).replace("\\", "/")
    root = _read_zip_xml(archive, rels_path)
    result: Dict[str, str] = {}
    if root is None:
        return result
    for rel in root:
        if _local(rel.tag) != "Relationship":
            continue
        rel_id = rel.get("Id")
        target = rel.get("Target")
        if rel_id and target:
            if target.startswith("/"):
                target = target.lstrip("/")
            else:
                target = os.path.normpath(os.path.join(os.path.dirname(path), target)).replace("\\", "/")
            result[rel_id] = target
    return result


def _parse_shared_strings(root: Optional[etree._Element]) -> List[str]:
    result: List[str] = []
    if root is None:
        return result
    for si in _children(root, "si"):
        parts: List[str] = []
        for t in si.iter(qn("t")):
            if t.text:
                parts.append(t.text)
        result.append("".join(parts))
    return result


def _parse_cell_value(cell: etree._Element, shared_strings: Sequence[str]) -> Tuple[str, Any]:
    cell_type = cell.get("t") or "n"
    if cell_type == "inlineStr":
        is_el = _child(cell, "is")
        parts = [t.text or "" for t in is_el.iter(qn("t"))] if is_el is not None else []
        return "str", "".join(parts)
    v_el = _child(cell, "v")
    if v_el is None or v_el.text is None:
        return "empty", None
    text = v_el.text
    if cell_type == "s":
        try:
            return "str", shared_strings[int(text)]
        except (ValueError, IndexError):
            return "str", ""
    if cell_type == "b":
        return "bool", text in ("1", "true", "True")
    if cell_type == "e":
        return "error", text
    if cell_type == "str":
        return "str", text
    try:
        number = float(text)
    except ValueError:
        return "str", text
    if not math.isfinite(number):
        return "number", number
    if number == int(number) and abs(number) < 1e15:
        return "number", int(number)
    return "number", number


def _parse_a1_range(ref: str) -> Optional[Tuple[int, int, int, int]]:
    """返回 (r1, r2, c1, c2)，0-based 闭区间。"""
    ref = ref.replace("$", "")
    if ":" in ref:
        first, second = ref.split(":", 1)
    else:
        first = second = ref
    def parse_part(part: str) -> Optional[Tuple[int, int]]:
        match = re.match(r"^([A-Za-z]+)(\d+)$", part)
        if match:
            col_text, row_text = match.groups()
            col = ooxml.column_name_to_index(col_text) - 1
            row = int(row_text) - 1
            return row, col
        if part.isdigit():
            return int(part) - 1, 0
        if re.match(r"^[A-Za-z]+$", part):
            return 0, ooxml.column_name_to_index(part) - 1
        return None
    a = parse_part(first)
    b = parse_part(second)
    if a is None or b is None:
        return None
    r1, c1 = a
    r2, c2 = b
    if re.match(r"^[A-Za-z]+$", first):
        c1 = ooxml.column_name_to_index(first) - 1
        c2 = ooxml.column_name_to_index(second) - 1
        r1, r2 = 0, 65535
    elif first.isdigit():
        r1, r2 = int(first) - 1, int(second) - 1
        c1, c2 = 0, 255
    return min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)


def _split_formula_areas(formula: str) -> List[str]:
    result: List[str] = []
    start = 0
    in_quote = False
    index = 0
    while index < len(formula):
        char = formula[index]
        if char == "'":
            if in_quote and index + 1 < len(formula) and formula[index + 1] == "'":
                index += 2
                continue
            in_quote = not in_quote
        elif char == "," and not in_quote:
            result.append(formula[start:index])
            start = index + 1
        index += 1
    result.append(formula[start:])
    return [part.strip() for part in result if part.strip()]


def _strip_sheet_prefix(part: str) -> str:
    if "!" in part:
        return part.rsplit("!", 1)[-1]
    return part


def _area_token(area: Tuple[int, int, int, int]) -> bytes:
    r1, r2, c1, c2 = area
    return bytes([0x25]) + struct.pack("<4H", r1, r2, c1, c2)


def _areas_rpn(formula: str) -> bytes:
    areas: List[Tuple[int, int, int, int]] = []
    for part in _split_formula_areas(formula):
        parsed = _parse_a1_range(_strip_sheet_prefix(part))
        if parsed is not None:
            areas.append(parsed)
    if not areas:
        return b""
    rpn = _area_token(areas[0])
    for area in areas[1:]:
        rpn += _area_token(area) + bytes([0x10])  # ptgUnion
    return rpn


def _name_record(name: str, formula: str, local_sheet_index: int, builtin: bool) -> bytes:
    rpn = _areas_rpn(formula)
    if builtin:
        name_bytes = name.encode("latin1")
        options = 0x20
    else:
        name_bytes = name.encode("utf-16-le")
        options = 0x00
    payload = struct.pack(
        "<HBBHHH4B",
        options,
        0,
        len(name_bytes) if builtin else len(name),
        len(rpn),
        0,
        local_sheet_index + 1,
        0,
        0,
        0,
        0,
    )
    if builtin:
        payload += b"\x00" + name_bytes
    else:
        payload += b"\x01" + name_bytes
    payload += rpn
    return struct.pack("<HH", 0x0018, len(payload)) + payload


class _XlsWorkbook(xlwt.Workbook):
    def __init__(self, *args: Any, **kwargs: Any) -> None:
        super().__init__(*args, **kwargs)
        self._extra_name_records: List[bytes] = []

    def add_extra_name(self, record: bytes) -> None:
        self._extra_name_records.append(record)

    def get_biff_data(self) -> bytes:
        data = super().get_biff_data()
        if not self._extra_name_records:
            return data
        insert_pos = None
        pos = 0
        while pos + 4 <= len(data):
            opcode, length = struct.unpack_from("<HH", data, pos)
            if opcode == 0x000A:
                insert_pos = pos
                break
            pos += 4 + length
        if insert_pos is None:
            return data
        inserted = b"".join(self._extra_name_records)
        output = bytearray(data[:insert_pos] + inserted + data[insert_pos:])
        pos = 0
        while pos + 4 <= len(output):
            opcode, length = struct.unpack_from("<HH", output, pos)
            if opcode == 0x0085 and pos + 8 <= len(output):
                old_offset = struct.unpack_from("<i", output, pos + 4)[0]
                struct.pack_into("<i", output, pos + 4, old_offset + len(inserted))
            elif opcode == 0x000A:
                break
            pos += 4 + length
        return bytes(output)


class _CachedFormulaCell(xlwt.Cell.FormulaCell):
    def __init__(
        self,
        rowx: int,
        colx: int,
        xf_idx: int,
        frmla: Any,
        result_kind: str,
        result_value: Any,
    ) -> None:
        super().__init__(rowx, colx, xf_idx, frmla, 1)
        self.result_kind = result_kind
        self.result_value = result_value

    def _result_bytes(self) -> bytes:
        if self.result_kind == "number":
            try:
                return struct.pack("<d", float(self.result_value))
            except (TypeError, ValueError):
                return b"\x03\x00\x00\x00\x00\x00\xff\xff"
        if self.result_kind == "bool":
            return bytes([1, 0, 1 if self.result_value else 0, 0, 0, 0, 0xFF, 0xFF])
        if self.result_kind == "error":
            code = _ERROR_CODES.get(str(self.result_value), 15)
            return bytes([2, 0, code, 0, 0, 0, 0xFF, 0xFF])
        if self.result_kind == "str":
            return bytes([0, 0, 0, 0, 0, 0, 0xFF, 0xFF])
        return b"\x03\x00\x00\x00\x00\x00\xff\xff"

    def get_biff_data(self) -> bytes:
        rpn = self.frmla.rpn()
        data = (
            struct.pack("<HHH", self.rowx, self.colx, self.xf_idx)
            + self._result_bytes()
            + struct.pack("<HL", self.calc_flags & 3, 0)
            + rpn
        )
        record = struct.pack("<HH", 0x0006, len(data)) + data
        if self.result_kind == "str":
            try:
                payload = xlwt.UnicodeUtils.upack2(str(self.result_value or ""))
                record += struct.pack("<HH", 0x0207, len(payload)) + payload
            except Exception:
                pass
        return record


_ERROR_CODES = {
    "#NULL!": 0,
    "#DIV/0!": 7,
    "#VALUE!": 15,
    "#REF!": 23,
    "#NAME?": 29,
    "#NUM!": 36,
    "#N/A": 42,
}


def _shift_formula(formula: str, row_delta: int, col_delta: int) -> str:
    if not row_delta and not col_delta:
        return formula
    # 结尾的 ! 用于排除形如 S1!A1 的工作表名，避免把表名当作单元格引用平移。
    pattern = re.compile(
        r"(?<![A-Za-z0-9_])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(!])"
    )

    def replace(match: "re.Match[str]") -> str:
        col_abs, col_text, row_abs, row_text = match.groups()
        try:
            col = ooxml.column_name_to_index(col_text) - 1
            row = int(row_text) - 1
        except Exception:
            return match.group(0)
        if not col_abs:
            col += col_delta
        if not row_abs:
            row += row_delta
        if col < 0 or col > 255 or row < 0 or row > 65535:
            return "#REF!"
        return "%s%s%s%d" % (
            col_abs,
            ooxml.index_to_column_name(col + 1),
            row_abs,
            row + 1,
        )

    return pattern.sub(replace, formula)


def _collect_shared_formulas(sheet_root: etree._Element) -> Dict[int, Tuple[str, int, int]]:
    result: Dict[int, Tuple[str, int, int]] = {}
    for cell in sheet_root.iter(qn("c")):
        f_el = _child(cell, "f")
        if f_el is None:
            continue
        if f_el.get("t") == "shared":
            si = f_el.get("si")
            text = f_el.text
            if si is not None and text:
                ref = cell.get("r") or "A1"
                row, col = _parse_ref(ref)
                result[int(si)] = (text, row, col)
    return result


def _parse_ref(ref: str) -> Tuple[int, int]:
    match = re.match(r"^([A-Za-z]+)(\d+)$", ref)
    if not match:
        return 0, 0
    return int(match.group(2)) - 1, ooxml.column_name_to_index(match.group(1)) - 1


def _apply_xlsx_sheet(
    workbook: _XlsWorkbook,
    sheet_root: etree._Element,
    worksheet: Any,
    shared_strings: Sequence[str],
    style_reader: _XlsxStyleReader,
) -> None:
    style_cache: Dict[int, Any] = {}
    style_index_cache: Dict[int, int] = {}

    def get_style(xf_index: int) -> Any:
        if xf_index not in style_cache:
            style_cache[xf_index] = style_reader.style(xf_index)
        return style_cache[xf_index]

    def get_style_index(xf_index: int) -> int:
        if xf_index not in style_index_cache:
            style_index_cache[xf_index] = workbook.add_style(get_style(xf_index))
        return style_index_cache[xf_index]

    # 列宽 / 列样式
    cols_el = _child(sheet_root, "cols")
    for col_el in _children(cols_el, "col"):
        min_col = _attr_int(col_el, "min", 1) - 1
        max_col = _attr_int(col_el, "max", 1) - 1
        for col in range(min_col, max_col + 1):
            column = worksheet.col(col)
            width = _attr_float(col_el, "width", 0.0)
            if width > 0:
                column.width = min(65535, int(round(width * 256)))
            if col_el.get("hidden") in ("1", "true", "True"):
                column.hidden = 1
            xf_index = _attr_int(col_el, "style", 0)
            if xf_index:
                column.set_style(get_style(xf_index))

    # 共享公式表
    shared_masters = _collect_shared_formulas(sheet_root)

    # 合并单元格：先合并再写值。xlwt 的 merge() 会用空白格覆盖合并区内的
    # 非左上角单元格；如果先写值再合并，源文件里合并区内残留的隐藏值会丢失。
    # 先合并、后写值可以保留这些值（Excel 仍只显示左上角）。
    merges = _child(sheet_root, "mergeCells")
    for merge in _children(merges, "mergeCell"):
        ref = merge.get("ref")
        if not ref or ":" not in ref:
            continue
        first, second = ref.split(":", 1)
        r1, c1 = _parse_ref(first)
        r2, c2 = _parse_ref(second)
        if r2 < r1 or c2 < c1:
            continue
        # 取左上角单元格样式（若存在），让合并区域边框一致。
        style_for_merge = xlwt.XFStyle()
        for cell in sheet_root.iter(qn("c")):
            if cell.get("r") == first:
                style_for_merge = get_style(_attr_int(cell, "s", 0))
                break
        worksheet.merge(r1, r2, c1, c2, style_for_merge)

    sheet_data = _child(sheet_root, "sheetData")
    for row_el in _children(sheet_data, "row"):
        row = _attr_int(row_el, "r", 1) - 1
        if row < 0:
            continue
        row_obj = worksheet.row(row)
        height = _attr_float(row_el, "ht", 0.0)
        if height > 0:
            row_obj.height = int(round(height * 20))
            row_obj.height_mismatch = 1
        if row_el.get("hidden") in ("1", "true", "True"):
            row_obj.hidden = 1
        row_style = _attr_int(row_el, "s", 0)
        if row_style:
            row_obj.set_style(get_style(row_style))
        for cell in _children(row_el, "c"):
            ref = cell.get("r")
            if not ref:
                continue
            col = _parse_ref(ref)[1]
            xf_index = _attr_int(cell, "s", 0)
            style = get_style(xf_index)
            f_el = _child(cell, "f")
            if f_el is not None:
                formula_text = f_el.text
                if f_el.get("t") == "shared":
                    si_text = f_el.get("si")
                    if si_text is not None:
                        try:
                            si = int(si_text)
                        except ValueError:
                            si = -1
                        master = shared_masters.get(si)
                        if master is not None:
                            base_text, base_row, base_col = master
                            formula_text = _shift_formula(
                                base_text, row - base_row, col - base_col
                            )
                if formula_text:
                    try:
                        if formula_text.startswith("="):
                            formula_text = formula_text[1:]
                        formula_obj = xlwt.ExcelFormula.Formula(formula_text)
                        workbook.add_sheet_reference(formula_obj)
                        result_kind, result_value = _parse_cell_value(cell, shared_strings)
                        style_idx = get_style_index(xf_index)
                        cell_obj = _CachedFormulaCell(
                            row, col, style_idx, formula_obj, result_kind, result_value
                        )
                        worksheet.row(row).insert_cell(col, cell_obj)
                        continue
                    except Exception:
                        pass
                # 公式无法转换时，退化为缓存值。
            value_kind, value = _parse_cell_value(cell, shared_strings)
            if value_kind == "empty":
                if xf_index:
                    worksheet.write(row, col, None, style)
                continue
            if value_kind == "error":
                # xlwt 的 ErrorCell 支持 BIFF 错误码；不要用 =NA() 公式代替，
                # 否则会把 #REF!/#VALUE! 等错误统一变成 #N/A。
                code = _XLS_ERROR_CODES.get(str(value).upper(), 0x2A)
                worksheet.row(row).set_cell_error(col, code, style)
                continue
            if value_kind == "str":
                worksheet.write(row, col, str(value), style)
            elif value_kind == "bool":
                worksheet.write(row, col, bool(value), style)
            elif value_kind == "number":
                worksheet.write(row, col, value, style)

    # 视图
    sheet_views = _child(sheet_root, "sheetViews")
    sheet_view = _child(sheet_views, "sheetView") if sheet_views is not None else None
    if sheet_view is not None:
        if sheet_view.get("showGridLines") in ("0", "false", "False"):
            worksheet.show_grid = False
        if sheet_view.get("showRowColHeaders") in ("0", "false", "False"):
            worksheet.show_headers = False
        if sheet_view.get("showZeros") in ("0", "false", "False"):
            worksheet.show_zero_values = False
        pane = _child(sheet_view, "pane")
        if pane is not None and pane.get("state") in ("frozen", "frozenSplit"):
            worksheet.panes_frozen = True
            x_split = _attr_int(pane, "xSplit", 0)
            y_split = _attr_int(pane, "ySplit", 0)
            if x_split:
                worksheet.vert_split_pos = x_split
            if y_split:
                worksheet.horz_split_pos = y_split
            top_left = pane.get("topLeftCell")
            if top_left:
                top_row, top_col = _parse_ref(top_left)
                worksheet.horz_split_first_visible = top_row
                worksheet.vert_split_first_visible = top_col

    # 页面设置
    sheet_pr = _child(sheet_root, "sheetPr")
    page_setup_pr = _child(sheet_pr, "pageSetUpPr") if sheet_pr is not None else None
    if page_setup_pr is not None and page_setup_pr.get("fitToPage") in ("1", "true", "True"):
        worksheet.fit_num_pages = 1

    margins = _child(sheet_root, "pageMargins")
    if margins is not None:
        worksheet.left_margin = _attr_float(margins, "left", 0.3)
        worksheet.right_margin = _attr_float(margins, "right", 0.3)
        worksheet.top_margin = _attr_float(margins, "top", 0.61)
        worksheet.bottom_margin = _attr_float(margins, "bottom", 0.37)
        worksheet.header_margin = _attr_float(margins, "header", 0.1)
        worksheet.footer_margin = _attr_float(margins, "footer", 0.1)

    print_options = _child(sheet_root, "printOptions")
    # xlwt 的默认值（水平居中=1）与 OOXML 默认值不一致，先归零再按源文件设置。
    worksheet.print_centered_horz = 0
    worksheet.print_centered_vert = 0
    worksheet.print_grid = 0
    worksheet.print_headers = 0
    if print_options is not None:
        worksheet.print_centered_horz = print_options.get("horizontalCentered") in (
            "1",
            "true",
            "True",
        )
        worksheet.print_centered_vert = print_options.get("verticalCentered") in (
            "1",
            "true",
            "True",
        )
        if print_options.get("gridLines") in ("1", "true", "True"):
            worksheet.print_grid = 1
        if print_options.get("headings") in ("1", "true", "True"):
            worksheet.print_headers = 1

    page_setup = _child(sheet_root, "pageSetup")
    if page_setup is not None:
        paper = _attr_int(page_setup, "paperSize", 9)
        if paper:
            worksheet.paper_size_code = paper
        orientation = page_setup.get("orientation")
        if orientation:
            worksheet.portrait = orientation == "portrait"
        if page_setup.get("fitToWidth") is not None:
            worksheet.fit_width_to_pages = _attr_int(page_setup, "fitToWidth", 1)
        if page_setup.get("fitToHeight") is not None:
            worksheet.fit_height_to_pages = _attr_int(page_setup, "fitToHeight", 1)
        scale = _attr_int(page_setup, "scale", 0)
        if scale:
            worksheet.print_scaling = scale
        if page_setup.get("pageOrder") == "overThenDown":
            worksheet.print_in_rows = 1

    header_footer = _child(sheet_root, "headerFooter")
    if header_footer is not None:
        odd_header = _child(header_footer, "oddHeader")
        odd_footer = _child(header_footer, "oddFooter")
        if odd_header is not None and odd_header.text:
            worksheet._Worksheet__header_str = odd_header.text
        if odd_footer is not None and odd_footer.text:
            worksheet._Worksheet__footer_str = odd_footer.text


# ---------------------------------------------------------------------------
# .xlsx -> .xls
# ---------------------------------------------------------------------------


def _parse_defined_names(workbook_root: etree._Element) -> List[Tuple[str, Optional[int], str]]:
    result: List[Tuple[str, Optional[int], str]] = []
    names_el = _child(workbook_root, "definedNames")
    for name_el in _children(names_el, "definedName"):
        name = name_el.get("name")
        text = name_el.text
        if not name or not text:
            continue
        local_text = name_el.get("localSheetId")
        try:
            local = int(local_text) if local_text is not None else None
        except ValueError:
            local = None
        result.append((name, local, text))
    return result


def _add_xlsx_defined_names(
    workbook: _XlsWorkbook, names: Sequence[Tuple[str, Optional[int], str]]
) -> None:
    for name, local, formula in names:
        if name == "_xlnm.Print_Area":
            builtin_name = "\x06"
        elif name == "_xlnm.Print_Titles":
            builtin_name = "\x07"
        else:
            continue
        if local is None:
            continue
        record = _name_record(builtin_name, formula, local, True)
        if len(record) > 4 and len(record) - 4 == struct.unpack_from("<H", record, 2)[0]:
            workbook.add_extra_name(record)


def _xlsx_relationship_map(archive: zipfile.ZipFile, path: str) -> Dict[str, Tuple[str, str]]:
    """返回 Id -> (Type, Target)。"""
    rels_path = os.path.join(
        os.path.dirname(path), "_rels", os.path.basename(path) + ".rels"
    ).replace("\\", "/")
    root = _read_zip_xml(archive, rels_path)
    result: Dict[str, Tuple[str, str]] = {}
    if root is None:
        return result
    for rel in root:
        if _local(rel.tag) != "Relationship":
            continue
        rel_id = rel.get("Id")
        target = rel.get("Target")
        rel_type = rel.get("Type") or ""
        if not rel_id or not target:
            continue
        if target.startswith("/"):
            resolved = target.lstrip("/")
        else:
            resolved = os.path.normpath(
                os.path.join(os.path.dirname(path), target)
            ).replace("\\", "/")
        result[rel_id] = (rel_type, resolved)
    return result


def convert_xlsx_to_xls(source_path: str, output_path: str) -> None:
    """把排版后的 .xlsx 转回旧版 .xls。"""
    try:
        with zipfile.ZipFile(source_path) as archive:
            workbook_root = _read_zip_xml(archive, "xl/workbook.xml")
            if workbook_root is None:
                raise XlsConversionError("缺少 xl/workbook.xml")
            rels = _xlsx_relationship_map(archive, "xl/workbook.xml")

            workbook = _XlsWorkbook(encoding="utf-8", style_compression=2)
            wb_pr = _child(workbook_root, "workbookPr")
            if wb_pr is not None and wb_pr.get("date1904") in ("1", "true", "True"):
                workbook.dates_1904 = True

            styles_root = _read_zip_xml(archive, "xl/styles.xml")
            if styles_root is None:
                styles_root = etree.Element(qn("styleSheet"))
            style_reader = _XlsxStyleReader(styles_root)

            shared_root = _read_zip_xml(archive, "xl/sharedStrings.xml")
            shared_strings = _parse_shared_strings(shared_root)

            sheets_el = _child(workbook_root, "sheets")
            pending_sheets = []
            for sheet_el in _children(sheets_el, "sheet"):
                name = sheet_el.get("name") or "Sheet"
                rel_id = sheet_el.get(qn("r:id"))
                rel = rels.get(rel_id) if rel_id else None
                if rel is None:
                    continue
                sheet_path = rel[1]
                sheet_root = _read_zip_xml(archive, sheet_path)
                if sheet_root is None:
                    continue
                worksheet = workbook.add_sheet(name, cell_overwrite_ok=True)
                state = sheet_el.get("state")
                if state == "veryHidden":
                    worksheet.visibility = 2
                elif state == "hidden":
                    worksheet.visibility = 1
                pending_sheets.append((sheet_root, worksheet))

            # xlwt 在写公式时需要把跨表引用解析成工作表索引，所以必须先建好
            # 所有工作表，再逐张填充内容。
            for sheet_root, worksheet in pending_sheets:
                _apply_xlsx_sheet(
                    workbook,
                    sheet_root,
                    worksheet,
                    shared_strings,
                    style_reader,
                )

            _add_xlsx_defined_names(workbook, _parse_defined_names(workbook_root))
            workbook.save(output_path)
    except XlsConversionError:
        raise
    except Exception as exc:  # pragma: no cover - 转换失败时给出上下文
        raise XlsConversionError("xlsx 转 xls 失败：%s" % exc) from exc
