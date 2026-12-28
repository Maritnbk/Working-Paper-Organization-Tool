"""同步 printerSettings 部件里的 DEVMODE 打印方向。

Excel 在分页预览与打印时优先采用工作表所引用 printerSettings 部件中的
DEVMODE（dmOrientation / dmPaperSize），而不是 worksheet 里 pageSetup 的
orientation 属性。只改 XML 会造成两边不一致：预览按旧方向排版，宽表被拦腰
切断（看起来像"内容显示不全"），或整表按竖向打印（看起来像"全是竖向"）。

参考项目的 PrintLayoutRewriter 只写 pageSetup，未处理这部分，这里补齐。
"""

from __future__ import annotations

import posixpath
import struct
from typing import Dict, Optional

from lxml import etree

from . import ooxml
from .ooxml import qn, rel_qn

# DEVMODE 结构偏移（字节）
_OFF_SPEC_VERSION = 64
_OFF_DRIVER_VERSION = 66
_OFF_SIZE = 68
_OFF_DRIVER_EXTRA = 70
_OFF_FIELDS = 72
_OFF_ORIENTATION = 76
_OFF_PAPER_SIZE = 78
_OFF_PAPER_LENGTH = 80
_OFF_PAPER_WIDTH = 82
_MIN_LENGTH = _OFF_PAPER_WIDTH + 2

# dmFields 位标志
_DM_ORIENTATION = 0x00000001
_DM_PAPERSIZE = 0x00000002

# 合理的 dmSize 取值（各 Windows 版本的 DEVMODE 结构大小）
_PLAUSIBLE_SIZES = frozenset({124, 126, 128, 148, 156, 180, 212, 218, 220, 222})

_ORIENTATION_PORTRAIT = 1
_ORIENTATION_LANDSCAPE = 2

# A4：210mm × 297mm，DEVMODE 用 0.1mm 为单位
_A4_PAPER_SIZE = 9
_A4_SHORT_EDGE = 2100
_A4_LONG_EDGE = 2970


class DevModeLayout:
    """printerSettings 里 DEVMODE 头的只读视图。"""

    __slots__ = ("orientation", "paper_size", "paper_length", "paper_width")

    def __init__(self, orientation: int, paper_size: int, paper_length: int, paper_width: int) -> None:
        self.orientation = orientation
        self.paper_size = paper_size
        self.paper_length = paper_length
        self.paper_width = paper_width


def read_devmode(data: bytes) -> Optional[DevModeLayout]:
    """解析 DEVMODE 头；结构不完整或不可信时返回 None。

    可靠性判据：dmSize 落在已知取值集合内，且 dmSize + dmDriverExtra 恰好等于
    部件长度。原件 333 个 printerSettings 全部满足，据此可安全排除误判。
    """
    if len(data) < _MIN_LENGTH:
        return None

    size = struct.unpack_from("<H", data, _OFF_SIZE)[0]
    extra = struct.unpack_from("<H", data, _OFF_DRIVER_EXTRA)[0]
    if size not in _PLAUSIBLE_SIZES:
        return None
    if size + extra != len(data):
        return None

    return DevModeLayout(
        orientation=struct.unpack_from("<h", data, _OFF_ORIENTATION)[0],
        paper_size=struct.unpack_from("<h", data, _OFF_PAPER_SIZE)[0],
        paper_length=struct.unpack_from("<h", data, _OFF_PAPER_LENGTH)[0],
        paper_width=struct.unpack_from("<h", data, _OFF_PAPER_WIDTH)[0],
    )


def _patch_devmode(data: bytes, landscape: bool) -> Optional[bytes]:
    """就地改写方向与纸张，返回新字节；结构不可信时返回 None。"""
    layout = read_devmode(data)
    if layout is None:
        return None

    mutable = bytearray(data)
    fields = struct.unpack_from("<I", mutable, _OFF_FIELDS)[0]

    orientation = _ORIENTATION_LANDSCAPE if landscape else _ORIENTATION_PORTRAIT
    struct.pack_into("<h", mutable, _OFF_ORIENTATION, orientation)
    fields |= _DM_ORIENTATION

    # pageSetup 一律写 A4，DEVMODE 的纸张随之对齐。
    struct.pack_into("<h", mutable, _OFF_PAPER_SIZE, _A4_PAPER_SIZE)
    fields |= _DM_PAPERSIZE

    # 原件里纸张物理尺寸恒按 A4 短边/长边书写，与方向无关；本来留空（0）的
    # 保持留空，让驱动按 dmPaperSize 推导，避免引入无谓差异。
    if layout.paper_length or layout.paper_width:
        struct.pack_into("<h", mutable, _OFF_PAPER_LENGTH, _A4_LONG_EDGE)
        struct.pack_into("<h", mutable, _OFF_PAPER_WIDTH, _A4_SHORT_EDGE)

    struct.pack_into("<I", mutable, _OFF_FIELDS, fields)
    return bytes(mutable)


# ---------------------------------------------------------------- 关系定位
def _read_part_relationships(archive, part_path: str) -> Dict[str, str]:
    """读取某个部件的关系表，返回 Id -> 包内部件路径。"""
    rels_path = ooxml.get_part_rels_path(part_path)
    if rels_path not in set(archive.namelist()):
        return {}

    root = ooxml.load_xml_entry(archive, rels_path)
    resolved: Dict[str, str] = {}
    for relationship in ooxml._rels_relationships(root):
        if relationship.get("TargetMode") == "External":
            continue
        relationship_id = relationship.get("Id")
        target = relationship.get("Target")
        if not relationship_id or not target:
            continue
        resolved[relationship_id] = ooxml.resolve_part_path(
            part_path, target, relationship.get("TargetMode")
        )
    return resolved


def resolve_printer_settings_path(archive, worksheet_part_path: str, worksheet_root: etree._Element) -> Optional[str]:
    """按 pageSetup 的 r:id 找到 printerSettings 部件路径。"""
    setup = worksheet_root.find(qn("pageSetup"))
    if setup is None:
        return None

    relationship_id = setup.get(rel_qn("id"))
    if not relationship_id:
        return None

    target = _read_part_relationships(archive, worksheet_part_path).get(relationship_id)
    if target is None or target not in set(archive.namelist()):
        return None
    return target


# ---------------------------------------------------------------- 同步
def sync_sheet_orientation(archive, worksheet_part_path: str, worksheet_root: etree._Element, landscape: bool) -> bool:
    """把该工作表 printerSettings 的 DEVMODE 方向改为与 pageSetup 一致。

    返回 True 表示确实改写了一个部件。
    """
    path = resolve_printer_settings_path(archive, worksheet_part_path, worksheet_root)
    if path is None:
        return False

    patched = _patch_devmode(archive.read(path), landscape)
    if patched is None:
        return False

    archive.writestr(path, patched)
    return True


def collect_orientation_conflicts(archive, parts) -> list:
    """列出 pageSetup 方向与 DEVMODE 不一致的工作表，供校验器使用。"""
    conflicts = []
    for part in parts:
        document = ooxml.load_xml_entry(archive, part.entry_path)
        setup = document.find(qn("pageSetup"))
        if setup is None:
            continue

        path = resolve_printer_settings_path(archive, part.entry_path, document)
        if path is None:
            continue

        layout = read_devmode(archive.read(path))
        if layout is None:
            continue

        declared = setup.get("orientation") or "portrait"
        expected = _ORIENTATION_LANDSCAPE if declared == "landscape" else _ORIENTATION_PORTRAIT
        if layout.orientation != expected:
            conflicts.append((part.name, declared, layout.orientation))
    return conflicts
