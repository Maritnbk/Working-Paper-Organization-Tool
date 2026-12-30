#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""底稿资料整理.py — 底稿资料转换与整理单文件工具。

功能：
- Excel（.xls/.xlsx）：按 Excel-Report-Formatting-Tool 的规则重排为 A4 打印版式，输出 .xlsx；
- 图片（jpg/jpeg/png/bmp/tif/tiff/webp/gif）：逐张转为 A4 竖向 PDF（横向默认顺时针旋转 90°）；
- PDF：逐页放入 A4 竖向 PDF（横向页默认顺时针旋转 90°）；
- Word（doc/docx/docm/dot/dotx/rtf/odt）：不转换，原样复制；
- 其它类型：跳过并在汇总中报告；
- 输出命名：Excel/图片/PDF 为“原名称-已排版”，Word 保持原名；
- 输出目录：默认 {输入目录}-已排版/，可用 -o 指定；保持原文件夹层级与顺序；
- 源文件只读，不覆盖；失败不中断，最后汇总。

依赖：lxml、PyMuPDF、Pillow、xlrd、xlwt（可用同目录 .pylibs 免安装）。
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import sys
import tempfile
from dataclasses import dataclass, field
from pathlib import Path


def _bootstrap_local_libs() -> None:
    """把脚本同目录的 .pylibs 加入模块搜索路径（免安装依赖）。"""
    if getattr(sys, "frozen", False):
        return
    script_dir = Path(__file__).resolve().parent
    local_libs = script_dir / ".pylibs"
    # Linux 构建的 .pylibs 在 Windows 上不可用（扩展名为 .so）；若其中
    # 没有 Windows 扩展（.pyd），则跳过，避免覆盖 Windows 已安装的依赖。
    if os.name == "nt" and not any(local_libs.rglob("*.pyd")):
        return
    if local_libs.is_dir() and str(local_libs) not in sys.path:
        sys.path.insert(0, str(local_libs))


_bootstrap_local_libs()

# ============================================================================
# Excel 排版引擎（参考 Excel-Report-Formatting-Tool，已融合为单命名空间）
# ============================================================================

import types

# ===== 来源模块：rules.py =====
import re
from typing import Iterable, Iterator, List, Optional
A4_PAPER_SIZE = 9
PORTRAIT_SCALE_THRESHOLD = 0.7
COLUMN_TEXT_WIDTH_CAP = 40.0
SINGLE_PAGE_HEIGHT_TOLERANCE = 1.15
TOP_MARGIN_CENTIMETERS = 2.0
BOTTOM_MARGIN_CENTIMETERS = 3.0
LEFT_MARGIN_CENTIMETERS = 1.5
RIGHT_MARGIN_CENTIMETERS = 1.5
HEADER_MARGIN_CENTIMETERS = 0.8
FOOTER_MARGIN_CENTIMETERS = 0.8
_CENTIMETERS_PER_INCH = 2.54
IDENTIFIER_KEYWORDS = ('序号', '编号', '代码', '编码', '索引号', '索引', '页码', '页次', '行次', '行数', '栏次', '凭证号', '凭证字号', '字号', '发票号', '账号', '税号', '证件号', '身份证号', '邮编', '手机号', '电话号', '联系电话', '办公电话', '附注', '注释', '备注')
NON_MONETARY_KEYWORDS = ('年度', '年份', '月份', '期间', '期数', '天数', '月数', '笔数', '张数', '人数', '户数', '套数', '件数', '份数', '数量', '电话', '手机', '会计年月', '会计期间', '分摊系数', '系数', '权重', '比例系数', '折旧年限', '使用年限', '摊销年限', '年限', '排名', '名次', '排序', '顺位')
NON_MONETARY_SUFFIXES = ('分摊系数', '比例系数', '系数', '权重', '年限', '编码', '代码', '字号', '账号', '证件号', '税号', '期间', '年月')
MONETARY_UNIT_LABELS = ('（元）', '（万元）', '(元)', '(万元)')
MONETARY_KEYWORDS = ('金额', '单价', '原值', '净值', '余额', '费用', '成本', '税额', '合计') + MONETARY_UNIT_LABELS
STRONG_HEADER_LABELS = ('项目', '科目', '摘要', '名称', '内容', '行次', '序号', '单位名称', '客户名称', '供应商名称', '款项性质', '类别', '明细', '说明')
PRE_HEADER_INFO_LABELS = ('编制单位', '被审计单位', '单位名称', '编制人', '复核人', '制表人', '审核人', '金额单位', '单位', '币种', '日期', '期间', '截止日期', '报表日期', '会计期间', '索引号', '索引', '页码', '页次', '附注', '项目', '填报日期', '批准日期')
PRE_HEADER_CURRENCY_VALUES = ('元', '万元', '人民币', '人民币元', '美元', '港币', '欧元', '日元')
PRE_HEADER_ORGANIZATION_SUFFIXES = ('公司', '集团', '事务所', '银行', '厂', '中心', '研究院', '局', '委员会')
PRE_HEADER_BUSINESS_KEYWORDS = ('金额', '余额', '合计', '借方', '贷方', '数量', '单价')
EXPLICIT_DATA_HEADER_KEYWORDS = ('借方', '贷方', '方向', '余额', '发生额', '本年', '上年', '本期', '上期', '增加', '减少', '折旧', '摊销', '减值', '准备', '账面', '计税', '公允', '票面', '利率', '账龄', '占比', '比例', '税率', '跌价', '坏账')
SPECIFIC_YEAR_LABEL = re.compile('(?:19|20)[0-9]{2}\\s*年', re.IGNORECASE)
FORMAT_DECORATION_TOKEN = re.compile('\\\\.|"[^"]*"|\\[[^\\]]*\\]')
DATE_FORMAT_TOKENS = re.compile('(?:\\\\|_|\\*).|"[^"]*"|(?P<date>\\[(?:h+|m+|s+|\\$-f(?:400|800))\\])|\\[[^\\]]*\\]|(?P<datetoken>(?<![a-z])(?:am/pm|a/p|[ymdhs]+)(?![a-z]))', re.IGNORECASE)
SCALING_PERCENT_TOKEN = re.compile('(?:\\\\|_|\\*).|"[^"]*"|\\[[^\\]]*\\]|(?P<pct>%)')
LITERAL_PERCENT_TOKEN = re.compile('(?P<lit>"[^"]*[%％][^"]*"|\\\\%|％)')
_COLOR_NAMES = 'black|blue|cyan|green|magenta|red|white|yellow|color\\d{1,2}|黑色|蓝色|青色|绿色|洋红色?|红色|白色|黄色|颜色\\d{1,2}'
NUMBER_FORMAT_COLOR_TOKEN = re.compile('\\[(?:' + _COLOR_NAMES + ')\\]', re.IGNORECASE)
EMPTY_NUMBER_FORMAT_SECTION = re.compile('\\A(?:\\s|"[\\s]*"|_.|(?:\\\\|\\*)\\s|\\[(?:' + _COLOR_NAMES + '|[<>=][^\\]]*)\\])*\\Z', re.IGNORECASE)

def get_target_number_format() -> str:
    return '#,##0.00;-#,##0.00'

def get_target_percentage_format() -> str:
    return '0.00%'

def get_target_chinese_font_name() -> str:
    return '宋体'

def get_target_western_font_name() -> str:
    return 'Times New Roman'

def get_pure_black_hex() -> str:
    return 'FF000000'

def _cm_to_inch(value: float) -> float:
    return value / _CENTIMETERS_PER_INCH

def get_target_top_margin_inches() -> float:
    return _cm_to_inch(TOP_MARGIN_CENTIMETERS)

def get_target_bottom_margin_inches() -> float:
    return _cm_to_inch(BOTTOM_MARGIN_CENTIMETERS)

def get_target_left_margin_inches() -> float:
    return _cm_to_inch(LEFT_MARGIN_CENTIMETERS)

def get_target_right_margin_inches() -> float:
    return _cm_to_inch(RIGHT_MARGIN_CENTIMETERS)

def get_target_header_margin_inches() -> float:
    return _cm_to_inch(HEADER_MARGIN_CENTIMETERS)

def get_target_footer_margin_inches() -> float:
    return _cm_to_inch(FOOTER_MARGIN_CENTIMETERS)

def get_target_fit_to_width() -> int:
    return 1
MODE_NONE = 0
MODE_NUMBER_FORMAT = 1
MODE_BORDER_UNIFORM = 2

def includes_number_format(mode: int) -> bool:
    return mode & MODE_NUMBER_FORMAT != 0

def includes_border_uniform(mode: int) -> bool:
    return mode & MODE_BORDER_UNIFORM != 0

def is_built_in_date_format_id(num_fmt_id: int) -> bool:
    return 14 <= num_fmt_id <= 22 or 45 <= num_fmt_id <= 47 or 55 <= num_fmt_id <= 58

def is_built_in_percentage_format_id(num_fmt_id: int) -> bool:
    return num_fmt_id in (9, 10)

def is_percentage_number_format(number_format: Optional[str]) -> bool:
    if not number_format or not number_format.strip():
        return False
    if has_literal_percent_sign(number_format):
        return False
    return any((m.group('pct') for m in SCALING_PERCENT_TOKEN.finditer(number_format)))

def has_literal_percent_sign(number_format: Optional[str]) -> bool:
    if not number_format or not number_format.strip():
        return False
    return LITERAL_PERCENT_TOKEN.search(number_format) is not None

def is_date_number_format(number_format: Optional[str]) -> bool:
    if not number_format or not number_format.strip():
        return False
    return any((m.group('date') or m.group('datetoken') for m in DATE_FORMAT_TOKENS.finditer(number_format)))

def count_unit_scaling_commas(number_format: Optional[str]) -> int:
    """检测自定义数字格式的单位缩放逗号（一个逗号除以一千，两个除以一百万）。"""
    if not number_format:
        return 0
    return sum((_count_section_scaling_commas(section) for section in split_format_sections(number_format)))

def get_unit_scaling_comma_count(number_format: Optional[str]) -> int:
    """按单个格式段估算显示长度时使用的最小缩放逗号数。"""
    if not number_format:
        return 0
    minimum = None
    for section in split_format_sections(number_format):
        count = _count_section_scaling_commas(section)
        if count > 0:
            minimum = count if minimum is None else min(minimum, count)
    return 0 if minimum is None else minimum

def _count_section_scaling_commas(section: str) -> int:
    total = 0
    index = 0
    length = len(section)
    while index < length:
        character = section[index]
        if character == '\\':
            index += 2
            continue
        if character == '"':
            end = section.find('"', index + 1)
            index = length if end < 0 else end + 1
            continue
        if character == '[':
            end = section.find(']', index + 1)
            index = length if end < 0 else end + 1
            continue
        if character != ',':
            index += 1
            continue
        run_end = index
        while run_end + 1 < length and section[run_end + 1] == ',':
            run_end += 1
        previous = section[index - 1] if index > 0 else '\x00'
        next_index = run_end + 1
        next_character = section[next_index] if next_index < length else '\x00'
        previous_is_placeholder = previous in '0#?'
        next_is_placeholder = next_character in '0#?'
        if previous_is_placeholder and (next_character == '\x00' or next_character == '.' or (not next_is_placeholder)):
            total += run_end - index + 1
        index = run_end + 1
    return total

def has_unit_scaling_commas(number_format: Optional[str]) -> bool:
    return count_unit_scaling_commas(number_format) > 0

def contains_digit_placeholder(format_code: Optional[str]) -> bool:
    """判断格式是否含真正的数字占位符；引号文字、转义字符和方括号内容不参与判断。"""
    if not format_code or not format_code.strip():
        return False
    index = 0
    length = len(format_code)
    while index < length:
        character = format_code[index]
        if character == '\\':
            index += 2
        elif character == '"':
            end = format_code.find('"', index + 1)
            index = length if end < 0 else end + 1
        elif character == '[':
            end = format_code.find(']', index + 1)
            index = length if end < 0 else end + 1
        elif character in '0#?':
            return True
        else:
            index += 1
    return False

def is_hidden_number_format(number_format: Optional[str]) -> bool:
    """保护正数或负数留空的格式，以及原本就不显示数字的格式。"""
    if not number_format or not number_format.strip():
        return False
    sections = split_format_sections(number_format)
    if len(sections) > 1 and (EMPTY_NUMBER_FORMAT_SECTION.search(sections[0]) is not None or EMPTY_NUMBER_FORMAT_SECTION.search(sections[1]) is not None):
        return True
    return number_format.strip().lower() != 'general' and (not is_date_number_format(number_format)) and (not any((contains_digit_placeholder(section) for section in sections)))

def contains_specific_year_label(header_text: Optional[str]) -> bool:
    if not header_text or not header_text.strip():
        return False
    return SPECIFIC_YEAR_LABEL.search(header_text) is not None

def is_specific_year_amount_header(header_text: Optional[str]) -> bool:
    return contains_specific_year_label(header_text) and (not is_non_monetary_header_text(header_text))

def is_explicit_monetary_header_text(header_text: Optional[str]) -> bool:
    """列头明确表达金额含义时返回 true，用于压过“最左列递增整数=序号”的启发式。"""
    text = (header_text or '').strip()
    if not text or is_non_monetary_header_text(text):
        return False
    return text.endswith('费') or any((text.endswith(unit) for unit in MONETARY_UNIT_LABELS)) or any((word in text for word in MONETARY_KEYWORDS))

def is_non_monetary_header_text(header_text: Optional[str]) -> bool:
    text = (header_text or '').strip()
    if not text or text.endswith('金额') or any((text.endswith(unit) for unit in MONETARY_UNIT_LABELS)):
        return False
    if any((text.endswith(suffix) for suffix in NON_MONETARY_SUFFIXES)):
        return True
    if any((word in text for word in IDENTIFIER_KEYWORDS)):
        return True
    if text.endswith('费') or any((word in text for word in MONETARY_KEYWORDS)):
        return False
    without_specific_year = SPECIFIC_YEAR_LABEL.sub('', text)
    return any((word in without_specific_year for word in NON_MONETARY_KEYWORDS))

def is_zero_padded_number_format(number_format: Optional[str]) -> bool:
    """识别纯前导补零编号格式（如 0000、000000）。"""
    if not number_format or not number_format.strip():
        return False
    has_zeros = False
    for section in split_format_sections(number_format):
        stripped = FORMAT_DECORATION_TOKEN.sub('', section).strip()
        if not stripped:
            continue
        if len(stripped) < 2 or any((character != '0' for character in stripped)):
            return False
        has_zeros = True
    return has_zeros

def is_monetary_unit_label(text: Optional[str]) -> bool:
    return text in MONETARY_UNIT_LABELS

def split_format_sections(format_code: str) -> List[str]:
    """按引号/方括号外的分号切分格式段。"""
    sections: List[str] = []
    start = 0
    in_quote = False
    in_bracket = False
    index = 0
    length = len(format_code)
    while index < length:
        character = format_code[index]
        if character == '\\' or (not in_quote and (not in_bracket) and (character in '_*')):
            index += 2
            continue
        if character == '"' and (not in_bracket):
            in_quote = not in_quote
        elif character == '[' and (not in_quote):
            in_bracket = True
        elif character == ']' and in_bracket:
            in_bracket = False
        elif character == ';' and (not in_quote) and (not in_bracket):
            sections.append(format_code[start:index])
            start = index + 1
        index += 1
    sections.append(format_code[start:])
    return sections
_ns_rules = types.SimpleNamespace(A4_PAPER_SIZE=A4_PAPER_SIZE, BOTTOM_MARGIN_CENTIMETERS=BOTTOM_MARGIN_CENTIMETERS, COLUMN_TEXT_WIDTH_CAP=COLUMN_TEXT_WIDTH_CAP, DATE_FORMAT_TOKENS=DATE_FORMAT_TOKENS, EMPTY_NUMBER_FORMAT_SECTION=EMPTY_NUMBER_FORMAT_SECTION, EXPLICIT_DATA_HEADER_KEYWORDS=EXPLICIT_DATA_HEADER_KEYWORDS, FOOTER_MARGIN_CENTIMETERS=FOOTER_MARGIN_CENTIMETERS, FORMAT_DECORATION_TOKEN=FORMAT_DECORATION_TOKEN, HEADER_MARGIN_CENTIMETERS=HEADER_MARGIN_CENTIMETERS, IDENTIFIER_KEYWORDS=IDENTIFIER_KEYWORDS, Iterable=Iterable, Iterator=Iterator, LEFT_MARGIN_CENTIMETERS=LEFT_MARGIN_CENTIMETERS, LITERAL_PERCENT_TOKEN=LITERAL_PERCENT_TOKEN, List=List, MODE_BORDER_UNIFORM=MODE_BORDER_UNIFORM, MODE_NONE=MODE_NONE, MODE_NUMBER_FORMAT=MODE_NUMBER_FORMAT, MONETARY_KEYWORDS=MONETARY_KEYWORDS, MONETARY_UNIT_LABELS=MONETARY_UNIT_LABELS, NON_MONETARY_KEYWORDS=NON_MONETARY_KEYWORDS, NON_MONETARY_SUFFIXES=NON_MONETARY_SUFFIXES, NUMBER_FORMAT_COLOR_TOKEN=NUMBER_FORMAT_COLOR_TOKEN, Optional=Optional, PORTRAIT_SCALE_THRESHOLD=PORTRAIT_SCALE_THRESHOLD, PRE_HEADER_BUSINESS_KEYWORDS=PRE_HEADER_BUSINESS_KEYWORDS, PRE_HEADER_CURRENCY_VALUES=PRE_HEADER_CURRENCY_VALUES, PRE_HEADER_INFO_LABELS=PRE_HEADER_INFO_LABELS, PRE_HEADER_ORGANIZATION_SUFFIXES=PRE_HEADER_ORGANIZATION_SUFFIXES, RIGHT_MARGIN_CENTIMETERS=RIGHT_MARGIN_CENTIMETERS, SCALING_PERCENT_TOKEN=SCALING_PERCENT_TOKEN, SINGLE_PAGE_HEIGHT_TOLERANCE=SINGLE_PAGE_HEIGHT_TOLERANCE, SPECIFIC_YEAR_LABEL=SPECIFIC_YEAR_LABEL, STRONG_HEADER_LABELS=STRONG_HEADER_LABELS, TOP_MARGIN_CENTIMETERS=TOP_MARGIN_CENTIMETERS, _CENTIMETERS_PER_INCH=_CENTIMETERS_PER_INCH, _COLOR_NAMES=_COLOR_NAMES, _cm_to_inch=_cm_to_inch, _count_section_scaling_commas=_count_section_scaling_commas, contains_digit_placeholder=contains_digit_placeholder, contains_specific_year_label=contains_specific_year_label, count_unit_scaling_commas=count_unit_scaling_commas, get_pure_black_hex=get_pure_black_hex, get_target_bottom_margin_inches=get_target_bottom_margin_inches, get_target_chinese_font_name=get_target_chinese_font_name, get_target_fit_to_width=get_target_fit_to_width, get_target_footer_margin_inches=get_target_footer_margin_inches, get_target_header_margin_inches=get_target_header_margin_inches, get_target_left_margin_inches=get_target_left_margin_inches, get_target_number_format=get_target_number_format, get_target_percentage_format=get_target_percentage_format, get_target_right_margin_inches=get_target_right_margin_inches, get_target_top_margin_inches=get_target_top_margin_inches, get_target_western_font_name=get_target_western_font_name, get_unit_scaling_comma_count=get_unit_scaling_comma_count, has_literal_percent_sign=has_literal_percent_sign, has_unit_scaling_commas=has_unit_scaling_commas, includes_border_uniform=includes_border_uniform, includes_number_format=includes_number_format, is_built_in_date_format_id=is_built_in_date_format_id, is_built_in_percentage_format_id=is_built_in_percentage_format_id, is_date_number_format=is_date_number_format, is_explicit_monetary_header_text=is_explicit_monetary_header_text, is_hidden_number_format=is_hidden_number_format, is_monetary_unit_label=is_monetary_unit_label, is_non_monetary_header_text=is_non_monetary_header_text, is_percentage_number_format=is_percentage_number_format, is_specific_year_amount_header=is_specific_year_amount_header, is_zero_padded_number_format=is_zero_padded_number_format, re=re, split_format_sections=split_format_sections)

# ===== 来源模块：ooxml.py =====
import io
import os
import posixpath
import re
import zipfile
from dataclasses import dataclass
from typing import Dict, Iterable, Iterator, List, Optional, Protocol, Sequence, Tuple
from lxml import etree
SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
STRICT_SPREADSHEET_NS = 'http://purl.oclc.org/ooxml/spreadsheetml/main'
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
MARKUP_COMPATIBILITY_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
DEFAULT_WORKBOOK_PATH = 'xl/workbook.xml'
MAX_COLUMN = 16384
MAX_ROW = 1048576
UNSUPPORTED_CORE_ALTERNATE_CONTENT_MESSAGE = '检测到工作簿核心结构位于特殊兼容分支，为避免损坏文件已自动跳过；建议在 Excel 中另存为标准工作簿后再处理'
_CELL_FUNCTION_CALL = re.compile('(?P<call>\\bCELL\\s*\\()|"(?:[^"]|"")*"|\\\'(?:[^\\\']|\\\'\\\')*\\\'', re.IGNORECASE)
_OLE2_SIGNATURE = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'

def qn(tag: str) -> str:
    """把 'sheetPr' 转成 '{spreadsheet}sheetPr'。"""
    return '{%s}%s' % (SPREADSHEET_NS, tag)

def rel_qn(tag: str) -> str:
    return '{%s}%s' % (REL_NS, tag)

def _spreadsheet_order(names: str) -> List[str]:
    return [qn(name) for name in names.split()]
WORKSHEET_ORDER: List[str] = _spreadsheet_order('sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects controls webPublishItems tableParts extLst')
_AC_ABS_PATH = '{http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac}absPath'
WORKBOOK_ORDER: List[str] = _spreadsheet_order('fileVersion fileSharing workbookPr') + [_AC_ABS_PATH] + _spreadsheet_order('workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes webPublishing fileRecoveryPr webPublishObjects extLst')
FONT_ORDER: List[str] = _spreadsheet_order('b i strike condense extend outline shadow u vertAlign sz color name family charset scheme')

class PackageLike(Protocol):
    """xlsx 包的最小读写协议：zipfile.ZipFile 与 Package 都满足。"""

    def namelist(self) -> List[str]:
        ...

    def read(self, name: str) -> bytes:
        ...

    def writestr(self, name: str, data: bytes) -> None:
        ...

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
    def empty() -> 'SheetBounds':
        return SheetBounds(0, 0, 0, 0, True)

def is_ole2_encrypted_or_legacy_file(file_path: str) -> bool:
    try:
        with open(file_path, 'rb') as stream:
            return stream.read(8) == _OLE2_SIGNATURE
    except OSError:
        return False

def ensure_valid_xlsx_file(file_path: str) -> None:
    if not os.path.exists(file_path):
        raise WorkbookFormatError('找不到工作簿。')
    if not file_path.lower().endswith('.xlsx'):
        raise WorkbookFormatError('仅支持 .xlsx 工作簿。')
    if os.path.basename(file_path).startswith('~$'):
        raise WorkbookFormatError('不能处理 Excel 临时锁定文件。')
    if is_ole2_encrypted_or_legacy_file(file_path):
        raise WorkbookFormatError('文件已加密或为旧版 Excel 格式，请另存为未加密的 .xlsx 工作簿。')
    try:
        archive = zipfile.ZipFile(file_path)
    except zipfile.BadZipFile as error:
        raise WorkbookFormatError('文件不是有效的 .xlsx 压缩包。') from error
    with archive:
        names = set(archive.namelist())
        workbook_path = resolve_workbook_part_path(archive)
        has_workbook = workbook_path in names
        is_strict = False
        try:
            if has_workbook:
                workbook = load_xml_entry(archive, workbook_path)
                is_strict = workbook.tag.startswith('{%s}' % STRICT_SPREADSHEET_NS)
                if not is_strict:
                    if contains_core_structure_in_alternate_content(workbook):
                        raise UnsupportedWorkbookStructureError(UNSUPPORTED_CORE_ALTERNATE_CONTENT_MESSAGE)
                    if get_part_rels_path(workbook_path) in names:
                        for part in read_worksheet_parts(archive):
                            if contains_core_structure_in_alternate_content(load_xml_entry(archive, part.entry_path)):
                                raise UnsupportedWorkbookStructureError(UNSUPPORTED_CORE_ALTERNATE_CONTENT_MESSAGE)
        except etree.XMLSyntaxError as error:
            raise WorkbookFormatError('工作簿内部 XML 结构已损坏。') from error
    if not has_workbook:
        raise WorkbookFormatError('文件缺少工作簿部件，不是有效的 .xlsx 文件。')
    if is_strict:
        raise WorkbookFormatError('暂不支持 Strict Open XML（严格开放格式）工作簿，请在 Excel 中另存为常规 .xlsx 工作簿后再处理。')

def _rels_relationships(root: etree._Element) -> List[etree._Element]:
    return root.findall('{%s}Relationship' % PACKAGE_REL_NS)

def _required_attribute(element: etree._Element, name: str) -> str:
    value = element.get(name)
    if value:
        return value
    raise WorkbookFormatError('工作簿部件的 %s 缺少 %s 属性。' % (etree.QName(element).localname, etree.QName(name).localname))

def resolve_workbook_part_path(archive: 'PackageLike') -> str:
    """沿包级 officeDocument 关系定位真实工作簿主部件，缺失时回退标准路径。"""
    names = set(archive.namelist())
    if '_rels/.rels' in names:
        root = load_xml_entry(archive, '_rels/.rels')
        for relationship in _rels_relationships(root):
            rel_type = relationship.get('Type')
            if not rel_type or not rel_type.lower().endswith('/officedocument'):
                continue
            target = _required_attribute(relationship, 'Target')
            entry_path = resolve_part_path('', target, relationship.get('TargetMode'))
            if entry_path in names:
                return entry_path
    return DEFAULT_WORKBOOK_PATH

def find_workbook_relationship_target(archive: 'PackageLike', relationship_type_suffix: str) -> Optional[str]:
    workbook_path = resolve_workbook_part_path(archive)
    rels_path = get_part_rels_path(workbook_path)
    if rels_path not in set(archive.namelist()):
        return None
    names = set(archive.namelist())
    root = load_xml_entry(archive, rels_path)
    for relationship in _rels_relationships(root):
        rel_type = relationship.get('Type')
        if rel_type and rel_type.lower().endswith(relationship_type_suffix.lower()):
            target = _required_attribute(relationship, 'Target')
            entry_path = resolve_part_path(workbook_path, target, relationship.get('TargetMode'))
            if entry_path in names:
                return entry_path
    return None

def ensure_styles_part(archive: 'PackageLike') -> str:
    existing = find_workbook_relationship_target(archive, '/styles')
    if existing is not None:
        return existing
    workbook_path = resolve_workbook_part_path(archive)
    styles_path = combine_part_path(workbook_path, 'styles.xml')
    if styles_path in set(archive.namelist()):
        return styles_path
    styles_doc = build_minimal_styles_document()
    save_xml_entry(archive, styles_path, styles_doc)
    rels_path = get_part_rels_path(workbook_path)
    names = set(archive.namelist())
    if rels_path in names:
        rels_doc = load_xml_entry(archive, rels_path)
        used_ids = {relationship.get('Id') for relationship in _rels_relationships(rels_doc) if relationship.get('Id')}
        id_number = 1
        while 'rId%d' % id_number in used_ids:
            id_number += 1
        relationship = etree.SubElement(rels_doc, '{%s}Relationship' % PACKAGE_REL_NS)
        relationship.set('Id', 'rId%d' % id_number)
        relationship.set('Type', REL_NS + '/styles')
        relationship.set('Target', posixpath.basename(styles_path))
        save_xml_entry(archive, rels_path, rels_doc)
    if '[Content_Types].xml' in names:
        content_types = load_xml_entry(archive, '[Content_Types].xml')
        part_name = '/' + styles_path
        has_override = any(((override.get('PartName') or '').lower() == part_name.lower() for override in content_types.findall('{%s}Override' % CONTENT_TYPES_NS)))
        if not has_override:
            override = etree.SubElement(content_types, '{%s}Override' % CONTENT_TYPES_NS)
            override.set('PartName', part_name)
            override.set('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml')
            save_xml_entry(archive, '[Content_Types].xml', content_types)
    return styles_path

def build_minimal_styles_document() -> etree._Element:
    spreadsheet = '{%s}' % SPREADSHEET_NS
    root = etree.Element(spreadsheet + 'styleSheet', nsmap={None: SPREADSHEET_NS})
    fonts = etree.SubElement(root, spreadsheet + 'fonts')
    fonts.set('count', '1')
    font = etree.SubElement(fonts, spreadsheet + 'font')
    size = etree.SubElement(font, spreadsheet + 'sz')
    size.set('val', '11')
    color = etree.SubElement(font, spreadsheet + 'color')
    color.set('rgb', 'FF000000')
    name = etree.SubElement(font, spreadsheet + 'name')
    name.set('val', 'Times New Roman')
    fills = etree.SubElement(root, spreadsheet + 'fills')
    fills.set('count', '2')
    fill = etree.SubElement(fills, spreadsheet + 'fill')
    pattern = etree.SubElement(fill, spreadsheet + 'patternFill')
    pattern.set('patternType', 'none')
    fill = etree.SubElement(fills, spreadsheet + 'fill')
    pattern = etree.SubElement(fill, spreadsheet + 'patternFill')
    pattern.set('patternType', 'gray125')
    borders = etree.SubElement(root, spreadsheet + 'borders')
    borders.set('count', '1')
    border = etree.SubElement(borders, spreadsheet + 'border')
    for side in ('left', 'right', 'top', 'bottom', 'diagonal'):
        etree.SubElement(border, spreadsheet + side)
    cell_style_xfs = etree.SubElement(root, spreadsheet + 'cellStyleXfs')
    cell_style_xfs.set('count', '1')
    xf = etree.SubElement(cell_style_xfs, spreadsheet + 'xf')
    xf.set('numFmtId', '0')
    xf.set('fontId', '0')
    xf.set('fillId', '0')
    xf.set('borderId', '0')
    cell_xfs = etree.SubElement(root, spreadsheet + 'cellXfs')
    cell_xfs.set('count', '1')
    xf = etree.SubElement(cell_xfs, spreadsheet + 'xf')
    xf.set('numFmtId', '0')
    xf.set('fontId', '0')
    xf.set('fillId', '0')
    xf.set('borderId', '0')
    xf.set('xfId', '0')
    return root

def resolve_part_path(base_part_path: str, target: str, target_mode: Optional[str]) -> str:
    """把相对目标解析为包内部件路径；targetMode 为 External 时拒绝。"""
    if target_mode == 'External' or target.startswith('//') or ':' in target or ('\\' in target) or ('?' in target) or ('#' in target):
        raise WorkbookFormatError('部件路径无效：%s' % target)
    base_dir = posixpath.dirname(base_part_path)
    if target.startswith('/'):
        resolved = target.lstrip('/')
    else:
        resolved = posixpath.normpath(posixpath.join(base_dir, target)) if base_dir else posixpath.normpath(target)
        if resolved.startswith('../') or resolved == '..':
            raise WorkbookFormatError('部件路径无效：%s' % target)
    return resolved.lstrip('/')

def get_part_rels_path(part_path: str) -> str:
    directory, file_name = posixpath.split(part_path)
    prefix = directory + '/' if directory else ''
    return prefix + '_rels/' + file_name + '.rels'

def combine_part_path(base_part_path: str, relative_path: str) -> str:
    directory = posixpath.dirname(base_part_path)
    if relative_path.startswith('/'):
        return relative_path.lstrip('/')
    return directory + '/' + relative_path if directory else relative_path
_TRUE_LITERALS = frozenset({'1', 'true', 'on', 'yes'})
_FALSE_LITERALS = frozenset({'0', 'false', 'off', 'no'})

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

def is_precision_as_displayed(workbook_root: etree._Element) -> bool:
    """仅当 calcPr/@fullPrecision 显式为 0 或 false 时才算启用“以显示精度为准”。"""
    calc_pr = workbook_root.find(qn('calcPr'))
    if calc_pr is None:
        return False
    value = calc_pr.get('fullPrecision')
    return value is not None and value.lower() in ('0', 'false')

def contains_core_structure_in_alternate_content(root: etree._Element) -> bool:
    """判断工作簿或工作表是否把核心结构放进了兼容分支。"""
    for alternate in root.iter('{%s}AlternateContent' % MARKUP_COMPATIBILITY_NS):
        if any((ancestor.tag == qn('extLst') for ancestor in alternate.iterancestors())):
            continue
        for branch in alternate:
            if branch.tag not in ('{%s}Choice' % MARKUP_COMPATIBILITY_NS, '{%s}Fallback' % MARKUP_COMPATIBILITY_NS):
                continue
            for element in branch.iter():
                if _is_core_structure_element(element.tag):
                    return True
    return False

def _is_core_structure_element(tag: str) -> bool:
    if not tag.startswith('{%s}' % SPREADSHEET_NS):
        return False
    if tag == qn('extLst'):
        return False
    return tag in WORKBOOK_ORDER or tag in WORKSHEET_ORDER or tag in (qn('row'), qn('c'))

def contains_format_dependent_formula(worksheet_root: etree._Element) -> bool:
    """扫描工作表中的全部公式，判断是否存在依赖单元格显示格式的公式（如 CELL 函数）。"""
    return any((_contains_format_dependent_formula_text(formula.text) for formula in worksheet_root.iter(qn('f'))))

def contains_format_dependent_defined_name(workbook_root: etree._Element) -> bool:
    names = workbook_root.find(qn('definedNames'))
    if names is None:
        return False
    return any((_contains_format_dependent_formula_text(name.text) for name in names.findall(qn('definedName'))))

def _contains_format_dependent_formula_text(formula: Optional[str]) -> bool:
    if not formula:
        return False
    return any((match.group('call') for match in _CELL_FUNCTION_CALL.finditer(formula)))

def resolve_row_index(row: etree._Element, previous_row: int) -> int:
    explicit = row.get('r')
    if explicit is not None:
        try:
            return int(explicit)
        except ValueError:
            return previous_row + 1
    first = row.find(qn('c'))
    if first is not None:
        address = first.get('r')
        if address:
            try:
                return parse_cell_reference(address)[0]
            except (ValueError, WorkbookFormatError):
                return previous_row + 1
    return previous_row + 1

def resolve_column_index(cell: etree._Element, previous_column: int) -> int:
    address = cell.get('r')
    if address:
        try:
            return parse_cell_reference(address)[1]
        except (ValueError, WorkbookFormatError):
            return previous_column + 1
    return previous_column + 1

def enumerate_all_rows(worksheet_root: etree._Element) -> Iterator[etree._Element]:
    """按文档顺序取得工作表全部行（含 mc:AlternateContent 各分支）。"""
    return worksheet_root.iter(qn('row'))

def enumerate_all_cells(row: etree._Element) -> Iterator[etree._Element]:
    """按文档顺序取得某行全部单元格（含 mc:AlternateContent 各分支）。"""
    return row.iter(qn('c'))

def enumerate_analysis_rows(worksheet_root: etree._Element) -> Iterator[etree._Element]:
    """分析场景只取兼容分支中第一个有效分支，避免 Choice 与 Fallback 重复计数。"""
    return _enumerate_analysis_elements(worksheet_root, qn('row'))

def enumerate_analysis_cells(row: etree._Element) -> Iterator[etree._Element]:
    return _enumerate_analysis_elements(row, qn('c'))

def _enumerate_analysis_elements(container: etree._Element, target: str) -> Iterator[etree._Element]:
    for child in container:
        if child.tag == '{%s}AlternateContent' % MARKUP_COMPATIBILITY_NS:
            branch = next((node for node in child if node.tag in ('{%s}Choice' % MARKUP_COMPATIBILITY_NS, '{%s}Fallback' % MARKUP_COMPATIBILITY_NS)), None)
            if branch is not None:
                yield from _enumerate_analysis_elements(branch, target)
            continue
        if child.tag == target:
            yield child
            continue
        yield from _enumerate_analysis_elements(child, target)

def load_xml_entry(archive: 'PackageLike', entry_path: str) -> etree._Element:
    if entry_path not in set(archive.namelist()):
        raise WorkbookFormatError('工作簿缺少部件：%s' % entry_path)
    parser = etree.XMLParser(remove_blank_text=False, huge_tree=True, resolve_entities=False)
    return etree.fromstring(archive.read(entry_path), parser=parser)

def serialize_xml(document: etree._Element) -> bytes:
    return etree.tostring(document, xml_declaration=True, encoding='UTF-8', standalone=True)

def save_xml_entry(archive: 'PackageLike', entry_path: str, document: etree._Element) -> None:
    """先完成 XML 序列化，防止序列化失败时损坏现有部件。"""
    payload = serialize_xml(document)
    archive.writestr(entry_path, payload)

def read_worksheet_parts(archive: 'PackageLike') -> List[WorksheetPartInfo]:
    workbook_path = resolve_workbook_part_path(archive)
    workbook = load_xml_entry(archive, workbook_path)
    rels_root = load_xml_entry(archive, get_part_rels_path(workbook_path))
    relationships = {_required_attribute(relationship, 'Id'): relationship for relationship in _rels_relationships(rels_root)}
    sheets = workbook.find(qn('sheets'))
    parts: List[WorksheetPartInfo] = []
    local_sheet_index = 0
    for sheet in sheets if sheets is not None else []:
        index = local_sheet_index
        local_sheet_index += 1
        relationship_id = _required_attribute(sheet, rel_qn('id'))
        relationship = relationships.get(relationship_id)
        if relationship is None:
            raise WorkbookFormatError('工作簿缺少工作表关系：%s' % relationship_id)
        rel_type = relationship.get('Type')
        if rel_type and rel_type != REL_NS + '/worksheet':
            continue
        target = _required_attribute(relationship, 'Target')
        entry_path = resolve_part_path(workbook_path, target, relationship.get('TargetMode'))
        parts.append(WorksheetPartInfo(local_sheet_index=index, sheet_id=_required_attribute(sheet, 'sheetId'), name=_required_attribute(sheet, 'name'), state=sheet.get('state') or 'visible', entry_path=entry_path))
    return parts

def read_shared_strings(archive: 'PackageLike') -> List[str]:
    workbook_path = resolve_workbook_part_path(archive)
    shared_strings_path = find_workbook_relationship_target(archive, '/sharedStrings')
    if shared_strings_path is None:
        candidate = combine_part_path(workbook_path, 'sharedStrings.xml')
        if candidate not in set(archive.namelist()):
            return []
        shared_strings_path = candidate
    root = load_xml_entry(archive, shared_strings_path)
    return [read_rich_text(item) for item in root.findall(qn('si'))]

def read_rich_text(content: Optional[etree._Element]) -> str:
    if content is None:
        return ''
    pieces: List[str] = []
    for child in content:
        if child.tag == qn('t'):
            pieces.append(child.text or '')
        elif child.tag == qn('r'):
            for text in child.findall(qn('t')):
                pieces.append(text.text or '')
    return ''.join(pieces)

def column_name_to_index(column_name: str) -> int:
    if not column_name or len(column_name) > 3:
        raise WorkbookFormatError('无效的 Excel 列名：%s' % column_name)
    index = 0
    for character in column_name:
        if not character.isascii() or not character.isalpha():
            raise WorkbookFormatError('无效的 Excel 列名：%s' % column_name)
        index = index * 26 + ord(character.upper()) - ord('A') + 1
    if index > MAX_COLUMN:
        raise WorkbookFormatError('无效的 Excel 列名：%s' % column_name)
    return index

def index_to_column_name(column_index: int) -> str:
    if column_index < 1 or column_index > MAX_COLUMN:
        raise WorkbookFormatError('列号超出范围：%d' % column_index)
    letters: List[str] = []
    while column_index > 0:
        column_index -= 1
        letters.append(chr(ord('A') + column_index % 26))
        column_index //= 26
    return ''.join(reversed(letters))

def parse_cell_reference(reference: str) -> Tuple[int, int]:
    """返回 (row, column)，均为 1-based。"""
    start = 1 if reference.startswith('$') else 0
    end = start
    while end < len(reference) and reference[end].isascii() and reference[end].isalpha():
        end += 1
    row_start = end + 1 if end < len(reference) and reference[end] == '$' else end
    row_text = reference[row_start:]
    if end == start or not row_text.isdigit():
        raise WorkbookFormatError('无效的 Excel 单元格引用：%s' % reference)
    row = int(row_text)
    if row < 1 or row > MAX_ROW:
        raise WorkbookFormatError('无效的 Excel 单元格引用：%s' % reference)
    return (row, column_name_to_index(reference[start:end]))

def parse_range_reference(range_reference: str) -> Tuple[int, int, int, int]:
    separator = range_reference.find(':')
    if separator == -1:
        row, column = parse_cell_reference(range_reference)
        return (row, column, row, column)
    start_row, start_column = parse_cell_reference(range_reference[:separator])
    end_row, end_column = parse_cell_reference(range_reference[separator + 1:])
    return (start_row, start_column, end_row, end_column)

def format_sheet_prefix(sheet_name: str) -> str:
    return "'%s'" % sheet_name.replace("'", "''")

def get_element_order_span(element: etree._Element, order: Sequence[str]) -> Tuple[int, int]:
    if element.tag == '{%s}AlternateContent' % MARKUP_COMPATIBILITY_NS:
        minimum = None
        maximum = -1
        for branch in element:
            if branch.tag not in ('{%s}Choice' % MARKUP_COMPATIBILITY_NS, '{%s}Fallback' % MARKUP_COMPATIBILITY_NS):
                continue
            for inner in branch:
                try:
                    index = order.index(inner.tag)
                except ValueError:
                    continue
                minimum = index if minimum is None else min(minimum, index)
                maximum = max(maximum, index)
        if maximum < 0:
            return (-1, -1)
        return (minimum if minimum is not None else -1, maximum)
    try:
        index = order.index(element.tag)
    except ValueError:
        return (-1, -1)
    return (index, index)

def insert_worksheet_element_in_order(worksheet_root: etree._Element, element: etree._Element) -> None:
    try:
        position = WORKSHEET_ORDER.index(element.tag)
    except ValueError as error:
        raise ValueError('不支持插入节点：%s' % element.tag) from error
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
        raise ValueError('不支持插入节点：%s' % element.tag) from error
    for child in parent:
        try:
            child_index = order.index(child.tag)
        except ValueError:
            child_index = -1
        if child_index > position:
            child.addprevious(element)
            return
    parent.append(element)
_ns_ooxml = types.SimpleNamespace(CONTENT_TYPES_NS=CONTENT_TYPES_NS, DEFAULT_WORKBOOK_PATH=DEFAULT_WORKBOOK_PATH, DRAWING_NS=DRAWING_NS, Dict=Dict, FONT_ORDER=FONT_ORDER, Iterable=Iterable, Iterator=Iterator, List=List, MARKUP_COMPATIBILITY_NS=MARKUP_COMPATIBILITY_NS, MAX_COLUMN=MAX_COLUMN, MAX_ROW=MAX_ROW, Optional=Optional, PACKAGE_REL_NS=PACKAGE_REL_NS, PackageLike=PackageLike, Protocol=Protocol, REL_NS=REL_NS, SPREADSHEET_NS=SPREADSHEET_NS, STRICT_SPREADSHEET_NS=STRICT_SPREADSHEET_NS, Sequence=Sequence, SheetBounds=SheetBounds, Tuple=Tuple, UNSUPPORTED_CORE_ALTERNATE_CONTENT_MESSAGE=UNSUPPORTED_CORE_ALTERNATE_CONTENT_MESSAGE, UnsupportedWorkbookStructureError=UnsupportedWorkbookStructureError, WORKBOOK_ORDER=WORKBOOK_ORDER, WORKSHEET_ORDER=WORKSHEET_ORDER, WorkbookFormatError=WorkbookFormatError, WorksheetPartInfo=WorksheetPartInfo, _AC_ABS_PATH=_AC_ABS_PATH, _CELL_FUNCTION_CALL=_CELL_FUNCTION_CALL, _FALSE_LITERALS=_FALSE_LITERALS, _OLE2_SIGNATURE=_OLE2_SIGNATURE, _TRUE_LITERALS=_TRUE_LITERALS, _contains_format_dependent_formula_text=_contains_format_dependent_formula_text, _enumerate_analysis_elements=_enumerate_analysis_elements, _insert_in_order=_insert_in_order, _is_core_structure_element=_is_core_structure_element, _rels_relationships=_rels_relationships, _required_attribute=_required_attribute, _spreadsheet_order=_spreadsheet_order, build_minimal_styles_document=build_minimal_styles_document, column_name_to_index=column_name_to_index, combine_part_path=combine_part_path, contains_core_structure_in_alternate_content=contains_core_structure_in_alternate_content, contains_format_dependent_defined_name=contains_format_dependent_defined_name, contains_format_dependent_formula=contains_format_dependent_formula, dataclass=dataclass, ensure_styles_part=ensure_styles_part, ensure_valid_xlsx_file=ensure_valid_xlsx_file, enumerate_all_cells=enumerate_all_cells, enumerate_all_rows=enumerate_all_rows, enumerate_analysis_cells=enumerate_analysis_cells, enumerate_analysis_rows=enumerate_analysis_rows, etree=etree, find_workbook_relationship_target=find_workbook_relationship_target, format_sheet_prefix=format_sheet_prefix, get_element_order_span=get_element_order_span, get_part_rels_path=get_part_rels_path, index_to_column_name=index_to_column_name, insert_font_child_in_order=insert_font_child_in_order, insert_workbook_element_in_order=insert_workbook_element_in_order, insert_worksheet_element_in_order=insert_worksheet_element_in_order, io=io, is_false_attribute=is_false_attribute, is_ole2_encrypted_or_legacy_file=is_ole2_encrypted_or_legacy_file, is_precision_as_displayed=is_precision_as_displayed, is_true_attribute=is_true_attribute, load_xml_entry=load_xml_entry, os=os, parse_cell_reference=parse_cell_reference, parse_range_reference=parse_range_reference, posixpath=posixpath, qn=qn, re=re, read_rich_text=read_rich_text, read_shared_strings=read_shared_strings, read_worksheet_parts=read_worksheet_parts, rel_qn=rel_qn, resolve_column_index=resolve_column_index, resolve_part_path=resolve_part_path, resolve_row_index=resolve_row_index, resolve_workbook_part_path=resolve_workbook_part_path, save_xml_entry=save_xml_entry, serialize_xml=serialize_xml, zipfile=zipfile)

# ===== 来源模块：package.py =====
import os
import tempfile
import time
import zipfile
from typing import Dict, List, Optional

class ZipEntry:
    """包内部件的轻量描述。"""
    __slots__ = ('name', 'data', 'compress_type', 'date_time', 'external_attr')

    def __init__(self, name: str, data: bytes, compress_type: int, date_time, external_attr: int) -> None:
        self.name = name
        self.data = data
        self.compress_type = compress_type
        self.date_time = date_time
        self.external_attr = external_attr

    @property
    def file_size(self) -> int:
        return len(self.data)

def _retryable_file_lock(error: OSError) -> bool:
    return isinstance(error, PermissionError) or getattr(error, 'winerror', None) in (5, 32, 33)

def replace_file(source: str, destination: str, attempts: int=10, delay: float=0.15) -> None:
    """原子替换文件；Windows 上遇到短暂占用（杀毒/索引）时重试。"""
    for attempt in range(attempts):
        try:
            os.replace(source, destination)
            return
        except OSError as error:
            if attempt == attempts - 1 or not _retryable_file_lock(error):
                raise
            time.sleep(delay * (attempt + 1))

def remove_file(path: str, attempts: int=10, delay: float=0.15) -> None:
    """删除临时文件；Windows 上遇到短暂占用时重试。"""
    for attempt in range(attempts):
        try:
            os.remove(path)
            return
        except FileNotFoundError:
            return
        except OSError as error:
            if attempt == attempts - 1 or not _retryable_file_lock(error):
                raise
            time.sleep(delay * (attempt + 1))

class Package:
    """可改写的 xlsx 包，接口对齐参考项目的 ZipArchive 用法。"""

    def __init__(self, entries: Dict[str, ZipEntry]) -> None:
        self._entries = entries

    @classmethod
    def open(cls, path: str) -> 'Package':
        entries: Dict[str, ZipEntry] = {}
        with zipfile.ZipFile(path) as archive:
            for info in archive.infolist():
                if info.is_dir():
                    continue
                entries[info.filename] = ZipEntry(name=info.filename, data=archive.read(info.filename), compress_type=info.compress_type, date_time=info.date_time, external_attr=info.external_attr)
        return cls(entries)

    def namelist(self) -> List[str]:
        return list(self._entries.keys())

    def __contains__(self, name: str) -> bool:
        return name in self._entries

    def get_entry(self, name: str) -> Optional[ZipEntry]:
        return self._entries.get(name)

    def read(self, name: str) -> bytes:
        entry = self._entries.get(name)
        if entry is None:
            raise KeyError(name)
        return entry.data

    def writestr(self, name: str, data: bytes) -> None:
        existing = self._entries.get(name)
        if existing is not None:
            existing.data = data
            return
        self._entries[name] = ZipEntry(name=name, data=data, compress_type=zipfile.ZIP_DEFLATED, date_time=(1980, 1, 1, 0, 0, 0), external_attr=384 << 16)

    def save(self, path: str) -> None:
        directory = os.path.dirname(os.path.abspath(path)) or '.'
        handle, temp_path = tempfile.mkstemp(dir=directory, prefix='.pkg-', suffix='.tmp')
        os.close(handle)
        try:
            with zipfile.ZipFile(temp_path, 'w', zipfile.ZIP_DEFLATED, allowZip64=True) as archive:
                for entry in self._entries.values():
                    info = zipfile.ZipInfo(entry.name, date_time=entry.date_time)
                    info.compress_type = entry.compress_type
                    info.external_attr = entry.external_attr
                    archive.writestr(info, entry.data)
            replace_file(temp_path, path)
            temp_path = ''
        finally:
            if temp_path and os.path.exists(temp_path):
                try:
                    remove_file(temp_path)
                except OSError:
                    pass
_ns_package = types.SimpleNamespace(Dict=Dict, List=List, Optional=Optional, Package=Package, ZipEntry=ZipEntry, _retryable_file_lock=_retryable_file_lock, os=os, remove_file=remove_file, replace_file=replace_file, tempfile=tempfile, time=time, zipfile=zipfile)

# ===== 来源模块：theme.py =====
from lxml import etree
ooxml = _ns_ooxml
DRAWING_NS = DRAWING_NS
PackageLike = PackageLike
combine_part_path = combine_part_path
find_workbook_relationship_target = find_workbook_relationship_target
load_xml_entry = load_xml_entry
resolve_workbook_part_path = resolve_workbook_part_path
save_xml_entry = save_xml_entry
get_target_chinese_font_name = get_target_chinese_font_name
get_target_western_font_name = get_target_western_font_name

def _ns_of(root: etree._Element) -> str:
    """取根元素的默认命名空间，缺省回退 DrawingML。"""
    qname = etree.QName(root)
    return qname.namespace or DRAWING_NS

def rewrite_theme_fonts(archive: PackageLike) -> bool:
    workbook_path = resolve_workbook_part_path(archive)
    theme_path = find_workbook_relationship_target(archive, '/theme')
    if theme_path is None:
        candidate = combine_part_path(workbook_path, 'theme/theme1.xml')
        theme_path = candidate if candidate in archive else None
    if theme_path is None:
        return False
    theme = load_xml_entry(archive, theme_path)
    ns = _ns_of(theme)
    theme_elements = theme.find('{%s}themeElements' % ns)
    scheme = theme_elements.find('{%s}fontScheme' % ns) if theme_elements is not None else None
    if scheme is None:
        return False
    chinese = get_target_chinese_font_name()
    western = get_target_western_font_name()
    for name in ('majorFont', 'minorFont'):
        fonts = scheme.find('{%s}%s' % (ns, name))
        if fonts is None:
            continue
        latin = fonts.find('{%s}latin' % ns)
        if latin is None:
            latin = etree.Element('{%s}latin' % ns)
            fonts.insert(0, latin)
        east_asian = fonts.find('{%s}ea' % ns)
        if east_asian is None:
            east_asian = etree.Element('{%s}ea' % ns)
            latin.addnext(east_asian)
        latin.set('typeface', western)
        east_asian.set('typeface', chinese)
        for script in ('Hans', 'Hant'):
            found = False
            for font in fonts.findall('{%s}font' % ns):
                if font.get('script') == script:
                    font.set('typeface', chinese)
                    found = True
            if not found:
                font = etree.Element('{%s}font' % ns)
                font.set('script', script)
                font.set('typeface', chinese)
                extensions = fonts.find('{%s}extLst' % ns)
                if extensions is not None:
                    extensions.addprevious(font)
                else:
                    fonts.append(font)
    save_xml_entry(archive, theme_path, theme)
    return True
_ns_theme = types.SimpleNamespace(DRAWING_NS=DRAWING_NS, PackageLike=PackageLike, _ns_of=_ns_of, combine_part_path=combine_part_path, etree=etree, find_workbook_relationship_target=find_workbook_relationship_target, get_target_chinese_font_name=get_target_chinese_font_name, get_target_western_font_name=get_target_western_font_name, load_xml_entry=load_xml_entry, ooxml=_ns_ooxml, resolve_workbook_part_path=resolve_workbook_part_path, rewrite_theme_fonts=rewrite_theme_fonts, save_xml_entry=save_xml_entry)

# ===== 来源模块：styles.py =====
from dataclasses import dataclass, field
from typing import Dict, Iterable, Iterator, List, Optional, Sequence
from lxml import etree
PACKAGE_REL_NS = PACKAGE_REL_NS
PackageLike = PackageLike
WorkbookFormatError = WorkbookFormatError
get_part_rels_path = get_part_rels_path
insert_font_child_in_order = insert_font_child_in_order
load_xml_entry = load_xml_entry
qn = qn
read_rich_text = read_rich_text
read_worksheet_parts = read_worksheet_parts
resolve_part_path = resolve_part_path
save_xml_entry = save_xml_entry
NUMBER_FORMAT_COLOR_TOKEN = NUMBER_FORMAT_COLOR_TOKEN
get_pure_black_hex = get_pure_black_hex
get_target_western_font_name = get_target_western_font_name
_RICH_FONT_ORDER: List[str] = [qn(name) for name in 'rFont charset family b i strike outline shadow condense extend color sz u vertAlign scheme'.split()]

@dataclass
class StylesheetRewriteStats:
    fonts_updated: int = 0
    fills_cleared: int = 0
    borders_updated: int = 0
    shared_string_runs_updated: int = 0

def rewrite_global_style(styles: etree._Element, shared_strings: Optional[etree._Element], rewrite_borders: bool, preserve_number_formats: bool) -> StylesheetRewriteStats:
    stats = StylesheetRewriteStats()
    fonts = styles.find(qn('fonts'))
    fonts_updated = 0
    if fonts is not None:
        for font in fonts.findall(qn('font')):
            _rewrite_font(font)
            fonts_updated += 1
        fonts.set('count', str(fonts_updated))
    stats.fonts_updated = fonts_updated
    if not preserve_number_formats:
        number_formats = styles.find(qn('numFmts'))
        if number_formats is not None:
            for number_format in number_formats.findall(qn('numFmt')):
                format_code = number_format.get('formatCode')
                if format_code is None:
                    continue
                cleaned = NUMBER_FORMAT_COLOR_TOKEN.sub('', format_code)
                if cleaned != format_code:
                    number_format.set('formatCode', cleaned if cleaned else 'General')
    fills = styles.find(qn('fills'))
    if fills is None:
        fills = etree.Element(qn('fills'))
        anchor = fonts if fonts is not None else styles.find(qn('numFmts'))
        if anchor is not None:
            anchor.addnext(fills)
        else:
            styles.insert(0, fills)
    stats.fills_cleared = max(0, len(fills.findall(qn('fill'))) - 2)
    for child in list(fills):
        fills.remove(child)
    for pattern_type in ('none', 'gray125'):
        fill = etree.SubElement(fills, qn('fill'))
        pattern = etree.SubElement(fill, qn('patternFill'))
        pattern.set('patternType', pattern_type)
    fills.set('count', '2')
    for xf in styles.iter(qn('xf')):
        xf.set('fillId', '0')
    borders = styles.find(qn('borders'))
    border_count = 0
    borders_updated = 0
    if borders is not None:
        for border in borders.findall(qn('border')):
            border_count += 1
            if rewrite_borders and _rewrite_border(border):
                borders_updated += 1
        borders.set('count', str(border_count))
    stats.borders_updated = borders_updated
    dxfs = styles.find(qn('dxfs'))
    if dxfs is not None:
        for dxf in dxfs.findall(qn('dxf')):
            for fill in dxf.findall(qn('fill')):
                dxf.remove(fill)
            if not preserve_number_formats:
                for number_format in dxf.findall(qn('numFmt')):
                    cleaned = NUMBER_FORMAT_COLOR_TOKEN.sub('', number_format.get('formatCode') or '')
                    if not cleaned.strip():
                        dxf.remove(number_format)
                        continue
                    number_format.set('formatCode', cleaned)
            font = dxf.find(qn('font'))
            if font is not None:
                _rewrite_font(font)
            border = dxf.find(qn('border'))
            if rewrite_borders and border is not None:
                _rewrite_border(border)
    stats.shared_string_runs_updated = rewrite_rich_text(shared_strings.findall(qn('si')) if shared_strings is not None else [])
    return stats

def strip_visual_color_rules(worksheet_root: etree._Element) -> None:
    for conditional in worksheet_root.findall(qn('conditionalFormatting')):
        for rule in conditional.findall(qn('cfRule')):
            if rule.get('type') in ('colorScale', 'dataBar', 'iconSet'):
                conditional.remove(rule)
        if conditional.find(qn('cfRule')) is None:
            worksheet_root.remove(conditional)

def clear_table_banding(archive: PackageLike) -> None:
    """清掉表格样式条纹（banding），避免打印出斑马纹底色。"""
    table_entries: List[str] = []
    seen = set()
    for sheet in read_worksheet_parts(archive):
        rels_path = get_part_rels_path(sheet.entry_path)
        if rels_path not in archive:
            continue
        relationships = load_xml_entry(archive, rels_path).findall('{%s}Relationship' % PACKAGE_REL_NS)
        for relationship in relationships:
            rel_type = relationship.get('Type')
            if not rel_type or not rel_type.lower().endswith('/table'):
                continue
            try:
                target = resolve_part_path(sheet.entry_path, relationship.get('Target') or '', relationship.get('TargetMode'))
            except WorkbookFormatError:
                continue
            if target in archive and target not in seen:
                seen.add(target)
                table_entries.append(target)
    for name in archive.namelist():
        lowered = name.lower()
        if lowered.startswith('xl/tables/') and lowered.endswith('.xml') and (name not in seen):
            seen.add(name)
            table_entries.append(name)
    for entry_path in table_entries:
        document = load_xml_entry(archive, entry_path)
        table_style = document.find(qn('tableStyleInfo'))
        if table_style is None:
            continue
        if 'name' in table_style.attrib:
            del table_style.attrib['name']
        table_style.set('showFirstColumn', '0')
        table_style.set('showLastColumn', '0')
        table_style.set('showRowStripes', '0')
        table_style.set('showColumnStripes', '0')
        save_xml_entry(archive, entry_path, document)

def rewrite_rich_text(strings: Iterable[etree._Element]) -> int:
    count = 0
    for text in strings:
        for run in text.findall(qn('r')):
            properties = run.find(qn('rPr'))
            if properties is None:
                continue
            _remove_font_overrides(properties, 'rFont')
            properties.append(_font_name('rFont'))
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
    return [read_rich_text(item) for item in shared_strings.findall(qn('si'))]

def _rich_font_sort_key(element: etree._Element) -> int:
    try:
        return _RICH_FONT_ORDER.index(element.tag)
    except ValueError:
        return len(_RICH_FONT_ORDER)

def _rewrite_font(font: etree._Element) -> None:
    _remove_font_overrides(font, 'name')
    insert_font_child_in_order(font, _black_color())
    insert_font_child_in_order(font, _font_name('name'))

def _remove_font_overrides(font: etree._Element, name: str) -> None:
    for tag in (qn(name), qn('color'), qn('scheme')):
        for child in font.findall(tag):
            font.remove(child)

def _rewrite_border(border: etree._Element) -> bool:
    """只统一已有边线为细实线纯黑，不新增任何边线。"""
    updated = False
    for edge in border:
        if not edge.tag.startswith('{%s}' % 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'):
            continue
        style = edge.get('style')
        if style is None or style == '' or style == 'none':
            continue
        edge.set('style', 'thin')
        for color in edge.findall(qn('color')):
            edge.remove(color)
        edge.append(_black_color())
        updated = True
    return updated

def _font_name(name: str) -> etree._Element:
    element = etree.Element(qn(name))
    element.set('val', get_target_western_font_name())
    return element

def _black_color() -> etree._Element:
    element = etree.Element(qn('color'))
    element.set('rgb', get_pure_black_hex())
    return element
_ns_styles = types.SimpleNamespace(Dict=Dict, Iterable=Iterable, Iterator=Iterator, List=List, NUMBER_FORMAT_COLOR_TOKEN=NUMBER_FORMAT_COLOR_TOKEN, Optional=Optional, PACKAGE_REL_NS=PACKAGE_REL_NS, PackageLike=PackageLike, Sequence=Sequence, StylesheetRewriteStats=StylesheetRewriteStats, WorkbookFormatError=WorkbookFormatError, _RICH_FONT_ORDER=_RICH_FONT_ORDER, _black_color=_black_color, _font_name=_font_name, _remove_font_overrides=_remove_font_overrides, _rewrite_border=_rewrite_border, _rewrite_font=_rewrite_font, _rich_font_sort_key=_rich_font_sort_key, clear_table_banding=clear_table_banding, dataclass=dataclass, etree=etree, field=field, get_part_rels_path=get_part_rels_path, get_pure_black_hex=get_pure_black_hex, get_target_western_font_name=get_target_western_font_name, insert_font_child_in_order=insert_font_child_in_order, load_xml_entry=load_xml_entry, qn=qn, read_rich_text=read_rich_text, read_shared_string_values=read_shared_string_values, read_worksheet_parts=read_worksheet_parts, resolve_part_path=resolve_part_path, rewrite_global_style=rewrite_global_style, rewrite_rich_text=rewrite_rich_text, save_xml_entry=save_xml_entry, strip_visual_color_rules=strip_visual_color_rules)

# ===== 来源模块：analysis.py =====
import math
import re
from dataclasses import dataclass, field
from typing import Dict, FrozenSet, Iterable, List, Optional, Sequence, Tuple
from lxml import etree
ooxml = _ns_ooxml
rules = _ns_rules
SheetBounds = SheetBounds
qn = qn
_SPECIFIC_PERIOD_LABEL = re.compile('\\A(?:(?:19[0-9]{2}|20[0-9]{2}|2100)(?:年(?:度)?)?|(?:[1-9]|1[0-2])月|[Qq][1-4]|[一二三四]季度)\\Z')
_analysis__STRONG_HEADER_LABELS = frozenset('序号 编号 凭证号 凭证字号 项目 项目名称 名称 摘要 日期 金额 审核金额 数量 单价 单位 规格 型号 科目 科目编码 科目名称 行次 备注 部门 期初 期初余额 期末 期末余额 发生额 借方 贷方 余额 会计年月 会计期间 字号'.split())
_analysis__PRE_HEADER_INFO_LABELS = ('编制单位', '编制人', '制表单位', '制表人', '复核人', '公司名称', '日期', '截止日期', '报表日期', '币种', '货币单位', '金额单位', '计量单位', '单位', '期间', '制表', '报送日期', '填表人', '审核人', '制表日期', '编制日期', '填报日期', '报出日期')
STRONG_PRE_HEADER_INFO_LABELS = frozenset('编制人 制表人 复核人 审核人 编制单位 制表单位 公司名称 编制日期 制表日期 填报日期 报出日期 截止日期 报表日期 币种 货币单位 金额单位 计量单位'.split())
_analysis__PRE_HEADER_BUSINESS_KEYWORDS = ('金额', '余额', '单价', '收入', '成本', '费用', '借方', '贷方')
_analysis__EXPLICIT_DATA_HEADER_KEYWORDS = ('名称', '项目', '摘要', '科目', '客户', '供应商', '发生额', '借方', '贷方', '完成值', '小计', '比例', '占比', '比率')
_PRE_HEADER_DATE_VALUE = re.compile('\\A\\d{4}\\s*[-/.年]\\s*\\d{1,2}(?:\\s*[-/.月]\\s*\\d{1,2}\\s*日?)?\\Z')
_analysis__PRE_HEADER_CURRENCY_VALUES = ('元', '万元', '亿元', '人民币', '人民币元', '美元', '港元', '港币', '欧元', '日元')
_analysis__PRE_HEADER_ORGANIZATION_SUFFIXES = ('公司', '单位', '集团', '银行', '事务所', '中心', '学校', '医院', '研究院', '委员会', '局', '厅', '委', '厂', '店', '所')

@dataclass(frozen=True)
class SheetCell:
    column: int
    last_column: int
    last_row: int
    text: Optional[str]
    number: Optional[float]
    has_formula: bool
    hidden: bool = False

@dataclass(frozen=True)
class ColumnHeader:
    text: str
    leaf_text: str
    has_merged_parent: bool
    leaf_merged_through_row: Optional[int] = None

@dataclass(frozen=True)
class HeaderBlock:
    start_row: int
    end_row: int
    excluded_columns: FrozenSet[int]
    column_headers: Dict[int, str]

@dataclass(frozen=True)
class ColumnAnalysisResult:
    bounds: SheetBounds
    header_start_row: int
    header_end_row: int
    excluded_columns: FrozenSet[int]
    column_headers: Dict[int, str]
    header_blocks: Tuple[HeaderBlock, ...] = ()

    def find_header_block(self, row: int) -> Optional[HeaderBlock]:
        """返回最后一个 start_row <= row 的表头块（二分查找）。"""
        low, high = (0, len(self.header_blocks) - 1)
        found: Optional[HeaderBlock] = None
        while low <= high:
            middle = (low + high) // 2
            block = self.header_blocks[middle]
            if block.start_row <= row:
                found = block
                low = middle + 1
            else:
                high = middle - 1
        return found

def analyze(worksheet_root: etree._Element, shared_strings: Sequence[str], header_search_start_row: Optional[int]=None) -> ColumnAnalysisResult:
    bounds, rows = _read_rows(worksheet_root, shared_strings)
    if bounds.is_empty:
        return ColumnAnalysisResult(bounds, 0, 0, frozenset(), {})
    header_start, header_end = _find_header_rows(rows, bounds, header_search_start_row)
    headers = _read_column_headers(rows, header_start, header_end)
    excluded = _build_excluded_columns(headers)
    first_header = headers.get(bounds.min_column)
    first_locks_amounts = first_header is not None and (rules.is_explicit_monetary_header_text(first_header.text) or rules.is_specific_year_amount_header(first_header.text))
    if not first_locks_amounts and _has_serial_numbers(rows, bounds.min_column, header_end):
        excluded.add(bounds.min_column)
    blocks: List[HeaderBlock] = []
    if header_start > 0:
        blocks.append(HeaderBlock(header_start, header_end, frozenset(excluded), {column: header.text for column, header in headers.items()}))
    blocks.extend(_find_sub_header_blocks(rows, bounds, header_end))
    blocks.sort(key=lambda block: block.start_row)
    return ColumnAnalysisResult(bounds, header_start, header_end, frozenset(excluded), {column: header.text for column, header in headers.items()}, tuple(blocks))

def _read_rows(root: etree._Element, shared_strings: Sequence[str]) -> Tuple[SheetBounds, Dict[int, List[SheetCell]]]:
    merges: Dict[Tuple[int, int], Tuple[int, int]] = {}
    merge_cells = root.find(qn('mergeCells'))
    if merge_cells is not None:
        for merge in merge_cells.findall(qn('mergeCell')):
            reference = merge.get('ref')
            if not reference:
                continue
            first_row, first_column, last_row, last_column = ooxml.parse_range_reference(reference)
            merges[first_row, first_column] = (last_row, last_column)
    rows: Dict[int, List[SheetCell]] = {}
    min_row = min_column = 1 << 62
    max_row = max_column = 0
    row_index = 0
    for row in ooxml.enumerate_analysis_rows(root):
        row_index = ooxml.resolve_row_index(row, row_index)
        row_hidden = ooxml.is_true_attribute(row, 'hidden')
        column = 0
        for element in ooxml.enumerate_analysis_cells(row):
            column = ooxml.resolve_column_index(element, column)
            has_formula = element.find(qn('f')) is not None
            has_value, text, number = _read_cell_value(element, shared_strings, has_formula)
            if not has_value:
                continue
            last_row, last_column = merges.get((row_index, column), (row_index, column))
            rows.setdefault(row_index, []).append(SheetCell(column, last_column, last_row, text, number, has_formula, row_hidden))
            min_row = min(min_row, row_index)
            min_column = min(min_column, column)
            max_row = max(max_row, last_row)
            max_column = max(max_column, last_column)
    if not rows:
        return (SheetBounds.empty(), {})
    return (SheetBounds(min_row, max_row, min_column, max_column, False), rows)

def _read_cell_value(cell: etree._Element, shared_strings: Sequence[str], has_formula: bool) -> Tuple[bool, Optional[str], Optional[float]]:
    cell_type = cell.get('t')
    value_element = cell.find(qn('v'))
    value = value_element.text if value_element is not None else None
    if cell_type in ('s', 'inlineStr', 'str'):
        if cell_type == 's':
            text = _read_shared_string(value, shared_strings)
        elif cell_type == 'inlineStr':
            text = ooxml.read_rich_text(cell.find(qn('is')))
        else:
            text = value
        if text is None or not text.strip():
            return (has_formula, None, None)
        return (True, text.strip(), None)
    if cell_type in (None, 'n'):
        number = _try_parse_number(value)
        if number is not None:
            return (True, None, number)
    has_typed_value = cell_type in ('b', 'e', 'd') and bool(value and value.strip())
    return (has_formula or has_typed_value, None, None)

def _try_parse_number(value: Optional[str]) -> Optional[float]:
    if value is None:
        return None
    text = value.strip()
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return number if math.isfinite(number) else None

def _read_shared_string(index_text: Optional[str], shared_strings: Sequence[str]) -> Optional[str]:
    if index_text is None:
        return None
    try:
        index = int(index_text.strip())
    except ValueError:
        return None
    if index < 0 or index >= len(shared_strings):
        return None
    return shared_strings[index]

def _find_header_rows(rows: Dict[int, List[SheetCell]], bounds: SheetBounds, header_search_start_row: Optional[int]) -> Tuple[int, int]:
    search_start = max(bounds.min_row, header_search_start_row if header_search_start_row is not None else bounds.min_row)
    search_end = min(search_start + 9, bounds.max_row)
    for include_hidden in (False, True):
        for row in range(search_start, search_end + 1):
            cells = rows.get(row)
            if not cells:
                continue
            if not include_hidden and any((cell.hidden for cell in cells)):
                continue
            candidate, _ = _is_header_candidate(rows, row, cells)
            if not candidate:
                continue
            if _looks_like_pre_header_info_row(cells) and _has_later_strong_header_row(rows, row, search_end):
                continue
            header_limit = min(search_start + 5, bounds.max_row)
            return (row, _extend_header(rows, row, header_limit, cells))
    return (0, 0)

def _is_header_candidate(rows: Dict[int, List[SheetCell]], row: int, cells: List[SheetCell]) -> Tuple[bool, bool]:
    if _is_title_row(cells, row) or not all((cell.text is not None or _is_header_year(cell) for cell in cells)):
        return (False, False)
    text_count = sum((1 for cell in cells if cell.text is not None))
    year_numbers = [cell.number for cell in cells if cell.text is None and cell.number is not None]
    if len(year_numbers) >= 2 and (not _are_plausible_header_years(year_numbers)):
        return (False, False)
    single_text_with_years = text_count == 1 and len(year_numbers) >= 2 and _has_following_data_row(rows, row)
    return (text_count >= 2 or single_text_with_years, single_text_with_years)

def _contains_strong_header_labels(cells: List[SheetCell]) -> bool:
    return any((cell.text is not None and cell.text.strip() in _analysis__STRONG_HEADER_LABELS for cell in cells))

def _looks_like_pre_header_info_row(cells: List[SheetCell]) -> bool:
    texts = [cell.text.strip() for cell in cells if cell.text is not None and cell.text.strip()]
    if not texts:
        return False
    for text in texts:
        separator = _index_of_separator(text)
        label = (text[:separator] if separator >= 0 else text).strip()
        if label in _analysis__PRE_HEADER_INFO_LABELS:
            continue
        if _is_explicit_data_header_name(text) or any((word in text for word in _analysis__PRE_HEADER_BUSINESS_KEYWORDS)):
            return False
    ordered = sorted(cells, key=lambda cell: cell.column)
    for index, cell in enumerate(ordered):
        if cell.text is None:
            continue
        text = cell.text.strip()
        if not text:
            continue
        separator = _index_of_separator(text)
        if separator >= 0 and text[:separator].strip() in _analysis__PRE_HEADER_INFO_LABELS:
            return True
        if text not in _analysis__PRE_HEADER_INFO_LABELS or index + 1 >= len(ordered):
            continue
        value = ordered[index + 1]
        if value.column != cell.last_column + 1:
            continue
        if text in STRONG_PRE_HEADER_INFO_LABELS:
            if _is_strong_pre_header_value(value):
                return True
        elif _is_concrete_pre_header_value(value):
            return True
    return False

def _index_of_separator(text: str) -> int:
    positions = [text.find(character) for character in ('：', ':')]
    positions = [position for position in positions if position >= 0]
    return min(positions) if positions else -1

def _is_strong_pre_header_value(cell: SheetCell) -> bool:
    if cell.number is not None:
        return not _is_header_year(cell)
    if cell.text is None:
        return False
    text = cell.text.strip()
    return bool(text) and _index_of_separator(text) < 0 and (text not in _analysis__PRE_HEADER_INFO_LABELS) and (text not in _analysis__STRONG_HEADER_LABELS) and (not _is_explicit_data_header_name(text))

def _is_concrete_pre_header_value(cell: SheetCell) -> bool:
    if cell.number is not None:
        return not _is_header_year(cell)
    if cell.text is None:
        return False
    text = cell.text.strip()
    return bool(text) and _index_of_separator(text) < 0 and (text not in _analysis__PRE_HEADER_INFO_LABELS) and (text not in _analysis__STRONG_HEADER_LABELS) and (not _is_explicit_data_header_name(text)) and (text in _analysis__PRE_HEADER_CURRENCY_VALUES or bool(_PRE_HEADER_DATE_VALUE.match(text)) or any((text.endswith(suffix) for suffix in _analysis__PRE_HEADER_ORGANIZATION_SUFFIXES)))

def _is_explicit_data_header_name(text: str) -> bool:
    return rules.is_non_monetary_header_text(text) or rules.is_explicit_monetary_header_text(text) or any((word in text for word in _analysis__EXPLICIT_DATA_HEADER_KEYWORDS))

def _has_later_strong_header_row(rows: Dict[int, List[SheetCell]], start_row: int, end_row: int) -> bool:
    for row in sorted(rows):
        if row <= start_row:
            continue
        if row > end_row:
            return False
        if _is_header_candidate(rows, row, rows[row])[0] and _contains_strong_header_labels(rows[row]):
            return True
    return False

def _extend_header(rows: Dict[int, List[SheetCell]], start: int, limit: int, parents: List[SheetCell]) -> int:
    end = start
    merged_through = max((cell.last_row for cell in parents))
    for row in range(start + 1, limit + 1):
        children = rows.get(row)
        if children:
            if all((cell.text is not None or _is_header_year(cell) for cell in children)):
                numeric_cells = [cell for cell in children if cell.text is None]
                if numeric_cells:
                    has_text_under_unmerged_parent = any((child.text is not None and any((parent.column == child.column and parent.last_column == parent.column and (parent.last_row < row) for parent in parents)) for child in children))
                    if has_text_under_unmerged_parent:
                        break
                    if len(numeric_cells) >= 2 and (not _are_plausible_grouped_header_years(parents, numeric_cells)):
                        break
                follows_merge = row <= merged_through if any((cell.text is not None for cell in children)) else all((_is_under_merged_header(parents, child) for child in children))
                if not follows_merge and (not _is_header_continuation(parents, children)):
                    break
            elif not _is_sequential_column_numbers(children) or not all((_is_under_merged_header(parents, child) for child in children)):
                break
            merged_through = max(merged_through, max((cell.last_row for cell in children)))
            parents = children
        elif row > merged_through:
            break
        end = row
    return end

def _are_plausible_grouped_header_years(parents: List[SheetCell], numeric_cells: List[SheetCell]) -> bool:
    grouped: Dict[Tuple[int, int], List[float]] = {}
    ungrouped: List[float] = []
    for cell in sorted(numeric_cells, key=lambda cell: cell.column):
        merged_parent = next((parent for parent in parents if parent.last_column > parent.column and parent.column <= cell.column and (cell.last_column <= parent.last_column)), None)
        if merged_parent is not None:
            grouped.setdefault((merged_parent.column, merged_parent.last_column), []).append(cell.number)
        else:
            ungrouped.append(cell.number)
    if len(ungrouped) >= 2 and (not _are_plausible_header_years(ungrouped)):
        return False
    return all((len(values) < 2 or _are_plausible_header_years(values) for values in grouped.values()))

def _are_plausible_header_years(years: List[float]) -> bool:
    if len(years) < 2:
        return True
    if any((year != math.trunc(year) or year < 1900 or year > 2100 for year in years)):
        return False
    direction = years[1] - years[0]
    direction = (direction > 0) - (direction < 0)
    if direction == 0:
        return False
    for index in range(1, len(years)):
        if (years[index] - years[index - 1]) * direction < 1:
            return False
    return True

def _has_following_data_row(rows: Dict[int, List[SheetCell]], header_row: int) -> bool:
    return any((row > header_row for row in rows))

def _is_title_row(cells: List[SheetCell], row: int) -> bool:
    if any((cell.last_row > row for cell in cells)):
        return False
    width = sum((cell.last_column - cell.column + 1 for cell in cells))
    return any((cell.last_column > cell.column and (cell.last_column - cell.column + 1) * 5 >= width * 4 for cell in cells))

def _is_header_year(cell: SheetCell) -> bool:
    return not cell.has_formula and cell.number is not None and (cell.number == math.trunc(cell.number)) and (1900 <= cell.number <= 2100)

def _is_sequential_column_numbers(cells: List[SheetCell]) -> bool:
    if len(cells) < 2 or len(cells) > 99:
        return False
    expected = 1
    for cell in sorted(cells, key=lambda cell: cell.column):
        if cell.text is not None or cell.has_formula or cell.number != expected:
            return False
        expected += 1
    return True

def _is_header_continuation(parents: List[SheetCell], children: List[SheetCell]) -> bool:
    start = min((cell.column for cell in parents))
    end = max((cell.last_column for cell in parents))
    if any((child.column < start or child.last_column > end for child in children)):
        return False
    if any((rules.is_monetary_unit_label(child.text) for child in children)):
        return True
    if len(children) == 1:
        child = children[0]
        return any((child.column > parent.column and child.column <= parent.last_column for parent in parents)) or (child.text is not None and bool(_SPECIFIC_PERIOD_LABEL.match(child.text)) and _is_under_merged_header(parents, child))
    parent_columns = {parent.column for parent in parents}
    return any((child.column not in parent_columns for child in children))

def _is_under_merged_header(parents: List[SheetCell], child: SheetCell) -> bool:
    return any((parent.last_column > parent.column and parent.column <= child.column and (child.last_column <= parent.last_column) for parent in parents))

def _has_serial_numbers(rows: Dict[int, List[SheetCell]], first_column: int, header_end: int) -> bool:
    count = 0
    previous = 0.0
    last_row = max(rows) if rows else 0
    for row in sorted(rows):
        if row <= header_end:
            continue
        cell = next((cell for cell in rows[row] if cell.column == first_column), None)
        if cell is None:
            continue
        if count >= 3 and cell.text in ('合计', '小计', '总计') and (row == last_row):
            return True
        number = cell.number
        if number is None or number <= previous or number != math.trunc(number) or (count == 0 and number != 1):
            return False
        previous = number
        count += 1
    return count >= 3

def _read_column_headers(rows: Dict[int, List[SheetCell]], start: int, end: int) -> Dict[int, ColumnHeader]:
    headers: Dict[int, ColumnHeader] = {}
    for row in range(start, end + 1):
        if row <= 0:
            continue
        cells = rows.get(row)
        if not cells:
            continue
        for cell in cells:
            text = cell.text if cell.text is not None else _format_zero(cell.number)
            if text is None:
                continue
            for column in range(cell.column, cell.last_column + 1):
                previous = headers.get(column)
                if previous is None:
                    headers[column] = ColumnHeader(text, text, False, cell.last_row if cell.last_column > cell.column else None)
                else:
                    headers[column] = ColumnHeader('%s %s' % (previous.text, text), text, previous.has_merged_parent or (previous.leaf_merged_through_row is not None and previous.leaf_merged_through_row < row), cell.last_row if cell.last_column > cell.column else None)
    return headers

def _format_zero(number: Optional[float]) -> Optional[str]:
    """等价于 C# 的 number.ToString("0")：四舍五入远离零。"""
    if number is None:
        return None
    return str(int(math.floor(abs(number) + 0.5)) * (1 if number >= 0 else -1))

def _build_excluded_columns(headers: Dict[int, ColumnHeader]) -> set:
    excluded = set()
    for column, header in headers.items():
        if header.has_merged_parent and _SPECIFIC_PERIOD_LABEL.match(header.leaf_text):
            continue
        if header.has_merged_parent and rules.is_non_monetary_header_text(header.leaf_text) or rules.is_non_monetary_header_text(header.text):
            excluded.add(column)
    return excluded

def _find_sub_header_blocks(rows: Dict[int, List[SheetCell]], bounds: SheetBounds, primary_header_end: int) -> List[HeaderBlock]:
    row_keys = sorted(rows)
    blocks: List[HeaderBlock] = []
    for index, row in enumerate(row_keys):
        if row <= primary_header_end or not _is_sub_header_row(rows[row], row_keys, index):
            continue
        headers = _read_column_headers(rows, row, row)
        excluded = _build_excluded_columns(headers)
        first_header = headers.get(bounds.min_column)
        if first_header is not None and rules.is_explicit_monetary_header_text(first_header.text):
            excluded.discard(bounds.min_column)
        blocks.append(HeaderBlock(row, row, frozenset(excluded), {column: header.text for column, header in headers.items()}))
    return blocks

def _is_sub_header_row(cells: List[SheetCell], row_keys: List[int], index: int) -> bool:
    texts = [cell.text.strip() for cell in cells if cell.text is not None and cell.text.strip()]
    if not texts:
        return False
    strong_header_count = len({text for text in texts if text in _analysis__STRONG_HEADER_LABELS})
    if strong_header_count < 2:
        return False
    if any((cell.has_formula or (cell.number is not None and (not _is_header_year(cell))) for cell in cells)):
        return False
    if index + 1 >= len(row_keys):
        return False
    has_gap_before = index == 0 or row_keys[index - 1] < row_keys[index] - 1
    return has_gap_before or len(texts) >= 2 or len(cells) >= 2
_ns_analysis = types.SimpleNamespace(ColumnAnalysisResult=ColumnAnalysisResult, ColumnHeader=ColumnHeader, Dict=Dict, EXPLICIT_DATA_HEADER_KEYWORDS=_analysis__EXPLICIT_DATA_HEADER_KEYWORDS, FrozenSet=FrozenSet, HeaderBlock=HeaderBlock, Iterable=Iterable, List=List, Optional=Optional, PRE_HEADER_BUSINESS_KEYWORDS=_analysis__PRE_HEADER_BUSINESS_KEYWORDS, PRE_HEADER_CURRENCY_VALUES=_analysis__PRE_HEADER_CURRENCY_VALUES, PRE_HEADER_INFO_LABELS=_analysis__PRE_HEADER_INFO_LABELS, PRE_HEADER_ORGANIZATION_SUFFIXES=_analysis__PRE_HEADER_ORGANIZATION_SUFFIXES, STRONG_HEADER_LABELS=_analysis__STRONG_HEADER_LABELS, STRONG_PRE_HEADER_INFO_LABELS=STRONG_PRE_HEADER_INFO_LABELS, Sequence=Sequence, SheetBounds=SheetBounds, SheetCell=SheetCell, Tuple=Tuple, _PRE_HEADER_DATE_VALUE=_PRE_HEADER_DATE_VALUE, _SPECIFIC_PERIOD_LABEL=_SPECIFIC_PERIOD_LABEL, _are_plausible_grouped_header_years=_are_plausible_grouped_header_years, _are_plausible_header_years=_are_plausible_header_years, _build_excluded_columns=_build_excluded_columns, _contains_strong_header_labels=_contains_strong_header_labels, _extend_header=_extend_header, _find_header_rows=_find_header_rows, _find_sub_header_blocks=_find_sub_header_blocks, _format_zero=_format_zero, _has_following_data_row=_has_following_data_row, _has_later_strong_header_row=_has_later_strong_header_row, _has_serial_numbers=_has_serial_numbers, _index_of_separator=_index_of_separator, _is_concrete_pre_header_value=_is_concrete_pre_header_value, _is_explicit_data_header_name=_is_explicit_data_header_name, _is_header_candidate=_is_header_candidate, _is_header_continuation=_is_header_continuation, _is_header_year=_is_header_year, _is_sequential_column_numbers=_is_sequential_column_numbers, _is_strong_pre_header_value=_is_strong_pre_header_value, _is_sub_header_row=_is_sub_header_row, _is_title_row=_is_title_row, _is_under_merged_header=_is_under_merged_header, _looks_like_pre_header_info_row=_looks_like_pre_header_info_row, _read_cell_value=_read_cell_value, _read_column_headers=_read_column_headers, _read_rows=_read_rows, _read_shared_string=_read_shared_string, _try_parse_number=_try_parse_number, analyze=analyze, dataclass=dataclass, etree=etree, field=field, math=math, ooxml=_ns_ooxml, qn=qn, re=re, rules=_ns_rules)

# ===== 来源模块：number_format.py =====
import math
from dataclasses import dataclass
from enum import IntEnum
from typing import Dict, List, Optional, Sequence, Tuple
from lxml import etree
ooxml = _ns_ooxml
rules = _ns_rules
styles = _ns_styles
ColumnAnalysisResult = ColumnAnalysisResult
HeaderBlock = HeaderBlock
qn = qn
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

def rewrite_worksheet(worksheet_root: etree._Element, styles_root: etree._Element, column_analysis: ColumnAnalysisResult, required_column_widths: Optional[Dict[int, float]]=None) -> int:
    formats = styles_root.find(qn('numFmts'))
    if formats is None:
        formats = etree.Element(qn('numFmts'))
        styles_root.insert(0, formats)
    format_codes: Dict[int, str] = {}
    for number_format in formats.findall(qn('numFmt')):
        format_codes[int(number_format.get('numFmtId'))] = number_format.get('formatCode')
    amount_code = rules.get_target_number_format()
    amount_id = 0
    for format_id, code in format_codes.items():
        if format_id >= FIRST_CUSTOM_FORMAT_ID and code == amount_code:
            amount_id = format_id
            break
    if amount_id == 0:
        amount_id = max(format_codes.keys(), default=FIRST_CUSTOM_FORMAT_ID - 1) + 1
        element = etree.SubElement(formats, qn('numFmt'))
        element.set('numFmtId', str(amount_id))
        element.set('formatCode', amount_code)
    formats.set('count', str(len(formats.findall(qn('numFmt')))))
    xfs = _ensure_cell_formats(styles_root)
    parent_styles = _children(styles_root.find(qn('cellStyleXfs')), qn('xf'))
    styles_by_index = list(xfs.findall(qn('xf')))
    existing: Dict[bytes, int] = {}
    for index, style in enumerate(styles_by_index):
        existing.setdefault(etree.tostring(style, method='c14n'), index)
    mapped_styles: Dict[Tuple[int, int], int] = {}
    format_decisions: Dict[int, CellFormatDecision] = {}
    formatted = 0
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        header_block = column_analysis.find_header_block(row_index)
        is_sub_header_row = header_block is not None and header_block.start_row <= row_index <= header_block.end_row
        excluded_columns = header_block.excluded_columns if header_block is not None else column_analysis.excluded_columns
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            styles.rewrite_rich_text(cell.findall(qn('is')))
            column = ooxml.resolve_column_index(cell, column)
            if row_index <= column_analysis.header_end_row or not _is_numeric(cell):
                continue
            index = int(cell.get('s') or 0)
            if index < 0 or index >= len(styles_by_index):
                if is_sub_header_row or column in excluded_columns:
                    continue
                raise ValueError('单元格样式索引 %d 超出范围。' % index)
            decision = format_decisions.get(index)
            if decision is None:
                decision = _resolve_decision(styles_by_index[index], parent_styles, format_codes)
                format_decisions[index] = decision
            if is_sub_header_row:
                continue
            action = decision.action
            if action == CellFormatAction.SKIP and decision.zero_padded and (not rules.is_hidden_number_format(decision.number_format_code)) and _is_explicit_monetary_column(column_analysis, header_block, column):
                action = CellFormatAction.AMOUNT
            excluded = column in excluded_columns
            if action in (CellFormatAction.AMOUNT, CellFormatAction.PERCENTAGE):
                if not excluded:
                    _record_required_width(required_column_widths, column, cell, action == CellFormatAction.PERCENTAGE, styles_by_index[index], parent_styles, styles_root)
            else:
                _record_preserved_width(required_column_widths, column, cell, decision, styles_by_index[index], parent_styles, styles_root)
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
                        clone.set('numFmtId', str(_get_effective_number_format(style, parent_styles)))
                    elif action == CellFormatAction.PERCENTAGE:
                        clone.set('numFmtId', str(PERCENTAGE_FORMAT_ID))
                    else:
                        clone.set('numFmtId', str(amount_id))
                    clone.set('applyNumberFormat', '1')
                    clone.set('applyAlignment', '1')
                    alignment = clone.find(qn('alignment'))
                    if alignment is None or ooxml.is_false_attribute(style, 'applyAlignment'):
                        parent_id = _int_or_none(style.get('xfId'))
                        if parent_id is not None and 0 <= parent_id < len(parent_styles):
                            inherited = parent_styles[parent_id].find(qn('alignment'))
                            if inherited is not None:
                                if alignment is not None:
                                    clone.remove(alignment)
                                alignment = _clone(inherited)
                                clone.insert(0, alignment)
                    if alignment is None:
                        alignment = etree.Element(qn('alignment'))
                        clone.insert(0, alignment)
                    alignment.set('horizontal', 'right')
                    signature = etree.tostring(clone, method='c14n')
                    if signature in existing:
                        target_index = existing[signature]
                    else:
                        target_index = len(styles_by_index)
                        styles_by_index.append(clone)
                        xfs.append(clone)
                        existing[signature] = target_index
                mapped_styles[key] = target_index
            if target_index != index:
                cell.set('s', str(target_index))
                formatted += 1
    xfs.set('count', str(len(styles_by_index)))
    return formatted

def compact_cell_formats(styles_root: etree._Element, worksheet_roots: Sequence[etree._Element]) -> None:
    xfs = styles_root.find(qn('cellXfs'))
    if xfs is None:
        return
    old_styles = list(xfs.findall(qn('xf')))
    if len(old_styles) <= 1:
        return
    used = {0}
    for worksheet_root in worksheet_roots:
        for row in ooxml.enumerate_all_rows(worksheet_root):
            row_style = _int_or_none(row.get('s'))
            if row_style is not None and 0 <= row_style < len(old_styles):
                used.add(row_style)
            for cell in ooxml.enumerate_all_cells(row):
                cell_style = _int_or_none(cell.get('s'))
                if cell_style is not None and 0 <= cell_style < len(old_styles):
                    used.add(cell_style)
        for col in worksheet_root.iter(qn('col')):
            col_style = _int_or_none(col.get('style'))
            if col_style is not None and 0 <= col_style < len(old_styles):
                used.add(col_style)
    new_styles: List[etree._Element] = []
    dedup: Dict[bytes, int] = {}
    remap: Dict[int, int] = {}
    for old_index in sorted(used):
        style = old_styles[old_index]
        signature = etree.tostring(style, method='c14n')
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
    xfs.set('count', str(len(new_styles)))
    for worksheet_root in worksheet_roots:
        for row in ooxml.enumerate_all_rows(worksheet_root):
            row_style = _int_or_none(row.get('s'))
            if row_style is not None and row_style in remap:
                row.set('s', str(remap[row_style]))
            for cell in ooxml.enumerate_all_cells(row):
                cell_style = _int_or_none(cell.get('s'))
                if cell_style is not None and cell_style in remap:
                    cell.set('s', str(remap[cell_style]))
        for col in worksheet_root.iter(qn('col')):
            col_style = _int_or_none(col.get('style'))
            if col_style is not None and col_style in remap:
                col.set('style', str(remap[col_style]))

def record_preserved_widths(worksheet_root: etree._Element, styles_root: etree._Element, required_column_widths: Dict[int, float]) -> None:
    """整本保留原数字格式时只做列宽检查。"""
    format_codes: Dict[int, str] = {}
    formats = styles_root.find(qn('numFmts'))
    if formats is not None:
        for number_format in formats.findall(qn('numFmt')):
            format_codes[int(number_format.get('numFmtId'))] = number_format.get('formatCode')
    xfs = styles_root.find(qn('cellXfs'))
    if xfs is None:
        return
    parent_styles = _children(styles_root.find(qn('cellStyleXfs')), qn('xf'))
    styles_by_index = list(xfs.findall(qn('xf')))
    decisions: Dict[int, CellFormatDecision] = {}
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            if not _is_numeric(cell):
                continue
            index = int(cell.get('s') or 0)
            if index < 0 or index >= len(styles_by_index):
                continue
            decision = decisions.get(index)
            if decision is None:
                decision = _resolve_decision(styles_by_index[index], parent_styles, format_codes)
                decisions[index] = decision
            _record_preserved_width(required_column_widths, column, cell, decision, styles_by_index[index], parent_styles, styles_root)

def _resolve_decision(style: etree._Element, parent_styles: Sequence[etree._Element], format_codes: Dict[int, str]) -> CellFormatDecision:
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
    return CellFormatDecision(action, number_format_id, code, rules.is_zero_padded_number_format(code))

def _is_explicit_monetary_column(column_analysis: ColumnAnalysisResult, header_block: Optional[HeaderBlock], column: int) -> bool:
    headers = header_block.column_headers if header_block is not None else column_analysis.column_headers
    header_text = headers.get(column)
    return header_text is not None and rules.is_explicit_monetary_header_text(header_text)

def _record_required_width(required_column_widths: Optional[Dict[int, float]], column: int, cell: etree._Element, percentage: bool, style: etree._Element, parent_styles: Sequence[etree._Element], styles_root: etree._Element) -> None:
    if required_column_widths is None:
        return
    value = _read_number(cell)
    if value is not None:
        if percentage:
            text = '%.2f%%' % (value * 100)
        else:
            text = _format_amount(value)
        width = max(9.0, (len(text) * 0.95 + 3 + _read_indent(style, parent_styles)) * _read_font_scale(style, parent_styles, styles_root))
    elif cell.find(qn('f')) is not None:
        base_width = 10.0 if percentage else 16.5
        width = max(9.0, (base_width + _read_indent(style, parent_styles)) * _read_font_scale(style, parent_styles, styles_root))
    else:
        return
    required_column_widths[column] = max(required_column_widths.get(column, 0.0), width)

def _is_date_style(number_format_id: int, code: Optional[str]) -> bool:
    return rules.is_built_in_date_format_id(number_format_id) or 27 <= number_format_id <= 36 or 50 <= number_format_id <= 54 or rules.is_date_number_format(code)

def _record_preserved_width(required_column_widths: Optional[Dict[int, float]], column: int, cell: etree._Element, decision: CellFormatDecision, style: etree._Element, parent_styles: Sequence[etree._Element], styles_root: etree._Element) -> None:
    if required_column_widths is None:
        return
    is_date = _is_date_style(decision.number_format_id, decision.number_format_code)
    scaling_commas = rules.get_unit_scaling_comma_count(decision.number_format_code)
    if not is_date and scaling_commas == 0:
        return
    value = _read_number(cell)
    if value is not None:
        length = _estimate_date_format_length(decision.number_format_code, decision.number_format_id) if is_date else _estimate_scaled_number_length(decision.number_format_code, value, scaling_commas)
    elif cell.find(qn('f')) is not None:
        decimals, literal_width = _measure_number_format_text(decision.number_format_code)
        length = 12 if is_date else max(14, 10 + decimals + literal_width)
    else:
        return
    width = max(9.0, (length * 0.95 + 3 + _read_indent(style, parent_styles)) * _read_font_scale(style, parent_styles, styles_root))
    required_column_widths[column] = max(required_column_widths.get(column, 0.0), width)

def _estimate_scaled_number_length(format_code: Optional[str], value: float, scaling_commas: int) -> int:
    decimals, literal_width = _measure_number_format_text(format_code)
    scaled = value / 1000.0 ** scaling_commas
    if decimals > 0:
        text = _format_grouped(scaled, decimals)
    else:
        text = _format_grouped(scaled, 0)
    return len(text) + literal_width

def _format_grouped(value: float, decimals: int) -> str:
    """等价于 .NET 的 ToString("N{decimals}")：千分位 + 固定小数位。"""
    return '{:,.{}f}'.format(value, decimals)

def _format_amount(value: float) -> str:
    """等价于 ToString("#,##0.00;-#,##0.00")。"""
    if value < 0:
        return '-' + '{:,.2f}'.format(abs(value))
    return '{:,.2f}'.format(value)

def _measure_number_format_text(format_code: Optional[str]) -> Tuple[int, int]:
    """读取格式码中实际小数位数和可见字面文字宽度。"""
    if not format_code or not format_code.strip():
        return (2, 0)
    max_decimals = 0
    max_literal_width = 0
    for section in rules.split_format_sections(format_code):
        decimals = 0
        literal_width = 0
        index = 0
        length = len(section)
        while index < length:
            character = section[index]
            if character == '\\':
                if index + 1 < length:
                    literal_width += _display_width(section[index + 1])
                index += 2
            elif character in ('_', '*'):
                index += 2
            elif character == '"':
                end = section.find('"', index + 1)
                if end < 0:
                    break
                for position in range(index + 1, end):
                    literal_width += _display_width(section[position])
                index = end + 1
            elif character == '[':
                end = section.find(']', index + 1)
                if end < 0:
                    break
                token = section[index + 1:end]
                if token.startswith('$'):
                    literal_width += max(1, len(token) - 1)
                index = end + 1
            elif character == '.':
                digits = 0
                while index + 1 + digits < length and section[index + 1 + digits] in '0#?':
                    digits += 1
                decimals = max(decimals, digits)
                index += 1
            elif character not in '0#?,; ':
                literal_width += _display_width(character)
                index += 1
            else:
                index += 1
        max_decimals = max(max_decimals, decimals)
        max_literal_width = max(max_literal_width, literal_width)
    return (max_decimals, max_literal_width)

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
        if character in ('\\', '_', '*'):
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
        if character == '[':
            end = format_code.find(']', index + 1)
            if end < 0:
                break
            token = format_code[index + 1:end].lower()
            if token in ('h', 'hh', 'hhh'):
                length += 3
            elif token in ('m', 'mm', 's', 'ss'):
                length += 2
            index = end + 1
            continue
        if character.isascii() and character.isalpha():
            run = 1
            while index + run < total and format_code[index + run].lower() == character.lower():
                run += 1
            lowered = character.lower()
            if lowered in ('y', 'd'):
                length += 4 if run >= 3 else 2
            elif lowered in ('m', 'h', 's'):
                length += 2
            else:
                length += run
            index += run
            continue
        length += _display_width(character)
        index += 1
    return max(5, min(30, length))

def _read_indent(style: etree._Element, parents: Sequence[etree._Element]) -> float:
    alignment = style.find(qn('alignment'))
    if alignment is None or ooxml.is_false_attribute(style, 'applyAlignment'):
        parent_id = _int_or_none(style.get('xfId'))
        if parent_id is not None and 0 <= parent_id < len(parents):
            inherited = parents[parent_id].find(qn('alignment'))
            if inherited is not None:
                alignment = inherited
    if alignment is None:
        return 0.0
    return _float_or_none(alignment.get('indent')) or 0.0

def _read_font_scale(style: etree._Element, parents: Sequence[etree._Element], styles_root: etree._Element) -> float:
    font_id = _int_or_none(style.get('fontId'))
    if font_id is None or ooxml.is_false_attribute(style, 'applyFont'):
        parent_id = _int_or_none(style.get('xfId'))
        if parent_id is not None and 0 <= parent_id < len(parents):
            inherited = _int_or_none(parents[parent_id].get('fontId'))
            if inherited is not None:
                font_id = inherited
    fonts = styles_root.find(qn('fonts'))
    font_elements = fonts.findall(qn('font')) if fonts is not None else []
    index = font_id if font_id is not None else 0
    font = font_elements[index] if 0 <= index < len(font_elements) else None
    size = 11.0
    if font is not None:
        size_element = font.find(qn('sz'))
        if size_element is not None:
            size = _float_or_none(size_element.get('val')) or 11.0
    return max(0.85, size / 10.0)

def _is_numeric(cell: etree._Element) -> bool:
    if cell.get('t') not in (None, 'n'):
        return False
    if cell.find(qn('f')) is not None:
        return True
    return _read_number(cell) is not None

def _read_number(cell: etree._Element) -> Optional[float]:
    value_element = cell.find(qn('v'))
    if value_element is None or value_element.text is None:
        return None
    try:
        value = float(value_element.text.strip())
    except ValueError:
        return None
    return value if math.isfinite(value) else None

def _get_effective_number_format(style: etree._Element, parents: Sequence[etree._Element]) -> int:
    number_format_id = _int_or_none(style.get('numFmtId'))
    if number_format_id is None or ooxml.is_false_attribute(style, 'applyNumberFormat'):
        parent_id = _int_or_none(style.get('xfId'))
        if parent_id is not None and 0 <= parent_id < len(parents):
            return _int_or_none(parents[parent_id].get('numFmtId')) or 0
    return number_format_id or 0

def _ensure_cell_formats(styles_root: etree._Element) -> etree._Element:
    xfs = styles_root.find(qn('cellXfs'))
    if xfs is None:
        xfs = etree.Element(qn('cellXfs'))
        following = None
        for child in styles_root:
            if child.tag in (qn('cellStyles'), qn('dxfs'), qn('tableStyles'), qn('colors'), qn('extLst')):
                following = child
                break
        if following is None:
            styles_root.append(xfs)
        else:
            following.addprevious(xfs)
    if xfs.find(qn('xf')) is None:
        etree.SubElement(xfs, qn('xf'))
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
_ns_number_format = types.SimpleNamespace(CellFormatAction=CellFormatAction, CellFormatDecision=CellFormatDecision, ColumnAnalysisResult=ColumnAnalysisResult, Dict=Dict, FIRST_CUSTOM_FORMAT_ID=FIRST_CUSTOM_FORMAT_ID, HeaderBlock=HeaderBlock, IntEnum=IntEnum, List=List, Optional=Optional, PERCENTAGE_FORMAT_ID=PERCENTAGE_FORMAT_ID, Sequence=Sequence, Tuple=Tuple, _children=_children, _clone=_clone, _display_width=_display_width, _ensure_cell_formats=_ensure_cell_formats, _estimate_date_format_length=_estimate_date_format_length, _estimate_scaled_number_length=_estimate_scaled_number_length, _float_or_none=_float_or_none, _format_amount=_format_amount, _format_grouped=_format_grouped, _get_effective_number_format=_get_effective_number_format, _int_or_none=_int_or_none, _is_date_style=_is_date_style, _is_explicit_monetary_column=_is_explicit_monetary_column, _is_numeric=_is_numeric, _measure_number_format_text=_measure_number_format_text, _read_font_scale=_read_font_scale, _read_indent=_read_indent, _read_number=_read_number, _record_preserved_width=_record_preserved_width, _record_required_width=_record_required_width, _resolve_decision=_resolve_decision, compact_cell_formats=compact_cell_formats, dataclass=dataclass, etree=etree, math=math, ooxml=_ns_ooxml, qn=qn, record_preserved_widths=record_preserved_widths, rewrite_worksheet=rewrite_worksheet, rules=_ns_rules, styles=_ns_styles)

# ===== 来源模块：layout.py =====
import re
from dataclasses import dataclass
from enum import Enum
from typing import Dict, List, Optional, Sequence, Tuple
from lxml import etree
analysis = _ns_analysis
ooxml = _ns_ooxml
rules = _ns_rules
ColumnAnalysisResult = ColumnAnalysisResult
SheetBounds = SheetBounds
qn = qn
PORTRAIT_USABLE_WIDTH = 510.24
PORTRAIT_USABLE_HEIGHT = 700.16
LANDSCAPE_USABLE_WIDTH = 756.85
LANDSCAPE_USABLE_HEIGHT = 453.55
DEFAULT_COLUMN_WIDTH = 8.43
MAX_COLUMN_WIDTH = 255.0
_HEADER_FOOTER_ORDER = [qn(name) for name in 'oddHeader oddFooter evenHeader evenFooter firstHeader firstFooter'.split()]
_HEADER_FOOTER_CONTROL_CODE = re.compile('&[A-Za-z]\\d*|&\\d+')
_MC_NS = ooxml.MARKUP_COMPATIBILITY_NS

class PageOrientation(Enum):
    PORTRAIT = 'portrait'
    LANDSCAPE = 'landscape'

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

def analyze_layout(sheet_name: str, worksheet_root: etree._Element, shared_strings: Sequence[str], column_analysis: ColumnAnalysisResult, existing_print_areas: Optional[Sequence[SheetBounds]]=None) -> A4PagePlan:
    active_areas = [area for area in existing_print_areas if not area.is_empty] if existing_print_areas else [] if column_analysis.bounds.is_empty else [column_analysis.bounds]
    if not active_areas:
        return A4PagePlan(PageOrientation.PORTRAIT, 1, 0, 0.0, 0.0, 0.0, None, None)
    sheet_format = worksheet_root.find(qn('sheetFormatPr'))
    default_col_width = _layout___float_or_none(sheet_format.get('defaultColWidth')) if sheet_format is not None else None
    valid_default_col_width = min(default_col_width, 255.0) if default_col_width is not None and default_col_width > 0 else None
    default_height = _layout___float_or_none(sheet_format.get('defaultRowHeight')) if sheet_format is not None else None
    if default_height is None:
        default_height = 15.0
    zero_height = ooxml.is_true_attribute(sheet_format, 'zeroHeight')
    implicit_height = 0.0 if zero_height else default_height
    max_area_width = 0.0
    total_height = 0.0
    for area in active_areas:
        area_width, area_height = _measure_area(worksheet_root, area, shared_strings, valid_default_col_width, default_height, implicit_height)
        max_area_width = max(max_area_width, area_width)
        total_height += area_height
    scale_width = max(max_area_width, 1.0)
    portrait_ratio = PORTRAIT_USABLE_WIDTH / scale_width
    portrait = portrait_ratio >= rules.PORTRAIT_SCALE_THRESHOLD
    usable_width = PORTRAIT_USABLE_WIDTH if portrait else LANDSCAPE_USABLE_WIDTH
    usable_height = PORTRAIT_USABLE_HEIGHT if portrait else LANDSCAPE_USABLE_HEIGHT
    effective_scale = min(1.0, usable_width / scale_width)
    has_drawing = any((True for _ in worksheet_root.iter(qn('drawing'))))
    keep_default_print_area = not existing_print_areas and has_drawing
    fit_height = 1 if not has_drawing and len(active_areas) == 1 and (total_height * effective_scale <= usable_height * rules.SINGLE_PAGE_HEIGHT_TOLERANCE) else 0
    bounds = active_areas[0] if column_analysis.bounds.is_empty else column_analysis.bounds
    start = ooxml.index_to_column_name(bounds.min_column)
    end = ooxml.index_to_column_name(bounds.max_column)
    prefix = ooxml.format_sheet_prefix(sheet_name)
    header_start_row, header_end_row = _resolve_print_title_rows(worksheet_root, shared_strings, column_analysis, existing_print_areas, active_areas)
    return A4PagePlan(PageOrientation.PORTRAIT if portrait else PageOrientation.LANDSCAPE, 1, fit_height, max_area_width, total_height, portrait_ratio, None if keep_default_print_area else '%s!$%s$%d:$%s$%d' % (prefix, start, bounds.min_row, end, bounds.max_row), _build_print_titles_formula(prefix, header_start_row, header_end_row, existing_print_areas, active_areas))

def _resolve_print_title_rows(worksheet_root: etree._Element, shared_strings: Sequence[str], column_analysis: ColumnAnalysisResult, existing_print_areas: Optional[Sequence[SheetBounds]], active_areas: Sequence[SheetBounds]) -> Tuple[int, int]:
    start = column_analysis.header_start_row
    end = column_analysis.header_end_row
    if not existing_print_areas or len(active_areas) != 1:
        return (start, end)
    area = active_areas[0]
    if area.min_row <= start <= area.max_row and end <= area.max_row and (start > 0):
        return (start, end)
    rescanned = analysis.analyze(worksheet_root, shared_strings, area.min_row)
    return (rescanned.header_start_row, rescanned.header_end_row)

def _build_print_titles_formula(prefix: str, header_start_row: int, header_end_row: int, existing_print_areas: Optional[Sequence[SheetBounds]], active_areas: Sequence[SheetBounds]) -> Optional[str]:
    if header_start_row <= 0 or header_end_row <= 0:
        return None
    if not existing_print_areas:
        return '%s!$1:$%d' % (prefix, header_end_row)
    if len(active_areas) != 1:
        return None
    area = active_areas[0]
    if header_start_row >= area.min_row and header_end_row <= area.max_row:
        return '%s!$%d:$%d' % (prefix, header_start_row, header_end_row)
    return None

def _measure_area(worksheet_root: etree._Element, bounds: SheetBounds, shared_strings: Sequence[str], valid_default_col_width: Optional[float], default_height: float, implicit_height: float) -> Tuple[float, float]:
    explicit_widths = _read_column_widths(worksheet_root, bounds)
    estimated_widths: Dict[int, float] = {}
    height = (bounds.max_row - bounds.min_row + 1) * implicit_height
    row_index = 0
    for row in ooxml.enumerate_analysis_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        if row_index < bounds.min_row or row_index > bounds.max_row:
            continue
        row_height = _layout___float_or_none(row.get('ht'))
        if row_height is None:
            row_height = default_height
        height += (0.0 if ooxml.is_true_attribute(row, 'hidden') else row_height) - implicit_height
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
    return (width_in_characters * 5.6, height)

def _is_wide(code_point: int) -> bool:
    return 11904 <= code_point <= 42191 or 44032 <= code_point <= 55215 or 63744 <= code_point <= 64255 or (65281 <= code_point <= 65376) or (65504 <= code_point <= 65510) or (131072 <= code_point <= 205743)

def _read_column_widths(worksheet_root: etree._Element, bounds: SheetBounds) -> Dict[int, Optional[float]]:
    widths: Dict[int, Optional[float]] = {}
    for col in worksheet_root.iter(qn('col')):
        min_text = col.get('min')
        max_text = col.get('max')
        if min_text is None or max_text is None:
            continue
        try:
            minimum = max(int(min_text), bounds.min_column)
            maximum = min(int(max_text), bounds.max_column)
        except ValueError:
            continue
        width = _layout___float_or_none(col.get('width'))
        if ooxml.is_true_attribute(col, 'hidden'):
            explicit: Optional[float] = 0.0
        elif width is not None and width > 0:
            explicit = min(width, 255.0)
        else:
            explicit = None
        for column in range(minimum, maximum + 1):
            widths[column] = explicit
    return widths

def _read_display_text(cell: etree._Element, shared_strings: Sequence[str]) -> str:
    value_element = cell.find(qn('v'))
    value = value_element.text if value_element is not None and value_element.text is not None else ''
    cell_type = cell.get('t')
    if cell_type == 'inlineStr':
        return ooxml.read_rich_text(cell.find(qn('is')))
    if cell_type == 's':
        try:
            index = int(value.strip())
        except ValueError:
            return ''
        return shared_strings[index] if 0 <= index < len(shared_strings) else ''
    return value

def widen_columns(worksheet_root: etree._Element, required_widths: Dict[int, float]) -> int:
    """按改写后数字的显示长度拓宽过窄列；只拓宽、不缩小。"""
    if not required_widths:
        return 0
    sheet_format = worksheet_root.find(qn('sheetFormatPr'))
    default_width = DEFAULT_COLUMN_WIDTH
    if sheet_format is not None:
        declared = _layout___float_or_none(sheet_format.get('defaultColWidth'))
        if declared is not None and declared > 0:
            default_width = min(declared, MAX_COLUMN_WIDTH)
    cols = worksheet_root.find(qn('cols'))
    widened = 0
    if cols is not None:
        for col in list(cols.findall(qn('col'))):
            widened += _split_and_widen(col, required_widths, default_width)
    maximum = max(required_widths.keys())
    covered = [False] * (maximum + 1)
    if cols is not None:
        for col in cols.findall(qn('col')):
            try:
                minimum = int(col.get('min'))
                maximum_index = int(col.get('max'))
            except (TypeError, ValueError):
                continue
            for column in range(max(minimum, 1), min(maximum_index, len(covered) - 1) + 1):
                covered[column] = True
    for column in sorted(required_widths):
        required = required_widths[column]
        if column <= 0 or column >= len(covered) or covered[column] or (required <= default_width):
            continue
        if cols is None:
            cols = etree.Element(qn('cols'))
            ooxml.insert_worksheet_element_in_order(worksheet_root, cols)
        target = min(MAX_COLUMN_WIDTH, max(default_width, required))
        element = etree.Element(qn('col'))
        element.set('min', str(column))
        element.set('max', str(column))
        element.set('width', _format_width(target))
        element.set('customWidth', '1')
        following = None
        for node in cols.findall(qn('col')):
            try:
                if int(node.get('min')) > column:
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

def _split_and_widen(col: etree._Element, required_widths: Dict[int, float], default_width: float) -> int:
    try:
        minimum = int(col.get('min'))
        maximum = int(col.get('max'))
    except (TypeError, ValueError):
        return 0
    width = _layout___float_or_none(col.get('width'))
    explicit_width = min(width, MAX_COLUMN_WIDTH) if width is not None and width > 0 else None
    hidden = ooxml.is_true_attribute(col, 'hidden')
    base_width = 0.0 if hidden else explicit_width if explicit_width is not None else default_width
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
        clone = _layout___clone(col)
        clone.set('min', str(run_start))
        clone.set('max', str(column - 1))
        run_width = desired[run_start - minimum]
        if run_width is not None:
            clone.set('width', _format_width(run_width))
            clone.set('customWidth', '1')
        else:
            for name in ('width', 'customWidth'):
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
    text = '%.2f' % width
    return text.rstrip('0').rstrip('.') if '.' in text else text

def _layout__rewrite_worksheet(worksheet_root: etree._Element, plan: A4PagePlan) -> None:
    for properties in _ensure_worksheet_elements(worksheet_root, 'sheetPr'):
        page_properties = properties.find(qn('pageSetUpPr'))
        if page_properties is None:
            page_properties = etree.SubElement(properties, qn('pageSetUpPr'))
        page_properties.set('fitToPage', '1')
    rewrite_views(worksheet_root, page_break_preview=True)
    for options in _ensure_worksheet_elements(worksheet_root, 'printOptions'):
        options.set('horizontalCentered', '1')
        options.set('gridLines', '0')
    for margins in _ensure_worksheet_elements(worksheet_root, 'pageMargins'):
        margins.set('left', _margin(rules.get_target_left_margin_inches()))
        margins.set('right', _margin(rules.get_target_right_margin_inches()))
        margins.set('top', _margin(rules.get_target_top_margin_inches()))
        margins.set('bottom', _margin(rules.get_target_bottom_margin_inches()))
        margins.set('header', _margin(rules.get_target_header_margin_inches()))
        margins.set('footer', _margin(rules.get_target_footer_margin_inches()))
    for setup in _ensure_worksheet_elements(worksheet_root, 'pageSetup'):
        setup.set('paperSize', str(rules.A4_PAPER_SIZE))
        for name in ('paperWidth', 'paperHeight', 'scale'):
            if name in setup.attrib:
                del setup.attrib[name]
        setup.set('orientation', 'portrait' if plan.orientation == PageOrientation.PORTRAIT else 'landscape')
        setup.set('fitToWidth', '1')
        setup.set('fitToHeight', str(plan.fit_to_height))
    for header_footer in worksheet_root.findall(qn('headerFooter')):
        _clean_header_footer(header_footer)
    for breaks in worksheet_root.findall(qn('colBreaks')):
        worksheet_root.remove(breaks)

def rewrite_views(worksheet_root: etree._Element, page_break_preview: bool) -> None:
    for views in _ensure_worksheet_elements(worksheet_root, 'sheetViews'):
        if views.find(qn('sheetView')) is None:
            view = etree.Element(qn('sheetView'))
            view.set('workbookViewId', '0')
            views.insert(0, view)
        for view in views.findall(qn('sheetView')):
            view.set('showZeros', '0')
            if page_break_preview:
                view.set('view', 'pageBreakPreview')

def read_existing_print_areas(workbook_root: etree._Element, local_sheet_index: int, used_bounds: Optional[SheetBounds]=None) -> List[SheetBounds]:
    defined = None
    for container in _find_defined_name_containers(workbook_root):
        for node in container.findall(qn('definedName')):
            if _layout___int_or_none(node.get('localSheetId')) != local_sheet_index:
                continue
            if (node.get('name') or '').lower() != '_xlnm.print_area':
                continue
            defined = node
            break
        if defined is not None:
            break
    formula = (defined.text or '').strip() if defined is not None else ''
    if not formula:
        return []
    fallback = used_bounds if used_bounds is not None and (not used_bounds.is_empty) else SheetBounds(1, 1, 1, 1, False)
    areas: List[SheetBounds] = []
    for segment in split_print_areas(formula):
        bang = segment.rfind('!')
        range_text = segment[bang + 1:].strip() if bang >= 0 else segment
        area = _try_parse_print_area_range(range_text, fallback)
        if area is None:
            return []
        areas.append(area)
    return areas

def _try_parse_print_area_range(range_text: str, fallback: SheetBounds) -> Optional[SheetBounds]:
    text = range_text.strip()
    separator = text.find(':')
    first = text[:separator] if separator >= 0 else text
    second = text[separator + 1:] if separator >= 0 else text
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
    return SheetBounds(min(min_row, max_row), max(min_row, max_row), min(min_column, max_column), max(min_column, max_column), False)

def _try_parse_print_area_endpoint(token: str) -> Optional[Tuple[Optional[int], Optional[int]]]:
    text = token.replace('$', '').strip()
    if not text:
        return None
    if text.isdigit():
        value = int(text)
        return (value, None) if value >= 1 else None
    if text.isascii() and text.isalpha():
        try:
            return (None, ooxml.column_name_to_index(text))
        except ooxml.WorkbookFormatError:
            return None
    try:
        row, column = ooxml.parse_cell_reference(token)
    except ooxml.WorkbookFormatError:
        return None
    return (row, column)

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
            if in_quote and index + 1 < length and (formula[index + 1] == "'"):
                index += 2
                continue
            in_quote = not in_quote
        elif character == ',' and (not in_quote):
            _add_segment(segments, formula[start:index])
            start = index + 1
        index += 1
    _add_segment(segments, formula[start:])
    return segments

def _add_segment(segments: List[str], segment: str) -> None:
    trimmed = segment.strip()
    if trimmed:
        segments.append(trimmed)

def ensure_defined_names(workbook_root: etree._Element, local_sheet_index: int, plan: A4PagePlan) -> None:
    entries: List[Tuple[str, str]] = []
    if plan.print_area_formula:
        entries.append(('_xlnm.Print_Area', plan.print_area_formula))
    if plan.print_titles_formula:
        entries.append(('_xlnm.Print_Titles', plan.print_titles_formula))
    if not entries:
        return
    containers = _ensure_defined_name_containers(workbook_root)
    for name, formula in entries:
        for container in containers:
            existing = None
            for node in container.findall(qn('definedName')):
                if _layout___int_or_none(node.get('localSheetId')) != local_sheet_index:
                    continue
                if (node.get('name') or '').lower() == name.lower():
                    existing = node
                    break
            if existing is None:
                element = etree.SubElement(container, qn('definedName'))
                element.set('name', name)
                element.set('localSheetId', str(local_sheet_index))
                element.text = formula
            elif name == '_xlnm.Print_Titles':
                _merge_print_titles(existing, formula)

def _merge_print_titles(existing: etree._Element, row_formula: str) -> None:
    current = (existing.text or '').strip()
    if not current:
        existing.text = row_formula
        return
    for segment in split_print_areas(current):
        bang = segment.rfind('!')
        range_text = (segment[bang + 1:] if bang >= 0 else segment).strip()
        if any((character.isdigit() for character in range_text)):
            return
    existing.text = current + ',' + row_formula

def _ensure_defined_name_containers(workbook_root: etree._Element) -> List[etree._Element]:
    direct = workbook_root.find(qn('definedNames'))
    if direct is not None:
        return [direct]
    alternates = [alternate for alternate in workbook_root.findall('{%s}AlternateContent' % _MC_NS) if any((branch.tag in ('{%s}Choice' % _MC_NS, '{%s}Fallback' % _MC_NS) and branch.find(qn('definedNames')) is not None for branch in alternate))]
    if alternates:
        containers: List[etree._Element] = []
        for alternate in alternates:
            for branch in alternate:
                if branch.tag not in ('{%s}Choice' % _MC_NS, '{%s}Fallback' % _MC_NS):
                    continue
                names = branch.find(qn('definedNames'))
                if names is None:
                    names = etree.Element(qn('definedNames'))
                    ooxml.insert_workbook_element_in_order(branch, names)
                containers.append(names)
        return containers
    created = etree.Element(qn('definedNames'))
    ooxml.insert_workbook_element_in_order(workbook_root, created)
    return [created]

def _find_defined_name_containers(workbook_root: etree._Element):
    direct = workbook_root.find(qn('definedNames'))
    if direct is not None:
        yield direct
        return
    for alternate in workbook_root.findall('{%s}AlternateContent' % _MC_NS):
        for branch in alternate:
            if branch.tag not in ('{%s}Choice' % _MC_NS, '{%s}Fallback' % _MC_NS):
                continue
            for names in branch.findall(qn('definedNames')):
                yield names

def _ensure_worksheet_elements(worksheet_root: etree._Element, name: str) -> List[etree._Element]:
    target = qn(name)
    existing = list(worksheet_root.findall(target))
    for alternate in worksheet_root.findall('{%s}AlternateContent' % _MC_NS):
        for branch in alternate:
            if branch.tag in ('{%s}Choice' % _MC_NS, '{%s}Fallback' % _MC_NS):
                existing.extend(branch.findall(target))
    if existing:
        return existing
    element = etree.Element(target)
    ooxml.insert_worksheet_element_in_order(worksheet_root, element)
    return [element]

def _clean_header_footer(header_footer: etree._Element) -> None:
    for name in _HEADER_FOOTER_ORDER:
        for slot in header_footer.findall(name):
            original = slot.text or ''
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
        if not section_has_text and (not value.isspace()):
            if not section_has_font:
                result.append('&"%s,Regular"' % rules.get_target_western_font_name())
                section_has_font = True
            section_has_text = True
        result.append(value)
    while position < length:
        character = text[position]
        if character != '&':
            append_text(character)
            position += 1
            continue
        if position + 1 >= length:
            append_text(character)
            position += 1
            continue
        following = text[position + 1]
        if following == '&':
            append_text('&')
            append_text('&')
            position += 2
            continue
        if following in 'LCRlcr':
            result.append('&' + following)
            section_has_font = False
            section_has_text = False
            position += 2
            continue
        if following in 'Kk' and position + 7 < length:
            token = text[position + 2:position + 8]
            if _is_hex_color(token) or _is_theme_color(token):
                position += 8
                continue
        if following == '"':
            closing = text.find('"', position + 2)
            if closing > position:
                result.append(_normalize_header_footer_font(text[position + 2:closing]))
                section_has_font = True
                position = closing + 1
                continue
        if following.isascii() and following.isalnum():
            control = _HEADER_FOOTER_CONTROL_CODE.match(text, position)
            if control is not None:
                result.append(control.group(0))
                position = control.end()
                continue
        result.append(character)
        position += 1
    return ''.join(result)

def _is_hex_color(value: str) -> bool:
    return len(value) == 6 and all((character in '0123456789abcdefABCDEF' for character in value))

def _is_theme_color(value: str) -> bool:
    """Excel 主题色格式：两位十进制主题色索引 + 加号或减号 + 三位十进制明暗偏移。"""
    return len(value) == 6 and value[0].isdigit() and value[1].isdigit() and (value[2] in '+-') and value[3:].isdigit()

def _normalize_header_footer_font(font_spec: str) -> str:
    comma = font_spec.find(',')
    style = font_spec[comma + 1:] if comma >= 0 else ''
    bold = 'bold' in style.lower() or '加粗' in style or '粗体' in style
    italic = 'italic' in style.lower() or '倾斜' in style or '斜体' in style
    style_name = 'Bold Italic' if bold and italic else 'Bold' if bold else 'Italic' if italic else 'Regular'
    return '&"%s,%s"' % (rules.get_target_western_font_name(), style_name)

def _margin(inches: float) -> str:
    return '%.4f' % inches

def _layout___clone(element: etree._Element) -> etree._Element:
    return etree.fromstring(etree.tostring(element))

def _layout___float_or_none(text: Optional[str]) -> Optional[float]:
    if text is None:
        return None
    try:
        return float(text.strip())
    except ValueError:
        return None

def _layout___int_or_none(text: Optional[str]) -> Optional[int]:
    if text is None:
        return None
    try:
        return int(text.strip())
    except ValueError:
        return None
_ns_layout = types.SimpleNamespace(A4PagePlan=A4PagePlan, ColumnAnalysisResult=ColumnAnalysisResult, DEFAULT_COLUMN_WIDTH=DEFAULT_COLUMN_WIDTH, Dict=Dict, Enum=Enum, LANDSCAPE_USABLE_HEIGHT=LANDSCAPE_USABLE_HEIGHT, LANDSCAPE_USABLE_WIDTH=LANDSCAPE_USABLE_WIDTH, List=List, MAX_COLUMN_WIDTH=MAX_COLUMN_WIDTH, Optional=Optional, PORTRAIT_USABLE_HEIGHT=PORTRAIT_USABLE_HEIGHT, PORTRAIT_USABLE_WIDTH=PORTRAIT_USABLE_WIDTH, PageOrientation=PageOrientation, Sequence=Sequence, SheetBounds=SheetBounds, Tuple=Tuple, _HEADER_FOOTER_CONTROL_CODE=_HEADER_FOOTER_CONTROL_CODE, _HEADER_FOOTER_ORDER=_HEADER_FOOTER_ORDER, _MC_NS=_MC_NS, _add_segment=_add_segment, _build_print_titles_formula=_build_print_titles_formula, _clean_header_footer=_clean_header_footer, _clone=_layout___clone, _ensure_defined_name_containers=_ensure_defined_name_containers, _ensure_worksheet_elements=_ensure_worksheet_elements, _find_defined_name_containers=_find_defined_name_containers, _float_or_none=_layout___float_or_none, _format_width=_format_width, _int_or_none=_layout___int_or_none, _is_hex_color=_is_hex_color, _is_theme_color=_is_theme_color, _is_wide=_is_wide, _margin=_margin, _measure_area=_measure_area, _merge_print_titles=_merge_print_titles, _normalize_header_footer_font=_normalize_header_footer_font, _read_column_widths=_read_column_widths, _read_display_text=_read_display_text, _resolve_print_title_rows=_resolve_print_title_rows, _split_and_widen=_split_and_widen, _try_parse_print_area_endpoint=_try_parse_print_area_endpoint, _try_parse_print_area_range=_try_parse_print_area_range, analysis=_ns_analysis, analyze_layout=analyze_layout, clean_header_footer_text=clean_header_footer_text, dataclass=dataclass, ensure_defined_names=ensure_defined_names, etree=etree, ooxml=_ns_ooxml, qn=qn, re=re, read_existing_print_areas=read_existing_print_areas, rewrite_views=rewrite_views, rewrite_worksheet=_layout__rewrite_worksheet, rules=_ns_rules, split_print_areas=split_print_areas, widen_columns=widen_columns)

# ===== 来源模块：printer_settings.py =====
import posixpath
import struct
from typing import Dict, Optional
from lxml import etree
ooxml = _ns_ooxml
qn = qn
rel_qn = rel_qn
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
_DM_ORIENTATION = 1
_DM_PAPERSIZE = 2
_PLAUSIBLE_SIZES = frozenset({124, 126, 128, 148, 156, 180, 212, 218, 220, 222})
_ORIENTATION_PORTRAIT = 1
_ORIENTATION_LANDSCAPE = 2
_A4_PAPER_SIZE = 9
_A4_SHORT_EDGE = 2100
_A4_LONG_EDGE = 2970

class DevModeLayout:
    """printerSettings 里 DEVMODE 头的只读视图。"""
    __slots__ = ('orientation', 'paper_size', 'paper_length', 'paper_width')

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
    size = struct.unpack_from('<H', data, _OFF_SIZE)[0]
    extra = struct.unpack_from('<H', data, _OFF_DRIVER_EXTRA)[0]
    if size not in _PLAUSIBLE_SIZES:
        return None
    if size + extra != len(data):
        return None
    return DevModeLayout(orientation=struct.unpack_from('<h', data, _OFF_ORIENTATION)[0], paper_size=struct.unpack_from('<h', data, _OFF_PAPER_SIZE)[0], paper_length=struct.unpack_from('<h', data, _OFF_PAPER_LENGTH)[0], paper_width=struct.unpack_from('<h', data, _OFF_PAPER_WIDTH)[0])

def _patch_devmode(data: bytes, landscape: bool) -> Optional[bytes]:
    """就地改写方向与纸张，返回新字节；结构不可信时返回 None。"""
    layout = read_devmode(data)
    if layout is None:
        return None
    mutable = bytearray(data)
    fields = struct.unpack_from('<I', mutable, _OFF_FIELDS)[0]
    orientation = _ORIENTATION_LANDSCAPE if landscape else _ORIENTATION_PORTRAIT
    struct.pack_into('<h', mutable, _OFF_ORIENTATION, orientation)
    fields |= _DM_ORIENTATION
    struct.pack_into('<h', mutable, _OFF_PAPER_SIZE, _A4_PAPER_SIZE)
    fields |= _DM_PAPERSIZE
    if layout.paper_length or layout.paper_width:
        struct.pack_into('<h', mutable, _OFF_PAPER_LENGTH, _A4_LONG_EDGE)
        struct.pack_into('<h', mutable, _OFF_PAPER_WIDTH, _A4_SHORT_EDGE)
    struct.pack_into('<I', mutable, _OFF_FIELDS, fields)
    return bytes(mutable)

def _read_part_relationships(archive, part_path: str) -> Dict[str, str]:
    """读取某个部件的关系表，返回 Id -> 包内部件路径。"""
    rels_path = ooxml.get_part_rels_path(part_path)
    if rels_path not in set(archive.namelist()):
        return {}
    root = ooxml.load_xml_entry(archive, rels_path)
    resolved: Dict[str, str] = {}
    for relationship in ooxml._rels_relationships(root):
        if relationship.get('TargetMode') == 'External':
            continue
        relationship_id = relationship.get('Id')
        target = relationship.get('Target')
        if not relationship_id or not target:
            continue
        resolved[relationship_id] = ooxml.resolve_part_path(part_path, target, relationship.get('TargetMode'))
    return resolved

def resolve_printer_settings_path(archive, worksheet_part_path: str, worksheet_root: etree._Element) -> Optional[str]:
    """按 pageSetup 的 r:id 找到 printerSettings 部件路径。"""
    setup = worksheet_root.find(qn('pageSetup'))
    if setup is None:
        return None
    relationship_id = setup.get(rel_qn('id'))
    if not relationship_id:
        return None
    target = _read_part_relationships(archive, worksheet_part_path).get(relationship_id)
    if target is None or target not in set(archive.namelist()):
        return None
    return target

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
        setup = document.find(qn('pageSetup'))
        if setup is None:
            continue
        path = resolve_printer_settings_path(archive, part.entry_path, document)
        if path is None:
            continue
        layout = read_devmode(archive.read(path))
        if layout is None:
            continue
        declared = setup.get('orientation') or 'portrait'
        expected = _ORIENTATION_LANDSCAPE if declared == 'landscape' else _ORIENTATION_PORTRAIT
        if layout.orientation != expected:
            conflicts.append((part.name, declared, layout.orientation))
    return conflicts
_ns_printer_settings = types.SimpleNamespace(DevModeLayout=DevModeLayout, Dict=Dict, Optional=Optional, _A4_LONG_EDGE=_A4_LONG_EDGE, _A4_PAPER_SIZE=_A4_PAPER_SIZE, _A4_SHORT_EDGE=_A4_SHORT_EDGE, _DM_ORIENTATION=_DM_ORIENTATION, _DM_PAPERSIZE=_DM_PAPERSIZE, _MIN_LENGTH=_MIN_LENGTH, _OFF_DRIVER_EXTRA=_OFF_DRIVER_EXTRA, _OFF_DRIVER_VERSION=_OFF_DRIVER_VERSION, _OFF_FIELDS=_OFF_FIELDS, _OFF_ORIENTATION=_OFF_ORIENTATION, _OFF_PAPER_LENGTH=_OFF_PAPER_LENGTH, _OFF_PAPER_SIZE=_OFF_PAPER_SIZE, _OFF_PAPER_WIDTH=_OFF_PAPER_WIDTH, _OFF_SIZE=_OFF_SIZE, _OFF_SPEC_VERSION=_OFF_SPEC_VERSION, _ORIENTATION_LANDSCAPE=_ORIENTATION_LANDSCAPE, _ORIENTATION_PORTRAIT=_ORIENTATION_PORTRAIT, _PLAUSIBLE_SIZES=_PLAUSIBLE_SIZES, _patch_devmode=_patch_devmode, _read_part_relationships=_read_part_relationships, collect_orientation_conflicts=collect_orientation_conflicts, etree=etree, ooxml=_ns_ooxml, posixpath=posixpath, qn=qn, read_devmode=read_devmode, rel_qn=rel_qn, resolve_printer_settings_path=resolve_printer_settings_path, struct=struct, sync_sheet_orientation=sync_sheet_orientation)

# ===== 来源模块：row_height.py =====
import math
from typing import Dict, List, Optional, Sequence, Set, Tuple
from lxml import etree
ooxml = _ns_ooxml
qn = qn
_row_height__DEFAULT_COLUMN_WIDTH = 8.43
DEFAULT_ROW_HEIGHT = 14.25
MAX_ROW_HEIGHT = 409.0
_LINE_HEIGHT_RATIO = 1.35
_CELL_PADDING = 0.5
_HEIGHT_TOLERANCE = 0.5
_TRUE_VALUES = frozenset({'1', 'true', 'on', 'yes'})

class RowHeightStats:
    """行高调整的统计结果。"""
    __slots__ = ('rows_raised', 'cells_measured')

    def __init__(self, rows_raised: int=0, cells_measured: int=0) -> None:
        self.rows_raised = rows_raised
        self.cells_measured = cells_measured

def _row_height___is_wide(code_point: int) -> bool:
    """全角字符按两个字符宽度计。"""
    return 11904 <= code_point <= 42191 or 44032 <= code_point <= 55215 or 63744 <= code_point <= 64255 or (65281 <= code_point <= 65376) or (65504 <= code_point <= 65510) or (131072 <= code_point <= 205743)

def display_width(text: str) -> float:
    """文本占用的字符宽度，全角算 2。"""
    total = 0.0
    for character in text:
        total += 2.0 if _row_height___is_wide(ord(character)) else 1.0
    return total

def _row_height___float_or_none(value: Optional[str]) -> Optional[float]:
    if value is None or value == '':
        return None
    try:
        return float(value)
    except ValueError:
        return None

def _row_height___int_or_none(value: Optional[str]) -> Optional[int]:
    if value is None or value == '':
        return None
    try:
        return int(value)
    except ValueError:
        return None

def _row_height___read_column_widths(worksheet_root: etree._Element, default_width: float) -> Dict[int, float]:
    """展开 cols 定义，返回列号 -> 字符宽度（隐藏列为 0）。"""
    widths: Dict[int, float] = {}
    cols = worksheet_root.find(qn('cols'))
    if cols is None:
        return widths
    for col in cols.findall(qn('col')):
        minimum = _row_height___int_or_none(col.get('min'))
        maximum = _row_height___int_or_none(col.get('max'))
        if minimum is None or maximum is None:
            continue
        if ooxml.is_true_attribute(col, 'hidden'):
            width = 0.0
        else:
            declared = _row_height___float_or_none(col.get('width'))
            width = declared if declared is not None and declared > 0 else default_width
        for column in range(max(minimum, 1), min(maximum, 16384) + 1):
            widths[column] = width
    return widths

def _read_default_column_width(worksheet_root: etree._Element) -> float:
    sheet_format = worksheet_root.find(qn('sheetFormatPr'))
    if sheet_format is not None:
        declared = _row_height___float_or_none(sheet_format.get('defaultColWidth'))
        if declared is not None and declared > 0:
            return declared
    return _row_height__DEFAULT_COLUMN_WIDTH

def _read_default_row_height(worksheet_root: etree._Element) -> float:
    sheet_format = worksheet_root.find(qn('sheetFormatPr'))
    if sheet_format is not None:
        declared = _row_height___float_or_none(sheet_format.get('defaultRowHeight'))
        if declared is not None and declared > 0:
            return declared
    return DEFAULT_ROW_HEIGHT

def _read_font_sizes(styles_root: Optional[etree._Element]) -> Tuple[List[float], List[int]]:
    """返回 (字号表, cellXfs 的 fontId 表)。样式缺失时按 11pt 兜底。"""
    sizes: List[float] = []
    font_ids: List[int] = []
    if styles_root is None:
        return (sizes, font_ids)
    fonts = styles_root.find(qn('fonts'))
    if fonts is not None:
        for font in fonts.findall(qn('font')):
            size_element = font.find(qn('sz'))
            value = _row_height___float_or_none(size_element.get('val')) if size_element is not None else None
            sizes.append(value if value is not None and value > 0 else 11.0)
    cell_xfs = styles_root.find(qn('cellXfs'))
    if cell_xfs is not None:
        for xf in cell_xfs.findall(qn('xf')):
            font_ids.append(_row_height___int_or_none(xf.get('fontId')) or 0)
    return (sizes, font_ids)

def _cell_font_size(cell: etree._Element, font_sizes: Sequence[float], font_ids: Sequence[int]) -> float:
    style_index = _row_height___int_or_none(cell.get('s')) or 0
    if 0 <= style_index < len(font_ids):
        font_id = font_ids[style_index]
        if 0 <= font_id < len(font_sizes):
            return font_sizes[font_id]
    return 11.0

def _cell_text(cell: etree._Element, shared_strings: Sequence[str]) -> str:
    inline = cell.find(qn('is'))
    if inline is not None:
        return ooxml.read_rich_text(inline)
    value_element = cell.find(qn('v'))
    if value_element is None or value_element.text is None:
        return ''
    if cell.get('t') == 's':
        index = _row_height___int_or_none(value_element.text)
        if index is None or not 0 <= index < len(shared_strings):
            return ''
        return shared_strings[index]
    return value_element.text

def _has_wrap(cell: etree._Element, styles_root: Optional[etree._Element]) -> bool:
    """单元格是否开启自动换行。"""
    if styles_root is None:
        return False
    cell_xfs = styles_root.find(qn('cellXfs'))
    if cell_xfs is None:
        return False
    style_index = _row_height___int_or_none(cell.get('s')) or 0
    entries = cell_xfs.findall(qn('xf'))
    if not 0 <= style_index < len(entries):
        return False
    alignment = entries[style_index].find(qn('alignment'))
    if alignment is None:
        return False
    return (alignment.get('wrapText') or '').strip().lower() in _TRUE_VALUES

def _count_lines(text: str, width_in_characters: float) -> int:
    """估算文本在给定列宽下占用的行数。

    尊重文本里已有的换行符，逐段计算。
    """
    usable = max(1.0, width_in_characters - _CELL_PADDING)
    lines = 0
    for segment in text.split('\n'):
        if not segment:
            lines += 1
            continue
        lines += max(1, int(math.ceil(display_width(segment) / usable)))
    return max(1, lines)

def _read_merges(worksheet_root: etree._Element) -> Tuple[Dict[Tuple[int, int], Tuple[int, int]], Set[Tuple[int, int]]]:
    """返回 (锚点 -> (末行,末列), 被合并覆盖的非锚点集合)。"""
    anchors: Dict[Tuple[int, int], Tuple[int, int]] = {}
    covered: Set[Tuple[int, int]] = set()
    merge_cells = worksheet_root.find(qn('mergeCells'))
    if merge_cells is None:
        return (anchors, covered)
    for merge in merge_cells.findall(qn('mergeCell')):
        reference = merge.get('ref')
        if not reference:
            continue
        try:
            first_row, first_column, last_row, last_column = ooxml.parse_range_reference(reference)
        except (ValueError, IndexError):
            continue
        anchors[first_row, first_column] = (last_row, last_column)
        for row in range(first_row, last_row + 1):
            for column in range(first_column, last_column + 1):
                if (row, column) != (first_row, first_column):
                    covered.add((row, column))
    return (anchors, covered)

def autofit_rows(worksheet_root: etree._Element, shared_strings: Sequence[str], styles_root: Optional[etree._Element]) -> RowHeightStats:
    """把被换行文字撑破的行调高，返回统计结果。"""
    default_width = _read_default_column_width(worksheet_root)
    default_height = _read_default_row_height(worksheet_root)
    column_widths = _row_height___read_column_widths(worksheet_root, default_width)
    font_sizes, font_ids = _read_font_sizes(styles_root)
    anchors, covered = _read_merges(worksheet_root)
    rows: List[etree._Element] = []
    heights: Dict[int, float] = {}
    index = 0
    for row in ooxml.enumerate_analysis_rows(worksheet_root):
        index = ooxml.resolve_row_index(row, index)
        declared = _row_height___float_or_none(row.get('ht'))
        heights[index] = declared if declared is not None else default_height
        rows.append(row)
    if not rows:
        return RowHeightStats()
    required: Dict[int, float] = {}
    measured = 0
    index = 0
    for row in rows:
        index = ooxml.resolve_row_index(row, index)
        if ooxml.is_true_attribute(row, 'hidden'):
            continue
        column = 0
        for cell in ooxml.enumerate_analysis_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            if (index, column) in covered:
                continue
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
                continue
            lines = _count_lines(text, width)
            line_height = _cell_font_size(cell, font_sizes, font_ids) * _LINE_HEIGHT_RATIO
            needed = lines * line_height
            if last_row > index:
                available = sum((heights.get(r, default_height) for r in range(index, last_row + 1)))
                if needed <= available + _HEIGHT_TOLERANCE:
                    continue
                deficit = needed - available
                target = heights.get(index, default_height) + deficit
            else:
                target = needed
            if target > MAX_ROW_HEIGHT + _HEIGHT_TOLERANCE:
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
        row.set('ht', _format_height(target))
        row.set('customHeight', '1')
        heights[index] = target
        raised += 1
    return RowHeightStats(raised, measured)

def _format_height(height: float) -> str:
    text = '%.2f' % height
    return text.rstrip('0').rstrip('.') if '.' in text else text
_ns_row_height = types.SimpleNamespace(DEFAULT_COLUMN_WIDTH=_row_height__DEFAULT_COLUMN_WIDTH, DEFAULT_ROW_HEIGHT=DEFAULT_ROW_HEIGHT, Dict=Dict, List=List, MAX_ROW_HEIGHT=MAX_ROW_HEIGHT, Optional=Optional, RowHeightStats=RowHeightStats, Sequence=Sequence, Set=Set, Tuple=Tuple, _CELL_PADDING=_CELL_PADDING, _HEIGHT_TOLERANCE=_HEIGHT_TOLERANCE, _LINE_HEIGHT_RATIO=_LINE_HEIGHT_RATIO, _TRUE_VALUES=_TRUE_VALUES, _cell_font_size=_cell_font_size, _cell_text=_cell_text, _count_lines=_count_lines, _float_or_none=_row_height___float_or_none, _format_height=_format_height, _has_wrap=_has_wrap, _int_or_none=_row_height___int_or_none, _is_wide=_row_height___is_wide, _read_column_widths=_row_height___read_column_widths, _read_default_column_width=_read_default_column_width, _read_default_row_height=_read_default_row_height, _read_font_sizes=_read_font_sizes, _read_merges=_read_merges, autofit_rows=autofit_rows, display_width=display_width, etree=etree, math=math, ooxml=_ns_ooxml, qn=qn)

# ===== 来源模块：text_block.py =====
import math
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Set, Tuple
from lxml import etree
ooxml = _ns_ooxml
qn = qn
_LINE_HEIGHT_RATIO = _LINE_HEIGHT_RATIO
_cell_font_size = _cell_font_size
_count_lines = _count_lines
_format_height = _format_height
_float_or_none = _row_height___float_or_none
_has_wrap = _has_wrap
_read_column_widths = _row_height___read_column_widths
_read_default_column_width = _read_default_column_width
_read_default_row_height = _read_default_row_height
_read_font_sizes = _read_font_sizes
_read_merges = _read_merges
MAX_ROW_HEIGHT = MAX_ROW_HEIGHT
display_width = display_width
MIN_LINE_COUNT = 5
MAX_MERGE_COLUMN = 255
_text_block___HEIGHT_TOLERANCE = 0.5

@dataclass
class TextBlockStats:
    """说明块调整统计。"""
    __slots__ = ('blocks_adjusted', 'rows_used')
    blocks_adjusted: int
    rows_used: int

@dataclass
class _RowInfo:
    __slots__ = ('index', 'element', 'height', 'hidden', 'has_text')
    index: int
    element: etree._Element
    height: float
    hidden: bool
    has_text: bool

def _letters(reference: str) -> str:
    letters = []
    for char in reference:
        if char.isalpha():
            letters.append(char)
        else:
            break
    return ''.join(letters)

def _text_block___cell_text(cell: etree._Element, shared_strings: Sequence[str]) -> str:
    kind = cell.get('t')
    if kind == 's':
        value = cell.find(qn('v'))
        if value is None or value.text is None:
            return ''
        try:
            index = int(value.text)
        except ValueError:
            return ''
        return shared_strings[index] if 0 <= index < len(shared_strings) else ''
    if kind == 'inlineStr':
        node = cell.find(qn('is'))
        return ooxml.read_rich_text(node) if node is not None else ''
    value = cell.find(qn('v'))
    return value.text or '' if value is not None else ''

def _row_span_end(row: etree._Element) -> Optional[int]:
    """读取 ``spans="1:26"`` 的末列，失败返回 None。"""
    spans = row.get('spans')
    if not spans or ':' not in spans:
        return None
    try:
        _, end = spans.split(':', 1)
        value = int(end)
    except (TypeError, ValueError):
        return None
    if value <= 0:
        return None
    return min(value, MAX_MERGE_COLUMN)

def _row_has_text(row: etree._Element, shared_strings: Sequence[str]) -> bool:
    for cell in ooxml.enumerate_analysis_cells(row):
        if _text_block___cell_text(cell, shared_strings).strip():
            return True
    return False

def _merged_width(column: int, last_column: int, column_widths: Dict[int, float], default_width: float) -> float:
    return sum((column_widths.get(index, default_width) for index in range(column, last_column + 1)))

def _max_line_width(text: str) -> float:
    return max((display_width(line) for line in text.split('\n')), default=0.0)

def _append_merge(worksheet_root: etree._Element, ref: str) -> None:
    node = worksheet_root.find(qn('mergeCells'))
    if node is None:
        node = etree.SubElement(worksheet_root, qn('mergeCells'))
    existing = {child.get('ref') for child in node.findall(qn('mergeCell')) if child.get('ref')}
    if ref in existing:
        return
    element = etree.SubElement(node, qn('mergeCell'))
    element.set('ref', ref)
    node.set('count', str(len(node.findall(qn('mergeCell')))))

def _drop_cell(row: etree._Element, column: int) -> None:
    """删掉合并区里除锚点外的空单元格，避免 Excel 打开时报错。"""
    for cell in list(ooxml.enumerate_analysis_cells(row)):
        reference = cell.get('r')
        if not reference:
            continue
        if ooxml.column_name_to_index(_letters(reference)) == column:
            row.remove(cell)
            return

def _overlaps_merge(anchors: Dict[Tuple[int, int], Tuple[int, int]], first_row: int, last_row: int, first_column: int, last_column: int) -> bool:
    for anchor_row in range(first_row, last_row + 1):
        for anchor_column in range(first_column, last_column + 1):
            if (anchor_row, anchor_column) in anchors:
                return True
    return False

def fit_text_blocks(worksheet_root: etree._Element, shared_strings: Sequence[str], styles_root: Optional[etree._Element]=None) -> TextBlockStats:
    default_width = _read_default_column_width(worksheet_root)
    default_width = default_width if 0 < default_width <= 255.0 else 8.43
    default_height = _read_default_row_height(worksheet_root)
    column_widths = _read_column_widths(worksheet_root, default_width)
    anchors, covered = _read_merges(worksheet_root)
    sizes, font_ids = _read_font_sizes(styles_root) if styles_root is not None else ([], [])
    rows: List[_RowInfo] = []
    lookup: Dict[int, _RowInfo] = {}
    previous_row = 0
    for row in ooxml.enumerate_analysis_rows(worksheet_root):
        previous_row = ooxml.resolve_row_index(row, previous_row)
        height = _float_or_none(row.get('ht'))
        if height is None or not ooxml.is_true_attribute(row, 'customHeight'):
            height = default_height
        info = _RowInfo(index=previous_row, element=row, height=height, hidden=ooxml.is_true_attribute(row, 'hidden'), has_text=_row_has_text(row, shared_strings))
        rows.append(info)
        lookup[previous_row] = info
    adjusted = 0
    used_rows = 0
    sheet_last_column = max(column_widths) if column_widths else 0
    for info in rows:
        for cell in ooxml.enumerate_analysis_cells(info.element):
            reference = cell.get('r')
            if reference:
                sheet_last_column = max(sheet_last_column, ooxml.column_name_to_index(_letters(reference)))
    sheet_last_column = min(sheet_last_column, MAX_MERGE_COLUMN)
    for info in reversed(rows):
        if info.hidden:
            continue
        cells = [cell for cell in ooxml.enumerate_analysis_cells(info.element) if _text_block___cell_text(cell, shared_strings).strip()]
        if len(cells) != 1:
            continue
        cell = cells[0]
        reference = cell.get('r')
        if not reference:
            continue
        text = _text_block___cell_text(cell, shared_strings)
        if text.count('\n') + 1 < MIN_LINE_COUNT:
            continue
        column = ooxml.column_name_to_index(_letters(reference))
        if not _has_wrap(cell, styles_root):
            continue
        anchor = anchors.get((info.index, column))
        if anchor is not None:
            last_row, last_column = anchor
            if (info.index, column) in covered:
                continue
            if _merged_width(column, last_column, column_widths, default_width) <= 0:
                continue
        else:
            if (info.index, column) in covered:
                continue
            last_row = info.index
            span_end = _row_span_end(info.element) or sheet_last_column or column
            last_column = max(span_end, column)
            if last_column == column:
                continue
            if _overlaps_merge(anchors, info.index, info.index, column, last_column):
                continue
        width = _merged_width(column, last_column, column_widths, default_width)
        if width <= 0:
            continue
        font_size = _cell_font_size(cell, sizes, font_ids)
        line_height = font_size * _LINE_HEIGHT_RATIO
        usable_width = max(width - 0.5, 1.0)
        lines = _count_lines(text, usable_width)
        needed = lines * line_height
        target_rows = [lookup.get(index) for index in range(info.index, last_row + 1)]
        if any((target is None for target in target_rows)):
            continue
        current = sum((target.height for target in target_rows))
        if needed <= current + _text_block___HEIGHT_TOLERANCE:
            continue
        if anchor is not None:
            row_count = last_row - info.index + 1
        else:
            row_count = max(1, int(math.ceil(needed / MAX_ROW_HEIGHT)))
            available = 0
            for offset in range(1, row_count):
                following = lookup.get(info.index + offset)
                if following is None or following.hidden or following.has_text:
                    break
                if _overlaps_merge(anchors, following.index, following.index, column, last_column):
                    break
                available += 1
            row_count = min(row_count, 1 + available)
            last_row = info.index + row_count - 1
            target_rows = [lookup[index] for index in range(info.index, last_row + 1)]
        deficit = needed - current
        capacity = sum((max(0.0, MAX_ROW_HEIGHT - target.height) for target in target_rows))
        if deficit > capacity + _text_block___HEIGHT_TOLERANCE:
            continue
        if anchor is None:
            ref = '%s%d:%s%d' % (ooxml.index_to_column_name(column), info.index, ooxml.index_to_column_name(last_column), last_row)
            _append_merge(worksheet_root, ref)
            for offset in range(1, row_count):
                _drop_cell(lookup[info.index + offset].element, column)
        for target in target_rows:
            if deficit <= _text_block___HEIGHT_TOLERANCE:
                break
            cap = MAX_ROW_HEIGHT - target.height
            if cap <= 0:
                continue
            add = min(cap, deficit)
            target.height += add
            deficit -= add
            target.element.set('ht', _format_height(target.height))
            target.element.set('customHeight', '1')
        for target in target_rows:
            if target.element.get('customHeight') != '1':
                target.element.set('ht', _format_height(target.height))
                target.element.set('customHeight', '1')
        adjusted += 1
        used_rows += row_count
    return TextBlockStats(blocks_adjusted=adjusted, rows_used=used_rows)
_ns_text_block = types.SimpleNamespace(Dict=Dict, List=List, MAX_MERGE_COLUMN=MAX_MERGE_COLUMN, MAX_ROW_HEIGHT=MAX_ROW_HEIGHT, MIN_LINE_COUNT=MIN_LINE_COUNT, Optional=Optional, Sequence=Sequence, Set=Set, TextBlockStats=TextBlockStats, Tuple=Tuple, _HEIGHT_TOLERANCE=_text_block___HEIGHT_TOLERANCE, _LINE_HEIGHT_RATIO=_LINE_HEIGHT_RATIO, _RowInfo=_RowInfo, _append_merge=_append_merge, _cell_font_size=_cell_font_size, _cell_text=_text_block___cell_text, _count_lines=_count_lines, _drop_cell=_drop_cell, _float_or_none=_row_height___float_or_none, _format_height=_format_height, _has_wrap=_has_wrap, _letters=_letters, _max_line_width=_max_line_width, _merged_width=_merged_width, _overlaps_merge=_overlaps_merge, _read_column_widths=_row_height___read_column_widths, _read_default_column_width=_read_default_column_width, _read_default_row_height=_read_default_row_height, _read_font_sizes=_read_font_sizes, _read_merges=_read_merges, _row_has_text=_row_has_text, _row_span_end=_row_span_end, dataclass=dataclass, display_width=display_width, etree=etree, fit_text_blocks=fit_text_blocks, math=math, ooxml=_ns_ooxml, qn=qn)

# ===== 来源模块：text_overflow.py =====
import copy
import re
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Set
from lxml import etree
layout = _ns_layout
ooxml = _ns_ooxml
rules = _ns_rules
qn = qn
_CELL_PADDING = _CELL_PADDING
_cell_text = _cell_text
_float_or_none = _row_height___float_or_none
_has_wrap = _has_wrap
_int_or_none = _row_height___int_or_none
_read_column_widths = _row_height___read_column_widths
_read_default_column_width = _read_default_column_width
_read_merges = _read_merges
display_width = display_width
_WIDEN_CAP = rules.COLUMN_TEXT_WIDTH_CAP
_WIDTH_TOLERANCE = 0.5
_NUMERIC_TEXT = re.compile('^[-+]?[\\d,]+(?:\\.\\d+)?(?:[eE][-+]?\\d+)?%?$')

def _is_numeric_text(text: str) -> bool:
    return bool(_NUMERIC_TEXT.match(text.replace(' ', '')))

@dataclass
class OverflowStats:
    """统计结果，便于日志与测试断言。"""
    __slots__ = ('columns_widened', 'cells_wrapped')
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

def _text_overflow___letters(reference: str) -> str:
    return ''.join((character for character in reference if character.isalpha()))

def _style_registry(styles_root: Optional[etree._Element]) -> Dict[bytes, int]:
    if styles_root is None:
        return {}
    xfs = styles_root.find(qn('cellXfs'))
    if xfs is None:
        return {}
    return {etree.tostring(xf, method='c14n'): index for index, xf in enumerate(xfs.findall(qn('xf')))}

def _enable_wrap(cell: etree._Element, styles_root: Optional[etree._Element], registry: Dict[bytes, int]) -> bool:
    """给单元格打开自动换行；复用已存在的等价样式，避免样式表膨胀。"""
    if styles_root is None:
        return False
    xfs = styles_root.find(qn('cellXfs'))
    if xfs is None:
        return False
    styles = xfs.findall(qn('xf'))
    index = _int_or_none(cell.get('s')) or 0
    if not 0 <= index < len(styles):
        return False
    style = styles[index]
    alignment = style.find(qn('alignment'))
    if alignment is not None and ooxml.is_true_attribute(alignment, 'wrapText') and (not ooxml.is_false_attribute(style, 'applyAlignment')):
        return False
    clone = copy.deepcopy(style)
    cloned_alignment = clone.find(qn('alignment'))
    if cloned_alignment is None:
        cloned_alignment = etree.Element(qn('alignment'))
        clone.insert(0, cloned_alignment)
    cloned_alignment.set('wrapText', '1')
    clone.set('applyAlignment', '1')
    signature = etree.tostring(clone, method='c14n')
    target = registry.get(signature)
    if target is None:
        target = len(styles)
        xfs.append(clone)
        xfs.set('count', str(target + 1))
        registry[signature] = target
    if target == index:
        return False
    cell.set('s', str(target))
    return True

def fit_overflowing_text(worksheet_root: etree._Element, shared_strings: Sequence[str], styles_root: Optional[etree._Element]=None, right_boundary: Optional[int]=None) -> OverflowStats:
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
        if ooxml.is_true_attribute(row, 'hidden'):
            continue
        filled = _content_columns(row, shared_strings)
        if not filled:
            continue
        for cell in ooxml.enumerate_analysis_cells(row):
            reference = cell.get('r')
            if not reference:
                continue
            column = ooxml.column_name_to_index(_text_overflow___letters(reference))
            if (index, column) in covered or (index, column) in anchors:
                continue
            text = _cell_text(cell, shared_strings).strip()
            if not text:
                continue
            if _has_wrap(cell, styles_root):
                continue
            if _is_numeric_text(text):
                continue
            available = widths.get(column, default_width)
            if available <= 0:
                continue
            needed = display_width(max(text.split('\n'), key=display_width)) + _CELL_PADDING
            if needed <= available + _WIDTH_TOLERANCE:
                continue
            if column + 1 not in filled:
                if right_boundary is None or column > right_boundary:
                    continue
                edge_width = sum((widths.get(c, default_width) for c in range(column, right_boundary + 1)))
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
            continue
        if _enable_wrap(cell, styles_root, registry):
            stats.cells_wrapped += 1
    return stats
_ns_text_overflow = types.SimpleNamespace(Dict=Dict, List=List, Optional=Optional, OverflowStats=OverflowStats, Sequence=Sequence, Set=Set, _CELL_PADDING=_CELL_PADDING, _NUMERIC_TEXT=_NUMERIC_TEXT, _WIDEN_CAP=_WIDEN_CAP, _WIDTH_TOLERANCE=_WIDTH_TOLERANCE, _cell_text=_cell_text, _content_columns=_content_columns, _enable_wrap=_enable_wrap, _float_or_none=_row_height___float_or_none, _has_wrap=_has_wrap, _int_or_none=_row_height___int_or_none, _is_numeric_text=_is_numeric_text, _letters=_text_overflow___letters, _read_column_widths=_row_height___read_column_widths, _read_default_column_width=_read_default_column_width, _read_merges=_read_merges, _style_registry=_style_registry, copy=copy, dataclass=dataclass, display_width=display_width, etree=etree, fit_overflowing_text=fit_overflowing_text, layout=_ns_layout, ooxml=_ns_ooxml, qn=qn, re=re, rules=_ns_rules)

# ===== 来源模块：xls_support.py =====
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
    vendor = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'vendor')
    if os.path.isdir(vendor) and vendor not in sys.path:
        sys.path.insert(0, vendor)
_ensure_vendor_path()
try:
    import xlrd
    import xlwt
except ImportError as exc:
    raise ImportError('处理 .xls 文件需要 xlrd 和 xlwt；请确认项目 vendor/ 目录完整，或执行 pip install xlrd xlwt。') from exc
ooxml = _ns_ooxml
MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
_xls_support__REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
NS_MAP = {None: MAIN_NS, 'r': _xls_support__REL_NS}

def _xls_support__qn(tag: str) -> str:
    if ':' in tag:
        prefix, local = tag.split(':', 1)
        return '{%s}%s' % (_xls_support__REL_NS if prefix == 'r' else MAIN_NS, local)
    return '{%s}%s' % (MAIN_NS, tag)

class XlsConversionError(Exception):
    """xls 转换失败。"""

def _local(tag: str) -> str:
    return tag.rsplit('}', 1)[-1]

def _child(element: Optional[etree._Element], name: str) -> Optional[etree._Element]:
    if element is None:
        return None
    for child in element:
        if _local(child.tag) == name:
            return child
    return None

def _xls_support___children(element: Optional[etree._Element], name: str) -> List[etree._Element]:
    if element is None:
        return []
    return [child for child in element if _local(child.tag) == name]

def _attr_int(element: Optional[etree._Element], name: str, default: int=0) -> int:
    if element is None:
        return default
    value = element.get(name)
    if value is None:
        return default
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return default

def _attr_float(element: Optional[etree._Element], name: str, default: float=0.0) -> float:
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
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

def _cell_ref(row: int, col: int) -> str:
    return '%s%d' % (ooxml.index_to_column_name(col + 1), row + 1)

def _sheet_prefix(name: str) -> str:
    return ooxml.format_sheet_prefix(name)

def _format_number(value: float) -> str:
    if value != value or value in (float('inf'), float('-inf')):
        return '0'
    if value == int(value) and abs(value) < 1000000000000000.0:
        return str(int(value))
    return repr(value)

def _read_xml(data: bytes) -> etree._Element:
    return etree.fromstring(data)
_BIFF_EOF = 10
_BIFF_BOUNDSHEET = 133
_BIFF_FORMULA = 6
_BIFF_STRING = 519
_BIFF_SHRFMLA = 1212
_BIFF_ARRAY = 545
_BIFF_HEADER = 20
_BIFF_FOOTER = 21
_BIFF_LEFTMARGIN = 38
_BIFF_RIGHTMARGIN = 39
_BIFF_TOPMARGIN = 40
_BIFF_BOTTOMMARGIN = 41
_BIFF_SETUP = 161
_BIFF_PRINTHEADERS = 42
_BIFF_PRINTGRIDLINES = 43
_BIFF_HCENTER = 131
_BIFF_VCENTER = 132
_BIFF_GRIDSET = 130
_BIFF_WSBOOL = 129
_BIFF_WINDOW2 = 574

def _read_workbook_stream(path: str) -> bytes:
    with open(path, 'rb') as handle:
        raw = handle.read()
    if raw[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
        from xlrd.compdoc import CompDoc
        doc = CompDoc(raw, logfile=io.StringIO())
        mem, base, length = doc.locate_named_stream('Workbook')
        if mem is None:
            mem, base, length = doc.locate_named_stream('Book')
        if mem is None:
            raise XlsConversionError('无法在 .xls 文件中找到 Workbook 流。')
        return bytes(mem[base:base + length])
    return raw

def _iter_records(stream: bytes, start: int=0) -> Iterable[Tuple[int, bytes, int]]:
    pos = start
    size = len(stream)
    while pos + 4 <= size:
        opcode, length = struct.unpack_from('<HH', stream, pos)
        data = stream[pos + 4:pos + 4 + length]
        yield (opcode, data, pos)
        pos += 4 + length

def _parse_boundsheets(stream: bytes) -> List[Tuple[int, str]]:
    result: List[Tuple[int, str]] = []
    for opcode, data, _pos in _iter_records(stream):
        if opcode == _BIFF_EOF:
            break
        if opcode == _BIFF_BOUNDSHEET and len(data) >= 8:
            offset = struct.unpack_from('<i', data, 0)[0]
            sheet_type = data[5]
            if sheet_type != 0:
                continue
            try:
                from xlrd.biffh import unpack_unicode
                name = unpack_unicode(data, 6, lenlen=1)
            except Exception:
                name = 'Sheet%d' % (len(result) + 1)
            result.append((offset, name))
    return result

def _decode_formula_result(book: Any, result: bytes) -> Tuple[Optional[str], Any]:
    """返回 (类型, 值)。类型: None/number/bool/error/str/empty。"""
    if len(result) < 8:
        return (None, None)
    if result[6:8] != b'\xff\xff':
        try:
            return ('number', struct.unpack('<d', result)[0])
        except struct.error:
            return (None, None)
    kind = result[0]
    if kind == 0:
        return ('str', None)
    if kind == 1:
        return ('bool', bool(result[2]))
    if kind == 2:
        return ('error', result[2])
    return ('empty', None)
_DECOMPILE_BASE = [None, None]

def _patch_xlrd_formula_decompiler() -> None:
    """修正 xlrd 2.0.2 解译三维区域/单个区域引用的两个缺陷。

    * ``tArea3d`` 分支没有把当前单元格作为相对引用基准传给
      ``get_cell_range_addr``，会导致相对的三维区域引用抛异常。
    * ``rangename2drel`` 对单个单元格也输出 ``A1:A1``。
    """
    from xlrd import formula as xlrd_formula
    if getattr(xlrd_formula, '_dsh_formula_patch', False):
        return
    original_range = xlrd_formula.get_cell_range_addr
    original_rangename2drel = xlrd_formula.rangename2drel

    def get_cell_range_addr(data, pos, bv, reldelta, browx=None, bcolx=None):
        if browx is None and bcolx is None and (_DECOMPILE_BASE[0] is not None):
            browx, bcolx = _DECOMPILE_BASE
        return original_range(data, pos, bv, reldelta, browx, bcolx)

    def rangename2drel(coords, relflags, browx=None, bcolx=None, r1c1=0):
        rlo, rhi, clo, chi = coords
        if rhi == rlo + 1 and chi == clo + 1:
            return xlrd_formula.cellnamerel(rlo, clo, relflags[0], relflags[2], browx, bcolx, r1c1)
        return original_rangename2drel(coords, relflags, browx, bcolx, r1c1)
    xlrd_formula.get_cell_range_addr = get_cell_range_addr
    xlrd_formula.rangename2drel = rangename2drel
    xlrd_formula._dsh_formula_patch = True

def _extract_sheet_data(book: Any, stream: bytes, sheet_offset: int) -> Tuple[Dict[Tuple[int, int], Dict[str, Any]], Dict[str, Any]]:
    """解析一个工作表的公式缓存与打印设置。"""
    formulas: Dict[Tuple[int, int], Dict[str, Any]] = {}
    shared_ranges: List[Tuple[int, int, int, int, bytes]] = []
    array_ranges: List[Tuple[int, int, int, int, bytes]] = []
    settings: Dict[str, Any] = {}
    pending_string: Optional[Dict[str, Any]] = None
    pos = sheet_offset
    size = len(stream)
    while pos + 4 <= size:
        opcode, length = struct.unpack_from('<HH', stream, pos)
        data = stream[pos + 4:pos + 4 + length]
        pos += 4 + length
        if opcode == _BIFF_EOF:
            break
        try:
            if opcode == _BIFF_FORMULA and len(data) >= 22:
                row, col, _xf, result, flags = struct.unpack_from('<HHH8sH', data, 0)
                cce = struct.unpack_from('<H', data, 20)[0]
                tokens = data[22:22 + cce]
                kind, value = _decode_formula_result(book, result)
                info: Dict[str, Any] = {'row': row, 'col': col, 'flags': flags, 'tokens': tokens, 'result_kind': kind, 'result_value': value, 'shared': bool(flags & 8), 'array': bool(flags & 16)}
                formulas[row, col] = info
                if kind == 'str':
                    pending_string = info
            elif opcode == _BIFF_STRING and pending_string is not None:
                try:
                    from xlrd.biffh import unpack_unicode
                    pending_string['result_value'] = unpack_unicode(data, 0, lenlen=2)
                except Exception:
                    pending_string['result_value'] = ''
                pending_string = None
            elif opcode == _BIFF_SHRFMLA and len(data) >= 10:
                row1, row2, col1, col2, _nfmlas, tokslen = struct.unpack_from('<HHBBxBH', data, 0)
                shared_ranges.append((row1, row2, col1, col2, data[10:10 + tokslen]))
            elif opcode == _BIFF_ARRAY and len(data) >= 14:
                row1, row2, col1, col2, _flags, tokslen = struct.unpack_from('<HHBBBxxxxxH', data, 0)
                array_ranges.append((row1, row2, col1, col2, data[14:14 + tokslen]))
            elif opcode == _BIFF_HEADER:
                try:
                    from xlrd.biffh import unpack_unicode
                    settings['header'] = unpack_unicode(data, 0, lenlen=2)
                except Exception:
                    pass
            elif opcode == _BIFF_FOOTER:
                try:
                    from xlrd.biffh import unpack_unicode
                    settings['footer'] = unpack_unicode(data, 0, lenlen=2)
                except Exception:
                    pass
            elif opcode in (_BIFF_LEFTMARGIN, _BIFF_RIGHTMARGIN, _BIFF_TOPMARGIN, _BIFF_BOTTOMMARGIN):
                if len(data) >= 8:
                    value = struct.unpack_from('<d', data, 0)[0]
                    key = {_BIFF_LEFTMARGIN: 'left', _BIFF_RIGHTMARGIN: 'right', _BIFF_TOPMARGIN: 'top', _BIFF_BOTTOMMARGIN: 'bottom'}[opcode]
                    settings[key] = value
            elif opcode == _BIFF_SETUP and len(data) >= 22:
                paper, scale, _start, fit_width, fit_height, options, _hres, _vres = struct.unpack_from('<HHHHHHHH', data, 0)
                settings['paper'] = paper
                settings['scale'] = scale
                settings['fit_width'] = fit_width
                settings['fit_height'] = fit_height
                settings['portrait'] = bool(options & 2)
                settings['print_in_rows'] = bool(options & 1)
                if len(data) >= 34:
                    settings['header_margin'] = struct.unpack_from('<d', data, 16)[0]
                    settings['footer_margin'] = struct.unpack_from('<d', data, 24)[0]
            elif opcode == _BIFF_PRINTHEADERS and len(data) >= 2:
                settings['print_headers'] = bool(struct.unpack_from('<H', data, 0)[0])
            elif opcode == _BIFF_PRINTGRIDLINES and len(data) >= 2:
                settings['print_grid'] = bool(struct.unpack_from('<H', data, 0)[0])
            elif opcode == _BIFF_HCENTER and len(data) >= 2:
                settings['center_h'] = bool(struct.unpack_from('<H', data, 0)[0])
            elif opcode == _BIFF_VCENTER and len(data) >= 2:
                settings['center_v'] = bool(struct.unpack_from('<H', data, 0)[0])
            elif opcode == _BIFF_WSBOOL and len(data) >= 2:
                value = struct.unpack_from('<H', data, 0)[0]
                settings['fit_to_page'] = bool(value & 256)
                settings['grid'] = bool(value & 64)
        except Exception:
            continue
    from xlrd.formula import FMLA_TYPE_ARRAY, FMLA_TYPE_CELL, FMLA_TYPE_SHARED, decompile_formula
    _patch_xlrd_formula_decompiler()
    for (row, col), info in formulas.items():
        tokens = info['tokens']
        fmla_type = FMLA_TYPE_CELL
        base_row, base_col = (row, col)
        if info['shared']:
            chosen = None
            for r1, r2, c1, c2, toks in shared_ranges:
                if r1 <= row <= r2 and c1 <= col <= c2:
                    chosen = toks
                    break
            if chosen is not None:
                tokens = chosen
                fmla_type = FMLA_TYPE_SHARED
        elif info['array']:
            for r1, r2, c1, c2, toks in array_ranges:
                if r1 <= row <= r2 and c1 <= col <= c2:
                    tokens = toks
                    fmla_type = FMLA_TYPE_ARRAY
                    base_row, base_col = (r1, c1)
                    break
        try:
            _DECOMPILE_BASE[0] = base_row
            _DECOMPILE_BASE[1] = base_col
            text = decompile_formula(book, tokens, len(tokens), fmla_type, browx=row if fmla_type == FMLA_TYPE_SHARED else base_row, bcolx=col if fmla_type == FMLA_TYPE_SHARED else base_col)
        except Exception:
            text = ''
        finally:
            _DECOMPILE_BASE[0] = None
            _DECOMPILE_BASE[1] = None
        info['formula'] = text or ''
    return (formulas, settings)

def _rgb_hex(book: Any, colour_index: Optional[int]) -> Optional[str]:
    if colour_index is None:
        return None
    try:
        rgb = book.colour_map.get(int(colour_index))
    except Exception:
        return None
    if not rgb:
        return None
    return 'FF%02X%02X%02X' % tuple(rgb)
_BORDER_STYLES = {0: None, 1: 'thin', 2: 'medium', 3: 'dashed', 4: 'dotted', 5: 'thick', 6: 'double', 7: 'hair', 8: 'mediumDashed', 9: 'dashDot', 10: 'mediumDashDot', 11: 'dashDotDot', 12: 'mediumDashDotDot', 13: 'slantDashDot'}
_H_ALIGN = {0: 'general', 1: 'left', 2: 'center', 3: 'right', 4: 'fill', 5: 'justify', 6: 'centerContinuous', 7: 'distributed'}
_V_ALIGN = {0: 'top', 1: 'center', 2: 'bottom', 3: 'justify', 4: 'distributed'}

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
        self._xf_map: Dict[int, int] = {0: 0}
        self._init_defaults()

    def _init_defaults(self) -> None:
        font = etree.Element(_xls_support__qn('font'))
        default_name = 'Calibri'
        default_size = 11.0
        try:
            default_xf = self.book.xf_list[0]
            default_font = self.book.font_list[default_xf.font_index]
            if getattr(default_font, 'name', None):
                default_name = default_font.name
            if getattr(default_font, 'height', 0):
                default_size = default_font.height / 20.0
        except Exception:
            pass
        etree.SubElement(font, _xls_support__qn('sz')).set('val', _format_number(default_size))
        etree.SubElement(font, _xls_support__qn('name')).set('val', default_name)
        self.fonts.append(font)
        fill0 = etree.Element(_xls_support__qn('fill'))
        etree.SubElement(fill0, _xls_support__qn('patternFill')).set('patternType', 'none')
        self.fills.append(fill0)
        fill1 = etree.Element(_xls_support__qn('fill'))
        etree.SubElement(fill1, _xls_support__qn('patternFill')).set('patternType', 'gray125')
        self.fills.append(fill1)
        border = etree.Element(_xls_support__qn('border'))
        for side in ('left', 'right', 'top', 'bottom', 'diagonal'):
            etree.SubElement(border, _xls_support__qn(side))
        self.borders.append(border)
        self.xfs.append(self._make_xf(0, 0, 0, 0, None, None, None))

    @staticmethod
    def _make_xf(num_fmt_id: int, font_id: int, fill_id: int, border_id: int, alignment: Optional[etree._Element], protection: Optional[etree._Element], xf_attrs: Optional[Dict[str, str]]) -> etree._Element:
        xf = etree.Element(_xls_support__qn('xf'))
        xf.set('numFmtId', str(num_fmt_id))
        xf.set('fontId', str(font_id))
        xf.set('fillId', str(fill_id))
        xf.set('borderId', str(border_id))
        xf.set('xfId', '0')
        if num_fmt_id:
            xf.set('applyNumberFormat', '1')
        if font_id:
            xf.set('applyFont', '1')
        if fill_id:
            xf.set('applyFill', '1')
        if border_id:
            xf.set('applyBorder', '1')
        if alignment is not None:
            xf.set('applyAlignment', '1')
            xf.append(alignment)
        if protection is not None:
            xf.set('applyProtection', '1')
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
        new_xf = self._make_xf(num_fmt_id, font_id, fill_id, border_id, alignment, protection, None)
        index = len(self.xfs)
        self.xfs.append(new_xf)
        self._xf_map[xf_index] = index
        return index

    def _font_id(self, xf: Any) -> int:
        try:
            font = self.book.font_list[xf.font_index]
        except Exception:
            return 0
        name = getattr(font, 'name', '') or 'Calibri'
        height = getattr(font, 'height', 220) or 220
        bold = bool(getattr(font, 'weight', 400) >= 700 or getattr(font, 'bold', False))
        italic = bool(getattr(font, 'italic', False))
        underline = bool(getattr(font, 'underline_type', 0) or getattr(font, 'underlined', 0))
        strike = bool(getattr(font, 'struck_out', False))
        color = _rgb_hex(self.book, getattr(font, 'colour_index', None))
        key = (name, height, bold, italic, underline, strike, color)
        if key in self._font_cache:
            return self._font_cache[key]
        font_el = etree.Element(_xls_support__qn('font'))
        if bold:
            etree.SubElement(font_el, _xls_support__qn('b'))
        if italic:
            etree.SubElement(font_el, _xls_support__qn('i'))
        if underline:
            etree.SubElement(font_el, _xls_support__qn('u'))
        if strike:
            etree.SubElement(font_el, _xls_support__qn('strike'))
        etree.SubElement(font_el, _xls_support__qn('sz')).set('val', _format_number(height / 20.0))
        color_el = etree.SubElement(font_el, _xls_support__qn('color'))
        if color:
            color_el.set('rgb', color)
        else:
            color_el.set('theme', '1')
        etree.SubElement(font_el, _xls_support__qn('name')).set('val', name)
        index = len(self.fonts)
        self.fonts.append(font_el)
        self._font_cache[key] = index
        return index

    def _fill_id(self, xf: Any) -> int:
        bg = getattr(xf, 'background', None)
        if bg is None:
            return 0
        pattern = getattr(bg, 'fill_pattern', 0) or 0
        if not pattern:
            return 0
        fg = _rgb_hex(self.book, getattr(bg, 'pattern_colour_index', None))
        bk = _rgb_hex(self.book, getattr(bg, 'background_colour_index', None))
        key = (fg, bk)
        if key in self._fill_cache:
            return self._fill_cache[key]
        fill = etree.Element(_xls_support__qn('fill'))
        pf = etree.SubElement(fill, _xls_support__qn('patternFill'))
        pf.set('patternType', 'solid')
        if fg:
            etree.SubElement(pf, _xls_support__qn('fgColor')).set('rgb', fg)
        if bk:
            etree.SubElement(pf, _xls_support__qn('bgColor')).set('rgb', bk)
        index = len(self.fills)
        self.fills.append(fill)
        self._fill_cache[key] = index
        return index

    def _border_id(self, xf: Any) -> int:
        border = getattr(xf, 'border', None)
        if border is None:
            return 0
        specs = []
        for side, style_attr, color_attr in (('left', 'left_line_style', 'left_colour_index'), ('right', 'right_line_style', 'right_colour_index'), ('top', 'top_line_style', 'top_colour_index'), ('bottom', 'bottom_line_style', 'bottom_colour_index'), ('diagonal', 'diag_line_style', 'diag_colour_index')):
            specs.append((side, getattr(border, style_attr, 0) or 0, _rgb_hex(self.book, getattr(border, color_attr, None))))
        key = tuple(specs)
        if key in self._border_cache:
            return self._border_cache[key]
        border_el = etree.Element(_xls_support__qn('border'))
        for side, style, color in specs:
            child = etree.SubElement(border_el, _xls_support__qn(side))
            style_name = _BORDER_STYLES.get(style)
            if style_name:
                child.set('style', style_name)
                if color:
                    etree.SubElement(child, _xls_support__qn('color')).set('rgb', color)
        index = len(self.borders)
        self.borders.append(border_el)
        self._border_cache[key] = index
        return index

    def _num_fmt_id(self, xf: Any) -> int:
        try:
            fmt = self.book.format_map.get(xf.format_key)
            if fmt is None:
                return 0
            key = int(getattr(fmt, 'format_key', xf.format_key))
            text = getattr(fmt, 'format_str', '') or ''
        except Exception:
            return 0
        if text.strip().lower() == 'general':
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
        align = getattr(xf, 'alignment', None)
        if align is None:
            return None
        attrs: Dict[str, str] = {}
        hor = _H_ALIGN.get(getattr(align, 'hor_align', 0) or 0)
        ver = _V_ALIGN.get(getattr(align, 'vert_align', 0) or 0)
        if hor and hor != 'general':
            attrs['horizontal'] = hor
        if ver and ver != 'bottom':
            attrs['vertical'] = ver
        if getattr(align, 'text_wrapped', False):
            attrs['wrapText'] = '1'
        rotation = getattr(align, 'rotation', 0) or 0
        if 0 < rotation <= 90:
            attrs['textRotation'] = str(rotation)
        elif rotation == 255:
            attrs['textRotation'] = '255'
        if getattr(align, 'indent_level', 0):
            attrs['indent'] = str(int(align.indent_level))
        if getattr(align, 'shrink_to_fit', False):
            attrs['shrinkToFit'] = '1'
        if not attrs:
            return None
        return etree.Element(_xls_support__qn('alignment'), **attrs)

    def _protection(self, xf: Any) -> Optional[etree._Element]:
        prot = getattr(xf, 'protection', None)
        if prot is None:
            return None
        attrs: Dict[str, str] = {}
        if getattr(prot, 'cell_locked', 1) == 0:
            attrs['locked'] = '0'
        if getattr(prot, 'formula_hidden', 0):
            attrs['hidden'] = '1'
        if not attrs:
            return None
        return etree.Element(_xls_support__qn('protection'), **attrs)

    def build(self) -> etree._Element:
        root = etree.Element(_xls_support__qn('styleSheet'))
        if self.num_fmts:
            num_fmts = etree.SubElement(root, _xls_support__qn('numFmts'))
            num_fmts.set('count', str(len(self.num_fmts)))
            for fmt_id in sorted(self.num_fmts):
                el = etree.SubElement(num_fmts, _xls_support__qn('numFmt'))
                el.set('numFmtId', str(fmt_id))
                el.set('formatCode', self.num_fmts[fmt_id])
        fonts = etree.SubElement(root, _xls_support__qn('fonts'))
        fonts.set('count', str(len(self.fonts)))
        for font in self.fonts:
            fonts.append(font)
        fills = etree.SubElement(root, _xls_support__qn('fills'))
        fills.set('count', str(len(self.fills)))
        for fill in self.fills:
            fills.append(fill)
        borders = etree.SubElement(root, _xls_support__qn('borders'))
        borders.set('count', str(len(self.borders)))
        for border in self.borders:
            borders.append(border)
        style_xfs = etree.SubElement(root, _xls_support__qn('cellStyleXfs'))
        style_xfs.set('count', '1')
        style_xfs.append(self._make_xf(0, 0, 0, 0, None, None, None))
        cell_xfs = etree.SubElement(root, _xls_support__qn('cellXfs'))
        cell_xfs.set('count', str(len(self.xfs)))
        for xf in self.xfs:
            cell_xfs.append(xf)
        cell_styles = etree.SubElement(root, _xls_support__qn('cellStyles'))
        cell_styles.set('count', '1')
        style = etree.SubElement(cell_styles, _xls_support__qn('cellStyle'))
        style.set('name', 'Normal')
        style.set('xfId', '0')
        style.set('builtinId', '0')
        etree.SubElement(root, _xls_support__qn('dxfs')).set('count', '0')
        table_styles = etree.SubElement(root, _xls_support__qn('tableStyles'))
        table_styles.set('count', '0')
        table_styles.set('defaultTableStyle', 'TableStyleMedium2')
        table_styles.set('defaultPivotStyle', 'PivotStyleLight16')
        return root

def _name_formula(book: Any, name_obj: Any, sheet_index: int, sheet_name: str) -> Optional[str]:
    """把 xlrd Name 的引用结果转成 xlsx definedName 公式文本。"""
    result = getattr(name_obj, 'result', None)
    value = getattr(result, 'value', None) if result is not None else None
    if value is None:
        return None
    refs = value if isinstance(value, (list, tuple)) else [value]
    parts: List[str] = []
    sheet_names = book.sheet_names()
    for ref in refs:
        coords = getattr(ref, 'coords', None)
        if not coords:
            continue
        try:
            shtxlo, shtxhi, rowxlo, rowxhi, colxlo, colxhi = coords
        except Exception:
            continue
        target_index = shtxlo if 0 <= shtxlo < len(sheet_names) else sheet_index
        target_name = sheet_names[target_index] if 0 <= target_index < len(sheet_names) else sheet_name
        full_cols = rowxlo == 0 and rowxhi >= 65536
        full_rows = colxlo == 0 and colxhi >= 256
        if full_cols:
            text = '$%s:$%s' % (ooxml.index_to_column_name(colxlo + 1), ooxml.index_to_column_name(colxhi))
        elif full_rows:
            text = '$%d:$%d' % (rowxlo + 1, rowxhi)
        else:
            text = '$%s$%d:$%s$%d' % (ooxml.index_to_column_name(colxlo + 1), rowxlo + 1, ooxml.index_to_column_name(colxhi), rowxhi)
        parts.append('%s!%s' % (_sheet_prefix(target_name), text))
    if not parts:
        return None
    return ','.join(parts)

def _write_xlsx_package(book: Any, out_path: str, sheet_payloads: List[Dict[str, Any]], style_builder: _StyleBuilder, shared_strings: List[str]) -> None:
    workbook = etree.Element(_xls_support__qn('workbook'), nsmap=NS_MAP)
    if getattr(book, 'datemode', 0):
        etree.SubElement(workbook, _xls_support__qn('workbookPr')).set('date1904', '1')
    views = etree.SubElement(workbook, _xls_support__qn('bookViews'))
    view = etree.SubElement(views, _xls_support__qn('workbookView'))
    view.set('xWindow', '0')
    view.set('yWindow', '0')
    view.set('windowWidth', '20000')
    view.set('windowHeight', '12000')
    sheets_el = etree.SubElement(workbook, _xls_support__qn('sheets'))
    for index, payload in enumerate(sheet_payloads):
        sheet = etree.SubElement(sheets_el, _xls_support__qn('sheet'))
        sheet.set('name', payload['name'])
        sheet.set('sheetId', str(index + 1))
        sheet.set(_xls_support__qn('r:id'), 'rId%d' % (index + 1))
        visibility = payload.get('visibility', 0)
        if visibility == 1:
            sheet.set('state', 'hidden')
        elif visibility == 2:
            sheet.set('state', 'veryHidden')
    defined_names = _build_defined_names(book, sheet_payloads)
    if defined_names:
        names_el = etree.SubElement(workbook, _xls_support__qn('definedNames'))
        for name, local_id, formula in defined_names:
            el = etree.SubElement(names_el, _xls_support__qn('definedName'))
            el.set('name', name)
            if local_id is not None:
                el.set('localSheetId', str(local_id))
            el.text = formula
    calc = etree.SubElement(workbook, _xls_support__qn('calcPr'))
    calc.set('calcId', '0')
    calc.set('fullCalcOnLoad', '1')
    rels = etree.Element('Relationships', nsmap={None: PKG_REL_NS})
    for index in range(len(sheet_payloads)):
        rel = etree.SubElement(rels, 'Relationship')
        rel.set('Id', 'rId%d' % (index + 1))
        rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet')
        rel.set('Target', 'worksheets/sheet%d.xml' % (index + 1))
    next_id = len(sheet_payloads) + 1
    rel = etree.SubElement(rels, 'Relationship')
    rel.set('Id', 'rId%d' % next_id)
    rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles')
    rel.set('Target', 'styles.xml')
    next_id += 1
    rel = etree.SubElement(rels, 'Relationship')
    rel.set('Id', 'rId%d' % next_id)
    rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings')
    rel.set('Target', 'sharedStrings.xml')
    root_rels = etree.Element('Relationships', nsmap={None: PKG_REL_NS})
    rel = etree.SubElement(root_rels, 'Relationship')
    rel.set('Id', 'rId1')
    rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument')
    rel.set('Target', 'xl/workbook.xml')
    content_types = etree.Element('Types', nsmap={None: CT_NS})
    default = etree.SubElement(content_types, 'Default')
    default.set('Extension', 'rels')
    default.set('ContentType', 'application/vnd.openxmlformats-package.relationships+xml')
    default = etree.SubElement(content_types, 'Default')
    default.set('Extension', 'xml')
    default.set('ContentType', 'application/xml')
    override = etree.SubElement(content_types, 'Override')
    override.set('PartName', '/xl/workbook.xml')
    override.set('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml')
    for index in range(len(sheet_payloads)):
        override = etree.SubElement(content_types, 'Override')
        override.set('PartName', '/xl/worksheets/sheet%d.xml' % (index + 1))
        override.set('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
    for part, content_type in (('/xl/styles.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'), ('/xl/sharedStrings.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml')):
        override = etree.SubElement(content_types, 'Override')
        override.set('PartName', part)
        override.set('ContentType', content_type)
    shared_root = etree.Element(_xls_support__qn('sst'), nsmap={None: MAIN_NS})
    shared_root.set('count', str(sum((p.get('string_count', 0) for p in sheet_payloads))))
    shared_root.set('uniqueCount', str(len(shared_strings)))
    for text in shared_strings:
        si = etree.SubElement(shared_root, _xls_support__qn('si'))
        t = etree.SubElement(si, _xls_support__qn('t'))
        if text.startswith(' ') or text.endswith(' ') or '\n' in text:
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t.text = text
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as archive:
        archive.writestr('[Content_Types].xml', _xml_bytes(content_types))
        archive.writestr('_rels/.rels', _xml_bytes(root_rels))
        archive.writestr('xl/workbook.xml', _xml_bytes(workbook))
        archive.writestr('xl/_rels/workbook.xml.rels', _xml_bytes(rels))
        archive.writestr('xl/styles.xml', _xml_bytes(style_builder.build()))
        archive.writestr('xl/sharedStrings.xml', _xml_bytes(shared_root))
        for index, payload in enumerate(sheet_payloads):
            archive.writestr('xl/worksheets/sheet%d.xml' % (index + 1), _xml_bytes(payload['root']))

def _build_defined_names(book: Any, sheet_payloads: List[Dict[str, Any]]) -> List[Tuple[str, Optional[int], str]]:
    result: List[Tuple[str, Optional[int], str]] = []
    sheet_names = [payload['name'] for payload in sheet_payloads]
    first_sheet = sheet_names[0] if sheet_names else ''
    for name_obj in getattr(book, 'name_obj_list', []) or []:
        name = getattr(name_obj, 'name', '')
        scope = getattr(name_obj, 'scope', -1)
        if scope != -1:
            continue
        formula = _name_formula(book, name_obj, 0, first_sheet)
        if not formula:
            continue
        if name == 'Print_Area':
            result.append(('_xlnm.Print_Area', None, formula))
        elif name == 'Print_Titles':
            result.append(('_xlnm.Print_Titles', None, formula))
        elif name and (not name.startswith('_xlnm.')):
            result.append((name, None, formula))
    for index, payload in enumerate(sheet_payloads):
        sheet = book.sheet_by_index(index)
        sheet_name = payload['name']
        for name_obj in getattr(book, 'name_obj_list', []) or []:
            name = getattr(name_obj, 'name', '')
            scope = getattr(name_obj, 'scope', -1)
            if scope != index:
                continue
            formula = _name_formula(book, name_obj, index, sheet_name)
            if not formula:
                continue
            if name == 'Print_Area':
                result.append(('_xlnm.Print_Area', index, formula))
            elif name == 'Print_Titles':
                result.append(('_xlnm.Print_Titles', index, formula))
            elif name and (not name.startswith('_xlnm.')):
                result.append((name, index, formula))
    return result

def _build_worksheet_root(book: Any, sheet_index: int, sheet: Any, formulas: Dict[Tuple[int, int], Dict[str, Any]], settings: Dict[str, Any], style_builder: _StyleBuilder, shared_index: Dict[str, int], shared_strings: List[str]) -> Tuple[etree._Element, int]:
    max_row = max(1, getattr(sheet, 'nrows', 0))
    max_col = max(1, getattr(sheet, 'ncols', 0))
    for rlo, rhi, clo, chi in getattr(sheet, 'merged_cells', []) or []:
        max_row = max(max_row, rhi)
        max_col = max(max_col, chi)
    for row, col in formulas:
        max_row = max(max_row, row + 1)
        max_col = max(max_col, col + 1)
    for row in getattr(sheet, 'rowinfo_map', {}) or {}:
        max_row = max(max_row, row + 1)
    for col in getattr(sheet, 'colinfo_map', {}) or {}:
        max_col = max(max_col, col + 1)
    root = etree.Element(_xls_support__qn('worksheet'), nsmap=NS_MAP)
    if settings.get('fit_to_page'):
        sheet_pr = etree.SubElement(root, _xls_support__qn('sheetPr'))
        page_setup_pr = etree.SubElement(sheet_pr, _xls_support__qn('pageSetUpPr'))
        page_setup_pr.set('fitToPage', '1')
    dimension = etree.SubElement(root, _xls_support__qn('dimension'))
    dimension.set('ref', 'A1:%s' % _cell_ref(max_row - 1, max_col - 1))
    sheet_views = etree.SubElement(root, _xls_support__qn('sheetViews'))
    sheet_view = etree.SubElement(sheet_views, _xls_support__qn('sheetView'))
    sheet_view.set('workbookViewId', '0')
    if getattr(sheet, 'show_grid_lines', True) is False:
        sheet_view.set('showGridLines', '0')
    if getattr(sheet, 'show_sheet_headers', True) is False:
        sheet_view.set('showRowColHeaders', '0')
    if getattr(sheet, 'show_zero_values', True) is False:
        sheet_view.set('showZeros', '0')
    if getattr(sheet, 'sheet_selected', False):
        sheet_view.set('tabSelected', '1')
    zoom = getattr(sheet, 'scl_mag_factor', None)
    if zoom and int(zoom) != 100:
        sheet_view.set('zoomScale', str(int(zoom)))
    if getattr(sheet, 'panes_are_frozen', False):
        x_split = int(getattr(sheet, 'vert_split_pos', 0) or 0)
        y_split = int(getattr(sheet, 'horz_split_pos', 0) or 0)
        top_row = int(getattr(sheet, 'horz_split_first_visible', 0) or 0)
        top_col = int(getattr(sheet, 'vert_split_first_visible', 0) or 0)
        if x_split or y_split:
            pane = etree.SubElement(sheet_view, _xls_support__qn('pane'))
            if x_split:
                pane.set('xSplit', str(x_split))
            if y_split:
                pane.set('ySplit', str(y_split))
            pane.set('topLeftCell', _cell_ref(top_row, top_col))
            if x_split and y_split:
                pane.set('activePane', 'bottomRight')
            elif y_split:
                pane.set('activePane', 'bottomLeft')
            else:
                pane.set('activePane', 'topRight')
            pane.set('state', 'frozen')
    fmt_pr = etree.SubElement(root, _xls_support__qn('sheetFormatPr'))
    default_height = getattr(sheet, 'default_row_height', 0) or 0
    fmt_pr.set('defaultRowHeight', _format_number(default_height / 20.0) if default_height else '15')
    default_width = getattr(sheet, 'defcolwidth', None)
    if default_width is None:
        standard_width = getattr(sheet, 'standardwidth', 0) or 0
        default_width = standard_width / 256.0 if standard_width else 8.43
    fmt_pr.set('defaultColWidth', _format_number(float(default_width)))
    col_infos = getattr(sheet, 'colinfo_map', {}) or {}
    if col_infos:
        cols_el = etree.SubElement(root, _xls_support__qn('cols'))
        for col in sorted(col_infos):
            info = col_infos[col]
            width = getattr(info, 'width', 0) or 0
            hidden = bool(getattr(info, 'hidden', False))
            xf_index = getattr(info, 'xf_index', 0) or 0
            style_index = style_builder.style_index(xf_index) if xf_index else 0
            if not width and (not hidden) and (not style_index):
                continue
            col_el = etree.SubElement(cols_el, _xls_support__qn('col'))
            col_el.set('min', str(col + 1))
            col_el.set('max', str(col + 1))
            if width:
                col_el.set('width', _format_number(width / 256.0))
                col_el.set('customWidth', '1')
            if hidden:
                col_el.set('hidden', '1')
            if style_index:
                col_el.set('style', str(style_index))
            level = getattr(info, 'outline_level', 0) or 0
            if level:
                col_el.set('outlineLevel', str(level))
            if getattr(info, 'collapsed', False):
                col_el.set('collapsed', '1')
    sheet_data = etree.SubElement(root, _xls_support__qn('sheetData'))
    string_count = 0
    row_infos = getattr(sheet, 'rowinfo_map', {}) or {}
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
            if formula_info is not None and formula_info.get('formula'):
                cell = etree.Element(_xls_support__qn('c'))
                cell.set('r', _cell_ref(row, col))
                if style_index:
                    cell.set('s', str(style_index))
                f_el = etree.SubElement(cell, _xls_support__qn('f'))
                f_el.text = formula_info['formula']
                kind = formula_info.get('result_kind')
                value = formula_info.get('result_value')
                if kind == 'number' and value is not None:
                    etree.SubElement(cell, _xls_support__qn('v')).text = _format_number(float(value))
                elif kind == 'bool':
                    cell.set('t', 'b')
                    etree.SubElement(cell, _xls_support__qn('v')).text = '1' if value else '0'
                elif kind == 'error':
                    cell.set('t', 'e')
                    etree.SubElement(cell, _xls_support__qn('v')).text = xlrd.error_text_from_code.get(int(value), '#VALUE!')
                elif kind == 'str' and value is not None:
                    cell.set('t', 'str')
                    etree.SubElement(cell, _xls_support__qn('v')).text = str(value)
                cells.append(cell)
                continue
            if cell_type == xlrd.XL_CELL_EMPTY or cell_type == xlrd.XL_CELL_BLANK:
                if style_index:
                    cell = etree.Element(_xls_support__qn('c'))
                    cell.set('r', _cell_ref(row, col))
                    cell.set('s', str(style_index))
                    cells.append(cell)
                continue
            cell = etree.Element(_xls_support__qn('c'))
            cell.set('r', _cell_ref(row, col))
            if style_index:
                cell.set('s', str(style_index))
            if cell_type == xlrd.XL_CELL_TEXT:
                text = '' if cell_value is None else str(cell_value)
                idx = shared_index.get(text)
                if idx is None:
                    idx = len(shared_strings)
                    shared_index[text] = idx
                    shared_strings.append(text)
                cell.set('t', 's')
                etree.SubElement(cell, _xls_support__qn('v')).text = str(idx)
                string_count += 1
            elif cell_type in (xlrd.XL_CELL_NUMBER, xlrd.XL_CELL_DATE):
                if isinstance(cell_value, (int, float)):
                    etree.SubElement(cell, _xls_support__qn('v')).text = _format_number(float(cell_value))
                else:
                    cell.set('t', 'str')
                    etree.SubElement(cell, _xls_support__qn('v')).text = str(cell_value)
            elif cell_type == xlrd.XL_CELL_BOOLEAN:
                cell.set('t', 'b')
                etree.SubElement(cell, _xls_support__qn('v')).text = '1' if cell_value else '0'
            elif cell_type == xlrd.XL_CELL_ERROR:
                cell.set('t', 'e')
                etree.SubElement(cell, _xls_support__qn('v')).text = xlrd.error_text_from_code.get(int(cell_value), '#VALUE!')
            elif cell_value is not None and str(cell_value) != '':
                text = str(cell_value)
                idx = shared_index.get(text)
                if idx is None:
                    idx = len(shared_strings)
                    shared_index[text] = idx
                    shared_strings.append(text)
                cell.set('t', 's')
                etree.SubElement(cell, _xls_support__qn('v')).text = str(idx)
                string_count += 1
            else:
                continue
            cells.append(cell)
        if not cells and row_info is None:
            continue
        row_el = etree.SubElement(sheet_data, _xls_support__qn('row'))
        row_el.set('r', str(row + 1))
        if row_info is not None:
            height = getattr(row_info, 'height', 0) or 0
            if height and (getattr(row_info, 'height_mismatch', False) or getattr(row_info, 'has_default_height', False) or height != (default_height or 255)):
                row_el.set('ht', _format_number(height / 20.0))
                row_el.set('customHeight', '1')
            if getattr(row_info, 'hidden', False):
                row_el.set('hidden', '1')
            xf_index = getattr(row_info, 'xf_index', 0) or 0
            if xf_index:
                row_el.set('s', str(style_builder.style_index(xf_index)))
                row_el.set('customFormat', '1')
            level = getattr(row_info, 'outline_level', 0) or 0
            if level:
                row_el.set('outlineLevel', str(level))
        for cell in cells:
            row_el.append(cell)
    merged = getattr(sheet, 'merged_cells', []) or []
    if merged:
        merge_cells = etree.SubElement(root, _xls_support__qn('mergeCells'))
        merge_cells.set('count', str(len(merged)))
        for rlo, rhi, clo, chi in merged:
            merge_cell = etree.SubElement(merge_cells, _xls_support__qn('mergeCell'))
            merge_cell.set('ref', '%s:%s' % (_cell_ref(rlo, clo), _cell_ref(rhi - 1, chi - 1)))
    if any((k in settings for k in ('center_h', 'center_v', 'print_grid', 'print_headers'))):
        print_options = etree.SubElement(root, _xls_support__qn('printOptions'))
        if settings.get('center_h'):
            print_options.set('horizontalCentered', '1')
        if settings.get('center_v'):
            print_options.set('verticalCentered', '1')
        if settings.get('print_grid'):
            print_options.set('gridLines', '1')
            print_options.set('gridLinesSet', '1')
        if settings.get('print_headers'):
            print_options.set('headings', '1')
    margins = etree.SubElement(root, _xls_support__qn('pageMargins'))
    margins.set('left', _format_number(float(settings.get('left', 0.7))))
    margins.set('right', _format_number(float(settings.get('right', 0.7))))
    margins.set('top', _format_number(float(settings.get('top', 0.75))))
    margins.set('bottom', _format_number(float(settings.get('bottom', 0.75))))
    margins.set('header', _format_number(float(settings.get('header_margin', 0.3))))
    margins.set('footer', _format_number(float(settings.get('footer_margin', 0.3))))
    if 'paper' in settings or 'portrait' in settings or 'fit_width' in settings:
        page_setup = etree.SubElement(root, _xls_support__qn('pageSetup'))
        if 'paper' in settings and settings.get('paper'):
            page_setup.set('paperSize', str(int(settings['paper'])))
        page_setup.set('orientation', 'portrait' if settings.get('portrait', True) else 'landscape')
        if settings.get('fit_to_page'):
            page_setup.set('fitToWidth', str(int(settings.get('fit_width', 1) or 1)))
            page_setup.set('fitToHeight', str(int(settings.get('fit_height', 1) or 1)))
        elif settings.get('scale'):
            page_setup.set('scale', str(int(settings['scale'])))
        if settings.get('print_in_rows'):
            page_setup.set('pageOrder', 'overThenDown')
    if settings.get('header') or settings.get('footer'):
        header_footer = etree.SubElement(root, _xls_support__qn('headerFooter'))
        if settings.get('header'):
            etree.SubElement(header_footer, _xls_support__qn('oddHeader')).text = settings['header']
        if settings.get('footer'):
            etree.SubElement(header_footer, _xls_support__qn('oddFooter')).text = settings['footer']
    return (root, string_count)

def convert_xls_to_xlsx(source_path: str, output_path: str) -> None:
    """把 .xls 转成 .xlsx，保留值、样式、合并、公式、打印区域等。"""
    try:
        with open(source_path, 'rb') as stream:
            head = stream.read(8)
    except OSError as exc:
        raise XlsConversionError('无法读取 .xls 文件：%s' % exc) from exc
    if head[:4] == b'PK\x03\x04':
        try:
            shutil.copyfile(source_path, output_path)
        except OSError as exc:
            raise XlsConversionError('无法复制 .xls（实为 xlsx）文件：%s' % exc) from exc
        return
    try:
        book = xlrd.open_workbook(source_path, formatting_info=True)
    except Exception as exc:
        raise XlsConversionError('无法读取 .xls 文件：%s' % exc) from exc
    try:
        stream = _read_workbook_stream(source_path)
        boundsheets = _parse_boundsheets(stream)
    except Exception:
        boundsheets = []
        stream = b''
    style_builder = _StyleBuilder(book)
    shared_index: Dict[str, int] = {}
    shared_strings: List[str] = []
    sheet_payloads: List[Dict[str, Any]] = []
    boundsheet_offsets = {name: offset for offset, name in boundsheets}
    for index in range(book.nsheets):
        sheet = book.sheet_by_index(index)
        offset = boundsheet_offsets.get(sheet.name, boundsheets[index][0] if index < len(boundsheets) else 0)
        formulas, settings = _extract_sheet_data(book, stream, offset) if stream else ({}, {})
        root, string_count = _build_worksheet_root(book, index, sheet, formulas, settings, style_builder, shared_index, shared_strings)
        sheet_payloads.append({'name': sheet.name, 'root': root, 'visibility': getattr(sheet, 'visibility', 0), 'string_count': string_count})
    _write_xlsx_package(book, output_path, sheet_payloads, style_builder, shared_strings)
_BUILTIN_NUM_FORMATS: Dict[int, str] = {}
try:
    _std = xlwt.Style.StyleCollection._std_num_fmt_list
    for _i in range(0, 23):
        _BUILTIN_NUM_FORMATS[_i] = _std[_i]
    for _i in range(37, 50):
        _BUILTIN_NUM_FORMATS[_i] = _std[23 + _i - 37]
except Exception:
    pass
_XLWT_BORDER_NAMES = {'thin': 1, 'medium': 2, 'dashed': 3, 'dotted': 4, 'thick': 5, 'double': 6, 'hair': 7, 'mediumDashed': 8, 'dashDot': 9, 'mediumDashDot': 10, 'dashDotDot': 11, 'mediumDashDotDot': 12, 'slantDashDot': 13}
_XLWT_H_ALIGN = {'general': 0, 'left': 1, 'center': 2, 'right': 3, 'fill': 4, 'justify': 5, 'centerContinuous': 6, 'distributed': 7}
_XLWT_V_ALIGN = {'top': 0, 'center': 1, 'bottom': 2, 'justify': 3, 'distributed': 4}
_XLS_ERROR_CODES = {'#NULL!': 0, '#DIV/0!': 7, '#VALUE!': 15, '#REF!': 23, '#NAME?': 29, '#NUM!': 36, '#N/A': 42}
_THEME_RGB = {0: 'FFFFFF', 1: '000000', 2: 'E7E6E6', 3: '44546A', 4: '4472C4', 5: 'ED7D31', 6: 'A5A5A5', 7: 'FFC000', 8: '5B9BD5', 9: '70AD47'}

def _nearest_xlwt_colour(rgb: Optional[str], default: int=8) -> int:
    if not rgb:
        return default
    rgb = rgb.strip().lstrip('#')
    if len(rgb) == 8:
        rgb = rgb[2:]
    if len(rgb) != 6:
        return default
    try:
        target = tuple((int(rgb[i:i + 2], 16) for i in (0, 2, 4)))
    except ValueError:
        return default
    palette = getattr(xlwt.Style, 'excel_default_palette_b8', None)
    if not palette:
        return default
    best_index = default
    best_distance = None
    for offset, entry in enumerate(palette):
        candidate = (entry >> 24 & 255, entry >> 16 & 255, entry >> 8 & 255)
        distance = sum(((a - b) ** 2 for a, b in zip(target, candidate)))
        if best_distance is None or distance < best_distance:
            best_distance = distance
            best_index = offset + 8
    return best_index

def _xlsx_colour_index(color_el: Optional[etree._Element]) -> Optional[int]:
    if color_el is None:
        return None
    rgb = color_el.get('rgb')
    if rgb:
        return _nearest_xlwt_colour(rgb)
    theme = color_el.get('theme')
    if theme is not None:
        try:
            theme_index = int(theme)
        except ValueError:
            theme_index = 1
        return _nearest_xlwt_colour(_THEME_RGB.get(theme_index, '000000'))
    indexed = color_el.get('indexed')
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
        num_fmts = _child(styles_root, 'numFmts')
        for fmt in _xls_support___children(num_fmts, 'numFmt'):
            fmt_id = _attr_int(fmt, 'numFmtId', -1)
            code = fmt.get('formatCode')
            if fmt_id >= 0 and code is not None:
                self.num_fmts[fmt_id] = code
        self.fonts = _xls_support___children(_child(styles_root, 'fonts'), 'font')
        self.fills = _xls_support___children(_child(styles_root, 'fills'), 'fill')
        self.borders = _xls_support___children(_child(styles_root, 'borders'), 'border')
        self.xfs = _xls_support___children(_child(styles_root, 'cellXfs'), 'xf')

    def style(self, xf_index: int) -> Any:
        if xf_index in self._cache:
            return self._cache[xf_index]
        style = xlwt.XFStyle()
        if 0 <= xf_index < len(self.xfs):
            xf = self.xfs[xf_index]
            self._apply_font(style, _attr_int(xf, 'fontId', 0))
            self._apply_fill(style, _attr_int(xf, 'fillId', 0))
            self._apply_border(style, _attr_int(xf, 'borderId', 0))
            self._apply_alignment(style, _child(xf, 'alignment'))
            self._apply_protection(style, _child(xf, 'protection'))
            num_fmt_id = _attr_int(xf, 'numFmtId', 0)
            style.num_format_str = self.num_fmts.get(num_fmt_id, _BUILTIN_NUM_FORMATS.get(num_fmt_id, 'General'))
        self._cache[xf_index] = style
        return style

    def _apply_font(self, style: Any, font_id: int) -> None:
        if not 0 <= font_id < len(self.fonts):
            return
        el = self.fonts[font_id]
        font = style.font
        name_el = _child(el, 'name')
        if name_el is not None and name_el.get('val'):
            font.name = name_el.get('val')
        sz_el = _child(el, 'sz')
        if sz_el is not None:
            size = _attr_float(sz_el, 'val', 11.0)
            font.height = int(round(size * 20))
        bold_el = _child(el, 'b')
        if bold_el is not None:
            font.bold = bold_el.get('val') not in ('0', 'false', 'False')
        italic_el = _child(el, 'i')
        if italic_el is not None:
            font.italic = italic_el.get('val') not in ('0', 'false', 'False')
        u_el = _child(el, 'u')
        if u_el is not None:
            val = u_el.get('val')
            font.underline = 2 if val == 'double' else 1
        strike_el = _child(el, 'strike')
        if strike_el is not None:
            font.struck_out = strike_el.get('val') not in ('0', 'false', 'False')
        color = _xlsx_colour_index(_child(el, 'color'))
        if color is not None:
            font.colour_index = color

    def _apply_fill(self, style: Any, fill_id: int) -> None:
        if not 0 <= fill_id < len(self.fills):
            return
        pf = _child(self.fills[fill_id], 'patternFill')
        if pf is None:
            return
        pattern_type = pf.get('patternType') or 'none'
        if pattern_type in ('none', 'gray125'):
            style.pattern.pattern = 0
            return
        style.pattern.pattern = 1
        fg = _xlsx_colour_index(_child(pf, 'fgColor'))
        bg = _xlsx_colour_index(_child(pf, 'bgColor'))
        if fg is not None:
            style.pattern.pattern_fore_colour = fg
        if bg is not None:
            style.pattern.pattern_back_colour = bg

    def _apply_border(self, style: Any, border_id: int) -> None:
        if not 0 <= border_id < len(self.borders):
            return
        el = self.borders[border_id]
        borders = style.borders
        mapping = (('left', 'left', 'left_colour'), ('right', 'right', 'right_colour'), ('top', 'top', 'top_colour'), ('bottom', 'bottom', 'bottom_colour'))
        for tag, attr, colour_attr in mapping:
            side = _child(el, tag)
            if side is None:
                continue
            style_name = side.get('style') or 'none'
            line = _XLWT_BORDER_NAMES.get(style_name, 0)
            setattr(borders, attr, line)
            color = _xlsx_colour_index(_child(side, 'color'))
            if color is not None:
                setattr(borders, colour_attr, color)
        diag = _child(el, 'diagonal')
        if diag is not None and (diag.get('style') or 'none') != 'none':
            borders.diag = _XLWT_BORDER_NAMES.get(diag.get('style') or '', 0)
            color = _xlsx_colour_index(_child(diag, 'color'))
            if color is not None:
                borders.diag_colour = color
            borders.need_diag1 = 1

    def _apply_alignment(self, style: Any, align: Optional[etree._Element]) -> None:
        if align is None:
            return
        alignment = style.alignment
        horizontal = align.get('horizontal')
        if horizontal in _XLWT_H_ALIGN:
            alignment.horz = _XLWT_H_ALIGN[horizontal]
        vertical = align.get('vertical')
        if vertical in _XLWT_V_ALIGN:
            alignment.vert = _XLWT_V_ALIGN[vertical]
        if align.get('wrapText') in ('1', 'true', 'True'):
            alignment.wrap = 1
        rotation = _attr_int(align, 'textRotation', 0)
        if rotation:
            alignment.rota = rotation
        indent = _attr_int(align, 'indent', 0)
        if indent:
            alignment.inde = indent
        if align.get('shrinkToFit') in ('1', 'true', 'True'):
            alignment.shri = 1

    def _apply_protection(self, style: Any, protection: Optional[etree._Element]) -> None:
        if protection is None:
            return
        if protection.get('locked') in ('0', 'false', 'False'):
            style.protection.cell_locked = 0
        if protection.get('hidden') in ('1', 'true', 'True'):
            style.protection.formula_hidden = 1

def _read_zip_xml(archive: zipfile.ZipFile, name: str) -> Optional[etree._Element]:
    try:
        return _read_xml(archive.read(name))
    except KeyError:
        return None

def _parse_relationships(archive: zipfile.ZipFile, path: str) -> Dict[str, str]:
    rels_path = os.path.join(os.path.dirname(path), '_rels', os.path.basename(path) + '.rels').replace('\\', '/')
    root = _read_zip_xml(archive, rels_path)
    result: Dict[str, str] = {}
    if root is None:
        return result
    for rel in root:
        if _local(rel.tag) != 'Relationship':
            continue
        rel_id = rel.get('Id')
        target = rel.get('Target')
        if rel_id and target:
            if target.startswith('/'):
                target = target.lstrip('/')
            else:
                target = os.path.normpath(os.path.join(os.path.dirname(path), target)).replace('\\', '/')
            result[rel_id] = target
    return result

def _parse_shared_strings(root: Optional[etree._Element]) -> List[str]:
    result: List[str] = []
    if root is None:
        return result
    for si in _xls_support___children(root, 'si'):
        parts: List[str] = []
        for t in si.iter(_xls_support__qn('t')):
            if t.text:
                parts.append(t.text)
        result.append(''.join(parts))
    return result

def _parse_cell_value(cell: etree._Element, shared_strings: Sequence[str]) -> Tuple[str, Any]:
    cell_type = cell.get('t') or 'n'
    if cell_type == 'inlineStr':
        is_el = _child(cell, 'is')
        parts = [t.text or '' for t in is_el.iter(_xls_support__qn('t'))] if is_el is not None else []
        return ('str', ''.join(parts))
    v_el = _child(cell, 'v')
    if v_el is None or v_el.text is None:
        return ('empty', None)
    text = v_el.text
    if cell_type == 's':
        try:
            return ('str', shared_strings[int(text)])
        except (ValueError, IndexError):
            return ('str', '')
    if cell_type == 'b':
        return ('bool', text in ('1', 'true', 'True'))
    if cell_type == 'e':
        return ('error', text)
    if cell_type == 'str':
        return ('str', text)
    try:
        number = float(text)
    except ValueError:
        return ('str', text)
    if not math.isfinite(number):
        return ('number', number)
    if number == int(number) and abs(number) < 1000000000000000.0:
        return ('number', int(number))
    return ('number', number)

def _parse_a1_range(ref: str) -> Optional[Tuple[int, int, int, int]]:
    """返回 (r1, r2, c1, c2)，0-based 闭区间。"""
    ref = ref.replace('$', '')
    if ':' in ref:
        first, second = ref.split(':', 1)
    else:
        first = second = ref

    def parse_part(part: str) -> Optional[Tuple[int, int]]:
        match = re.match('^([A-Za-z]+)(\\d+)$', part)
        if match:
            col_text, row_text = match.groups()
            col = ooxml.column_name_to_index(col_text) - 1
            row = int(row_text) - 1
            return (row, col)
        if part.isdigit():
            return (int(part) - 1, 0)
        if re.match('^[A-Za-z]+$', part):
            return (0, ooxml.column_name_to_index(part) - 1)
        return None
    a = parse_part(first)
    b = parse_part(second)
    if a is None or b is None:
        return None
    r1, c1 = a
    r2, c2 = b
    if re.match('^[A-Za-z]+$', first):
        c1 = ooxml.column_name_to_index(first) - 1
        c2 = ooxml.column_name_to_index(second) - 1
        r1, r2 = (0, 65535)
    elif first.isdigit():
        r1, r2 = (int(first) - 1, int(second) - 1)
        c1, c2 = (0, 255)
    return (min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2))

def _split_formula_areas(formula: str) -> List[str]:
    result: List[str] = []
    start = 0
    in_quote = False
    index = 0
    while index < len(formula):
        char = formula[index]
        if char == "'":
            if in_quote and index + 1 < len(formula) and (formula[index + 1] == "'"):
                index += 2
                continue
            in_quote = not in_quote
        elif char == ',' and (not in_quote):
            result.append(formula[start:index])
            start = index + 1
        index += 1
    result.append(formula[start:])
    return [part.strip() for part in result if part.strip()]

def _strip_sheet_prefix(part: str) -> str:
    if '!' in part:
        return part.rsplit('!', 1)[-1]
    return part

def _area_token(area: Tuple[int, int, int, int]) -> bytes:
    r1, r2, c1, c2 = area
    return bytes([37]) + struct.pack('<4H', r1, r2, c1, c2)

def _areas_rpn(formula: str) -> bytes:
    areas: List[Tuple[int, int, int, int]] = []
    for part in _split_formula_areas(formula):
        parsed = _parse_a1_range(_strip_sheet_prefix(part))
        if parsed is not None:
            areas.append(parsed)
    if not areas:
        return b''
    rpn = _area_token(areas[0])
    for area in areas[1:]:
        rpn += _area_token(area) + bytes([16])
    return rpn

def _name_record(name: str, formula: str, local_sheet_index: int, builtin: bool) -> bytes:
    rpn = _areas_rpn(formula)
    if builtin:
        name_bytes = name.encode('latin1')
        options = 32
    else:
        name_bytes = name.encode('utf-16-le')
        options = 0
    payload = struct.pack('<HBBHHH4B', options, 0, len(name_bytes) if builtin else len(name), len(rpn), 0, local_sheet_index + 1, 0, 0, 0, 0)
    if builtin:
        payload += b'\x00' + name_bytes
    else:
        payload += b'\x01' + name_bytes
    payload += rpn
    return struct.pack('<HH', 24, len(payload)) + payload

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
            opcode, length = struct.unpack_from('<HH', data, pos)
            if opcode == 10:
                insert_pos = pos
                break
            pos += 4 + length
        if insert_pos is None:
            return data
        inserted = b''.join(self._extra_name_records)
        output = bytearray(data[:insert_pos] + inserted + data[insert_pos:])
        pos = 0
        while pos + 4 <= len(output):
            opcode, length = struct.unpack_from('<HH', output, pos)
            if opcode == 133 and pos + 8 <= len(output):
                old_offset = struct.unpack_from('<i', output, pos + 4)[0]
                struct.pack_into('<i', output, pos + 4, old_offset + len(inserted))
            elif opcode == 10:
                break
            pos += 4 + length
        return bytes(output)

class _CachedFormulaCell(xlwt.Cell.FormulaCell):

    def __init__(self, rowx: int, colx: int, xf_idx: int, frmla: Any, result_kind: str, result_value: Any) -> None:
        super().__init__(rowx, colx, xf_idx, frmla, 1)
        self.result_kind = result_kind
        self.result_value = result_value

    def _result_bytes(self) -> bytes:
        if self.result_kind == 'number':
            try:
                return struct.pack('<d', float(self.result_value))
            except (TypeError, ValueError):
                return b'\x03\x00\x00\x00\x00\x00\xff\xff'
        if self.result_kind == 'bool':
            return bytes([1, 0, 1 if self.result_value else 0, 0, 0, 0, 255, 255])
        if self.result_kind == 'error':
            code = _ERROR_CODES.get(str(self.result_value), 15)
            return bytes([2, 0, code, 0, 0, 0, 255, 255])
        if self.result_kind == 'str':
            return bytes([0, 0, 0, 0, 0, 0, 255, 255])
        return b'\x03\x00\x00\x00\x00\x00\xff\xff'

    def get_biff_data(self) -> bytes:
        rpn = self.frmla.rpn()
        data = struct.pack('<HHH', self.rowx, self.colx, self.xf_idx) + self._result_bytes() + struct.pack('<HL', self.calc_flags & 3, 0) + rpn
        record = struct.pack('<HH', 6, len(data)) + data
        if self.result_kind == 'str':
            try:
                payload = xlwt.UnicodeUtils.upack2(str(self.result_value or ''))
                record += struct.pack('<HH', 519, len(payload)) + payload
            except Exception:
                pass
        return record
_ERROR_CODES = {'#NULL!': 0, '#DIV/0!': 7, '#VALUE!': 15, '#REF!': 23, '#NAME?': 29, '#NUM!': 36, '#N/A': 42}

def _shift_formula(formula: str, row_delta: int, col_delta: int) -> str:
    if not row_delta and (not col_delta):
        return formula
    pattern = re.compile('(?<![A-Za-z0-9_])(\\$?)([A-Za-z]{1,3})(\\$?)(\\d+)(?![A-Za-z0-9_(!])')

    def replace(match: 're.Match[str]') -> str:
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
        if col < 0 or col > 255 or row < 0 or (row > 65535):
            return '#REF!'
        return '%s%s%s%d' % (col_abs, ooxml.index_to_column_name(col + 1), row_abs, row + 1)
    return pattern.sub(replace, formula)

def _collect_shared_formulas(sheet_root: etree._Element) -> Dict[int, Tuple[str, int, int]]:
    result: Dict[int, Tuple[str, int, int]] = {}
    for cell in sheet_root.iter(_xls_support__qn('c')):
        f_el = _child(cell, 'f')
        if f_el is None:
            continue
        if f_el.get('t') == 'shared':
            si = f_el.get('si')
            text = f_el.text
            if si is not None and text:
                ref = cell.get('r') or 'A1'
                row, col = _parse_ref(ref)
                result[int(si)] = (text, row, col)
    return result

def _parse_ref(ref: str) -> Tuple[int, int]:
    match = re.match('^([A-Za-z]+)(\\d+)$', ref)
    if not match:
        return (0, 0)
    return (int(match.group(2)) - 1, ooxml.column_name_to_index(match.group(1)) - 1)

def _apply_xlsx_sheet(workbook: _XlsWorkbook, sheet_root: etree._Element, worksheet: Any, shared_strings: Sequence[str], style_reader: _XlsxStyleReader) -> None:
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
    cols_el = _child(sheet_root, 'cols')
    for col_el in _xls_support___children(cols_el, 'col'):
        min_col = _attr_int(col_el, 'min', 1) - 1
        max_col = _attr_int(col_el, 'max', 1) - 1
        for col in range(min_col, max_col + 1):
            column = worksheet.col(col)
            width = _attr_float(col_el, 'width', 0.0)
            if width > 0:
                column.width = min(65535, int(round(width * 256)))
            if col_el.get('hidden') in ('1', 'true', 'True'):
                column.hidden = 1
            xf_index = _attr_int(col_el, 'style', 0)
            if xf_index:
                column.set_style(get_style(xf_index))
    shared_masters = _collect_shared_formulas(sheet_root)
    merges = _child(sheet_root, 'mergeCells')
    for merge in _xls_support___children(merges, 'mergeCell'):
        ref = merge.get('ref')
        if not ref or ':' not in ref:
            continue
        first, second = ref.split(':', 1)
        r1, c1 = _parse_ref(first)
        r2, c2 = _parse_ref(second)
        if r2 < r1 or c2 < c1:
            continue
        style_for_merge = xlwt.XFStyle()
        for cell in sheet_root.iter(_xls_support__qn('c')):
            if cell.get('r') == first:
                style_for_merge = get_style(_attr_int(cell, 's', 0))
                break
        worksheet.merge(r1, r2, c1, c2, style_for_merge)
    sheet_data = _child(sheet_root, 'sheetData')
    for row_el in _xls_support___children(sheet_data, 'row'):
        row = _attr_int(row_el, 'r', 1) - 1
        if row < 0:
            continue
        row_obj = worksheet.row(row)
        height = _attr_float(row_el, 'ht', 0.0)
        if height > 0:
            row_obj.height = int(round(height * 20))
            row_obj.height_mismatch = 1
        if row_el.get('hidden') in ('1', 'true', 'True'):
            row_obj.hidden = 1
        row_style = _attr_int(row_el, 's', 0)
        if row_style:
            row_obj.set_style(get_style(row_style))
        for cell in _xls_support___children(row_el, 'c'):
            ref = cell.get('r')
            if not ref:
                continue
            col = _parse_ref(ref)[1]
            xf_index = _attr_int(cell, 's', 0)
            style = get_style(xf_index)
            f_el = _child(cell, 'f')
            if f_el is not None:
                formula_text = f_el.text
                if f_el.get('t') == 'shared':
                    si_text = f_el.get('si')
                    if si_text is not None:
                        try:
                            si = int(si_text)
                        except ValueError:
                            si = -1
                        master = shared_masters.get(si)
                        if master is not None:
                            base_text, base_row, base_col = master
                            formula_text = _shift_formula(base_text, row - base_row, col - base_col)
                if formula_text:
                    try:
                        if formula_text.startswith('='):
                            formula_text = formula_text[1:]
                        formula_obj = xlwt.ExcelFormula.Formula(formula_text)
                        workbook.add_sheet_reference(formula_obj)
                        result_kind, result_value = _parse_cell_value(cell, shared_strings)
                        style_idx = get_style_index(xf_index)
                        cell_obj = _CachedFormulaCell(row, col, style_idx, formula_obj, result_kind, result_value)
                        worksheet.row(row).insert_cell(col, cell_obj)
                        continue
                    except Exception:
                        pass
            value_kind, value = _parse_cell_value(cell, shared_strings)
            if value_kind == 'empty':
                if xf_index:
                    worksheet.write(row, col, None, style)
                continue
            if value_kind == 'error':
                code = _XLS_ERROR_CODES.get(str(value).upper(), 42)
                worksheet.row(row).set_cell_error(col, code, style)
                continue
            if value_kind == 'str':
                worksheet.write(row, col, str(value), style)
            elif value_kind == 'bool':
                worksheet.write(row, col, bool(value), style)
            elif value_kind == 'number':
                worksheet.write(row, col, value, style)
    sheet_views = _child(sheet_root, 'sheetViews')
    sheet_view = _child(sheet_views, 'sheetView') if sheet_views is not None else None
    if sheet_view is not None:
        if sheet_view.get('showGridLines') in ('0', 'false', 'False'):
            worksheet.show_grid = False
        if sheet_view.get('showRowColHeaders') in ('0', 'false', 'False'):
            worksheet.show_headers = False
        if sheet_view.get('showZeros') in ('0', 'false', 'False'):
            worksheet.show_zero_values = False
        pane = _child(sheet_view, 'pane')
        if pane is not None and pane.get('state') in ('frozen', 'frozenSplit'):
            worksheet.panes_frozen = True
            x_split = _attr_int(pane, 'xSplit', 0)
            y_split = _attr_int(pane, 'ySplit', 0)
            if x_split:
                worksheet.vert_split_pos = x_split
            if y_split:
                worksheet.horz_split_pos = y_split
            top_left = pane.get('topLeftCell')
            if top_left:
                top_row, top_col = _parse_ref(top_left)
                worksheet.horz_split_first_visible = top_row
                worksheet.vert_split_first_visible = top_col
    sheet_pr = _child(sheet_root, 'sheetPr')
    page_setup_pr = _child(sheet_pr, 'pageSetUpPr') if sheet_pr is not None else None
    if page_setup_pr is not None and page_setup_pr.get('fitToPage') in ('1', 'true', 'True'):
        worksheet.fit_num_pages = 1
    margins = _child(sheet_root, 'pageMargins')
    if margins is not None:
        worksheet.left_margin = _attr_float(margins, 'left', 0.3)
        worksheet.right_margin = _attr_float(margins, 'right', 0.3)
        worksheet.top_margin = _attr_float(margins, 'top', 0.61)
        worksheet.bottom_margin = _attr_float(margins, 'bottom', 0.37)
        worksheet.header_margin = _attr_float(margins, 'header', 0.1)
        worksheet.footer_margin = _attr_float(margins, 'footer', 0.1)
    print_options = _child(sheet_root, 'printOptions')
    worksheet.print_centered_horz = 0
    worksheet.print_centered_vert = 0
    worksheet.print_grid = 0
    worksheet.print_headers = 0
    if print_options is not None:
        worksheet.print_centered_horz = print_options.get('horizontalCentered') in ('1', 'true', 'True')
        worksheet.print_centered_vert = print_options.get('verticalCentered') in ('1', 'true', 'True')
        if print_options.get('gridLines') in ('1', 'true', 'True'):
            worksheet.print_grid = 1
        if print_options.get('headings') in ('1', 'true', 'True'):
            worksheet.print_headers = 1
    page_setup = _child(sheet_root, 'pageSetup')
    if page_setup is not None:
        paper = _attr_int(page_setup, 'paperSize', 9)
        if paper:
            worksheet.paper_size_code = paper
        orientation = page_setup.get('orientation')
        if orientation:
            worksheet.portrait = orientation == 'portrait'
        if page_setup.get('fitToWidth') is not None:
            worksheet.fit_width_to_pages = _attr_int(page_setup, 'fitToWidth', 1)
        if page_setup.get('fitToHeight') is not None:
            worksheet.fit_height_to_pages = _attr_int(page_setup, 'fitToHeight', 1)
        scale = _attr_int(page_setup, 'scale', 0)
        if scale:
            worksheet.print_scaling = scale
        if page_setup.get('pageOrder') == 'overThenDown':
            worksheet.print_in_rows = 1
    header_footer = _child(sheet_root, 'headerFooter')
    if header_footer is not None:
        odd_header = _child(header_footer, 'oddHeader')
        odd_footer = _child(header_footer, 'oddFooter')
        if odd_header is not None and odd_header.text:
            worksheet._Worksheet__header_str = odd_header.text
        if odd_footer is not None and odd_footer.text:
            worksheet._Worksheet__footer_str = odd_footer.text

def _parse_defined_names(workbook_root: etree._Element) -> List[Tuple[str, Optional[int], str]]:
    result: List[Tuple[str, Optional[int], str]] = []
    names_el = _child(workbook_root, 'definedNames')
    for name_el in _xls_support___children(names_el, 'definedName'):
        name = name_el.get('name')
        text = name_el.text
        if not name or not text:
            continue
        local_text = name_el.get('localSheetId')
        try:
            local = int(local_text) if local_text is not None else None
        except ValueError:
            local = None
        result.append((name, local, text))
    return result

def _add_xlsx_defined_names(workbook: _XlsWorkbook, names: Sequence[Tuple[str, Optional[int], str]]) -> None:
    for name, local, formula in names:
        if name == '_xlnm.Print_Area':
            builtin_name = '\x06'
        elif name == '_xlnm.Print_Titles':
            builtin_name = '\x07'
        else:
            continue
        if local is None:
            continue
        record = _name_record(builtin_name, formula, local, True)
        if len(record) > 4 and len(record) - 4 == struct.unpack_from('<H', record, 2)[0]:
            workbook.add_extra_name(record)

def _xlsx_relationship_map(archive: zipfile.ZipFile, path: str) -> Dict[str, Tuple[str, str]]:
    """返回 Id -> (Type, Target)。"""
    rels_path = os.path.join(os.path.dirname(path), '_rels', os.path.basename(path) + '.rels').replace('\\', '/')
    root = _read_zip_xml(archive, rels_path)
    result: Dict[str, Tuple[str, str]] = {}
    if root is None:
        return result
    for rel in root:
        if _local(rel.tag) != 'Relationship':
            continue
        rel_id = rel.get('Id')
        target = rel.get('Target')
        rel_type = rel.get('Type') or ''
        if not rel_id or not target:
            continue
        if target.startswith('/'):
            resolved = target.lstrip('/')
        else:
            resolved = os.path.normpath(os.path.join(os.path.dirname(path), target)).replace('\\', '/')
        result[rel_id] = (rel_type, resolved)
    return result

def convert_xlsx_to_xls(source_path: str, output_path: str) -> None:
    """把排版后的 .xlsx 转回旧版 .xls。"""
    try:
        with zipfile.ZipFile(source_path) as archive:
            workbook_root = _read_zip_xml(archive, 'xl/workbook.xml')
            if workbook_root is None:
                raise XlsConversionError('缺少 xl/workbook.xml')
            rels = _xlsx_relationship_map(archive, 'xl/workbook.xml')
            workbook = _XlsWorkbook(encoding='utf-8', style_compression=2)
            wb_pr = _child(workbook_root, 'workbookPr')
            if wb_pr is not None and wb_pr.get('date1904') in ('1', 'true', 'True'):
                workbook.dates_1904 = True
            styles_root = _read_zip_xml(archive, 'xl/styles.xml')
            if styles_root is None:
                styles_root = etree.Element(_xls_support__qn('styleSheet'))
            style_reader = _XlsxStyleReader(styles_root)
            shared_root = _read_zip_xml(archive, 'xl/sharedStrings.xml')
            shared_strings = _parse_shared_strings(shared_root)
            sheets_el = _child(workbook_root, 'sheets')
            pending_sheets = []
            for sheet_el in _xls_support___children(sheets_el, 'sheet'):
                name = sheet_el.get('name') or 'Sheet'
                rel_id = sheet_el.get(_xls_support__qn('r:id'))
                rel = rels.get(rel_id) if rel_id else None
                if rel is None:
                    continue
                sheet_path = rel[1]
                sheet_root = _read_zip_xml(archive, sheet_path)
                if sheet_root is None:
                    continue
                worksheet = workbook.add_sheet(name, cell_overwrite_ok=True)
                state = sheet_el.get('state')
                if state == 'veryHidden':
                    worksheet.visibility = 2
                elif state == 'hidden':
                    worksheet.visibility = 1
                pending_sheets.append((sheet_root, worksheet))
            for sheet_root, worksheet in pending_sheets:
                _apply_xlsx_sheet(workbook, sheet_root, worksheet, shared_strings, style_reader)
            _add_xlsx_defined_names(workbook, _parse_defined_names(workbook_root))
            workbook.save(output_path)
    except XlsConversionError:
        raise
    except Exception as exc:
        raise XlsConversionError('xlsx 转 xls 失败：%s' % exc) from exc
_ns_xls_support = types.SimpleNamespace(Any=Any, CT_NS=CT_NS, Dict=Dict, Iterable=Iterable, List=List, MAIN_NS=MAIN_NS, NS_MAP=NS_MAP, Optional=Optional, PKG_REL_NS=PKG_REL_NS, REL_NS=_xls_support__REL_NS, Sequence=Sequence, Tuple=Tuple, XlsConversionError=XlsConversionError, _BIFF_ARRAY=_BIFF_ARRAY, _BIFF_BOTTOMMARGIN=_BIFF_BOTTOMMARGIN, _BIFF_BOUNDSHEET=_BIFF_BOUNDSHEET, _BIFF_EOF=_BIFF_EOF, _BIFF_FOOTER=_BIFF_FOOTER, _BIFF_FORMULA=_BIFF_FORMULA, _BIFF_GRIDSET=_BIFF_GRIDSET, _BIFF_HCENTER=_BIFF_HCENTER, _BIFF_HEADER=_BIFF_HEADER, _BIFF_LEFTMARGIN=_BIFF_LEFTMARGIN, _BIFF_PRINTGRIDLINES=_BIFF_PRINTGRIDLINES, _BIFF_PRINTHEADERS=_BIFF_PRINTHEADERS, _BIFF_RIGHTMARGIN=_BIFF_RIGHTMARGIN, _BIFF_SETUP=_BIFF_SETUP, _BIFF_SHRFMLA=_BIFF_SHRFMLA, _BIFF_STRING=_BIFF_STRING, _BIFF_TOPMARGIN=_BIFF_TOPMARGIN, _BIFF_VCENTER=_BIFF_VCENTER, _BIFF_WINDOW2=_BIFF_WINDOW2, _BIFF_WSBOOL=_BIFF_WSBOOL, _BORDER_STYLES=_BORDER_STYLES, _BUILTIN_NUM_FORMATS=_BUILTIN_NUM_FORMATS, _CachedFormulaCell=_CachedFormulaCell, _DECOMPILE_BASE=_DECOMPILE_BASE, _ERROR_CODES=_ERROR_CODES, _H_ALIGN=_H_ALIGN, _StyleBuilder=_StyleBuilder, _THEME_RGB=_THEME_RGB, _V_ALIGN=_V_ALIGN, _XLS_ERROR_CODES=_XLS_ERROR_CODES, _XLWT_BORDER_NAMES=_XLWT_BORDER_NAMES, _XLWT_H_ALIGN=_XLWT_H_ALIGN, _XLWT_V_ALIGN=_XLWT_V_ALIGN, _XlsWorkbook=_XlsWorkbook, _XlsxStyleReader=_XlsxStyleReader, _add_xlsx_defined_names=_add_xlsx_defined_names, _apply_xlsx_sheet=_apply_xlsx_sheet, _area_token=_area_token, _areas_rpn=_areas_rpn, _attr_float=_attr_float, _attr_int=_attr_int, _build_defined_names=_build_defined_names, _build_worksheet_root=_build_worksheet_root, _cell_ref=_cell_ref, _child=_child, _children=_xls_support___children, _collect_shared_formulas=_collect_shared_formulas, _decode_formula_result=_decode_formula_result, _ensure_vendor_path=_ensure_vendor_path, _extract_sheet_data=_extract_sheet_data, _format_number=_format_number, _iter_records=_iter_records, _local=_local, _name_formula=_name_formula, _name_record=_name_record, _nearest_xlwt_colour=_nearest_xlwt_colour, _parse_a1_range=_parse_a1_range, _parse_boundsheets=_parse_boundsheets, _parse_cell_value=_parse_cell_value, _parse_defined_names=_parse_defined_names, _parse_ref=_parse_ref, _parse_relationships=_parse_relationships, _parse_shared_strings=_parse_shared_strings, _patch_xlrd_formula_decompiler=_patch_xlrd_formula_decompiler, _read_workbook_stream=_read_workbook_stream, _read_xml=_read_xml, _read_zip_xml=_read_zip_xml, _rgb_hex=_rgb_hex, _sheet_prefix=_sheet_prefix, _shift_formula=_shift_formula, _split_formula_areas=_split_formula_areas, _strip_sheet_prefix=_strip_sheet_prefix, _write_xlsx_package=_write_xlsx_package, _xlsx_colour_index=_xlsx_colour_index, _xlsx_relationship_map=_xlsx_relationship_map, _xml_bytes=_xml_bytes, convert_xls_to_xlsx=convert_xls_to_xlsx, convert_xlsx_to_xls=convert_xlsx_to_xls, etree=etree, io=io, math=math, ooxml=_ns_ooxml, os=os, qn=_xls_support__qn, re=re, shutil=shutil, struct=struct, sys=sys, xlrd=xlrd, xlwt=xlwt, zipfile=zipfile)

# ===== 来源模块：planner.py =====
import os
import re
from dataclasses import dataclass, field
from enum import Enum
from typing import Dict, Iterable, List, Optional, Sequence, Set
MAX_OUTPUT_FILE_NAME_LENGTH = 250
FORMATTED_MARKER = '_已排版'
_SUFFIX_PATTERN = re.compile('^(?:\\s*\\(\\d+\\)|_\\d+)*$')

class ProcessingMode(Enum):
    NONE = 0
    NUMBER_FORMAT = 1
    BORDER_UNIFORM = 2

class InputMode(Enum):
    FILES = 'files'
    FOLDER = 'folder'

@dataclass(frozen=True)
class BatchRequest:
    mode: InputMode
    selected_files: Sequence[str] = ()
    selected_folder: Optional[str] = None
    include_subfolders: bool = False
    output_root_directory: Optional[str] = None
    processing_modes: int = 3

@dataclass(frozen=True)
class PlannedFileOperation:
    source_path: str
    output_path: str

@dataclass(frozen=True)
class SingleFileFormatResult:
    source_path: str
    output_path: str
    sheet_count: int
    formatted_cell_count: int
    border_touched_count: int
    warnings: Sequence[str] = field(default_factory=tuple)

@dataclass(frozen=True)
class BatchRunSummary:
    success_count: int
    failure_count: int
    formatted_cell_count: int
    border_touched_count: int
    failed_messages: Sequence[str] = field(default_factory=tuple)
    warnings: Sequence[str] = field(default_factory=tuple)

    @property
    def completion_message(self) -> str:
        text = '成功 %d 个，失败 %d 个。调整数字格式 %d 个单元格，统一边框样式 %d 项。' % (self.success_count, self.failure_count, self.formatted_cell_count, self.border_touched_count)
        if self.warnings:
            text += ' 另有 %d 条保护性提示。' % len(self.warnings)
        return text

class BatchPlanningError(Exception):
    """批处理规划被安全规则拒绝。"""

def resolve_canonical_path(path: str) -> str:
    """解析符号链接后的规范路径，用于覆盖冲突判定。"""
    return os.path.realpath(os.path.abspath(os.path.expanduser(path)))

def _same_path(left: str, right: str) -> bool:
    return os.path.normcase(left) == os.path.normcase(right)

def _ensure_trailing_separator(path: str) -> str:
    return path if path.endswith(os.sep) else path + os.sep

def _is_lock_file(path: str) -> bool:
    return os.path.basename(path).startswith('~$')

def _is_supported_excel_file(path: str) -> bool:
    return os.path.splitext(path)[1].lower() in ('.xlsx', '.xls') and (not _is_lock_file(path))

def _find_formatted_suffix_index(name: str) -> int:
    index = name.rfind(FORMATTED_MARKER)
    if index <= 0:
        return -1
    return index if _SUFFIX_PATTERN.match(name[index + len(FORMATTED_MARKER):]) else -1

def is_formatted_output_name(path: str) -> bool:
    return _find_formatted_suffix_index(os.path.splitext(os.path.basename(path))[0]) > 0

def _with_formatted_suffix(path: str) -> str:
    return _with_file_name_suffix(path, '_2') if is_formatted_output_name(path) else _with_file_name_suffix(path, FORMATTED_MARKER)

def _formatted_output_path(source_path: str, target_path: str) -> str:
    """为源文件生成输出路径。

    旧版 .xls 读取后已经在内存/临时文件中转成 .xlsx 再排版，成品直接输出
    .xlsx，不再额外做一次 xlsx -> xls 转换。其他输入保持原扩展名。
    """
    if os.path.splitext(source_path)[1].lower() == '.xls':
        target_path = os.path.splitext(target_path)[0] + '.xlsx'
    return _with_formatted_suffix(target_path)

def _with_file_name_suffix(path: str, suffix: str) -> str:
    directory = os.path.dirname(path)
    extension = os.path.splitext(path)[1]
    name = os.path.splitext(os.path.basename(path))[0]
    marker_index = _find_formatted_suffix_index(name)
    if marker_index > 0:
        existing_suffix = name[marker_index:]
        suffix = existing_suffix + suffix if len(existing_suffix) + len(suffix) + len(extension) < MAX_OUTPUT_FILE_NAME_LENGTH else FORMATTED_MARKER + suffix
        name = name[:marker_index]
    budget = max(1, MAX_OUTPUT_FILE_NAME_LENGTH - len(suffix) - len(extension))
    if len(name) > budget:
        name = name[:budget].rstrip(' .')
        if not name:
            name = '_'
    return os.path.join(directory, '%s%s%s' % (name, suffix, extension)) if directory else '%s%s%s' % (name, suffix, extension)

def plan_batch(request: BatchRequest) -> List[PlannedFileOperation]:
    if request.processing_modes == ProcessingMode.NONE.value:
        raise BatchPlanningError('至少要选择一种处理类型。')
    _ensure_output_root_is_not_source_root(request)
    if request.mode is InputMode.FILES:
        raw_plan = _collect_file_pairs(request)
    elif request.mode is InputMode.FOLDER:
        raw_plan = _collect_folder_pairs(request)
    else:
        raise BatchPlanningError('未知的输入模式。')
    source_paths: Set[str] = {os.path.normcase(resolve_canonical_path(item.source_path)) for item in raw_plan}
    for item in raw_plan:
        if os.path.normcase(resolve_canonical_path(item.output_path)) in source_paths:
            raise BatchPlanningError('输出路径会覆盖源工作簿：%s' % item.output_path)
    used_outputs: Set[str] = set()
    final_plan: List[PlannedFileOperation] = []
    for item in raw_plan:
        final_plan.append(PlannedFileOperation(item.source_path, _resolve_duplicate_output_path(item.output_path, source_paths, used_outputs)))
    return final_plan

def _ensure_output_root_is_not_source_root(request: BatchRequest) -> None:
    if not request.output_root_directory or not request.output_root_directory.strip():
        return
    output_root = _ensure_trailing_separator(resolve_canonical_path(request.output_root_directory))
    source_roots: List[str] = []
    if request.mode is InputMode.FOLDER and request.selected_folder:
        source_roots.append(_ensure_trailing_separator(resolve_canonical_path(request.selected_folder)))
    elif request.mode is InputMode.FILES:
        for path in request.selected_files:
            if not _is_supported_excel_file(path):
                continue
            directory = os.path.dirname(os.path.abspath(path))
            source_roots.append(_ensure_trailing_separator(resolve_canonical_path(directory)))
    for root in source_roots:
        if _same_path(root, output_root):
            raise BatchPlanningError('输出目录不能与源文件所在目录相同：%s' % request.output_root_directory)

def _collect_file_pairs(request: BatchRequest) -> List[PlannedFileOperation]:
    selected = [path for path in request.selected_files if _is_supported_excel_file(path)]
    if not selected:
        raise BatchPlanningError('至少要选择一个文件。')
    plan: List[PlannedFileOperation] = []
    for source_path in selected:
        if request.output_root_directory and request.output_root_directory.strip():
            target = os.path.join(request.output_root_directory, os.path.basename(source_path))
        else:
            target = source_path
        plan.append(PlannedFileOperation(source_path, _formatted_output_path(source_path, target)))
    return plan

def _collect_folder_pairs(request: BatchRequest) -> List[PlannedFileOperation]:
    paths = sorted((path for path in _enumerate_folder_files(request, ('.xlsx', '.xls')) if _is_supported_excel_file(path)), key=lambda value: value.lower())
    plan: List[PlannedFileOperation] = []
    for path in paths:
        if request.output_root_directory and request.output_root_directory.strip():
            target = os.path.join(request.output_root_directory, os.path.relpath(path, os.path.abspath(request.selected_folder or '.')))
        else:
            target = path
        plan.append(PlannedFileOperation(path, _formatted_output_path(path, target)))
    return plan

def find_skipped_legacy_files(request: BatchRequest) -> List[str]:
    if request.mode is InputMode.FILES:
        paths = list(request.selected_files)
    elif request.mode is InputMode.FOLDER:
        paths = list(_enumerate_folder_files(request, '.xlsm'))
    else:
        raise BatchPlanningError('未知的输入模式。')
    skipped = {path for path in paths if os.path.splitext(path)[1].lower() == '.xlsm' and (not _is_lock_file(path))}
    return sorted(skipped, key=lambda value: value.lower())

def _enumerate_folder_files(request: BatchRequest, extensions) -> Iterable[str]:
    if not request.selected_folder:
        raise BatchPlanningError('文件夹模式必须提供源目录。')
    if isinstance(extensions, str):
        extensions = (extensions,)
    wanted = {extension.lower() for extension in extensions}
    root_dir = os.path.abspath(request.selected_folder)
    lexical_root = _ensure_trailing_separator(root_dir)
    canonical_root = _ensure_trailing_separator(resolve_canonical_path(root_dir))
    canonical_output = _resolve_output_subtree(request.output_root_directory, lexical_root, canonical_root)
    pending = [root_dir]
    visited = {os.path.normcase(canonical_root)}
    while pending:
        current = pending.pop()
        try:
            names = sorted(os.listdir(current))
        except OSError:
            continue
        for name in names:
            full = os.path.join(current, name)
            if not os.path.isfile(full):
                continue
            if os.path.splitext(name)[1].lower() not in wanted:
                continue
            if is_formatted_output_name(full):
                continue
            canonical_file = resolve_canonical_path(full)
            normalized_file = os.path.normcase(canonical_file)
            if not normalized_file.startswith(os.path.normcase(canonical_root)):
                continue
            if canonical_output is not None and normalized_file.startswith(os.path.normcase(canonical_output)):
                continue
            yield full
        if not request.include_subfolders:
            continue
        for name in names:
            sub_dir = os.path.join(current, name)
            if not os.path.isdir(sub_dir) or (os.path.islink(sub_dir) and (not os.path.exists(sub_dir))):
                continue
            canonical_sub = _ensure_trailing_separator(resolve_canonical_path(sub_dir))
            normalized_sub = os.path.normcase(canonical_sub)
            if not normalized_sub.startswith(os.path.normcase(canonical_root)):
                continue
            if canonical_output is not None and normalized_sub.startswith(os.path.normcase(canonical_output)):
                continue
            if normalized_sub in visited:
                continue
            visited.add(normalized_sub)
            pending.append(sub_dir)

def _resolve_output_subtree(output_root: Optional[str], lexical_root: str, canonical_root: str) -> Optional[str]:
    if not output_root or not output_root.strip():
        return None
    full_output = os.path.abspath(output_root)
    canonical_output = _ensure_trailing_separator(resolve_canonical_path(full_output))
    normalized_output = os.path.normcase(canonical_output)
    normalized_root = os.path.normcase(canonical_root)
    if len(canonical_output) <= len(canonical_root) or not normalized_output.startswith(normalized_root):
        return None
    lexical_output = _ensure_trailing_separator(full_output)
    if not os.path.normcase(lexical_output).startswith(os.path.normcase(lexical_root)) and (not normalized_output.startswith(normalized_root)):
        raise BatchPlanningError('输出目录通过目录联结指向源目录内部，可能覆盖源工作簿：%s' % output_root)
    return canonical_output

def _resolve_duplicate_output_path(proposed_path: str, source_paths: Set[str], used_output_paths: Set[str]) -> str:
    canonical_proposed = os.path.normcase(resolve_canonical_path(proposed_path))
    if canonical_proposed not in source_paths and (not os.path.exists(canonical_proposed)) and (canonical_proposed not in used_output_paths):
        used_output_paths.add(canonical_proposed)
        return proposed_path
    formatted = is_formatted_output_name(proposed_path)
    index = 2
    while True:
        candidate = _with_file_name_suffix(proposed_path, '_%d' % index if formatted else ' (%d)' % index)
        canonical_candidate = os.path.normcase(resolve_canonical_path(candidate))
        if canonical_candidate not in source_paths and (not os.path.exists(canonical_candidate)) and (canonical_candidate not in used_output_paths):
            used_output_paths.add(canonical_candidate)
            return candidate
        index += 1

def validate_batch_canonical_paths(plan: Sequence[PlannedFileOperation]) -> None:
    canonical_sources = {os.path.normcase(resolve_canonical_path(item.source_path)) for item in plan}
    canonical_outputs: Set[str] = set()
    for item in plan:
        canonical_output = os.path.normcase(resolve_canonical_path(item.output_path))
        if canonical_output in canonical_sources:
            raise BatchPlanningError('输出路径会覆盖源工作簿：%s' % item.output_path)
        if canonical_output in canonical_outputs:
            raise BatchPlanningError('批处理中存在指向同一文件的重复输出路径：%s' % item.output_path)
        canonical_outputs.add(canonical_output)
_ns_planner = types.SimpleNamespace(BatchPlanningError=BatchPlanningError, BatchRequest=BatchRequest, BatchRunSummary=BatchRunSummary, Dict=Dict, Enum=Enum, FORMATTED_MARKER=FORMATTED_MARKER, InputMode=InputMode, Iterable=Iterable, List=List, MAX_OUTPUT_FILE_NAME_LENGTH=MAX_OUTPUT_FILE_NAME_LENGTH, Optional=Optional, PlannedFileOperation=PlannedFileOperation, ProcessingMode=ProcessingMode, Sequence=Sequence, Set=Set, SingleFileFormatResult=SingleFileFormatResult, _SUFFIX_PATTERN=_SUFFIX_PATTERN, _collect_file_pairs=_collect_file_pairs, _collect_folder_pairs=_collect_folder_pairs, _ensure_output_root_is_not_source_root=_ensure_output_root_is_not_source_root, _ensure_trailing_separator=_ensure_trailing_separator, _enumerate_folder_files=_enumerate_folder_files, _find_formatted_suffix_index=_find_formatted_suffix_index, _formatted_output_path=_formatted_output_path, _is_lock_file=_is_lock_file, _is_supported_excel_file=_is_supported_excel_file, _resolve_duplicate_output_path=_resolve_duplicate_output_path, _resolve_output_subtree=_resolve_output_subtree, _same_path=_same_path, _with_file_name_suffix=_with_file_name_suffix, _with_formatted_suffix=_with_formatted_suffix, dataclass=dataclass, field=field, find_skipped_legacy_files=find_skipped_legacy_files, is_formatted_output_name=is_formatted_output_name, os=os, plan_batch=plan_batch, re=re, resolve_canonical_path=resolve_canonical_path, validate_batch_canonical_paths=validate_batch_canonical_paths)

# ===== 来源模块：validator.py =====
import zipfile
from dataclasses import dataclass
from typing import Dict, Iterable, Iterator, List, Optional, Sequence, Set, Tuple
from lxml import etree
ooxml = _ns_ooxml
printer_settings = _ns_printer_settings
rules = _ns_rules
styles = _ns_styles
SheetBounds = SheetBounds
qn = qn
rel_qn = rel_qn
Package = Package
MAX_EXCEL_CELL_FORMATS = 65490
_SINGLETON_WORKSHEET_ELEMENTS = {qn(name) for name in 'sheetPr dimension sheetViews sheetFormatPr sheetData mergeCells printOptions pageMargins pageSetup headerFooter'.split()}
_CONTENT_TYPES_NS = ooxml.CONTENT_TYPES_NS
_validator___MC_NS = ooxml.MARKUP_COMPATIBILITY_NS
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

def validate(source_path: str, output_path: str) -> None:
    try:
        with zipfile.ZipFile(source_path) as source, zipfile.ZipFile(output_path) as output:
            source_book, source_styles, source_strings = _read_workbook(source, require_styles=False)
            output_book, output_styles, output_strings = _read_workbook(output, require_styles=True)
            source_sheets = ooxml.read_worksheet_parts(source)
            output_sheets = ooxml.read_worksheet_parts(output)
            if _read_sheet_identities(source_book) != _read_sheet_identities(output_book) or _sheet_signature(source_sheets) != _sheet_signature(output_sheets):
                raise WorkbookIntegrityError('工作表清单、顺序、标识或状态与源工作簿不一致。')
            _validate_workbook_structure(output_book)
            style_count, dxf_count = _validate_styles(output_styles)
            _validate_table_parts(output, dxf_count)
            precision_as_displayed = ooxml.is_precision_as_displayed(output_book) or ooxml.is_precision_as_displayed(source_book)
            contains_format_dependent_formula = ooxml.contains_format_dependent_defined_name(source_book) or any((ooxml.contains_format_dependent_formula(_read_root(source, sheet.entry_path, qn('worksheet'))) for sheet in source_sheets))
            if contains_format_dependent_formula and _read_differential_number_formats(source_styles) != _read_differential_number_formats(output_styles):
                raise WorkbookIntegrityError('工作簿包含依赖显示格式的公式，成品更改了差异样式的数字格式。')
            preserve_number_formats = precision_as_displayed or contains_format_dependent_formula
            if precision_as_displayed and contains_format_dependent_formula:
                preserve_reason = '以显示精度为准或依赖显示格式的公式'
            elif contains_format_dependent_formula:
                preserve_reason = '依赖显示格式的公式'
            else:
                preserve_reason = '以显示精度为准'
            for sheet in source_sheets:
                source_sheet = _read_root(source, sheet.entry_path, qn('worksheet'))
                output_sheet = _read_root(output, sheet.entry_path, qn('worksheet'))
                _validate_worksheet_structure(sheet.name, output_sheet)
                _validate_style_references(sheet.name, output_sheet, style_count, dxf_count)
                if _read_merge_references(source_sheet) != _read_merge_references(output_sheet):
                    raise WorkbookIntegrityError('工作表“%s”的合并单元格与源工作簿不一致。' % sheet.name)
                _compare_cells(sheet.name, _read_cells(source_sheet, source_strings, None), _read_cells(output_sheet, output_strings, style_count))
                _validate_printer_orientation(sheet.name, output, sheet.entry_path, output_sheet)
                if preserve_number_formats:
                    _validate_number_formats_preserved(sheet.name, source_sheet, source_styles, output_sheet, output_styles, preserve_reason, contains_format_dependent_formula)
    except WorkbookIntegrityError:
        raise
    except (etree.XMLSyntaxError, zipfile.BadZipFile, ValueError, OverflowError) as error:
        raise WorkbookIntegrityError('工作簿 XML 或压缩包校验失败：%s' % error) from error

def _validate_printer_orientation(sheet_name: str, archive, entry_path: str, worksheet_root: etree._Element) -> None:
    """确认 printerSettings 的 DEVMODE 方向与 pageSetup 一致。

    Excel 打印与分页预览以 DEVMODE 为准，两边不一致时宽表会被按错误方向
    分页，表现为内容被切断或整表竖向。
    """
    setup = worksheet_root.find(qn('pageSetup'))
    if setup is None:
        return
    path = printer_settings.resolve_printer_settings_path(archive, entry_path, worksheet_root)
    if path is None:
        return
    layout = printer_settings.read_devmode(archive.read(path))
    if layout is None:
        return
    declared = setup.get('orientation') or 'portrait'
    expected = 2 if declared == 'landscape' else 1
    if layout.orientation == expected:
        return
    raise WorkbookIntegrityError('工作表“%s”的页面方向与打印设置不一致：pageSetup 为 %s，printerSettings 的 DEVMODE 为 %s。' % (sheet_name, declared, '纵向' if layout.orientation == 1 else '横向'))

def _read_root(archive, path: str, expected_tag: str) -> etree._Element:
    try:
        root = ooxml.load_xml_entry(archive, path)
    except ooxml.WorkbookFormatError as error:
        raise WorkbookIntegrityError(str(error)) from error
    if root.tag != expected_tag:
        raise WorkbookIntegrityError('工作簿部件 %s 的 XML 根节点无效。' % path)
    return root

def _read_workbook(archive, require_styles: bool):
    _read_root(archive, '[Content_Types].xml', '{%s}Types' % _CONTENT_TYPES_NS)
    _read_root(archive, '_rels/.rels', '{%s}Relationships' % ooxml.PACKAGE_REL_NS)
    workbook_path = ooxml.resolve_workbook_part_path(archive)
    workbook_rels_path = ooxml.get_part_rels_path(workbook_path)
    if workbook_rels_path in set(archive.namelist()):
        _read_root(archive, workbook_rels_path, '{%s}Relationships' % ooxml.PACKAGE_REL_NS)
    styles_path = ooxml.find_workbook_relationship_target(archive, '/styles')
    if styles_path is None:
        candidate = ooxml.combine_part_path(workbook_path, 'styles.xml')
        styles_path = candidate if candidate in set(archive.namelist()) else None
    if styles_path is not None:
        styles_root = _read_root(archive, styles_path, qn('styleSheet'))
    elif require_styles:
        raise WorkbookIntegrityError('工作簿缺少样式部件。')
    else:
        styles_root = None
    shared_strings_path = ooxml.find_workbook_relationship_target(archive, '/sharedStrings')
    if shared_strings_path is None:
        candidate = ooxml.combine_part_path(workbook_path, 'sharedStrings.xml')
        shared_strings_path = candidate if candidate in set(archive.namelist()) else None
    strings_root = _read_root(archive, shared_strings_path, qn('sst')) if shared_strings_path is not None else None
    theme_path = ooxml.find_workbook_relationship_target(archive, '/theme')
    if theme_path is None:
        candidate = ooxml.combine_part_path(workbook_path, 'theme/theme1.xml')
        theme_path = candidate if candidate in set(archive.namelist()) else None
    if theme_path is not None:
        _read_root(archive, theme_path, '{%s}theme' % _DRAWING_NS)
    return (_read_root(archive, workbook_path, qn('workbook')), styles_root, styles.read_shared_string_values(strings_root))

def _sheet_signature(parts) -> List[Tuple[int, str, str, str, str]]:
    return [(part.local_sheet_index, part.sheet_id, part.name, part.state, part.entry_path) for part in parts]

def _read_sheet_identities(workbook_root: etree._Element) -> List[Tuple[Optional[str], Optional[str], str]]:
    sheets = workbook_root.find(qn('sheets'))
    identities: List[Tuple[Optional[str], Optional[str], str]] = []
    for sheet in sheets if sheets is not None else []:
        identities.append((sheet.get('name'), sheet.get('sheetId'), sheet.get('state') or 'visible'))
    return identities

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
    alternate_tag = '{%s}AlternateContent' % _validator___MC_NS
    for child in workbook_root:
        if child.tag == alternate_tag:
            contains_defined_names = False
            for branch in child:
                if branch.tag not in ('{%s}Choice' % _validator___MC_NS, '{%s}Fallback' % _validator___MC_NS):
                    continue
                branch_seen: Set[str] = set()
                branch_order_index = -1
                for inner in branch:
                    inner_order_index = _workbook_order_index(inner.tag)
                    if inner_order_index >= 0:
                        if inner_order_index < branch_order_index:
                            raise WorkbookIntegrityError('工作簿兼容分支节点顺序不符合 OpenXML 规范：%s。' % _validator___local(inner.tag))
                        branch_order_index = inner_order_index
                        if inner.tag in branch_seen:
                            raise WorkbookIntegrityError('工作簿兼容分支内存在重复的结构节点：%s。' % _validator___local(inner.tag))
                        branch_seen.add(inner.tag)
                    if inner.tag == qn('definedNames'):
                        contains_defined_names = True
            if contains_defined_names:
                alternate_defined_names += 1
            minimum, maximum = ooxml.get_element_order_span(child, ooxml.WORKBOOK_ORDER)
            if maximum >= 0:
                if minimum < last_order_index:
                    raise WorkbookIntegrityError('工作簿兼容分支节点顺序不符合 OpenXML 规范。')
                last_order_index = max(last_order_index, maximum)
            continue
        order_index = _workbook_order_index(child.tag)
        if order_index >= 0 and child.tag in seen:
            raise WorkbookIntegrityError('工作簿存在重复的结构节点：%s。' % _validator___local(child.tag))
        seen.add(child.tag)
        if child.tag == qn('definedNames'):
            has_direct_defined_names = True
        if order_index >= 0:
            if order_index < last_order_index:
                raise WorkbookIntegrityError('工作簿节点顺序不符合 OpenXML 规范：%s。' % _validator___local(child.tag))
            last_order_index = order_index
    if has_direct_defined_names and alternate_defined_names > 0:
        raise WorkbookIntegrityError('工作簿根节点与兼容分支同时存在定义名容器，展开后会出现重复的 definedNames。')
    if alternate_defined_names > 1:
        raise WorkbookIntegrityError('工作簿多个兼容分支同时定义了定义名容器，展开后会出现重复的 definedNames。')

def _validate_worksheet_structure(sheet_name: str, worksheet_root: etree._Element) -> None:
    for cols in worksheet_root.findall(qn('cols')):
        if not cols.findall(qn('col')):
            raise WorkbookIntegrityError('工作表“%s”的列宽容器不含任何列定义，不符合 OpenXML 规范。' % sheet_name)
    seen: Set[str] = set()
    last_order_index = -1
    alternate_tag = '{%s}AlternateContent' % _validator___MC_NS
    for child in worksheet_root:
        if child.tag == alternate_tag:
            branch_singletons: Set[str] = set()
            for branch in child:
                if branch.tag not in ('{%s}Choice' % _validator___MC_NS, '{%s}Fallback' % _validator___MC_NS):
                    continue
                for inner in branch:
                    if inner.tag in _SINGLETON_WORKSHEET_ELEMENTS:
                        branch_singletons.add(inner.tag)
            for singleton in branch_singletons:
                if singleton in seen:
                    raise WorkbookIntegrityError('工作表“%s”存在重复的结构节点：%s。' % (sheet_name, _validator___local(singleton)))
                seen.add(singleton)
            minimum, maximum = ooxml.get_element_order_span(child, ooxml.WORKSHEET_ORDER)
            if maximum >= 0:
                if minimum < last_order_index:
                    raise WorkbookIntegrityError('工作表“%s”兼容分支节点顺序不符合 OpenXML 规范。' % sheet_name)
                last_order_index = max(last_order_index, maximum)
            continue
        if child.tag in _SINGLETON_WORKSHEET_ELEMENTS:
            if child.tag in seen:
                raise WorkbookIntegrityError('工作表“%s”存在重复的结构节点：%s。' % (sheet_name, _validator___local(child.tag)))
            seen.add(child.tag)
        order_index = _worksheet_order_index(child.tag)
        if order_index >= 0:
            if order_index < last_order_index:
                raise WorkbookIntegrityError('工作表“%s”节点顺序不符合 OpenXML 规范：%s。' % (sheet_name, _validator___local(child.tag)))
            last_order_index = order_index

def _validator___local(tag: str) -> str:
    return tag.rsplit('}', 1)[-1]

def _validate_styles(styles_root: Optional[etree._Element]) -> Tuple[int, int]:
    if styles_root is None:
        raise WorkbookIntegrityError('工作簿缺少样式部件。')
    font_count = len(styles_root.findall('%s/%s' % (qn('fonts'), qn('font'))))
    fill_count = len(styles_root.findall('%s/%s' % (qn('fills'), qn('fill'))))
    border_count = len(styles_root.findall('%s/%s' % (qn('borders'), qn('border'))))
    if fill_count < 2:
        raise WorkbookIntegrityError('成品样式表缺少两项基础填充。')
    cell_style_count = 0
    for table_name in ('cellXfs', 'cellStyleXfs'):
        table = styles_root.find(qn(table_name))
        if table is None:
            continue
        for xf in table.findall(qn('xf')):
            _check_index(xf, 'fontId', font_count, '字体索引')
            _check_index(xf, 'fillId', fill_count, '填充索引')
            _check_index(xf, 'borderId', border_count, '边框索引')
            if table_name == 'cellXfs':
                cell_style_count += 1
    if cell_style_count > MAX_EXCEL_CELL_FORMATS:
        raise WorkbookIntegrityError('成品单元格样式数量（%d）超过 Excel 上限（%d）。' % (cell_style_count, MAX_EXCEL_CELL_FORMATS))
    dxfs = styles_root.find(qn('dxfs'))
    dxf_count = len(dxfs.findall(qn('dxf'))) if dxfs is not None else 0
    return (cell_style_count, dxf_count)

def _check_index(element: etree._Element, attribute: str, count: int, description: str) -> None:
    raw = element.get(attribute)
    if raw is None:
        return
    index = _validator___int_or_none(raw)
    if index is None or index < 0 or index >= count:
        raise WorkbookIntegrityError('成品%s %s=%s 超出表中 %d 项的范围。' % (description, attribute, raw, count))

def _validate_style_references(sheet_name: str, worksheet_root: etree._Element, cell_style_count: int, dxf_count: int) -> None:
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        _check_index(row, 's', cell_style_count, '工作表“%s”的行样式索引' % sheet_name)
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            _check_index(cell, 's', cell_style_count, '工作表“%s”的单元格 %s%d 样式索引' % (sheet_name, ooxml.index_to_column_name(column), row_index))
    for col in worksheet_root.iter(qn('col')):
        _check_index(col, 'style', cell_style_count, '工作表“%s”的列样式索引' % sheet_name)
    for rule in worksheet_root.iter(qn('cfRule')):
        raw = rule.get('dxfId')
        if raw is None:
            continue
        dxf_id = _validator___int_or_none(raw)
        if dxf_id is None or dxf_id < 0 or dxf_id >= dxf_count:
            raise WorkbookIntegrityError('工作表“%s”的条件格式 dxfId=%s 超出成品 %d 项差异样式的范围。' % (sheet_name, raw, dxf_count))

def _validate_table_parts(archive, dxf_count: int) -> None:
    for entry_path in _collect_table_entry_paths(archive):
        try:
            document = ooxml.load_xml_entry(archive, entry_path)
        except ooxml.WorkbookFormatError as error:
            raise WorkbookIntegrityError(str(error)) from error
        for element in document.iter():
            raw = element.get('dxfId')
            if raw is None:
                continue
            dxf_id = _validator___int_or_none(raw)
            if dxf_id is None or dxf_id < 0 or dxf_id >= dxf_count:
                raise WorkbookIntegrityError('表格部件 %s 的差异样式 dxfId=%s 超出成品 %d 项范围。' % (entry_path, raw, dxf_count))
        for table_style in document.iter(qn('tableStyleInfo')):
            name = table_style.get('name')
            if name is not None and (not name.strip() or len(name) > 255):
                raise WorkbookIntegrityError('表格部件 %s 的 tableStyleInfo 名称不能为空白且长度不能超过 255。' % entry_path)
            for attribute_name in ('showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'):
                value = table_style.get(attribute_name)
                if value is not None and value not in ('0', '1', 'true', 'false'):
                    raise WorkbookIntegrityError('表格部件 %s 的 tableStyleInfo %s 属性值“%s”不是合法的 OOXML 布尔值。' % (entry_path, attribute_name, value))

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
        for relationship in rels_root.findall('{%s}Relationship' % ooxml.PACKAGE_REL_NS):
            rel_type = relationship.get('Type')
            if rel_type is None or not rel_type.lower().endswith('/table'):
                continue
            try:
                target = ooxml.resolve_part_path(sheet.entry_path, relationship.get('Target') or '', relationship.get('TargetMode'))
            except ooxml.WorkbookFormatError:
                continue
            if target in names:
                paths.add(target)
    for name in names:
        lowered = name.lower()
        if lowered.startswith('xl/tables/') and lowered.endswith('.xml'):
            paths.add(name)
    return sorted(paths)

def _read_differential_number_formats(styles_root: Optional[etree._Element]) -> List[Tuple[int, Optional[str], Optional[str]]]:
    if styles_root is None:
        return []
    dxfs = styles_root.find(qn('dxfs'))
    if dxfs is None:
        return []
    entries: List[Tuple[int, Optional[str], Optional[str]]] = []
    for index, dxf in enumerate(dxfs.findall(qn('dxf'))):
        for number_format in dxf.findall(qn('numFmt')):
            entries.append((index, number_format.get('numFmtId'), number_format.get('formatCode')))
    return entries

def _read_merge_references(worksheet_root: etree._Element) -> List[str]:
    merges = worksheet_root.find(qn('mergeCells'))
    if merges is None:
        return []
    return sorted((merge.get('ref') or '' for merge in merges.findall(qn('mergeCell'))))

def _read_cells(worksheet_root: etree._Element, shared_strings: Sequence[str], style_count: Optional[int]) -> Iterator[_CellSignature]:
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            if style_count is not None:
                raw_style = cell.get('s')
                if raw_style is not None:
                    index = _validator___int_or_none(raw_style)
                    if index is None or index < 0 or index >= style_count:
                        raise WorkbookIntegrityError('成品单元格 %s%d 样式索引 s=%s 超出表中 %d 项的范围。' % (ooxml.index_to_column_name(column), row_index, raw_style, style_count))
            cell_type = cell.get('t') or 'n'
            value_element = cell.find(qn('v'))
            value = value_element.text if value_element is not None else None
            if cell_type == 'inlineStr':
                value = ooxml.read_rich_text(cell.find(qn('is')))
            elif cell_type == 's' and value:
                string_index = _validator___int_or_none(value)
                if string_index is None or string_index < 0 or string_index >= len(shared_strings):
                    raise WorkbookIntegrityError('工作表单元格引用了无效的共享字符串索引 %s。' % value)
                value = shared_strings[string_index]
            formula_element = cell.find(qn('f'))
            formula = _FormulaSignature(formula_element.text or '', formula_element.get('t'), formula_element.get('si'), formula_element.get('ref')) if formula_element is not None else None
            if formula is not None or value:
                yield _CellSignature(row_index, column, cell_type if value else None, value or None, formula)

def _compare_cells(sheet_name: str, source_cells: Iterable[_CellSignature], output_cells: Iterable[_CellSignature]) -> None:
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
        subject = '公式' if formula_changed else '单元格值'
        raise WorkbookIntegrityError('工作表“%s”的 %s%d %s与源工作簿不一致。' % (sheet_name, ooxml.index_to_column_name(cell.column), cell.row, subject))

def _validate_number_formats_preserved(sheet_name: str, source_sheet: etree._Element, source_styles: Optional[etree._Element], output_sheet: etree._Element, output_styles: Optional[etree._Element], reason: str, preserve_format_colors: bool) -> None:
    source_formats = _read_numeric_number_formats(source_sheet, source_styles, preserve_format_colors)
    output_formats = _read_numeric_number_formats(output_sheet, output_styles, preserve_format_colors)
    for cell, source_format in source_formats.items():
        output_format = output_formats.get(cell)
        if output_format is not None and output_format != source_format:
            raise WorkbookIntegrityError('工作簿%s，在工作表“%s”的 %s%d 改变了数字格式，可能影响公式重算结果。' % (reason, sheet_name, ooxml.index_to_column_name(cell[1]), cell[0]))

def _read_numeric_number_formats(worksheet_root: etree._Element, styles_root: Optional[etree._Element], preserve_format_colors: bool) -> Dict[Tuple[int, int], str]:
    cell_styles = _validator___children(_validator___child(styles_root, 'cellXfs'), 'xf')
    parents = _validator___children(_validator___child(styles_root, 'cellStyleXfs'), 'xf')
    custom_formats: Dict[int, str] = {}
    for number_format in _validator___children(_validator___child(styles_root, 'numFmts'), 'numFmt'):
        format_id = _validator___int_or_none(number_format.get('numFmtId'))
        code = number_format.get('formatCode')
        if format_id is None or code is None:
            continue
        custom_formats[format_id] = 'code:' + (code if preserve_format_colors else rules.NUMBER_FORMAT_COLOR_TOKEN.sub('', code))
    formats: Dict[Tuple[int, int], str] = {}
    row_index = 0
    for row in ooxml.enumerate_all_rows(worksheet_root):
        row_index = ooxml.resolve_row_index(row, row_index)
        column = 0
        for cell in ooxml.enumerate_all_cells(row):
            column = ooxml.resolve_column_index(cell, column)
            if not _validator___is_numeric(cell) and (not (preserve_format_colors and cell.find(qn('f')) is not None)):
                continue
            style_index = _validator___int_or_none(cell.get('s')) or 0
            if cell_styles and (style_index < 0 or style_index >= len(cell_styles)):
                formats[row_index, column] = '#invalid'
                continue
            format_id = _effective_number_format(cell_styles[style_index], parents) if cell_styles else 0
            formats[row_index, column] = custom_formats.get(format_id, '#%d' % format_id)
    return formats

def _validator___child(parent: Optional[etree._Element], name: str) -> Optional[etree._Element]:
    return parent.find(qn(name)) if parent is not None else None

def _validator___children(parent: Optional[etree._Element], name: str) -> List[etree._Element]:
    return list(parent.findall(qn(name))) if parent is not None else []

def _effective_number_format(xf: etree._Element, parents: Sequence[etree._Element]) -> int:
    """与参考项目 GetEffectiveNumberFormat 一致：未应用或未声明时回退到 xfId 指向的父样式。"""
    format_id = _validator___int_or_none(xf.get('numFmtId'))
    if (format_id is None or ooxml.is_false_attribute(xf, 'applyNumberFormat')) and parents:
        parent_id = _validator___int_or_none(xf.get('xfId'))
        if parent_id is not None and 0 <= parent_id < len(parents):
            return _validator___int_or_none(parents[parent_id].get('numFmtId')) or 0
    return format_id or 0

def _validator___is_numeric(cell: etree._Element) -> bool:
    cell_type = cell.get('t')
    if cell_type not in (None, 'n'):
        return False
    if cell.find(qn('f')) is not None:
        return True
    value_element = cell.find(qn('v'))
    text = value_element.text if value_element is not None else None
    if text is None:
        return False
    try:
        value = float(text)
    except ValueError:
        return False
    return value == value and value not in (float('inf'), float('-inf'))

def _validator___int_or_none(text: Optional[str]) -> Optional[int]:
    if text is None:
        return None
    try:
        return int(text.strip())
    except (TypeError, ValueError):
        return None
_ns_validator = types.SimpleNamespace(Dict=Dict, Iterable=Iterable, Iterator=Iterator, List=List, MAX_EXCEL_CELL_FORMATS=MAX_EXCEL_CELL_FORMATS, Optional=Optional, Package=Package, Sequence=Sequence, Set=Set, SheetBounds=SheetBounds, Tuple=Tuple, WorkbookIntegrityError=WorkbookIntegrityError, _CONTENT_TYPES_NS=_CONTENT_TYPES_NS, _CellSignature=_CellSignature, _DRAWING_NS=_DRAWING_NS, _FormulaSignature=_FormulaSignature, _MC_NS=_validator___MC_NS, _SINGLETON_WORKSHEET_ELEMENTS=_SINGLETON_WORKSHEET_ELEMENTS, _check_index=_check_index, _child=_validator___child, _children=_validator___children, _collect_table_entry_paths=_collect_table_entry_paths, _compare_cells=_compare_cells, _effective_number_format=_effective_number_format, _int_or_none=_validator___int_or_none, _is_numeric=_validator___is_numeric, _local=_validator___local, _read_cells=_read_cells, _read_differential_number_formats=_read_differential_number_formats, _read_merge_references=_read_merge_references, _read_numeric_number_formats=_read_numeric_number_formats, _read_root=_read_root, _read_sheet_identities=_read_sheet_identities, _read_workbook=_read_workbook, _sheet_signature=_sheet_signature, _validate_number_formats_preserved=_validate_number_formats_preserved, _validate_printer_orientation=_validate_printer_orientation, _validate_style_references=_validate_style_references, _validate_styles=_validate_styles, _validate_table_parts=_validate_table_parts, _validate_workbook_structure=_validate_workbook_structure, _validate_worksheet_structure=_validate_worksheet_structure, _workbook_order_index=_workbook_order_index, _worksheet_order_index=_worksheet_order_index, dataclass=dataclass, etree=etree, ooxml=_ns_ooxml, printer_settings=_ns_printer_settings, qn=qn, rel_qn=rel_qn, rules=_ns_rules, styles=_ns_styles, validate=validate, zipfile=zipfile)

# ===== 来源模块：formatter.py =====
import os
import shutil
import tempfile
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Tuple
from lxml import etree
analysis = _ns_analysis
layout = _ns_layout
number_format = _ns_number_format
ooxml = _ns_ooxml
planner = _ns_planner
printer_settings = _ns_printer_settings
row_height = _ns_row_height
rules = _ns_rules
styles = _ns_styles
text_block = _ns_text_block
text_overflow = _ns_text_overflow
theme = _ns_theme
validator = _ns_validator
xls_support = _ns_xls_support
qn = qn
Package = Package
remove_file = remove_file
replace_file = replace_file
BatchRunSummary = BatchRunSummary
PlannedFileOperation = PlannedFileOperation
SingleFileFormatResult = SingleFileFormatResult

class FormattingError(Exception):
    """排版过程中的可恢复错误（对应 C# 的 InvalidOperationException）。"""

@dataclass
class _RewriteOutcome:
    sheet_count: int
    formatted_cell_count: int
    border_touched_count: int
    warnings: List[str]

def format_file(source_path: str, output_path: str, processing_modes: int=3) -> SingleFileFormatResult:
    source_path = os.path.abspath(source_path)
    output_path = os.path.abspath(output_path)
    source_extension = os.path.splitext(source_path)[1].lower()
    output_extension = os.path.splitext(output_path)[1].lower()
    if source_extension not in ('.xlsx', '.xls'):
        raise FormattingError('仅支持 .xlsx 或 .xls 工作簿：%s' % source_path)
    if output_extension not in ('.xlsx', '.xls'):
        raise FormattingError('输出文件必须是 .xlsx 或 .xls：%s' % output_path)
    if source_extension == '.xls' and output_extension == '.xls':
        raise FormattingError('读取 .xls 工作簿后直接输出 .xlsx，不再转换回 .xls：%s' % output_path)
    canonical_source = planner.resolve_canonical_path(source_path)
    canonical_output = planner.resolve_canonical_path(output_path)
    if os.path.normcase(canonical_source) == os.path.normcase(canonical_output):
        raise FormattingError('输出路径不能与源工作簿相同。')
    if os.path.exists(canonical_output):
        raise FormattingError('目标输出文件已存在，为防覆盖已有成果已拒绝写入：%s' % output_path)
    source_is_xls = source_extension == '.xls'
    output_is_xls = output_extension == '.xls'
    output_directory = os.path.dirname(output_path) or '.'
    os.makedirs(output_directory, exist_ok=True)
    handle, temp_path = tempfile.mkstemp(dir=output_directory, prefix='.fmt-', suffix='.tmp.xlsx')
    os.close(handle)
    owns_temp = True
    converted_source_path: Optional[str] = None
    temp_xls_path: Optional[str] = None
    try:
        if source_is_xls:
            source_handle, converted_source_path = tempfile.mkstemp(dir=output_directory, prefix='.fmt-src-', suffix='.xlsx')
            os.close(source_handle)
            try:
                xls_support.convert_xls_to_xlsx(source_path, converted_source_path)
            except Exception as error:
                raise FormattingError('读取 .xls 工作簿失败：%s' % error) from error
            validation_source = converted_source_path
        else:
            ooxml.ensure_valid_xlsx_file(source_path)
            validation_source = source_path
        shutil.copyfile(validation_source, temp_path)
        outcome = _rewrite(temp_path, processing_modes)
        validator.validate(validation_source, temp_path)
        if output_is_xls:
            output_handle, temp_xls_path = tempfile.mkstemp(dir=output_directory, prefix='.fmt-', suffix='.tmp.xls')
            os.close(output_handle)
            try:
                xls_support.convert_xlsx_to_xls(temp_path, temp_xls_path)
            except Exception as error:
                raise FormattingError('写入 .xls 工作簿失败：%s' % error) from error
            replace_file(temp_xls_path, output_path)
            temp_xls_path = None
        else:
            replace_file(temp_path, output_path)
            owns_temp = False
        return SingleFileFormatResult(source_path=source_path, output_path=output_path, sheet_count=outcome.sheet_count, formatted_cell_count=outcome.formatted_cell_count, border_touched_count=outcome.border_touched_count, warnings=tuple(outcome.warnings))
    finally:
        if owns_temp and os.path.exists(temp_path):
            try:
                remove_file(temp_path)
            except OSError:
                pass
        if converted_source_path and os.path.exists(converted_source_path):
            try:
                remove_file(converted_source_path)
            except OSError:
                pass
        if temp_xls_path and os.path.exists(temp_xls_path):
            try:
                remove_file(temp_xls_path)
            except OSError:
                pass

def run_batch(plan: Sequence[PlannedFileOperation], processing_modes: int=3, progress=None) -> BatchRunSummary:
    planner.validate_batch_canonical_paths(plan)
    successes = 0
    formatted = 0
    borders = 0
    failures: List[str] = []
    warnings: List[str] = []
    for index, operation in enumerate(plan):
        try:
            result = format_file(operation.source_path, operation.output_path, processing_modes)
        except Exception as error:
            message = '处理失败：%s，%s' % (operation.source_path, error)
            failures.append(message)
        else:
            successes += 1
            formatted += result.formatted_cell_count
            borders += result.border_touched_count
            warnings.extend(('%s：%s' % (result.output_path, warning) for warning in result.warnings))
            message = '排版完成：%s' % result.output_path
            if result.warnings:
                message += '；提示：' + '；'.join(result.warnings)
        if progress is not None:
            progress(index + 1, len(plan), message)
    return BatchRunSummary(success_count=successes, failure_count=len(failures), formatted_cell_count=formatted, border_touched_count=borders, failed_messages=tuple(failures), warnings=tuple(warnings))

def _rewrite(path: str, processing_modes: int) -> _RewriteOutcome:
    archive = Package.open(path)
    theme.rewrite_theme_fonts(archive)
    workbook_path = ooxml.resolve_workbook_part_path(archive)
    workbook = ooxml.load_xml_entry(archive, workbook_path)
    sheets = ooxml.read_worksheet_parts(archive)
    loaded: List[Tuple[ooxml.WorksheetPartInfo, etree._Element]] = [(part, ooxml.load_xml_entry(archive, part.entry_path)) for part in sheets]
    contains_format_dependent_formula = ooxml.contains_format_dependent_defined_name(workbook) or any((ooxml.contains_format_dependent_formula(document) for _, document in loaded))
    styles_path = ooxml.ensure_styles_part(archive)
    styles_root = ooxml.load_xml_entry(archive, styles_path)
    shared_strings_path = ooxml.find_workbook_relationship_target(archive, '/sharedStrings')
    if shared_strings_path is None:
        candidate = ooxml.combine_part_path(workbook_path, 'sharedStrings.xml')
        shared_strings_path = candidate if candidate in set(archive.namelist()) else None
    shared_strings_root = ooxml.load_xml_entry(archive, shared_strings_path) if shared_strings_path is not None else None
    shared_strings = styles.read_shared_string_values(shared_strings_root)
    style_stats = styles.rewrite_global_style(styles_root, shared_strings_root, rules.includes_border_uniform(processing_modes), contains_format_dependent_formula)
    styles.clear_table_banding(archive)
    format_numbers = rules.includes_number_format(processing_modes)
    precision_as_displayed = ooxml.is_precision_as_displayed(workbook)
    preserve_number_formats = format_numbers and (precision_as_displayed or contains_format_dependent_formula)
    warnings: List[str] = []
    if format_numbers and precision_as_displayed:
        warnings.append('该工作簿启用了“以显示精度为准”，已保留原数字格式以防改变公式计算结果。')
    if format_numbers and contains_format_dependent_formula:
        warnings.append('检测到工作簿包含依赖显示格式的公式，已保留原数字格式以防改变计算结果。')
    formatted = 0
    for part, worksheet in loaded:
        styles.strip_visual_color_rules(worksheet)
        if part.state == 'visible':
            _ensure_workbook_view(workbook, part.local_sheet_index)
        columns = analysis.analyze(worksheet, shared_strings)
        if format_numbers and (not preserve_number_formats):
            required_widths: Dict[int, float] = {}
            formatted += number_format.rewrite_worksheet(worksheet, styles_root, columns, required_widths)
            layout.widen_columns(worksheet, required_widths)
        else:
            styles.rewrite_rich_text(worksheet.iter(qn('is')))
            if preserve_number_formats:
                required_widths = {}
                number_format.record_preserved_widths(worksheet, styles_root, required_widths)
                layout.widen_columns(worksheet, required_widths)
        text_overflow.fit_overflowing_text(worksheet, shared_strings, styles_root, right_boundary=None if columns.bounds.is_empty else columns.bounds.max_column)
        text_block.fit_text_blocks(worksheet, shared_strings, styles_root)
        row_height.autofit_rows(worksheet, shared_strings, styles_root)
        existing_print_areas = layout.read_existing_print_areas(workbook, part.local_sheet_index, columns.bounds)
        page_plan = layout.analyze_layout(part.name, worksheet, shared_strings, columns, existing_print_areas)
        layout.rewrite_worksheet(worksheet, page_plan)
        layout.ensure_defined_names(workbook, part.local_sheet_index, page_plan)
        printer_settings.sync_sheet_orientation(archive, part.entry_path, worksheet, page_plan.orientation is layout.PageOrientation.LANDSCAPE)
    number_format.compact_cell_formats(styles_root, [document for _, document in loaded])
    for part, worksheet in loaded:
        ooxml.save_xml_entry(archive, part.entry_path, worksheet)
    ooxml.save_xml_entry(archive, styles_path, styles_root)
    ooxml.save_xml_entry(archive, workbook_path, workbook)
    if shared_strings_root is not None and shared_strings_path is not None:
        ooxml.save_xml_entry(archive, shared_strings_path, shared_strings_root)
    archive.save(path)
    return _RewriteOutcome(len(sheets), formatted, style_stats.borders_updated, warnings)

def _ensure_workbook_view(workbook_root: etree._Element, visible_sheet_index: int) -> None:
    views = workbook_root.find(qn('bookViews'))
    if views is None:
        views = etree.Element(qn('bookViews'))
        ooxml.insert_workbook_element_in_order(workbook_root, views)
    view = views.find(qn('workbookView'))
    if view is None:
        view = etree.SubElement(views, qn('workbookView'))
    sheets = workbook_root.find(qn('sheets'))
    active = view.get('activeTab')
    if active is not None and sheets is not None:
        try:
            active_index = int(active)
        except ValueError:
            active_index = -1
        sheet_elements = sheets.findall(qn('sheet'))
        if 0 <= active_index < len(sheet_elements) and (sheet_elements[active_index].get('state') or 'visible') == 'visible':
            return
    view.set('activeTab', str(visible_sheet_index))
_ns_formatter = types.SimpleNamespace(BatchRunSummary=BatchRunSummary, Dict=Dict, FormattingError=FormattingError, List=List, Optional=Optional, Package=Package, PlannedFileOperation=PlannedFileOperation, Sequence=Sequence, SingleFileFormatResult=SingleFileFormatResult, Tuple=Tuple, _RewriteOutcome=_RewriteOutcome, _ensure_workbook_view=_ensure_workbook_view, _rewrite=_rewrite, analysis=_ns_analysis, dataclass=dataclass, etree=etree, format_file=format_file, layout=_ns_layout, number_format=_ns_number_format, ooxml=_ns_ooxml, os=os, planner=_ns_planner, printer_settings=_ns_printer_settings, qn=qn, remove_file=remove_file, replace_file=replace_file, row_height=_ns_row_height, rules=_ns_rules, run_batch=run_batch, shutil=shutil, styles=_ns_styles, tempfile=tempfile, text_block=_ns_text_block, text_overflow=_ns_text_overflow, theme=_ns_theme, validator=_ns_validator, xls_support=_ns_xls_support)

# ============================================================================
# 整理器（参考 Audit-Working-Paper-Organization-Tool，PDF/图片转换与调度）
# ============================================================================

# ===== 整理器模块：config.py =====
A4_W, A4_H = (595.276, 841.89)
MM = 72.0 / 25.4
WORD_EXTS = {'.doc', '.docx', '.docm', '.dot', '.dotx', '.rtf', '.odt'}
EXCEL_EXTS = {'.xls', '.xlsx'}
PDF_EXTS = {'.pdf'}
IMAGE_EXTS = {'.jpg', '.jpeg', '.png', '.bmp', '.tif', '.tiff', '.webp', '.gif'}
OUTPUT_SUFFIX = '-已排版'

# ===== 整理器模块：naming.py =====
import re
from pathlib import Path
_OUTPUT_NAME_RE = re.compile('-已排版(?:_\\d+)?$')

def natural_key(name: str):
    """自然排序：2 < 10，忽略大小写。"""
    return [int(t) if t.isdigit() else t.casefold() for t in re.split('(\\d+)', name)]

def is_output_name(name: str) -> bool:
    stem = Path(name).stem
    return bool(_OUTPUT_NAME_RE.search(stem))

def unique_output_path(out_dir: Path, base: str, ext: str, reserved: set[Path]) -> Path:
    candidate = out_dir / f'{base}{ext}'
    n = 2
    while candidate in reserved or candidate.exists():
        candidate = out_dir / f'{base}_{n}{ext}'
        n += 1
    reserved.add(candidate)
    return candidate

# ===== 整理器模块：fs.py =====
import os
import shutil
import tempfile
import time
from pathlib import Path

def _org_retryable_file_lock(error: OSError) -> bool:
    return isinstance(error, PermissionError) or getattr(error, 'winerror', None) in (5, 32, 33)

def _org_replace_file(source: Path, destination: Path, attempts: int=10, delay: float=0.15) -> None:
    """原子替换文件；Windows 上遇到短暂占用时重试。"""
    for attempt in range(attempts):
        try:
            os.replace(source, destination)
            return
        except OSError as error:
            if attempt == attempts - 1 or not _org_retryable_file_lock(error):
                raise
            time.sleep(delay * (attempt + 1))

def _org_remove_file(path: Path, attempts: int=10, delay: float=0.15) -> None:
    """删除临时文件；Windows 上遇到短暂占用时重试。"""
    for attempt in range(attempts):
        try:
            os.remove(path)
            return
        except FileNotFoundError:
            return
        except OSError as error:
            if attempt == attempts - 1 or not _org_retryable_file_lock(error):
                raise
            time.sleep(delay * (attempt + 1))

def _relax_permissions(path: Path) -> None:
    """mkstemp 生成的文件默认 0600，输出后放宽为常规 0644（Windows 跳过）。"""
    if os.name == 'nt':
        return
    try:
        os.chmod(path, 420)
    except OSError:
        pass

def copy_file_atomic(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=dst.parent, prefix='.copy-', suffix='.tmp')
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        shutil.copy2(src, tmp_path)
        _org_replace_file(tmp_path, dst)
        _relax_permissions(dst)
    finally:
        if tmp_path.exists():
            try:
                _org_remove_file(tmp_path)
            except OSError:
                pass

# ===== 整理器模块：converters.pdf.py =====
import os
import tempfile
from dataclasses import dataclass
from pathlib import Path

def _import_pymupdf():
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf
        except ImportError:
            raise RuntimeError('缺少依赖 PyMuPDF，请先执行：pip install pymupdf') from None
    return pymupdf

@dataclass
class PdfConfig:
    margin: float = 12.0 * MM
    bottom_margin: float = 12.0 * MM
    max_image_px: int = 3000

    def content_rect(self):
        pymupdf = _import_pymupdf()
        return pymupdf.Rect(self.margin, self.margin, A4_W - self.margin, A4_H - self.bottom_margin)

def convert_pdf_file(src: Path, dst: Path, cfg: PdfConfig, rotate_landscape: bool) -> int:
    """把源 PDF 的每一页放入一张 A4 竖向页面，输出新 PDF，返回页数。"""
    pymupdf = _import_pymupdf()
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=dst.parent, prefix='.pdf-', suffix='.tmp.pdf')
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        _org_remove_file(tmp_path)
    except OSError:
        pass
    doc = None
    try:
        src_doc = pymupdf.open(str(src))
        try:
            doc = pymupdf.open()
            rect = cfg.content_rect()
            for pno in range(src_doc.page_count):
                sp = src_doc[pno]
                rot = 270 if rotate_landscape and sp.rect.width > sp.rect.height + 1 else 0
                page = doc.new_page(width=A4_W, height=A4_H)
                page.show_pdf_page(rect, src_doc, pno, rotate=rot)
            page_count = doc.page_count
            doc.save(str(tmp_path))
            doc.close()
            doc = None
        finally:
            src_doc.close()
        _org_replace_file(tmp_path, dst)
        _relax_permissions(dst)
        return page_count
    finally:
        if doc is not None:
            doc.close()
        if tmp_path.exists():
            try:
                _org_remove_file(tmp_path)
            except OSError:
                pass

# ===== 整理器模块：converters.image.py =====
import os
import tempfile
from pathlib import Path

def _import_pil():
    try:
        from PIL import Image, ImageOps
    except ImportError:
        raise RuntimeError('缺少依赖 Pillow，请先执行：pip install pillow') from None
    return (Image, ImageOps)

def prepare_image(src: Path, dst_jpg: Path, max_px: int, rotate_landscape: bool) -> Path:
    """把图片转成适合嵌入 PDF 的 JPEG：纠正 EXIF 方向、横向顺时针旋转 90°、限制像素。"""
    Image, ImageOps = _import_pil()
    resample = getattr(Image, 'Resampling', Image).LANCZOS
    rotate_cw_90 = getattr(getattr(Image, 'Transpose', Image), 'ROTATE_270', 270)
    with Image.open(src) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode in ('RGBA', 'LA', 'P'):
            rgba = im.convert('RGBA')
            bg = Image.new('RGB', rgba.size, 'white')
            bg.paste(rgba, mask=rgba.split()[-1])
            im = bg
        elif im.mode != 'RGB':
            im = im.convert('RGB')
        w, h = im.size
        if rotate_landscape and w > h:
            im = im.transpose(rotate_cw_90)
            w, h = im.size
        if max_px and max(w, h) > max_px:
            scale = max_px / max(w, h)
            im = im.resize((max(1, round(w * scale)), max(1, round(h * scale))), resample)
        im.save(dst_jpg, 'JPEG', quality=92, optimize=True)
    return dst_jpg

def convert_image_file(src: Path, dst: Path, cfg: PdfConfig, rotate_landscape: bool) -> int:
    """把一张图片放入一张 A4 竖向页面，输出 PDF，返回 1。"""
    pymupdf = _import_pymupdf()
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=dst.parent, prefix='.img-', suffix='.tmp.pdf')
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        _org_remove_file(tmp_path)
    except OSError:
        pass
    doc = None
    try:
        with tempfile.TemporaryDirectory() as td:
            jpg = Path(td) / 'image.jpg'
            prepare_image(src, jpg, cfg.max_image_px, rotate_landscape)
            doc = pymupdf.open()
            page = doc.new_page(width=A4_W, height=A4_H)
            page.insert_image(cfg.content_rect(), filename=str(jpg), keep_proportion=True)
            doc.save(str(tmp_path))
            doc.close()
            doc = None
        _org_replace_file(tmp_path, dst)
        _relax_permissions(dst)
        return 1
    finally:
        if doc is not None:
            doc.close()
        if tmp_path.exists():
            try:
                _org_remove_file(tmp_path)
            except OSError:
                pass

# ===== 整理器模块：converters.excel.py =====
from pathlib import Path

def convert_excel_file(src: Path, dst: Path):
    """转换单个工作簿，返回 excel_formatter 的 FormatResult。"""
    result = format_file(str(src), str(dst), processing_modes=3)
    _relax_permissions(dst)
    return result

# ===== 整理器模块：scanner.py =====
import os
from dataclasses import dataclass
from pathlib import Path

def classify_file(path: Path) -> str | None:
    ext = path.suffix.lower()
    if ext in EXCEL_EXTS:
        return 'excel'
    if ext in IMAGE_EXTS:
        return 'image'
    if ext in PDF_EXTS:
        return 'pdf'
    if ext in WORD_EXTS:
        return 'word'
    return None

@dataclass
class Task:
    source: Path
    rel_dir: Path
    kind: str
    output: Path | None = None
    reason: str = ''

def default_output_root(input_root: Path) -> Path:
    """默认输出目录：{输入目录}-已排版/（与输入目录同级）。"""
    input_root = input_root.resolve()
    if not input_root.name:
        return input_root / '已排版'
    return input_root.parent / f'{input_root.name}-已排版'

def add_file_task(source: Path, rel_dir: Path, output_root: Path, tasks: list[Task], reserved: set[Path]) -> None:
    name = source.name
    if name.startswith('~$'):
        return
    if is_output_name(name):
        return
    kind = classify_file(source)
    if kind is None:
        tasks.append(Task(source, rel_dir, 'skip', reason='不支持的文件类型'))
        return
    out_dir = output_root / rel_dir
    if kind == 'excel':
        out = unique_output_path(out_dir, f'{source.stem}{OUTPUT_SUFFIX}', '.xlsx', reserved)
    elif kind in ('image', 'pdf'):
        out = unique_output_path(out_dir, f'{source.stem}{OUTPUT_SUFFIX}', '.pdf', reserved)
    else:
        out = unique_output_path(out_dir, source.stem, source.suffix, reserved)
    tasks.append(Task(source, rel_dir, kind, out))

def plan_target(target: Path, output_override: str | None, reserved: set[Path]) -> tuple[Path, list[Task]]:
    target = target.expanduser()
    if target.is_file():
        input_root = target.parent.resolve()
        output_root = Path(output_override).expanduser().resolve() if output_override else default_output_root(input_root)
        if output_root == input_root:
            raise ValueError('输出目录不能与输入目录相同。')
        tasks: list[Task] = []
        add_file_task(target.resolve(), Path('.'), output_root, tasks, reserved)
        return (output_root, tasks)
    input_root = target.resolve()
    output_root = Path(output_override).expanduser().resolve() if output_override else default_output_root(input_root)
    if output_root == input_root:
        raise ValueError('输出目录不能与输入目录相同。')
    tasks = []
    for dirpath, dirnames, filenames in os.walk(input_root):
        current = Path(dirpath)
        kept_dirs = []
        for d in sorted(dirnames, key=natural_key):
            if d.startswith('.'):
                continue
            dpath = (current / d).resolve()
            if dpath == output_root or output_root in dpath.parents:
                continue
            kept_dirs.append(d)
        dirnames[:] = kept_dirs
        rel_dir = current.relative_to(input_root)
        for fname in sorted(filenames, key=natural_key):
            if fname.startswith('.') or fname.startswith('~$'):
                continue
            add_file_task(current / fname, rel_dir, output_root, tasks, reserved)
    return (output_root, tasks)

# ===== 整理器模块：pipeline.py =====
import sys
from dataclasses import dataclass, field
from pathlib import Path

@dataclass
class RunStats:
    excel_ok: int = 0
    image_ok: int = 0
    pdf_ok: int = 0
    word_ok: int = 0
    skipped: list[tuple[Path, str]] = field(default_factory=list)
    failed: list[tuple[Path, str]] = field(default_factory=list)

def process_tasks(tasks: list[Task], cfg: PdfConfig, rotate_landscape: bool, dry_run: bool, quiet: bool) -> RunStats:
    stats = RunStats()
    for task in tasks:
        if task.kind == 'skip':
            stats.skipped.append((task.source, task.reason))
            if not quiet:
                print(f'[跳过] {task.source}（{task.reason}）')
            continue
        if dry_run:
            if not quiet:
                print(f'[计划] {task.source} -> {task.output}')
            continue
        try:
            if task.kind == 'excel':
                result = convert_excel_file(task.source, task.output)
                stats.excel_ok += 1
                if not quiet:
                    print(f'[Excel] {task.source.name} -> {task.output}（{result.sheet_count} 个工作表）')
                    for warning in result.warnings:
                        print(f'  [提示] {warning}')
            elif task.kind == 'image':
                convert_image_file(task.source, task.output, cfg, rotate_landscape)
                stats.image_ok += 1
                if not quiet:
                    print(f'[图片] {task.source.name} -> {task.output}')
            elif task.kind == 'pdf':
                convert_pdf_file(task.source, task.output, cfg, rotate_landscape)
                stats.pdf_ok += 1
                if not quiet:
                    print(f'[PDF] {task.source.name} -> {task.output}')
            elif task.kind == 'word':
                copy_file_atomic(task.source, task.output)
                stats.word_ok += 1
                if not quiet:
                    print(f'[Word 复制] {task.source.name} -> {task.output}')
        except Exception as error:
            stats.failed.append((task.source, str(error)))
            print(f'[失败] {task.source}: {error}', file=sys.stderr)
    return stats

# ===== 整理器模块：version.py =====
APP_VERSION = '1.4.1'

# ===== 整理器模块：updater.py =====
import json
import hashlib
import http.client
import os
import random
import re
import ssl
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import Callable
REPO = 'Maritnbk/Working-Paper-Organization-Tool'
RELEASES_API_URL = f'https://api.github.com/repos/{REPO}/releases/latest'
RELEASES_PAGE_URL = f'https://github.com/{REPO}/releases/latest'
DOWNLOAD_PROXY_PREFIX = 'https://gh-proxy.org/'
_GITHUB_DOWNLOAD_HOSTS = frozenset({'github.com', 'www.github.com', 'objects.githubusercontent.com', 'release-assets.githubusercontent.com', 'raw.githubusercontent.com', 'gist.githubusercontent.com', 'codeload.github.com'})
REQUEST_TIMEOUT = 8.0
MAX_RESPONSE_BYTES = 1024 * 1024
AUTO_CHECK_INTERVAL = 24 * 60 * 60
DOWNLOAD_TIMEOUT = 30.0
DOWNLOAD_CHUNK_SIZE = 64 * 1024
MAX_CHECKSUM_BYTES = 256 * 1024
DOWNLOAD_MAX_THREADS = 32
DOWNLOAD_MIN_PART_SIZE = 256 * 1024
DOWNLOAD_PROGRESS_INTERVAL = 0.1
DOWNLOAD_MAX_RETRIES = 4
DOWNLOAD_RETRY_DELAY = 0.5
DOWNLOAD_RETRY_MAX_DELAY = 5.0
_RETRYABLE_HTTP_CODES = frozenset({408, 425, 429, 500, 502, 503, 504})
_RETRYABLE_NETWORK_ERRORS = (urllib.error.URLError, TimeoutError, ConnectionError, http.client.HTTPException, ssl.SSLError)
STATE_DIR_NAME = 'WorkingPaperTool'
STATE_FILE_NAME = 'update_state.json'
UPDATE_DIR_NAME = 'WorkingPaperTool'
UPDATE_SUBDIR = 'updates'
_PYINSTALLER_ENV_VARS = ('_MEIPASS', '_MEIPASS2', '_PYI_APPLICATION_HOME_DIR', '_PYI_ARCHIVE_FILE', '_PYI_PARENT_PROCESS_LEVEL', '_PYI_SPLASH_IPC')
_VERSION_RE = re.compile('^v?(\\d+)\\.(\\d+)\\.(\\d+)(?:[-+].*)?$')
_SHA256_RE = re.compile('^[0-9a-f]{64}$')

class UpdateCheckError(Exception):
    """检查更新失败；异常消息可直接展示给用户。"""

class UpdateDownloadError(Exception):
    """下载更新失败；异常消息可直接展示给用户。"""

class UpdateDownloadCancelled(Exception):
    """用户取消了更新下载。"""

class UpdateInstallError(Exception):
    """无法启动自替换安装程序；异常消息可直接展示给用户。"""

@dataclass(frozen=True)
class ReleaseAsset:
    name: str
    download_url: str
    size: int = 0
    sha256: str = ''

@dataclass(frozen=True)
class DownloadResult:
    path: Path
    size: int
    sha256: str
    checksum_verified: bool = False

@dataclass(frozen=True)
class UpdateCheckResult:
    status: str
    current_version: str
    latest_version: str | None = None
    release_url: str = RELEASES_PAGE_URL
    release_notes: str = ''
    download_url: str = ''
    published_at: str = ''
    error: str | None = None
    asset_name: str = ''
    asset_size: int = 0
    asset_sha256: str = ''
    checksums_url: str = ''

def parse_version(text: str) -> tuple[int, int, int] | None:
    """解析 v1.2.3 / 1.2.3，忽略 -beta / +build 后缀；非法返回 None。"""
    if not isinstance(text, str):
        return None
    match = _VERSION_RE.match(text.strip())
    if match is None:
        return None
    return (int(match.group(1)), int(match.group(2)), int(match.group(3)))

def format_version(version: tuple[int, int, int]) -> str:
    return f'{version[0]}.{version[1]}.{version[2]}'

def is_newer(latest: str, current: str) -> bool:
    """latest 是否比 current 新；任一方无法解析时返回 False。"""
    latest_parsed = parse_version(latest)
    current_parsed = parse_version(current)
    if latest_parsed is None or current_parsed is None:
        return False
    return latest_parsed > current_parsed

def proxied_download_url(url: str) -> str:
    """为 GitHub 文件下载地址加上加速前缀；其他地址原样返回。"""
    if not isinstance(url, str):
        return ''
    text = url.strip()
    if not text:
        return ''
    if text.lower().startswith(DOWNLOAD_PROXY_PREFIX):
        return text
    try:
        parts = urllib.parse.urlsplit(text)
    except ValueError:
        return text
    if parts.scheme.lower() not in ('http', 'https'):
        return text
    if (parts.hostname or '').lower() not in _GITHUB_DOWNLOAD_HOSTS:
        return text
    return DOWNLOAD_PROXY_PREFIX + text

def _error_result(current_version: str, message: str) -> UpdateCheckResult:
    return UpdateCheckResult(status='error', current_version=current_version, error=message)

def fetch_latest_release(timeout: float=REQUEST_TIMEOUT, opener=None, user_agent: str='WorkingPaperTool') -> dict:
    """请求 GitHub Releases API，返回最新 Release 的 JSON 字典。"""
    request = urllib.request.Request(RELEASES_API_URL, headers={'Accept': 'application/vnd.github+json', 'User-Agent': user_agent})
    open_url = opener or urllib.request.urlopen
    try:
        with open_url(request, timeout=timeout) as response:
            raw = response.read(MAX_RESPONSE_BYTES + 1)
    except urllib.error.HTTPError as exc:
        if exc.code in (403, 429):
            raise UpdateCheckError('GitHub 请求过于频繁，请稍后再试。') from exc
        if exc.code == 404:
            raise UpdateCheckError('未找到可用的发布版本。') from exc
        raise UpdateCheckError(f'GitHub 返回错误（HTTP {exc.code}）。') from exc
    except ssl.SSLError as exc:
        raise UpdateCheckError('HTTPS 证书校验失败，请检查系统时间或网络代理。') from exc
    except urllib.error.URLError as exc:
        if isinstance(exc.reason, TimeoutError):
            raise UpdateCheckError('检查更新超时，请稍后重试。') from exc
        raise UpdateCheckError('网络连接失败，请检查网络或稍后重试。') from exc
    except TimeoutError as exc:
        raise UpdateCheckError('检查更新超时，请稍后重试。') from exc
    except OSError as exc:
        raise UpdateCheckError('网络连接失败，请检查网络或稍后重试。') from exc
    if len(raw) > MAX_RESPONSE_BYTES:
        raise UpdateCheckError('更新信息过大，无法解析。')
    try:
        data = json.loads(raw.decode('utf-8'))
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise UpdateCheckError('更新信息解析失败。') from exc
    if not isinstance(data, dict):
        raise UpdateCheckError('更新信息格式异常。')
    return data

def _normalize_sha256(value: object) -> str:
    """从 GitHub digest（sha256:...）或裸 SHA256 字符串中提取规范摘要。"""
    if not isinstance(value, str):
        return ''
    text = value.strip().lower()
    if text.startswith('sha256:'):
        text = text[len('sha256:'):]
    return text if _SHA256_RE.match(text) else ''

def select_release_asset(release: dict, latest_version: str) -> ReleaseAsset | None:
    """优先选择与版本匹配的 Windows exe 附件，否则选择第一个 exe。"""
    assets = release.get('assets')
    if not isinstance(assets, list):
        assets = []
    expected = f'Working-Paper-Organization-Tool-v{latest_version}.exe'.lower()
    first_exe: ReleaseAsset | None = None
    for asset in assets:
        if not isinstance(asset, dict):
            continue
        name = str(asset.get('name') or '')
        url = str(asset.get('browser_download_url') or '')
        if not url:
            continue
        size_value = asset.get('size')
        size = size_value if isinstance(size_value, int) and (not isinstance(size_value, bool)) and (size_value >= 0) else 0
        sha256 = _normalize_sha256(asset.get('digest')) or _normalize_sha256(asset.get('sha256'))
        item = ReleaseAsset(name=name, download_url=proxied_download_url(url), size=size, sha256=sha256)
        if name.lower() == expected:
            return item
        if first_exe is None and name.lower().endswith('.exe'):
            first_exe = item
    return first_exe

def select_checksums_url(release: dict) -> str:
    """查找 Release 中的 SHA256SUMS.txt 附件下载地址。"""
    assets = release.get('assets')
    if not isinstance(assets, list):
        return ''
    for asset in assets:
        if not isinstance(asset, dict):
            continue
        name = str(asset.get('name') or '').strip().lower()
        if name in ('sha256sums.txt', 'sha256sums'):
            url = str(asset.get('browser_download_url') or '')
            if url:
                return proxied_download_url(url)
    return ''

def select_download_url(release: dict, latest_version: str) -> str:
    """优先选择与版本匹配的 Windows exe 附件，否则回退 Release 页面。"""
    asset = select_release_asset(release, latest_version)
    if asset is not None:
        return asset.download_url
    return str(release.get('html_url') or RELEASES_PAGE_URL)

def build_result(current_version: str, release: dict) -> UpdateCheckResult:
    """由 Release JSON 构造检查结果（纯函数）。"""
    current_parsed = parse_version(current_version)
    if current_parsed is None:
        return _error_result(current_version, f'无法解析当前版本号：{current_version}。')
    tag = str(release.get('tag_name') or '').strip()
    latest_parsed = parse_version(tag)
    if latest_parsed is None:
        return _error_result(current_version, f"无法解析最新版本号：{tag or '未知'}。")
    latest_version = format_version(latest_parsed)
    status = 'update_available' if latest_parsed > current_parsed else 'up_to_date'
    body = release.get('body')
    release_notes = body if isinstance(body, str) else ''
    published_at = release.get('published_at')
    asset = select_release_asset(release, latest_version)
    return UpdateCheckResult(status=status, current_version=current_version, latest_version=latest_version, release_url=str(release.get('html_url') or RELEASES_PAGE_URL), release_notes=release_notes, download_url=asset.download_url if asset is not None else str(release.get('html_url') or RELEASES_PAGE_URL), published_at=published_at if isinstance(published_at, str) else '', asset_name=asset.name if asset is not None else '', asset_size=asset.size if asset is not None else 0, asset_sha256=asset.sha256 if asset is not None else '', checksums_url=select_checksums_url(release))

def check_for_update(current_version: str, timeout: float=REQUEST_TIMEOUT, opener=None) -> UpdateCheckResult:
    """检查更新入口；任何失败都转成 status="error" 的结果，不向调用方抛异常。"""
    try:
        release = fetch_latest_release(timeout=timeout, opener=opener, user_agent=f'WorkingPaperTool/{current_version}')
    except UpdateCheckError as exc:
        return _error_result(current_version, str(exc))
    except Exception:
        return _error_result(current_version, '检查更新时发生未知错误。')
    return build_result(current_version, release)

def updates_dir() -> Path:
    """更新文件临时目录：%TEMP%\\WorkingPaperTool\\updates（其他平台为系统临时目录）。"""
    return Path(tempfile.gettempdir()) / UPDATE_DIR_NAME / UPDATE_SUBDIR

def parse_checksums(text: str) -> dict[str, str]:
    """解析 SHA256SUMS 文本，返回“文件名（小写） -> SHA256”映射。"""
    checksums: dict[str, str] = {}
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith('#'):
            continue
        parts = line.split(None, 1)
        if len(parts) != 2:
            continue
        digest, filename = parts
        digest = digest.lower()
        if not _SHA256_RE.match(digest):
            continue
        filename = filename.strip()
        if filename.startswith('*'):
            filename = filename[1:].strip()
        filename = filename.replace('\\', '/').rsplit('/', 1)[-1].lower()
        if filename:
            checksums[filename] = digest
    return checksums

def fetch_checksum_file(url: str, timeout: float=REQUEST_TIMEOUT, opener=None, user_agent: str='WorkingPaperTool') -> str:
    """下载 SHA256SUMS.txt 内容；失败时抛出 UpdateDownloadError。"""
    url = proxied_download_url(url)
    try:
        request = urllib.request.Request(url, headers={'User-Agent': user_agent})
    except ValueError as exc:
        raise UpdateDownloadError('校验文件下载地址无效。') from exc
    open_url = opener or urllib.request.urlopen
    try:
        with open_url(request, timeout=timeout) as response:
            raw = response.read(MAX_CHECKSUM_BYTES + 1)
    except urllib.error.HTTPError as exc:
        raise UpdateDownloadError(f'无法获取校验文件（HTTP {exc.code}）。') from exc
    except ssl.SSLError as exc:
        raise UpdateDownloadError('HTTPS 证书校验失败，请检查系统时间或网络代理。') from exc
    except urllib.error.URLError as exc:
        if isinstance(exc.reason, TimeoutError):
            raise UpdateDownloadError('获取校验文件超时，请稍后重试。') from exc
        raise UpdateDownloadError('无法获取校验文件，请检查网络后重试。') from exc
    except TimeoutError as exc:
        raise UpdateDownloadError('获取校验文件超时，请稍后重试。') from exc
    except OSError as exc:
        raise UpdateDownloadError('无法获取校验文件，请检查网络后重试。') from exc
    if len(raw) > MAX_CHECKSUM_BYTES:
        raise UpdateDownloadError('校验文件过大，无法解析。')
    try:
        return raw.decode('utf-8-sig')
    except UnicodeDecodeError as exc:
        raise UpdateDownloadError('校验文件格式异常。') from exc

def _notify_progress(callback: Callable[[int, int], None] | None, downloaded: int, total: int) -> None:
    if callback is None:
        return
    try:
        callback(downloaded, total)
    except Exception:
        pass

def _remove_quietly(path: Path) -> None:
    try:
        path.unlink()
    except OSError:
        pass

class _RangeNotSupported(Exception):
    """服务器未按 Range 返回 206，需要回退到单线程整文件下载。"""
_CONTENT_RANGE_RE = re.compile('^\\s*bytes\\s+(\\d+)-(\\d+)/(\\d+|\\*)\\s*$', re.IGNORECASE)

def _resolve_download_threads(total: int, threads: int | None) -> int:
    """把线程数限制在 1..DOWNLOAD_MAX_THREADS，并按分片大小下限收敛。"""
    value = DOWNLOAD_MAX_THREADS if threads is None else threads
    if isinstance(value, bool) or not isinstance(value, int):
        value = DOWNLOAD_MAX_THREADS
    value = max(1, min(DOWNLOAD_MAX_THREADS, value))
    if total > 0:
        value = min(value, max(1, total // DOWNLOAD_MIN_PART_SIZE))
    return value

def _split_ranges(total: int, parts: int) -> list[tuple[int, int]]:
    """把 total 字节均分为 parts 个闭区间 [(start, end), ...]。"""
    if parts <= 1 or total <= 0:
        return [(0, max(0, total - 1))]
    base, extra = divmod(total, parts)
    ranges: list[tuple[int, int]] = []
    start = 0
    for index in range(parts):
        size = base + (1 if index < extra else 0)
        ranges.append((start, start + size - 1))
        start += size
    return ranges

def _file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open('rb') as handle:
        while True:
            chunk = handle.read(1024 * 1024)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()

class _DownloadProgress:
    """线程安全的进度汇总；并行下载时限制回调频率。"""

    def __init__(self, callback: Callable[[int, int], None] | None, total: int) -> None:
        self._callback = callback
        self._total = total
        self._downloaded = 0
        self._lock = threading.Lock()
        self._last_notify = time.monotonic()

    def add(self, amount: int) -> None:
        with self._lock:
            self._downloaded += amount
            now = time.monotonic()
            if now - self._last_notify < DOWNLOAD_PROGRESS_INTERVAL:
                return
            self._last_notify = now
            _notify_progress(self._callback, self._downloaded, self._total)

    def flush(self) -> None:
        with self._lock:
            _notify_progress(self._callback, self._downloaded, self._total)

def _check_range_response(response: object, start: int, end: int, total: int) -> None:
    """校验分片响应确实是请求的 206 区间；否则抛 _RangeNotSupported。"""
    status = getattr(response, 'status', None)
    if status is None:
        getcode = getattr(response, 'getcode', None)
        if callable(getcode):
            status = getcode()
    if status != 206:
        raise _RangeNotSupported(f'HTTP {status}')
    headers = getattr(response, 'headers', None)
    if headers is None:
        return
    value = headers.get('Content-Range')
    if not value:
        return
    match = _CONTENT_RANGE_RE.match(str(value))
    if match is None:
        raise _RangeNotSupported('Content-Range 格式异常')
    if int(match.group(1)) != start or int(match.group(2)) != end:
        raise _RangeNotSupported('Content-Range 与请求分片不一致')
    total_text = match.group(3)
    if total_text != '*' and int(total_text) != total:
        raise _RangeNotSupported('Content-Range 总大小与预期不一致')

def _is_timeout_error(exc: BaseException) -> bool:
    if isinstance(exc, TimeoutError):
        return True
    if isinstance(exc, urllib.error.URLError):
        return isinstance(exc.reason, TimeoutError)
    return False

def _wait_before_retry(attempt: int, cancel_event: threading.Event | None, abort: threading.Event) -> None:
    """分片重试前的指数退避加随机抖动；期间仍响应取消和整体失败。"""
    base_delay = min(DOWNLOAD_RETRY_DELAY * 2 ** (attempt - 1), DOWNLOAD_RETRY_MAX_DELAY)
    delay = random.uniform(base_delay * 0.5, base_delay)
    deadline = time.monotonic() + delay
    while True:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return
        if cancel_event is not None and cancel_event.is_set():
            raise UpdateDownloadCancelled('已取消下载。')
        if abort.is_set():
            return
        time.sleep(min(0.1, remaining))

def _download_parallel(url: str, part_path: Path, total: int, threads: int, *, timeout: float, opener, user_agent: str, progress_callback: Callable[[int, int], None] | None, cancel_event: threading.Event | None) -> tuple[int, int, str]:
    """按 Range 分片并行下载到预分配文件；返回 (已下载, 总大小, SHA256)。"""
    ranges = _split_ranges(total, threads)
    _notify_progress(progress_callback, 0, total)
    with part_path.open('wb') as handle:
        handle.truncate(total)
    open_url = opener or urllib.request.urlopen
    abort = threading.Event()
    errors: list[BaseException] = []
    errors_lock = threading.Lock()
    progress = _DownloadProgress(progress_callback, total)

    def worker(start: int, end: int) -> None:
        try:
            with part_path.open('r+b') as handle:
                handle.seek(start)
                current = start
                attempts = 0
                while current <= end:
                    if cancel_event is not None and cancel_event.is_set():
                        raise UpdateDownloadCancelled('已取消下载。')
                    if abort.is_set():
                        return
                    request = urllib.request.Request(url, headers={'User-Agent': user_agent, 'Range': f'bytes={current}-{end}'})
                    try:
                        with open_url(request, timeout=timeout) as response:
                            _check_range_response(response, current, end, total)
                            while current <= end:
                                if cancel_event is not None and cancel_event.is_set():
                                    raise UpdateDownloadCancelled('已取消下载。')
                                if abort.is_set():
                                    return
                                chunk = response.read(min(DOWNLOAD_CHUNK_SIZE, end - current + 1))
                                if not chunk:
                                    raise http.client.IncompleteRead(b'', end - current + 1)
                                handle.write(chunk)
                                current += len(chunk)
                                progress.add(len(chunk))
                                attempts = 0
                            handle.flush()
                    except _RangeNotSupported:
                        raise
                    except UpdateDownloadCancelled:
                        raise
                    except urllib.error.HTTPError as exc:
                        if exc.code not in _RETRYABLE_HTTP_CODES:
                            raise
                        exc.close()
                        attempts += 1
                        if attempts > DOWNLOAD_MAX_RETRIES:
                            raise UpdateDownloadError(f'分片下载失败（HTTP {exc.code}），已自动重试 {DOWNLOAD_MAX_RETRIES} 次仍失败，请稍后重试。') from exc
                        _wait_before_retry(attempts, cancel_event, abort)
                    except _RETRYABLE_NETWORK_ERRORS as exc:
                        attempts += 1
                        if attempts > DOWNLOAD_MAX_RETRIES:
                            if _is_timeout_error(exc):
                                raise UpdateDownloadError(f'分片下载超时，已自动重试 {DOWNLOAD_MAX_RETRIES} 次仍失败，请稍后重试。') from exc
                            raise UpdateDownloadError(f'分片下载失败，已自动重试 {DOWNLOAD_MAX_RETRIES} 次仍失败，请检查网络后重试。') from exc
                        _wait_before_retry(attempts, cancel_event, abort)
                        handle.seek(current)
        except BaseException as exc:
            with errors_lock:
                if not errors:
                    errors.append(exc)
            abort.set()
    workers = [threading.Thread(target=worker, args=(start, end), daemon=True, name=f'wpo-download-{index}') for index, (start, end) in enumerate(ranges)]
    for item in workers:
        item.start()
    for item in workers:
        item.join()
    if errors:
        raise errors[0]
    progress.flush()
    with part_path.open('r+b') as handle:
        handle.flush()
        os.fsync(handle.fileno())
    return (total, total, _file_sha256(part_path))

def _download_single(url: str, part_path: Path, total: int, asset_size: int, *, timeout: float, opener, user_agent: str, progress_callback: Callable[[int, int], None] | None, cancel_event: threading.Event | None) -> tuple[int, int, str]:
    """单线程整文件下载；返回 (已下载, 总大小, SHA256)。"""
    try:
        request = urllib.request.Request(url, headers={'User-Agent': user_agent})
    except ValueError as exc:
        raise UpdateDownloadError('下载地址无效。') from exc
    open_url = opener or urllib.request.urlopen
    downloaded = 0
    digest = hashlib.sha256()
    with open_url(request, timeout=timeout) as response:
        headers = getattr(response, 'headers', None)
        if total <= 0 and headers is not None:
            try:
                header_size = int(headers.get('Content-Length', ''))
            except (TypeError, ValueError):
                header_size = 0
            if header_size > 0:
                total = header_size
        _notify_progress(progress_callback, 0, total)
        with part_path.open('wb') as handle:
            while True:
                if cancel_event is not None and cancel_event.is_set():
                    raise UpdateDownloadCancelled('已取消下载。')
                chunk = response.read(DOWNLOAD_CHUNK_SIZE)
                if not chunk:
                    break
                handle.write(chunk)
                downloaded += len(chunk)
                digest.update(chunk)
                if asset_size > 0 and downloaded > asset_size:
                    raise UpdateDownloadError('下载文件大小超出预期，已取消。')
                _notify_progress(progress_callback, downloaded, total)
            handle.flush()
            os.fsync(handle.fileno())
    if cancel_event is not None and cancel_event.is_set():
        raise UpdateDownloadCancelled('已取消下载。')
    return (downloaded, total, digest.hexdigest())

def download_update(asset: ReleaseAsset, *, dest_dir: Path | None=None, dest_path: Path | None=None, checksums_url: str='', progress_callback: Callable[[int, int], None] | None=None, cancel_event: threading.Event | None=None, timeout: float=DOWNLOAD_TIMEOUT, opener=None, user_agent: str='WorkingPaperTool', threads: int | None=None) -> DownloadResult:
    """下载 Windows exe 更新包，校验大小与 SHA256，支持进度回调和取消。

    已知文件大小时默认按最多 DOWNLOAD_MAX_THREADS 个连接做 Range 分片下载；
    服务器不支持 Range 时自动回退到单线程整文件下载。
    """
    filename = Path(asset.name).name
    if not filename or filename != asset.name or (not filename.lower().endswith('.exe')):
        raise UpdateDownloadError('更新文件名称无效。')
    download_url = proxied_download_url(asset.download_url)
    if not download_url:
        raise UpdateDownloadError('没有可用的下载地址。')
    if dest_path is None:
        base = Path(dest_dir) if dest_dir is not None else updates_dir()
        dest_path = base / filename
    else:
        dest_path = Path(dest_path)
        if dest_path.is_dir():
            dest_path = dest_path / filename
    if not dest_path.name:
        raise UpdateDownloadError('更新文件保存路径无效。')
    if cancel_event is not None and cancel_event.is_set():
        raise UpdateDownloadCancelled('已取消下载。')
    expected_sha = _normalize_sha256(asset.sha256)
    if checksums_url:
        checksum_text = fetch_checksum_file(checksums_url, timeout=REQUEST_TIMEOUT, opener=opener, user_agent=user_agent)
        checksum = parse_checksums(checksum_text).get(filename.lower())
        if not checksum:
            raise UpdateDownloadError('校验文件未包含该更新文件，已取消下载。')
        if expected_sha and checksum != expected_sha:
            raise UpdateDownloadError('校验信息不一致，已取消下载。')
        expected_sha = checksum
    part_path = dest_path.with_name(dest_path.name + '.part')
    total = asset.size if asset.size > 0 else 0
    thread_count = _resolve_download_threads(total, threads)
    try:
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        if total > 0 and thread_count > 1:
            try:
                downloaded, total, actual_sha = _download_parallel(download_url, part_path, total, thread_count, timeout=timeout, opener=opener, user_agent=user_agent, progress_callback=progress_callback, cancel_event=cancel_event)
            except _RangeNotSupported:
                _remove_quietly(part_path)
                downloaded, total, actual_sha = _download_single(download_url, part_path, total, asset.size, timeout=timeout, opener=opener, user_agent=user_agent, progress_callback=progress_callback, cancel_event=cancel_event)
        else:
            downloaded, total, actual_sha = _download_single(download_url, part_path, total, asset.size, timeout=timeout, opener=opener, user_agent=user_agent, progress_callback=progress_callback, cancel_event=cancel_event)
        if asset.size > 0 and downloaded != asset.size:
            raise UpdateDownloadError('下载文件大小不匹配，请重试。')
        if total > 0 and downloaded != total:
            raise UpdateDownloadError('下载文件大小不匹配，请重试。')
        if expected_sha and actual_sha != expected_sha:
            raise UpdateDownloadError('下载文件校验失败，文件可能已损坏或被篡改，已删除。')
        os.replace(part_path, dest_path)
    except UpdateDownloadCancelled:
        _remove_quietly(part_path)
        raise
    except UpdateDownloadError:
        _remove_quietly(part_path)
        raise
    except urllib.error.HTTPError as exc:
        _remove_quietly(part_path)
        if exc.code in (403, 429):
            raise UpdateDownloadError('下载请求过于频繁，请稍后再试。') from exc
        if exc.code == 404:
            raise UpdateDownloadError('更新文件不存在，可能已被移除。') from exc
        raise UpdateDownloadError(f'下载失败：GitHub 返回错误（HTTP {exc.code}）。') from exc
    except ssl.SSLError as exc:
        _remove_quietly(part_path)
        raise UpdateDownloadError('HTTPS 证书校验失败，请检查系统时间或网络代理。') from exc
    except urllib.error.URLError as exc:
        _remove_quietly(part_path)
        if isinstance(exc.reason, TimeoutError):
            raise UpdateDownloadError('下载超时，请稍后重试。') from exc
        raise UpdateDownloadError('下载失败，请检查网络或稍后重试。') from exc
    except TimeoutError as exc:
        _remove_quietly(part_path)
        raise UpdateDownloadError('下载超时，请稍后重试。') from exc
    except OSError as exc:
        _remove_quietly(part_path)
        raise UpdateDownloadError('无法保存更新文件，请检查磁盘空间或目录权限。') from exc
    except Exception as exc:
        _remove_quietly(part_path)
        raise UpdateDownloadError('下载更新时发生未知错误。') from exc
    return DownloadResult(path=dest_path, size=downloaded, sha256=actual_sha, checksum_verified=bool(expected_sha))

def state_path() -> Path:
    """本地状态文件路径：Windows 用 %APPDATA%，其他环境用用户目录。"""
    appdata = os.environ.get('APPDATA')
    if appdata:
        base = Path(appdata) / STATE_DIR_NAME
    else:
        base = Path.home() / '.working_paper_tool'
    return base / STATE_FILE_NAME

def load_state() -> dict[str, object]:
    """读取本地检查状态；文件缺失或损坏时返回空字典。"""
    try:
        data = json.loads(state_path().read_text(encoding='utf-8'))
    except (OSError, ValueError, UnicodeDecodeError):
        return {}
    if not isinstance(data, dict):
        return {}
    state: dict[str, object] = {}
    last_checked = data.get('last_checked_at')
    if isinstance(last_checked, (int, float)) and (not isinstance(last_checked, bool)):
        state['last_checked_at'] = float(last_checked)
    skipped = data.get('skipped_version')
    if isinstance(skipped, str) and skipped.strip():
        state['skipped_version'] = skipped.strip()
    return state

def save_state(state: dict[str, object]) -> bool:
    """原子写入本地状态；失败时返回 False，不抛异常。"""
    path = state_path()
    tmp = path.with_name(f'{path.name}.{os.getpid()}.tmp')
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding='utf-8')
        os.replace(tmp, path)
        return True
    except OSError:
        try:
            tmp.unlink()
        except OSError:
            pass
        return False

def should_auto_check(state: dict[str, object], now: float | None=None, interval: float=AUTO_CHECK_INTERVAL) -> bool:
    """距上次成功检查是否已达到自动检查间隔。"""
    last_checked = state.get('last_checked_at')
    if not isinstance(last_checked, (int, float)) or isinstance(last_checked, bool):
        return True
    current = time.time() if now is None else now
    elapsed = current - float(last_checked)
    return not 0 <= elapsed < interval

def is_version_skipped(state: dict[str, object], version: str) -> bool:
    """用户是否选择了跳过该版本。"""
    skipped = state.get('skipped_version')
    if not isinstance(skipped, str) or not skipped.strip():
        return False
    skipped_parsed = parse_version(skipped)
    version_parsed = parse_version(version)
    if skipped_parsed is not None and version_parsed is not None:
        return skipped_parsed == version_parsed
    return skipped.strip().lstrip('vV') == version.strip().lstrip('vV')

def mark_checked(state: dict[str, object], checked_at: float | None=None, skipped_version: str | None=None) -> dict[str, object]:
    """返回更新后的状态副本：记录检查时间，可选记录跳过的版本。"""
    updated = dict(state)
    updated['last_checked_at'] = time.time() if checked_at is None else checked_at
    if skipped_version:
        updated['skipped_version'] = skipped_version
    return updated

def is_self_update_supported() -> bool:
    """仅 Windows 下的 PyInstaller 打包版本支持应用内自替换。"""
    return os.name == 'nt' and bool(getattr(sys, 'frozen', False))

def can_write_install_dir(target: Path | None=None) -> bool:
    """检查当前 exe 所在目录是否可写（避免在 Program Files 下强行提权）。"""
    target_path = Path(target) if target is not None else Path(sys.executable)
    parent = target_path.parent
    if not parent.is_dir():
        return False
    try:
        with tempfile.NamedTemporaryFile(prefix='.wpt_write_', dir=parent, delete=True):
            return True
    except OSError:
        return False

def build_update_script() -> str:
    """生成自替换批处理脚本。

    脚本只包含 ASCII 字符，路径通过环境变量传入，避免中文或空格路径在
    不同系统代码页下被错误解析；所有路径引用都使用双引号。
    """
    lines = ['@echo off', 'setlocal EnableExtensions DisableDelayedExpansion', 'set "WPT_PID=%WPT_UPDATE_PID%"', 'set "WPT_TARGET=%WPT_UPDATE_TARGET%"', 'set "WPT_SOURCE=%WPT_UPDATE_SOURCE%"', 'set "WPT_LIST=%~dp0wait_%WPT_PID%.txt"', 'if not defined WPT_PID goto :failed', 'if not defined WPT_TARGET goto :failed', 'if not defined WPT_SOURCE goto :failed', ':wait', 'tasklist /FI "PID eq %WPT_PID%" /NH > "%WPT_LIST%" 2>nul', 'findstr /C:"%WPT_PID%" "%WPT_LIST%" >nul', 'if not errorlevel 1 (', '    ping -n 2 127.0.0.1 >nul', '    goto :wait', ')', 'del "%WPT_LIST%" >nul 2>&1', 'set /a WPT_ATTEMPTS=0', ':replace', 'copy /Y "%WPT_SOURCE%" "%WPT_TARGET%" >nul 2>&1', 'if not errorlevel 1 goto :launch', 'set /a WPT_ATTEMPTS=WPT_ATTEMPTS+1', 'if %WPT_ATTEMPTS% GEQ 30 goto :failed', 'ping -n 2 127.0.0.1 >nul', 'goto :replace', ':launch', 'start "" "%WPT_TARGET%"', 'del "%~f0" >nul 2>&1', 'exit /b 0', ':failed', 'if defined WPT_LIST del "%WPT_LIST%" >nul 2>&1', 'if defined WPT_TARGET start "" "%WPT_TARGET%"', 'del "%~f0" >nul 2>&1', 'exit /b 1']
    return '\n'.join(lines) + '\n'

def launch_update_installer(source: Path, *, target: Path | None=None, pid: int | None=None, script_dir: Path | None=None, popen=None) -> Path:
    """生成并启动独立的更新脚本；调用方随后应退出当前应用。"""
    if os.name != 'nt':
        raise UpdateInstallError('应用内安装仅支持 Windows。')
    source_path = Path(source)
    if not source_path.is_file():
        raise UpdateInstallError('更新文件不存在，请重新下载。')
    target_path = Path(target) if target is not None else Path(sys.executable)
    if not target_path.is_file():
        raise UpdateInstallError('无法找到当前程序文件。')
    source_path = source_path.resolve()
    target_path = target_path.resolve()
    directory = Path(script_dir) if script_dir is not None else updates_dir()
    script_path = directory / f'apply_update_{(pid if pid is not None else os.getpid())}.cmd'
    try:
        directory.mkdir(parents=True, exist_ok=True)
        script_path.write_text(build_update_script(), encoding='ascii')
    except OSError as exc:
        raise UpdateInstallError('无法创建更新脚本，请检查临时目录权限。') from exc
    env = os.environ.copy()
    for name in _PYINSTALLER_ENV_VARS:
        env.pop(name, None)
    env.update({'WPT_UPDATE_PID': str(pid if pid is not None else os.getpid()), 'WPT_UPDATE_TARGET': str(target_path), 'WPT_UPDATE_SOURCE': str(source_path)})
    creationflags = getattr(subprocess, 'DETACHED_PROCESS', 0) | getattr(subprocess, 'CREATE_NEW_PROCESS_GROUP', 0)
    command = [os.environ.get('COMSPEC') or 'cmd.exe', '/d', '/c', str(script_path)]
    try:
        (popen or subprocess.Popen)(command, env=env, cwd=str(directory), creationflags=creationflags, close_fds=True, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception as exc:
        _remove_quietly(script_path)
        raise UpdateInstallError(f'无法启动更新程序：{exc}') from exc
    return script_path

# ===== 整理器模块：cli.py =====
import argparse
import sys
from pathlib import Path

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog='底稿资料整理.py', description='把指定文件/文件夹中的 Excel、图片、PDF 转换排版，Word 原样复制。')
    parser.add_argument('targets', nargs='+', help='要处理的文件或文件夹（可多个）')
    parser.add_argument('-o', '--output', help='输出根目录（默认：{输入目录}-已排版）')
    parser.add_argument('--no-rotate', action='store_true', help='不把横向图片/PDF 顺时针旋转 90°')
    parser.add_argument('--max-image-px', type=int, default=3000, help='图片最长边像素上限（默认 3000）')
    parser.add_argument('--margin', type=float, default=12.0, help='PDF 页边距，单位毫米（默认 12）')
    parser.add_argument('--dry-run', action='store_true', help='只列出处理计划，不写文件')
    parser.add_argument('-q', '--quiet', action='store_true', help='只输出错误与汇总')
    parser.add_argument('--version', action='version', version=APP_VERSION)
    return parser

def main(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    rotate_landscape = not args.no_rotate
    cfg = PdfConfig(margin=args.margin * MM, bottom_margin=args.margin * MM, max_image_px=args.max_image_px)
    reserved: set[Path] = set()
    all_tasks = []
    output_roots: list[Path] = []
    for target_text in args.targets:
        target = Path(target_text)
        if not target.exists():
            print(f'[错误] 目标不存在：{target_text}', file=sys.stderr)
            return 2
        try:
            output_root, tasks = plan_target(target, args.output, reserved)
        except ValueError as error:
            print(f'[错误] {error}', file=sys.stderr)
            return 2
        output_roots.append(output_root)
        all_tasks.extend(tasks)
    if not all_tasks:
        print('没有需要处理的文件。')
        return 0
    stats = process_tasks(all_tasks, cfg, rotate_landscape, args.dry_run, args.quiet)
    if args.dry_run:
        planned = sum((1 for t in all_tasks if t.kind != 'skip'))
        print(f'计划处理 {planned} 个文件，跳过 {len(stats.skipped)} 个。')
        return 0
    print(f'完成：Excel {stats.excel_ok} 个，图片 {stats.image_ok} 个，PDF {stats.pdf_ok} 个，Word 复制 {stats.word_ok} 个，跳过 {len(stats.skipped)} 个，失败 {len(stats.failed)} 个。')
    for root in dict.fromkeys(output_roots):
        print(f'输出目录：{root}')
    for path, reason in stats.skipped:
        print(f'  跳过：{path}（{reason}）')
    for path, reason in stats.failed:
        print(f'  失败：{path}（{reason}）')
    return 1 if stats.failed else 0

if __name__ == "__main__":
    sys.exit(main())
