"""排版规则常量与数字格式判定。

对应参考项目 Core/Rules/ExcelFormattingRules.cs。
"""

from __future__ import annotations

import re
from typing import Iterable, Iterator, List, Optional

# ---------------------------------------------------------------- 页面常量
A4_PAPER_SIZE = 9
PORTRAIT_SCALE_THRESHOLD = 0.70
# 文字比列宽时，只把列拓到这个宽度；再宽就改为自动换行，避免一个超长名称撑宽整张表。
COLUMN_TEXT_WIDTH_CAP = 40.0
SINGLE_PAGE_HEIGHT_TOLERANCE = 1.15
TOP_MARGIN_CENTIMETERS = 2.0
BOTTOM_MARGIN_CENTIMETERS = 3.0
LEFT_MARGIN_CENTIMETERS = 1.5
RIGHT_MARGIN_CENTIMETERS = 1.5
HEADER_MARGIN_CENTIMETERS = 0.8
FOOTER_MARGIN_CENTIMETERS = 0.8

_CENTIMETERS_PER_INCH = 2.54

# ---------------------------------------------------------------- 关键词表
IDENTIFIER_KEYWORDS = (
    "序号", "编号", "代码", "编码", "索引号", "索引", "页码", "页次", "行次", "行数", "栏次", "凭证号", "凭证字号", "字号",
    "发票号", "账号", "税号", "证件号", "身份证号", "邮编", "手机号", "电话号",
    "联系电话", "办公电话", "附注", "注释", "备注",
)

NON_MONETARY_KEYWORDS = (
    "年度", "年份", "月份", "期间", "期数", "天数", "月数", "笔数", "张数",
    "人数", "户数", "套数", "件数", "份数", "数量", "电话", "手机",
    "会计年月", "会计期间", "分摊系数", "系数", "权重", "比例系数",
    "折旧年限", "使用年限", "摊销年限", "年限", "排名", "名次", "排序", "顺位",
)

# 列名明确以这些非金额性质词结尾时，前缀里的“成本/费用/收入/资产”等词不得把整列误判为金额。
NON_MONETARY_SUFFIXES = (
    "分摊系数", "比例系数", "系数", "权重", "年限", "编码", "代码", "字号", "账号",
    "证件号", "税号", "期间", "年月",
)

MONETARY_UNIT_LABELS = ("（元）", "（万元）", "(元)", "(万元)")

MONETARY_KEYWORDS = ("金额", "单价", "原值", "净值", "余额", "费用", "成本", "税额", "合计") + MONETARY_UNIT_LABELS

STRONG_HEADER_LABELS = (
    "项目", "科目", "摘要", "名称", "内容", "行次", "序号", "单位名称", "客户名称",
    "供应商名称", "款项性质", "类别", "明细", "说明",
)

PRE_HEADER_INFO_LABELS = (
    "编制单位", "被审计单位", "单位名称", "编制人", "复核人", "制表人", "审核人",
    "金额单位", "单位", "币种", "日期", "期间", "截止日期", "报表日期", "会计期间",
    "索引号", "索引", "页码", "页次", "附注", "项目", "填报日期", "批准日期",
)

PRE_HEADER_CURRENCY_VALUES = ("元", "万元", "人民币", "人民币元", "美元", "港币", "欧元", "日元")
PRE_HEADER_ORGANIZATION_SUFFIXES = ("公司", "集团", "事务所", "银行", "厂", "中心", "研究院", "局", "委员会")
PRE_HEADER_BUSINESS_KEYWORDS = ("金额", "余额", "合计", "借方", "贷方", "数量", "单价")

EXPLICIT_DATA_HEADER_KEYWORDS = (
    "借方", "贷方", "方向", "余额", "发生额", "本年", "上年", "本期", "上期",
    "增加", "减少", "折旧", "摊销", "减值", "准备", "账面", "计税", "公允",
    "票面", "利率", "账龄", "占比", "比例", "税率", "跌价", "坏账",
)

# 具体年份标签（如 2025年度）表示横向年度对比金额列。
SPECIFIC_YEAR_LABEL = re.compile(r"(?:19|20)[0-9]{2}\s*年", re.IGNORECASE)
FORMAT_DECORATION_TOKEN = re.compile(r'\\.|"[^"]*"|\[[^\]]*\]')

# 跳过引号文字、转义字符和颜色条件，保留日期标记与累计时间格式。
DATE_FORMAT_TOKENS = re.compile(
    r'(?:\\|_|\*).|"[^"]*"|(?P<date>\[(?:h+|m+|s+|\$-f(?:400|800))\])|\[[^\]]*\]'
    r'|(?P<datetoken>(?<![a-z])(?:am/pm|a/p|[ymdhs]+)(?![a-z]))',
    re.IGNORECASE,
)

# 跳过引号文字、转义字符和方括号条件，仅匹配真正会乘以 100 的未转义百分号。
SCALING_PERCENT_TOKEN = re.compile(r'(?:\\|_|\*).|"[^"]*"|\[[^\]]*\]|(?P<pct>%)')

# 匹配带引号的文字百分号、反斜杠转义百分号或全角百分号（均不触发 Excel 乘以 100）。
LITERAL_PERCENT_TOKEN = re.compile(r'(?P<lit>"[^"]*[%％][^"]*"|\\%|％)')

_COLOR_NAMES = (
    r"black|blue|cyan|green|magenta|red|white|yellow|color\d{1,2}"
    r"|黑色|蓝色|青色|绿色|洋红色?|红色|白色|黄色|颜色\d{1,2}"
)

NUMBER_FORMAT_COLOR_TOKEN = re.compile(r"\[(?:" + _COLOR_NAMES + r")\]", re.IGNORECASE)

EMPTY_NUMBER_FORMAT_SECTION = re.compile(
    r'\A(?:\s|"[\s]*"|_.|(?:\\|\*)\s|\[(?:' + _COLOR_NAMES + r'|[<>=][^\]]*)\])*\Z',
    re.IGNORECASE,
)


# ---------------------------------------------------------------- 目标格式
def get_target_number_format() -> str:
    return "#,##0.00;-#,##0.00"


def get_target_percentage_format() -> str:
    return "0.00%"


def get_target_chinese_font_name() -> str:
    return "宋体"


def get_target_western_font_name() -> str:
    return "Times New Roman"


def get_pure_black_hex() -> str:
    return "FF000000"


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


# ---------------------------------------------------------------- 模式位
MODE_NONE = 0
MODE_NUMBER_FORMAT = 1
MODE_BORDER_UNIFORM = 2


def includes_number_format(mode: int) -> bool:
    return (mode & MODE_NUMBER_FORMAT) != 0


def includes_border_uniform(mode: int) -> bool:
    return (mode & MODE_BORDER_UNIFORM) != 0


# ---------------------------------------------------------------- 数字格式判定
def is_built_in_date_format_id(num_fmt_id: int) -> bool:
    return 14 <= num_fmt_id <= 22 or 45 <= num_fmt_id <= 47 or 55 <= num_fmt_id <= 58


def is_built_in_percentage_format_id(num_fmt_id: int) -> bool:
    return num_fmt_id in (9, 10)


def is_percentage_number_format(number_format: Optional[str]) -> bool:
    if not number_format or not number_format.strip():
        return False
    if has_literal_percent_sign(number_format):
        return False
    return any(m.group("pct") for m in SCALING_PERCENT_TOKEN.finditer(number_format))


def has_literal_percent_sign(number_format: Optional[str]) -> bool:
    if not number_format or not number_format.strip():
        return False
    return LITERAL_PERCENT_TOKEN.search(number_format) is not None


def is_date_number_format(number_format: Optional[str]) -> bool:
    if not number_format or not number_format.strip():
        return False
    return any(
        m.group("date") or m.group("datetoken") for m in DATE_FORMAT_TOKENS.finditer(number_format)
    )


def count_unit_scaling_commas(number_format: Optional[str]) -> int:
    """检测自定义数字格式的单位缩放逗号（一个逗号除以一千，两个除以一百万）。"""
    if not number_format:
        return 0
    return sum(_count_section_scaling_commas(section) for section in split_format_sections(number_format))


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
        if character == "\\":
            index += 2
            continue

        if character == '"':
            end = section.find('"', index + 1)
            index = length if end < 0 else end + 1
            continue

        if character == "[":
            end = section.find("]", index + 1)
            index = length if end < 0 else end + 1
            continue

        if character != ",":
            index += 1
            continue

        run_end = index
        while run_end + 1 < length and section[run_end + 1] == ",":
            run_end += 1

        previous = section[index - 1] if index > 0 else "\0"
        next_index = run_end + 1
        next_character = section[next_index] if next_index < length else "\0"
        previous_is_placeholder = previous in "0#?"
        next_is_placeholder = next_character in "0#?"

        # 千分位逗号后面紧跟另一个占位符，属于分组而非单位缩放。
        if previous_is_placeholder and (
            next_character == "\0" or next_character == "." or not next_is_placeholder
        ):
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
        if character == "\\":
            index += 2
        elif character == '"':
            end = format_code.find('"', index + 1)
            index = length if end < 0 else end + 1
        elif character == "[":
            end = format_code.find("]", index + 1)
            index = length if end < 0 else end + 1
        elif character in "0#?":
            return True
        else:
            index += 1

    return False


def is_hidden_number_format(number_format: Optional[str]) -> bool:
    """保护正数或负数留空的格式，以及原本就不显示数字的格式。"""
    if not number_format or not number_format.strip():
        return False

    sections = split_format_sections(number_format)
    if len(sections) > 1 and (
        EMPTY_NUMBER_FORMAT_SECTION.search(sections[0]) is not None
        or EMPTY_NUMBER_FORMAT_SECTION.search(sections[1]) is not None
    ):
        return True

    return (
        number_format.strip().lower() != "general"
        and not is_date_number_format(number_format)
        and not any(contains_digit_placeholder(section) for section in sections)
    )


def contains_specific_year_label(header_text: Optional[str]) -> bool:
    if not header_text or not header_text.strip():
        return False
    return SPECIFIC_YEAR_LABEL.search(header_text) is not None


def is_specific_year_amount_header(header_text: Optional[str]) -> bool:
    return contains_specific_year_label(header_text) and not is_non_monetary_header_text(header_text)


def is_explicit_monetary_header_text(header_text: Optional[str]) -> bool:
    """列头明确表达金额含义时返回 true，用于压过“最左列递增整数=序号”的启发式。"""
    text = (header_text or "").strip()
    if not text or is_non_monetary_header_text(text):
        return False

    return (
        text.endswith("费")
        or any(text.endswith(unit) for unit in MONETARY_UNIT_LABELS)
        or any(word in text for word in MONETARY_KEYWORDS)
    )


def is_non_monetary_header_text(header_text: Optional[str]) -> bool:
    text = (header_text or "").strip()
    if not text or text.endswith("金额") or any(text.endswith(unit) for unit in MONETARY_UNIT_LABELS):
        return False

    # “成本分摊系数”“收入确认年限”“资产编号”等后缀已明确业务性质，优先于前缀金额词。
    if any(text.endswith(suffix) for suffix in NON_MONETARY_SUFFIXES):
        return True

    if any(word in text for word in IDENTIFIER_KEYWORDS):
        return True

    if text.endswith("费") or any(word in text for word in MONETARY_KEYWORDS):
        return False

    # “2025年度”“2024年1-12月”等带具体年份的横向对比列是金额列，只有泛指年度仍按年份列排除。
    without_specific_year = SPECIFIC_YEAR_LABEL.sub("", text)
    return any(word in without_specific_year for word in NON_MONETARY_KEYWORDS)


def is_zero_padded_number_format(number_format: Optional[str]) -> bool:
    """识别纯前导补零编号格式（如 0000、000000）。"""
    if not number_format or not number_format.strip():
        return False

    has_zeros = False
    for section in split_format_sections(number_format):
        stripped = FORMAT_DECORATION_TOKEN.sub("", section).strip()
        if not stripped:
            continue
        if len(stripped) < 2 or any(character != "0" for character in stripped):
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
        if character == "\\" or (not in_quote and not in_bracket and character in "_*"):
            index += 2
            continue

        if character == '"' and not in_bracket:
            in_quote = not in_quote
        elif character == "[" and not in_quote:
            in_bracket = True
        elif character == "]" and in_bracket:
            in_bracket = False
        elif character == ";" and not in_quote and not in_bracket:
            sections.append(format_code[start:index])
            start = index + 1

        index += 1

    sections.append(format_code[start:])
    return sections
