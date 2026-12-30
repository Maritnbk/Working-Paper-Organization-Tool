"""表头与列识别。

对应参考项目 Analysis/HeaderAndColumnAnalyzer.cs。
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from typing import Dict, FrozenSet, Iterable, List, Optional, Sequence, Tuple

from lxml import etree

from . import ooxml, rules
from .ooxml import SheetBounds, qn

_SPECIFIC_PERIOD_LABEL = re.compile(
    r"\A(?:(?:19[0-9]{2}|20[0-9]{2}|2100)(?:年(?:度)?)?|(?:[1-9]|1[0-2])月|[Qq][1-4]|[一二三四]季度)\Z"
)

STRONG_HEADER_LABELS = frozenset(
    (
        "序号 编号 凭证号 凭证字号 项目 项目名称 名称 摘要 日期 金额 审核金额 "
        "数量 单价 单位 规格 型号 科目 科目编码 科目名称 行次 备注 部门 "
        "期初 期初余额 期末 期末余额 发生额 借方 贷方 余额 会计年月 会计期间 字号"
    ).split()
)

# 表前元信息词只在“整个标签格”或“冒号前标签”完全匹配时才生效。
PRE_HEADER_INFO_LABELS = (
    "编制单位", "编制人", "制表单位", "制表人", "复核人", "公司名称", "日期", "截止日期",
    "报表日期", "币种", "货币单位", "金额单位", "计量单位", "单位", "期间", "制表",
    "报送日期", "填表人", "审核人", "制表日期", "编制日期", "填报日期", "报出日期",
)

STRONG_PRE_HEADER_INFO_LABELS = frozenset(
    (
        "编制人 制表人 复核人 审核人 编制单位 制表单位 公司名称 "
        "编制日期 制表日期 填报日期 报出日期 截止日期 报表日期 "
        "币种 货币单位 金额单位 计量单位"
    ).split()
)

PRE_HEADER_BUSINESS_KEYWORDS = ("金额", "余额", "单价", "收入", "成本", "费用", "借方", "贷方")

EXPLICIT_DATA_HEADER_KEYWORDS = (
    "名称", "项目", "摘要", "科目", "客户", "供应商", "发生额", "借方", "贷方",
    "完成值", "小计", "比例", "占比", "比率",
)

_PRE_HEADER_DATE_VALUE = re.compile(
    r"\A\d{4}\s*[-/.年]\s*\d{1,2}(?:\s*[-/.月]\s*\d{1,2}\s*日?)?\Z"
)
PRE_HEADER_CURRENCY_VALUES = ("元", "万元", "亿元", "人民币", "人民币元", "美元", "港元", "港币", "欧元", "日元")
PRE_HEADER_ORGANIZATION_SUFFIXES = (
    "公司", "单位", "集团", "银行", "事务所", "中心", "学校", "医院", "研究院", "委员会", "局", "厅", "委", "厂", "店", "所",
)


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
        low, high = 0, len(self.header_blocks) - 1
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


def analyze(
    worksheet_root: etree._Element,
    shared_strings: Sequence[str],
    header_search_start_row: Optional[int] = None,
) -> ColumnAnalysisResult:
    bounds, rows = _read_rows(worksheet_root, shared_strings)
    if bounds.is_empty:
        return ColumnAnalysisResult(bounds, 0, 0, frozenset(), {})

    header_start, header_end = _find_header_rows(rows, bounds, header_search_start_row)
    headers = _read_column_headers(rows, header_start, header_end)
    excluded = _build_excluded_columns(headers)

    first_header = headers.get(bounds.min_column)
    first_locks_amounts = first_header is not None and (
        rules.is_explicit_monetary_header_text(first_header.text)
        or rules.is_specific_year_amount_header(first_header.text)
    )
    if not first_locks_amounts and _has_serial_numbers(rows, bounds.min_column, header_end):
        excluded.add(bounds.min_column)

    blocks: List[HeaderBlock] = []
    if header_start > 0:
        blocks.append(
            HeaderBlock(
                header_start,
                header_end,
                frozenset(excluded),
                {column: header.text for column, header in headers.items()},
            )
        )

    blocks.extend(_find_sub_header_blocks(rows, bounds, header_end))
    blocks.sort(key=lambda block: block.start_row)
    return ColumnAnalysisResult(
        bounds,
        header_start,
        header_end,
        frozenset(excluded),
        {column: header.text for column, header in headers.items()},
        tuple(blocks),
    )


# ---------------------------------------------------------------- 行读取
def _read_rows(
    root: etree._Element, shared_strings: Sequence[str]
) -> Tuple[SheetBounds, Dict[int, List[SheetCell]]]:
    merges: Dict[Tuple[int, int], Tuple[int, int]] = {}
    merge_cells = root.find(qn("mergeCells"))
    if merge_cells is not None:
        for merge in merge_cells.findall(qn("mergeCell")):
            reference = merge.get("ref")
            if not reference:
                continue
            first_row, first_column, last_row, last_column = ooxml.parse_range_reference(reference)
            merges[(first_row, first_column)] = (last_row, last_column)

    rows: Dict[int, List[SheetCell]] = {}
    min_row = min_column = 1 << 62
    max_row = max_column = 0
    row_index = 0
    for row in ooxml.enumerate_analysis_rows(root):
        row_index = ooxml.resolve_row_index(row, row_index)
        row_hidden = ooxml.is_true_attribute(row, "hidden")
        column = 0
        for element in ooxml.enumerate_analysis_cells(row):
            column = ooxml.resolve_column_index(element, column)

            has_formula = element.find(qn("f")) is not None
            has_value, text, number = _read_cell_value(element, shared_strings, has_formula)
            if not has_value:
                continue

            last_row, last_column = merges.get((row_index, column), (row_index, column))
            rows.setdefault(row_index, []).append(
                SheetCell(column, last_column, last_row, text, number, has_formula, row_hidden)
            )
            min_row = min(min_row, row_index)
            min_column = min(min_column, column)
            max_row = max(max_row, last_row)
            max_column = max(max_column, last_column)

    if not rows:
        return SheetBounds.empty(), {}

    return SheetBounds(min_row, max_row, min_column, max_column, False), rows


def _read_cell_value(
    cell: etree._Element, shared_strings: Sequence[str], has_formula: bool
) -> Tuple[bool, Optional[str], Optional[float]]:
    cell_type = cell.get("t")
    value_element = cell.find(qn("v"))
    value = value_element.text if value_element is not None else None

    if cell_type in ("s", "inlineStr", "str"):
        if cell_type == "s":
            text = _read_shared_string(value, shared_strings)
        elif cell_type == "inlineStr":
            text = ooxml.read_rich_text(cell.find(qn("is")))
        else:
            text = value

        if text is None or not text.strip():
            return has_formula, None, None
        return True, text.strip(), None

    if cell_type in (None, "n"):
        number = _try_parse_number(value)
        if number is not None:
            return True, None, number

    has_typed_value = cell_type in ("b", "e", "d") and bool(value and value.strip())
    return has_formula or has_typed_value, None, None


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


# ---------------------------------------------------------------- 表头定位
def _find_header_rows(
    rows: Dict[int, List[SheetCell]], bounds: SheetBounds, header_search_start_row: Optional[int]
) -> Tuple[int, int]:
    search_start = max(bounds.min_row, header_search_start_row if header_search_start_row is not None else bounds.min_row)
    search_end = min(search_start + 9, bounds.max_row)
    # 先选可见行，避免隐藏标记行（如“calction”占位行）抢占真正表头；
    # 如果工作簿只有隐藏表头，再回退到包含隐藏行的原逻辑。
    for include_hidden in (False, True):
        for row in range(search_start, search_end + 1):
            cells = rows.get(row)
            if not cells:
                continue
            if not include_hidden and any(cell.hidden for cell in cells):
                continue
            candidate, _ = _is_header_candidate(rows, row, cells)
            if not candidate:
                continue

            # 表前“编制单位：…｜日期：…｜币种：…”说明行不能盖过下方真正的业务表头。
            if _looks_like_pre_header_info_row(cells) and _has_later_strong_header_row(rows, row, search_end):
                continue

            header_limit = min(search_start + 5, bounds.max_row)
            return row, _extend_header(rows, row, header_limit, cells)

    return 0, 0


def _is_header_candidate(
    rows: Dict[int, List[SheetCell]], row: int, cells: List[SheetCell]
) -> Tuple[bool, bool]:
    if _is_title_row(cells, row) or not all(
        cell.text is not None or _is_header_year(cell) for cell in cells
    ):
        return False, False

    text_count = sum(1 for cell in cells if cell.text is not None)
    year_numbers = [cell.number for cell in cells if cell.text is None and cell.number is not None]
    if len(year_numbers) >= 2 and not _are_plausible_header_years(year_numbers):
        return False, False

    # “项目｜2024｜2025”这类 1 个文本格配至少 2 个连续年份且下方存在数据行也识别为表头。
    single_text_with_years = (
        text_count == 1 and len(year_numbers) >= 2 and _has_following_data_row(rows, row)
    )
    return text_count >= 2 or single_text_with_years, single_text_with_years


def _contains_strong_header_labels(cells: List[SheetCell]) -> bool:
    return any(
        cell.text is not None and cell.text.strip() in STRONG_HEADER_LABELS for cell in cells
    )


def _looks_like_pre_header_info_row(cells: List[SheetCell]) -> bool:
    texts = [cell.text.strip() for cell in cells if cell.text is not None and cell.text.strip()]
    if not texts:
        return False

    for text in texts:
        separator = _index_of_separator(text)
        label = (text[:separator] if separator >= 0 else text).strip()
        if label in PRE_HEADER_INFO_LABELS:
            continue

        # 行内出现明确业务数据列名时整行不是表前说明行。
        if _is_explicit_data_header_name(text) or any(
            word in text for word in PRE_HEADER_BUSINESS_KEYWORDS
        ):
            return False

    ordered = sorted(cells, key=lambda cell: cell.column)
    for index, cell in enumerate(ordered):
        if cell.text is None:
            continue
        text = cell.text.strip()
        if not text:
            continue

        separator = _index_of_separator(text)
        if separator >= 0 and text[:separator].strip() in PRE_HEADER_INFO_LABELS:
            return True

        if text not in PRE_HEADER_INFO_LABELS or index + 1 >= len(ordered):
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
    positions = [text.find(character) for character in ("：", ":")]
    positions = [position for position in positions if position >= 0]
    return min(positions) if positions else -1


def _is_strong_pre_header_value(cell: SheetCell) -> bool:
    if cell.number is not None:
        return not _is_header_year(cell)
    if cell.text is None:
        return False

    text = cell.text.strip()
    return (
        bool(text)
        and _index_of_separator(text) < 0
        and text not in PRE_HEADER_INFO_LABELS
        and text not in STRONG_HEADER_LABELS
        and not _is_explicit_data_header_name(text)
    )


def _is_concrete_pre_header_value(cell: SheetCell) -> bool:
    if cell.number is not None:
        # 数字具体值（如日期序列）算具体值；孤立的四位年份仍是表头列名。
        return not _is_header_year(cell)
    if cell.text is None:
        return False

    text = cell.text.strip()
    return (
        bool(text)
        and _index_of_separator(text) < 0
        and text not in PRE_HEADER_INFO_LABELS
        and text not in STRONG_HEADER_LABELS
        and not _is_explicit_data_header_name(text)
        and (
            text in PRE_HEADER_CURRENCY_VALUES
            or bool(_PRE_HEADER_DATE_VALUE.match(text))
            or any(text.endswith(suffix) for suffix in PRE_HEADER_ORGANIZATION_SUFFIXES)
        )
    )


def _is_explicit_data_header_name(text: str) -> bool:
    return (
        rules.is_non_monetary_header_text(text)
        or rules.is_explicit_monetary_header_text(text)
        or any(word in text for word in EXPLICIT_DATA_HEADER_KEYWORDS)
    )


def _has_later_strong_header_row(
    rows: Dict[int, List[SheetCell]], start_row: int, end_row: int
) -> bool:
    for row in sorted(rows):
        if row <= start_row:
            continue
        if row > end_row:
            return False
        if _is_header_candidate(rows, row, rows[row])[0] and _contains_strong_header_labels(rows[row]):
            return True
    return False


def _extend_header(
    rows: Dict[int, List[SheetCell]], start: int, limit: int, parents: List[SheetCell]
) -> int:
    end = start
    merged_through = max(cell.last_row for cell in parents)
    for row in range(start + 1, limit + 1):
        children = rows.get(row)
        if children:
            if all(cell.text is not None or _is_header_year(cell) for cell in children):
                numeric_cells = [cell for cell in children if cell.text is None]
                if numeric_cells:
                    # 子行同时含“未纵向合并父列下的新文字”和数字时是数据行，不是子表头。
                    has_text_under_unmerged_parent = any(
                        child.text is not None
                        and any(
                            parent.column == child.column
                            and parent.last_column == parent.column
                            and parent.last_row < row
                            for parent in parents
                        )
                        for child in children
                    )
                    if has_text_under_unmerged_parent:
                        break

                    if len(numeric_cells) >= 2 and not _are_plausible_grouped_header_years(
                        parents, numeric_cells
                    ):
                        break

                follows_merge = (
                    row <= merged_through
                    if any(cell.text is not None for cell in children)
                    else all(_is_under_merged_header(parents, child) for child in children)
                )
                if not follows_merge and not _is_header_continuation(parents, children):
                    break
            elif not _is_sequential_column_numbers(children) or not all(
                _is_under_merged_header(parents, child) for child in children
            ):
                break

            merged_through = max(merged_through, max(cell.last_row for cell in children))
            parents = children
        elif row > merged_through:
            break

        end = row

    return end


def _are_plausible_grouped_header_years(
    parents: List[SheetCell], numeric_cells: List[SheetCell]
) -> bool:
    grouped: Dict[Tuple[int, int], List[float]] = {}
    ungrouped: List[float] = []
    for cell in sorted(numeric_cells, key=lambda cell: cell.column):
        merged_parent = next(
            (
                parent
                for parent in parents
                if parent.last_column > parent.column
                and parent.column <= cell.column
                and cell.last_column <= parent.last_column
            ),
            None,
        )
        if merged_parent is not None:
            grouped.setdefault((merged_parent.column, merged_parent.last_column), []).append(cell.number)
        else:
            ungrouped.append(cell.number)

    if len(ungrouped) >= 2 and not _are_plausible_header_years(ungrouped):
        return False

    return all(
        len(values) < 2 or _are_plausible_header_years(values) for values in grouped.values()
    )


def _are_plausible_header_years(years: List[float]) -> bool:
    if len(years) < 2:
        return True
    if any(year != math.trunc(year) or year < 1900 or year > 2100 for year in years):
        return False

    direction = (years[1] - years[0])
    direction = (direction > 0) - (direction < 0)
    if direction == 0:
        return False

    for index in range(1, len(years)):
        # 只要求严格单调递增或递减，允许跨度较大的多年份对比表（如 2019 与 2025）。
        if (years[index] - years[index - 1]) * direction < 1:
            return False

    return True


def _has_following_data_row(rows: Dict[int, List[SheetCell]], header_row: int) -> bool:
    return any(row > header_row for row in rows)


def _is_title_row(cells: List[SheetCell], row: int) -> bool:
    if any(cell.last_row > row for cell in cells):
        return False

    width = sum(cell.last_column - cell.column + 1 for cell in cells)
    return any(
        cell.last_column > cell.column and (cell.last_column - cell.column + 1) * 5 >= width * 4
        for cell in cells
    )


def _is_header_year(cell: SheetCell) -> bool:
    return (
        not cell.has_formula
        and cell.number is not None
        and cell.number == math.trunc(cell.number)
        and 1900 <= cell.number <= 2100
    )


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
    # 用合并列、列空位和单独的金额单位判断表头层级。
    start = min(cell.column for cell in parents)
    end = max(cell.last_column for cell in parents)
    if any(child.column < start or child.last_column > end for child in children):
        return False

    if any(rules.is_monetary_unit_label(child.text) for child in children):
        return True

    if len(children) == 1:
        child = children[0]
        return any(
            child.column > parent.column and child.column <= parent.last_column
            for parent in parents
        ) or (
            child.text is not None
            and bool(_SPECIFIC_PERIOD_LABEL.match(child.text))
            and _is_under_merged_header(parents, child)
        )

    parent_columns = {parent.column for parent in parents}
    return any(child.column not in parent_columns for child in children)


def _is_under_merged_header(parents: List[SheetCell], child: SheetCell) -> bool:
    return any(
        parent.last_column > parent.column
        and parent.column <= child.column
        and child.last_column <= parent.last_column
        for parent in parents
    )


def _has_serial_numbers(
    rows: Dict[int, List[SheetCell]], first_column: int, header_end: int
) -> bool:
    count = 0
    previous = 0.0
    last_row = max(rows) if rows else 0
    for row in sorted(rows):
        if row <= header_end:
            continue

        cell = next((cell for cell in rows[row] if cell.column == first_column), None)
        if cell is None:
            continue

        if count >= 3 and cell.text in ("合计", "小计", "总计") and row == last_row:
            return True

        number = cell.number
        if (
            number is None
            or number <= previous
            or number != math.trunc(number)
            or (count == 0 and number != 1)
        ):
            return False

        previous = number
        count += 1

    return count >= 3


# ---------------------------------------------------------------- 列头读取
def _read_column_headers(
    rows: Dict[int, List[SheetCell]], start: int, end: int
) -> Dict[int, ColumnHeader]:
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
                    headers[column] = ColumnHeader(
                        text,
                        text,
                        False,
                        cell.last_row if cell.last_column > cell.column else None,
                    )
                else:
                    headers[column] = ColumnHeader(
                        "%s %s" % (previous.text, text),
                        text,
                        previous.has_merged_parent
                        or (
                            previous.leaf_merged_through_row is not None
                            and previous.leaf_merged_through_row < row
                        ),
                        cell.last_row if cell.last_column > cell.column else None,
                    )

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

        if (header.has_merged_parent and rules.is_non_monetary_header_text(header.leaf_text)) or (
            rules.is_non_monetary_header_text(header.text)
        ):
            excluded.add(column)

    return excluded


def _find_sub_header_blocks(
    rows: Dict[int, List[SheetCell]], bounds: SheetBounds, primary_header_end: int
) -> List[HeaderBlock]:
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

        blocks.append(
            HeaderBlock(
                row, row, frozenset(excluded), {column: header.text for column, header in headers.items()}
            )
        )

    return blocks


def _is_sub_header_row(cells: List[SheetCell], row_keys: List[int], index: int) -> bool:
    texts = [cell.text.strip() for cell in cells if cell.text is not None and cell.text.strip()]
    if not texts:
        return False

    # 必须是两个以上互相独立的明确表头列名。
    strong_header_count = len({text for text in texts if text in STRONG_HEADER_LABELS})
    if strong_header_count < 2:
        return False

    if any(cell.has_formula or (cell.number is not None and not _is_header_year(cell)) for cell in cells):
        return False

    if index + 1 >= len(row_keys):
        return False

    # 子表头下方必须紧跟数据行；空行分隔、或同行有多个表头词时认定为新表段。
    has_gap_before = index == 0 or row_keys[index - 1] < row_keys[index] - 1
    return has_gap_before or len(texts) >= 2 or len(cells) >= 2
