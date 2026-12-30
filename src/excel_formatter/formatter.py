"""单文件与批量排版主流程。

对应参考项目 ExcelWorkbookFormatter.cs：
按“主题字体 → 全局样式 → 数字格式 → 列宽 → A4 版面”的顺序改写，
写完先跑完整性校验，通过后才把成品移动到目标路径。
"""

from __future__ import annotations

import os
import shutil
import tempfile
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Tuple

from lxml import etree

from . import (
    analysis,
    layout,
    number_format,
    ooxml,
    planner,
    printer_settings,
    row_height,
    rules,
    styles,
    text_block,
    text_overflow,
    theme,
    validator,
    xls_support,
)
from .ooxml import qn
from .package import Package, remove_file, replace_file
from .planner import (
    BatchRunSummary,
    PlannedFileOperation,
    SingleFileFormatResult,
)


class FormattingError(Exception):
    """排版过程中的可恢复错误（对应 C# 的 InvalidOperationException）。"""


@dataclass
class _RewriteOutcome:
    sheet_count: int
    formatted_cell_count: int
    border_touched_count: int
    warnings: List[str]


# ---------------------------------------------------------------- 单文件
def format_file(
    source_path: str, output_path: str, processing_modes: int = 3
) -> SingleFileFormatResult:
    source_path = os.path.abspath(source_path)
    output_path = os.path.abspath(output_path)
    source_extension = os.path.splitext(source_path)[1].lower()
    output_extension = os.path.splitext(output_path)[1].lower()
    if source_extension not in (".xlsx", ".xls"):
        raise FormattingError("仅支持 .xlsx 或 .xls 工作簿：%s" % source_path)
    if output_extension not in (".xlsx", ".xls"):
        raise FormattingError("输出文件必须是 .xlsx 或 .xls：%s" % output_path)
    if source_extension == ".xls" and output_extension == ".xls":
        raise FormattingError(
            "读取 .xls 工作簿后直接输出 .xlsx，不再转换回 .xls：%s" % output_path
        )

    canonical_source = planner.resolve_canonical_path(source_path)
    canonical_output = planner.resolve_canonical_path(output_path)
    if os.path.normcase(canonical_source) == os.path.normcase(canonical_output):
        raise FormattingError("输出路径不能与源工作簿相同。")

    if os.path.exists(canonical_output):
        raise FormattingError(
            "目标输出文件已存在，为防覆盖已有成果已拒绝写入：%s" % output_path
        )

    source_is_xls = source_extension == ".xls"
    output_is_xls = output_extension == ".xls"

    output_directory = os.path.dirname(output_path) or "."
    os.makedirs(output_directory, exist_ok=True)
    handle, temp_path = tempfile.mkstemp(dir=output_directory, prefix=".fmt-", suffix=".tmp.xlsx")
    os.close(handle)
    owns_temp = True
    converted_source_path: Optional[str] = None
    temp_xls_path: Optional[str] = None
    try:
        if source_is_xls:
            source_handle, converted_source_path = tempfile.mkstemp(
                dir=output_directory, prefix=".fmt-src-", suffix=".xlsx"
            )
            os.close(source_handle)
            try:
                xls_support.convert_xls_to_xlsx(source_path, converted_source_path)
            except Exception as error:
                raise FormattingError("读取 .xls 工作簿失败：%s" % error) from error
            validation_source = converted_source_path
        else:
            ooxml.ensure_valid_xlsx_file(source_path)
            validation_source = source_path

        shutil.copyfile(validation_source, temp_path)
        outcome = _rewrite(temp_path, processing_modes)
        validator.validate(validation_source, temp_path)
        if output_is_xls:
            output_handle, temp_xls_path = tempfile.mkstemp(
                dir=output_directory, prefix=".fmt-", suffix=".tmp.xls"
            )
            os.close(output_handle)
            try:
                xls_support.convert_xlsx_to_xls(temp_path, temp_xls_path)
            except Exception as error:
                raise FormattingError("写入 .xls 工作簿失败：%s" % error) from error
            replace_file(temp_xls_path, output_path)
            temp_xls_path = None
        else:
            replace_file(temp_path, output_path)
            owns_temp = False
        return SingleFileFormatResult(
            source_path=source_path,
            output_path=output_path,
            sheet_count=outcome.sheet_count,
            formatted_cell_count=outcome.formatted_cell_count,
            border_touched_count=outcome.border_touched_count,
            warnings=tuple(outcome.warnings),
        )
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


# ---------------------------------------------------------------- 批处理
def run_batch(
    plan: Sequence[PlannedFileOperation],
    processing_modes: int = 3,
    progress=None,
) -> BatchRunSummary:
    planner.validate_batch_canonical_paths(plan)

    successes = 0
    formatted = 0
    borders = 0
    failures: List[str] = []
    warnings: List[str] = []
    for index, operation in enumerate(plan):
        try:
            result = format_file(operation.source_path, operation.output_path, processing_modes)
        except Exception as error:  # noqa: BLE001 - 逐个文件隔离失败
            message = "处理失败：%s，%s" % (operation.source_path, error)
            failures.append(message)
        else:
            successes += 1
            formatted += result.formatted_cell_count
            borders += result.border_touched_count
            warnings.extend("%s：%s" % (result.output_path, warning) for warning in result.warnings)
            message = "排版完成：%s" % result.output_path
            if result.warnings:
                message += "；提示：" + "；".join(result.warnings)

        if progress is not None:
            progress(index + 1, len(plan), message)

    return BatchRunSummary(
        success_count=successes,
        failure_count=len(failures),
        formatted_cell_count=formatted,
        border_touched_count=borders,
        failed_messages=tuple(failures),
        warnings=tuple(warnings),
    )


# ---------------------------------------------------------------- 改写
def _rewrite(path: str, processing_modes: int) -> _RewriteOutcome:
    archive = Package.open(path)
    theme.rewrite_theme_fonts(archive)

    workbook_path = ooxml.resolve_workbook_part_path(archive)
    workbook = ooxml.load_xml_entry(archive, workbook_path)
    sheets = ooxml.read_worksheet_parts(archive)
    loaded: List[Tuple[ooxml.WorksheetPartInfo, etree._Element]] = [
        (part, ooxml.load_xml_entry(archive, part.entry_path)) for part in sheets
    ]

    contains_format_dependent_formula = ooxml.contains_format_dependent_defined_name(
        workbook
    ) or any(ooxml.contains_format_dependent_formula(document) for _, document in loaded)

    styles_path = ooxml.ensure_styles_part(archive)
    styles_root = ooxml.load_xml_entry(archive, styles_path)

    shared_strings_path = ooxml.find_workbook_relationship_target(archive, "/sharedStrings")
    if shared_strings_path is None:
        candidate = ooxml.combine_part_path(workbook_path, "sharedStrings.xml")
        shared_strings_path = candidate if candidate in set(archive.namelist()) else None
    shared_strings_root = (
        ooxml.load_xml_entry(archive, shared_strings_path)
        if shared_strings_path is not None
        else None
    )
    shared_strings = styles.read_shared_string_values(shared_strings_root)

    style_stats = styles.rewrite_global_style(
        styles_root,
        shared_strings_root,
        rules.includes_border_uniform(processing_modes),
        contains_format_dependent_formula,
    )
    styles.clear_table_banding(archive)

    format_numbers = rules.includes_number_format(processing_modes)
    precision_as_displayed = ooxml.is_precision_as_displayed(workbook)
    preserve_number_formats = format_numbers and (
        precision_as_displayed or contains_format_dependent_formula
    )

    warnings: List[str] = []
    if format_numbers and precision_as_displayed:
        warnings.append("该工作簿启用了“以显示精度为准”，已保留原数字格式以防改变公式计算结果。")
    if format_numbers and contains_format_dependent_formula:
        warnings.append("检测到工作簿包含依赖显示格式的公式，已保留原数字格式以防改变计算结果。")

    formatted = 0
    for part, worksheet in loaded:
        styles.strip_visual_color_rules(worksheet)
        # 隐藏工作表也要完整排版：审计底稿里的“底稿目录”等表默认隐藏，
        # 但用户取消隐藏后看到的仍应是整理后的版式；只跳过激活标签的切换。
        if part.state == "visible":
            _ensure_workbook_view(workbook, part.local_sheet_index)
        columns = analysis.analyze(worksheet, shared_strings)
        if format_numbers and not preserve_number_formats:
            required_widths: Dict[int, float] = {}
            formatted += number_format.rewrite_worksheet(
                worksheet, styles_root, columns, required_widths
            )
            layout.widen_columns(worksheet, required_widths)
        else:
            styles.rewrite_rich_text(worksheet.iter(qn("is")))
            if preserve_number_formats:
                # 即使整本保留原数字格式，字体已换成新罗马，日期与单位缩放金额仍要防井号。
                required_widths = {}
                number_format.record_preserved_widths(worksheet, styles_root, required_widths)
                layout.widen_columns(worksheet, required_widths)

        # 文字比列宽、右邻又有内容时会被横向截断：先按内容拓列（最多 40 字符），
        # 仍放不下的改为自动换行，交给后面的行高逻辑加高。
        text_overflow.fit_overflowing_text(
            worksheet,
            shared_strings,
            styles_root,
            right_boundary=None if columns.bounds.is_empty else columns.bounds.max_column,
        )

        # 说明块要先铺开成合并区，再由行高逻辑按合并后的宽度收尾：
        # 一格塞几十行文字时单靠行高顶到 409pt 也会被切成两截。
        text_block.fit_text_blocks(worksheet, shared_strings, styles_root)

        # 行高必须在列宽定稿之后、页面测量之前调整：列宽决定换行数，行高决定页高。
        row_height.autofit_rows(worksheet, shared_strings, styles_root)

        existing_print_areas = layout.read_existing_print_areas(
            workbook, part.local_sheet_index, columns.bounds
        )
        page_plan = layout.analyze_layout(
            part.name, worksheet, shared_strings, columns, existing_print_areas
        )
        layout.rewrite_worksheet(worksheet, page_plan)
        layout.ensure_defined_names(workbook, part.local_sheet_index, page_plan)
        # pageSetup 是方向的唯一真相，printerSettings 里的 DEVMODE 必须跟着走，
        # 否则 Excel 按旧方向分页预览，宽表会被拦腰切断。
        printer_settings.sync_sheet_orientation(
            archive,
            part.entry_path,
            worksheet,
            page_plan.orientation is layout.PageOrientation.LANDSCAPE,
        )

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
    views = workbook_root.find(qn("bookViews"))
    if views is None:
        views = etree.Element(qn("bookViews"))
        ooxml.insert_workbook_element_in_order(workbook_root, views)

    view = views.find(qn("workbookView"))
    if view is None:
        view = etree.SubElement(views, qn("workbookView"))

    # 有些工作簿省略 activeTab（默认指向第 0 张表），或指向一张隐藏表；
    # 部分 Excel/WPS 会把这种隐藏表当作当前表显示出来。始终确保活动标签
    # 落在一张可见表上；原 activeTab 本身可见时保持不动。
    sheets = workbook_root.find(qn("sheets"))
    active = view.get("activeTab")
    if active is not None and sheets is not None:
        try:
            active_index = int(active)
        except ValueError:
            active_index = -1
        sheet_elements = sheets.findall(qn("sheet"))
        if (
            0 <= active_index < len(sheet_elements)
            and (sheet_elements[active_index].get("state") or "visible") == "visible"
        ):
            return

    view.set("activeTab", str(visible_sheet_index))
