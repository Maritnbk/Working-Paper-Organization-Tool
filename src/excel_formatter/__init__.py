"""Excel 排版工具（参考 quanfanpro-code/excel-report-formatter 的 Python 实现）。

对外主入口：
    from excel_formatter import format_file, plan_batch, run_batch, BatchRequest, InputMode
"""

from __future__ import annotations

from .formatter import FormattingError, format_file, run_batch
from .planner import (
    FORMATTED_MARKER,
    BatchPlanningError,
    BatchRequest,
    BatchRunSummary,
    InputMode,
    PlannedFileOperation,
    ProcessingMode,
    SingleFileFormatResult,
    find_skipped_legacy_files,
    is_formatted_output_name,
    plan_batch,
    validate_batch_canonical_paths,
)
from .validator import WorkbookIntegrityError, validate

__all__ = [
    "FORMATTED_MARKER",
    "BatchPlanningError",
    "BatchRequest",
    "BatchRunSummary",
    "FormattingError",
    "InputMode",
    "PlannedFileOperation",
    "ProcessingMode",
    "SingleFileFormatResult",
    "WorkbookIntegrityError",
    "find_skipped_legacy_files",
    "format_file",
    "is_formatted_output_name",
    "plan_batch",
    "run_batch",
    "validate",
    "validate_batch_canonical_paths",
]

__version__ = "1.2.0"
