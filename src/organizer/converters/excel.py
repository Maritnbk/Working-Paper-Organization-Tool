"""Excel 转换：调用 excel_formatter 引擎。"""

from __future__ import annotations

from pathlib import Path

from excel_formatter import format_file

from ..fs import _relax_permissions


def convert_excel_file(src: Path, dst: Path):
    """转换单个工作簿，返回 excel_formatter 的 FormatResult。"""
    result = format_file(str(src), str(dst), processing_modes=3)
    _relax_permissions(dst)
    return result
