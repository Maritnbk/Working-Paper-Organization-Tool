"""任务执行与统计。"""

from __future__ import annotations

import sys
from dataclasses import dataclass, field
from pathlib import Path

from .converters.excel import convert_excel_file
from .converters.image import convert_image_file
from .converters.pdf import PdfConfig, convert_pdf_file
from .fs import copy_file_atomic
from .scanner import Task


@dataclass
class RunStats:
    excel_ok: int = 0
    image_ok: int = 0
    pdf_ok: int = 0
    word_ok: int = 0
    skipped: list[tuple[Path, str]] = field(default_factory=list)
    failed: list[tuple[Path, str]] = field(default_factory=list)


def process_tasks(
    tasks: list[Task],
    cfg: PdfConfig,
    rotate_landscape: bool,
    dry_run: bool,
    quiet: bool,
) -> RunStats:
    stats = RunStats()
    for task in tasks:
        if task.kind == "skip":
            stats.skipped.append((task.source, task.reason))
            if not quiet:
                print(f"[跳过] {task.source}（{task.reason}）")
            continue
        if dry_run:
            if not quiet:
                print(f"[计划] {task.source} -> {task.output}")
            continue
        try:
            if task.kind == "excel":
                result = convert_excel_file(task.source, task.output)
                stats.excel_ok += 1
                if not quiet:
                    print(f"[Excel] {task.source.name} -> {task.output}（{result.sheet_count} 个工作表）")
                    for warning in result.warnings:
                        print(f"  [提示] {warning}")
            elif task.kind == "image":
                convert_image_file(task.source, task.output, cfg, rotate_landscape)
                stats.image_ok += 1
                if not quiet:
                    print(f"[图片] {task.source.name} -> {task.output}")
            elif task.kind == "pdf":
                convert_pdf_file(task.source, task.output, cfg, rotate_landscape)
                stats.pdf_ok += 1
                if not quiet:
                    print(f"[PDF] {task.source.name} -> {task.output}")
            elif task.kind == "word":
                copy_file_atomic(task.source, task.output)
                stats.word_ok += 1
                if not quiet:
                    print(f"[Word 复制] {task.source.name} -> {task.output}")
        except Exception as error:  # noqa: BLE001
            stats.failed.append((task.source, str(error)))
            print(f"[失败] {task.source}: {error}", file=sys.stderr)
    return stats
