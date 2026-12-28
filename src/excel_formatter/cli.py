"""命令行入口：文件模式与目录模式批量排版。

用法示例：
    python -m excel_formatter "测试文件" -o out
    python -m excel_formatter a.xlsx b.xlsx -o out
    python -m excel_formatter "测试文件" -o out --modes number,border --recursive
"""

from __future__ import annotations

import argparse
import os
import sys
from typing import List, Optional, Sequence

from . import __version__
from .formatter import FormattingError, run_batch
from .planner import (
    BatchPlanningError,
    BatchRequest,
    InputMode,
    ProcessingMode,
    find_skipped_legacy_files,
    plan_batch,
)

_MODE_ALIASES = {
    "number": ProcessingMode.NUMBER_FORMAT.value,
    "format": ProcessingMode.NUMBER_FORMAT.value,
    "border": ProcessingMode.BORDER_UNIFORM.value,
    "none": ProcessingMode.NONE.value,
}


def _parse_modes(text: str) -> int:
    modes = 0
    for token in text.replace("+", ",").split(","):
        token = token.strip().lower()
        if not token:
            continue
        if token not in _MODE_ALIASES:
            raise argparse.ArgumentTypeError("未知的处理类型：%s" % token)
        modes |= _MODE_ALIASES[token]
    if modes == ProcessingMode.NONE.value:
        raise argparse.ArgumentTypeError("至少要选择一种处理类型。")
    return modes


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel_formatter",
        description="Excel 报表排版工具：统一字体、千分位数字格式、边框、A4 打印版面。",
    )
    parser.add_argument(
        "targets",
        nargs="+",
        help="待处理的 xlsx / xls 文件，或包含 xlsx / xls 的目录。",
    )
    parser.add_argument("-o", "--output", help="输出目录；缺省时与原文件同目录，文件名追加“_已排版”。")
    parser.add_argument(
        "-r", "--recursive", action="store_true", help="目录模式下递归处理子目录。"
    )
    parser.add_argument(
        "--modes",
        type=_parse_modes,
        default=3,
        help="处理类型，逗号分隔：number（数字格式）、border（边框）、none。默认两者都做。",
    )
    parser.add_argument("-q", "--quiet", action="store_true", help="只输出汇总，不逐条打印。")
    parser.add_argument("--version", action="version", version="%(prog)s " + __version__)
    return parser


def _build_request(args) -> BatchRequest:
    files: List[str] = []
    folders: List[str] = []
    for target in args.targets:
        path = os.path.abspath(os.path.expanduser(target))
        if os.path.isdir(path):
            folders.append(path)
        elif os.path.isfile(path):
            files.append(path)
        else:
            raise BatchPlanningError("路径不存在：%s" % target)

    if folders and files:
        raise BatchPlanningError("不能同时混用文件与目录，请分两次运行。")
    if len(folders) > 1:
        raise BatchPlanningError("目录模式一次只能处理一个目录。")

    if folders:
        return BatchRequest(
            mode=InputMode.FOLDER,
            selected_folder=folders[0],
            include_subfolders=bool(args.recursive),
            output_root_directory=args.output,
            processing_modes=args.modes,
        )
    return BatchRequest(
        mode=InputMode.FILES,
        selected_files=tuple(files),
        output_root_directory=args.output,
        processing_modes=args.modes,
    )


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        request = _build_request(args)
        operations = plan_batch(request)
    except BatchPlanningError as error:
        print("规划失败：%s" % error, file=sys.stderr)
        return 2

    if not operations:
        print("没有找到可处理的 xlsx / xls 文件。", file=sys.stderr)
        return 2

    if not args.quiet:
        print("待处理 %d 个文件。" % len(operations))

    def progress(index: int, total: int, message: str) -> None:
        if not args.quiet:
            print("[%d/%d] %s" % (index, total, message))

    summary = run_batch(operations, request.processing_modes, progress=progress)

    skipped = find_skipped_legacy_files(request)
    if skipped and not args.quiet:
        print("已跳过 %d 个暂不支持的文件（支持 .xlsx / .xls）：" % len(skipped))
        for path in skipped:
            print("  " + path)

    print(summary.completion_message)
    for message in summary.failed_messages:
        print(message, file=sys.stderr)
    for warning in summary.warnings:
        print("提示：" + warning, file=sys.stderr)

    return 0 if summary.failure_count == 0 else 1


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
