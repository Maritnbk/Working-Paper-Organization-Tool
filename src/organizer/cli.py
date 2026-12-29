"""命令行入口。"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .config import MM
from .converters.pdf import PdfConfig
from .pipeline import process_tasks
from .scanner import plan_target
from .version import APP_VERSION


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="底稿资料整理.py",
        description="把指定文件/文件夹中的 Excel、图片、PDF 转换排版，Word 原样复制。",
    )
    parser.add_argument("targets", nargs="+", help="要处理的文件或文件夹（可多个）")
    parser.add_argument("-o", "--output", help="输出根目录（默认：{输入目录}-已排版）")
    parser.add_argument("--no-rotate", action="store_true", help="不把横向图片/PDF 顺时针旋转 90°")
    parser.add_argument("--max-image-px", type=int, default=3000, help="图片最长边像素上限（默认 3000）")
    parser.add_argument("--margin", type=float, default=12.0, help="PDF 页边距，单位毫米（默认 12）")
    parser.add_argument("--dry-run", action="store_true", help="只列出处理计划，不写文件")
    parser.add_argument("-q", "--quiet", action="store_true", help="只输出错误与汇总")
    parser.add_argument("--version", action="version", version=APP_VERSION)
    return parser


def main(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    rotate_landscape = not args.no_rotate
    cfg = PdfConfig(
        margin=args.margin * MM,
        bottom_margin=args.margin * MM,
        max_image_px=args.max_image_px,
    )

    reserved: set[Path] = set()
    all_tasks = []
    output_roots: list[Path] = []
    for target_text in args.targets:
        target = Path(target_text)
        if not target.exists():
            print(f"[错误] 目标不存在：{target_text}", file=sys.stderr)
            return 2
        try:
            output_root, tasks = plan_target(target, args.output, reserved)
        except ValueError as error:
            print(f"[错误] {error}", file=sys.stderr)
            return 2
        output_roots.append(output_root)
        all_tasks.extend(tasks)

    if not all_tasks:
        print("没有需要处理的文件。")
        return 0

    stats = process_tasks(all_tasks, cfg, rotate_landscape, args.dry_run, args.quiet)

    if args.dry_run:
        planned = sum(1 for t in all_tasks if t.kind != "skip")
        print(f"计划处理 {planned} 个文件，跳过 {len(stats.skipped)} 个。")
        return 0

    print(
        f"完成：Excel {stats.excel_ok} 个，图片 {stats.image_ok} 个，PDF {stats.pdf_ok} 个，"
        f"Word 复制 {stats.word_ok} 个，跳过 {len(stats.skipped)} 个，失败 {len(stats.failed)} 个。"
    )
    for root in dict.fromkeys(output_roots):
        print(f"输出目录：{root}")
    for path, reason in stats.skipped:
        print(f"  跳过：{path}（{reason}）")
    for path, reason in stats.failed:
        print(f"  失败：{path}（{reason}）")
    return 1 if stats.failed else 0
