"""扫描输入目标并规划输出路径。"""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path

from .config import EXCEL_EXTS, IMAGE_EXTS, PDF_EXTS, WORD_EXTS, OUTPUT_SUFFIX
from .naming import is_output_name, natural_key, unique_output_path


def classify_file(path: Path) -> str | None:
    ext = path.suffix.lower()
    if ext in EXCEL_EXTS:
        return "excel"
    if ext in IMAGE_EXTS:
        return "image"
    if ext in PDF_EXTS:
        return "pdf"
    if ext in WORD_EXTS:
        return "word"
    return None


@dataclass
class Task:
    source: Path
    rel_dir: Path
    kind: str  # excel / image / pdf / word / skip
    output: Path | None = None
    reason: str = ""


def default_output_root(input_root: Path) -> Path:
    """默认输出目录：{输入目录}-已排版/（与输入目录同级）。"""
    input_root = input_root.resolve()
    if not input_root.name:
        return input_root / "已排版"
    return input_root.parent / f"{input_root.name}-已排版"


def add_file_task(
    source: Path,
    rel_dir: Path,
    output_root: Path,
    tasks: list[Task],
    reserved: set[Path],
) -> None:
    name = source.name
    if name.startswith("~$"):
        return
    if is_output_name(name):
        return
    kind = classify_file(source)
    if kind is None:
        tasks.append(Task(source, rel_dir, "skip", reason="不支持的文件类型"))
        return
    out_dir = output_root / rel_dir
    if kind == "excel":
        out = unique_output_path(out_dir, f"{source.stem}{OUTPUT_SUFFIX}", ".xlsx", reserved)
    elif kind in ("image", "pdf"):
        out = unique_output_path(out_dir, f"{source.stem}{OUTPUT_SUFFIX}", ".pdf", reserved)
    else:  # word：不转换、不改名
        out = unique_output_path(out_dir, source.stem, source.suffix, reserved)
    tasks.append(Task(source, rel_dir, kind, out))


def plan_target(
    target: Path,
    output_override: str | None,
    reserved: set[Path],
) -> tuple[Path, list[Task]]:
    target = target.expanduser()
    if target.is_file():
        input_root = target.parent.resolve()
        output_root = (
            Path(output_override).expanduser().resolve()
            if output_override
            else default_output_root(input_root)
        )
        if output_root == input_root:
            raise ValueError("输出目录不能与输入目录相同。")
        tasks: list[Task] = []
        add_file_task(target.resolve(), Path("."), output_root, tasks, reserved)
        return output_root, tasks

    input_root = target.resolve()
    output_root = (
        Path(output_override).expanduser().resolve()
        if output_override
        else default_output_root(input_root)
    )
    if output_root == input_root:
        raise ValueError("输出目录不能与输入目录相同。")

    tasks = []
    for dirpath, dirnames, filenames in os.walk(input_root):
        current = Path(dirpath)
        kept_dirs = []
        for d in sorted(dirnames, key=natural_key):
            if d.startswith("."):
                continue
            dpath = (current / d).resolve()
            if dpath == output_root or output_root in dpath.parents:
                continue
            kept_dirs.append(d)
        dirnames[:] = kept_dirs
        rel_dir = current.relative_to(input_root)
        for fname in sorted(filenames, key=natural_key):
            if fname.startswith(".") or fname.startswith("~$"):
                continue
            add_file_task(current / fname, rel_dir, output_root, tasks, reserved)
    return output_root, tasks
