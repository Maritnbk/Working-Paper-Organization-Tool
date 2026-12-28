"""批处理规划：文件/目录两种输入模式、输出命名、重复与覆盖防护。

对应参考项目 Planning/FileBatchPlanner.cs 与 Contracts/FormatterContracts.cs。
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from enum import Enum
from typing import Dict, Iterable, List, Optional, Sequence, Set

MAX_OUTPUT_FILE_NAME_LENGTH = 250
FORMATTED_MARKER = "_已排版"
_SUFFIX_PATTERN = re.compile(r"^(?:\s*\(\d+\)|_\d+)*$")


class ProcessingMode(Enum):
    NONE = 0
    NUMBER_FORMAT = 1
    BORDER_UNIFORM = 2


class InputMode(Enum):
    FILES = "files"
    FOLDER = "folder"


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
        text = "成功 %d 个，失败 %d 个。调整数字格式 %d 个单元格，统一边框样式 %d 项。" % (
            self.success_count,
            self.failure_count,
            self.formatted_cell_count,
            self.border_touched_count,
        )
        if self.warnings:
            text += " 另有 %d 条保护性提示。" % len(self.warnings)
        return text


class BatchPlanningError(Exception):
    """批处理规划被安全规则拒绝。"""


# ---------------------------------------------------------------- 路径工具
def resolve_canonical_path(path: str) -> str:
    """解析符号链接后的规范路径，用于覆盖冲突判定。"""
    return os.path.realpath(os.path.abspath(os.path.expanduser(path)))


def _same_path(left: str, right: str) -> bool:
    return os.path.normcase(left) == os.path.normcase(right)


def _ensure_trailing_separator(path: str) -> str:
    return path if path.endswith(os.sep) else path + os.sep


def _is_lock_file(path: str) -> bool:
    return os.path.basename(path).startswith("~$")


def _is_supported_excel_file(path: str) -> bool:
    return os.path.splitext(path)[1].lower() in (".xlsx", ".xls") and not _is_lock_file(path)


def _find_formatted_suffix_index(name: str) -> int:
    index = name.rfind(FORMATTED_MARKER)
    if index <= 0:
        return -1
    return index if _SUFFIX_PATTERN.match(name[index + len(FORMATTED_MARKER) :]) else -1


def is_formatted_output_name(path: str) -> bool:
    return _find_formatted_suffix_index(os.path.splitext(os.path.basename(path))[0]) > 0


def _with_formatted_suffix(path: str) -> str:
    return _with_file_name_suffix(path, "_2") if is_formatted_output_name(path) else _with_file_name_suffix(
        path, FORMATTED_MARKER
    )


def _formatted_output_path(source_path: str, target_path: str) -> str:
    """为源文件生成输出路径。

    旧版 .xls 读取后已经在内存/临时文件中转成 .xlsx 再排版，成品直接输出
    .xlsx，不再额外做一次 xlsx -> xls 转换。其他输入保持原扩展名。
    """
    if os.path.splitext(source_path)[1].lower() == ".xls":
        target_path = os.path.splitext(target_path)[0] + ".xlsx"
    return _with_formatted_suffix(target_path)


def _with_file_name_suffix(path: str, suffix: str) -> str:
    directory = os.path.dirname(path)
    extension = os.path.splitext(path)[1]
    name = os.path.splitext(os.path.basename(path))[0]
    marker_index = _find_formatted_suffix_index(name)
    if marker_index > 0:
        existing_suffix = name[marker_index:]
        suffix = (
            existing_suffix + suffix
            if len(existing_suffix) + len(suffix) + len(extension) < MAX_OUTPUT_FILE_NAME_LENGTH
            else FORMATTED_MARKER + suffix
        )
        name = name[:marker_index]

    budget = max(1, MAX_OUTPUT_FILE_NAME_LENGTH - len(suffix) - len(extension))
    if len(name) > budget:
        name = name[:budget].rstrip(" .")
        if not name:
            name = "_"

    return os.path.join(directory, "%s%s%s" % (name, suffix, extension)) if directory else "%s%s%s" % (
        name,
        suffix,
        extension,
    )


# ---------------------------------------------------------------- 规划
def plan_batch(request: BatchRequest) -> List[PlannedFileOperation]:
    if request.processing_modes == ProcessingMode.NONE.value:
        raise BatchPlanningError("至少要选择一种处理类型。")

    _ensure_output_root_is_not_source_root(request)

    if request.mode is InputMode.FILES:
        raw_plan = _collect_file_pairs(request)
    elif request.mode is InputMode.FOLDER:
        raw_plan = _collect_folder_pairs(request)
    else:  # pragma: no cover - 枚举已封闭
        raise BatchPlanningError("未知的输入模式。")

    source_paths: Set[str] = {os.path.normcase(resolve_canonical_path(item.source_path)) for item in raw_plan}
    for item in raw_plan:
        if os.path.normcase(resolve_canonical_path(item.output_path)) in source_paths:
            raise BatchPlanningError("输出路径会覆盖源工作簿：%s" % item.output_path)

    used_outputs: Set[str] = set()
    final_plan: List[PlannedFileOperation] = []
    for item in raw_plan:
        final_plan.append(
            PlannedFileOperation(
                item.source_path,
                _resolve_duplicate_output_path(item.output_path, source_paths, used_outputs),
            )
        )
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
            raise BatchPlanningError("输出目录不能与源文件所在目录相同：%s" % request.output_root_directory)


def _collect_file_pairs(request: BatchRequest) -> List[PlannedFileOperation]:
    selected = [path for path in request.selected_files if _is_supported_excel_file(path)]
    if not selected:
        raise BatchPlanningError("至少要选择一个文件。")

    plan: List[PlannedFileOperation] = []
    for source_path in selected:
        if request.output_root_directory and request.output_root_directory.strip():
            target = os.path.join(request.output_root_directory, os.path.basename(source_path))
        else:
            target = source_path
        plan.append(PlannedFileOperation(source_path, _formatted_output_path(source_path, target)))
    return plan


def _collect_folder_pairs(request: BatchRequest) -> List[PlannedFileOperation]:
    paths = sorted(
        (
            path
            for path in _enumerate_folder_files(request, (".xlsx", ".xls"))
            if _is_supported_excel_file(path)
        ),
        key=lambda value: value.lower(),
    )
    plan: List[PlannedFileOperation] = []
    for path in paths:
        if request.output_root_directory and request.output_root_directory.strip():
            target = os.path.join(
                request.output_root_directory,
                os.path.relpath(path, os.path.abspath(request.selected_folder or ".")),
            )
        else:
            target = path
        plan.append(PlannedFileOperation(path, _formatted_output_path(path, target)))
    return plan


def find_skipped_legacy_files(request: BatchRequest) -> List[str]:
    if request.mode is InputMode.FILES:
        paths = list(request.selected_files)
    elif request.mode is InputMode.FOLDER:
        paths = list(_enumerate_folder_files(request, ".xlsm"))
    else:  # pragma: no cover
        raise BatchPlanningError("未知的输入模式。")

    skipped = {
        path
        for path in paths
        if os.path.splitext(path)[1].lower() == ".xlsm" and not _is_lock_file(path)
    }
    return sorted(skipped, key=lambda value: value.lower())


def _enumerate_folder_files(request: BatchRequest, extensions) -> Iterable[str]:
    if not request.selected_folder:
        raise BatchPlanningError("文件夹模式必须提供源目录。")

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
            if not os.path.isdir(sub_dir) or os.path.islink(sub_dir) and not os.path.exists(sub_dir):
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


def _resolve_output_subtree(
    output_root: Optional[str], lexical_root: str, canonical_root: str
) -> Optional[str]:
    if not output_root or not output_root.strip():
        return None

    full_output = os.path.abspath(output_root)
    canonical_output = _ensure_trailing_separator(resolve_canonical_path(full_output))
    normalized_output = os.path.normcase(canonical_output)
    normalized_root = os.path.normcase(canonical_root)
    if len(canonical_output) <= len(canonical_root) or not normalized_output.startswith(normalized_root):
        return None

    lexical_output = _ensure_trailing_separator(full_output)
    if not os.path.normcase(lexical_output).startswith(
        os.path.normcase(lexical_root)
    ) and not normalized_output.startswith(normalized_root):
        raise BatchPlanningError("输出目录通过目录联结指向源目录内部，可能覆盖源工作簿：%s" % output_root)

    return canonical_output


def _resolve_duplicate_output_path(
    proposed_path: str, source_paths: Set[str], used_output_paths: Set[str]
) -> str:
    canonical_proposed = os.path.normcase(resolve_canonical_path(proposed_path))
    if (
        canonical_proposed not in source_paths
        and not os.path.exists(canonical_proposed)
        and canonical_proposed not in used_output_paths
    ):
        used_output_paths.add(canonical_proposed)
        return proposed_path

    formatted = is_formatted_output_name(proposed_path)
    index = 2
    while True:
        candidate = _with_file_name_suffix(proposed_path, ("_%d" % index) if formatted else (" (%d)" % index))
        canonical_candidate = os.path.normcase(resolve_canonical_path(candidate))
        if (
            canonical_candidate not in source_paths
            and not os.path.exists(canonical_candidate)
            and canonical_candidate not in used_output_paths
        ):
            used_output_paths.add(canonical_candidate)
            return candidate
        index += 1


# ---------------------------------------------------------------- 覆盖校验
def validate_batch_canonical_paths(plan: Sequence[PlannedFileOperation]) -> None:
    canonical_sources = {os.path.normcase(resolve_canonical_path(item.source_path)) for item in plan}
    canonical_outputs: Set[str] = set()
    for item in plan:
        canonical_output = os.path.normcase(resolve_canonical_path(item.output_path))
        if canonical_output in canonical_sources:
            raise BatchPlanningError("输出路径会覆盖源工作簿：%s" % item.output_path)
        if canonical_output in canonical_outputs:
            raise BatchPlanningError("批处理中存在指向同一文件的重复输出路径：%s" % item.output_path)
        canonical_outputs.add(canonical_output)
