"""文件系统辅助：权限放宽与原子复制。"""

from __future__ import annotations

import os
import shutil
import tempfile
import time
from pathlib import Path


def _org_retryable_file_lock(error: OSError) -> bool:
    return isinstance(error, PermissionError) or getattr(error, "winerror", None) in (5, 32, 33)


def _org_replace_file(source: Path, destination: Path, attempts: int = 10, delay: float = 0.15) -> None:
    """原子替换文件；Windows 上遇到短暂占用时重试。"""
    for attempt in range(attempts):
        try:
            os.replace(source, destination)
            return
        except OSError as error:
            if attempt == attempts - 1 or not _org_retryable_file_lock(error):
                raise
            time.sleep(delay * (attempt + 1))


def _org_remove_file(path: Path, attempts: int = 10, delay: float = 0.15) -> None:
    """删除临时文件；Windows 上遇到短暂占用时重试。"""
    for attempt in range(attempts):
        try:
            os.remove(path)
            return
        except FileNotFoundError:
            return
        except OSError as error:
            if attempt == attempts - 1 or not _org_retryable_file_lock(error):
                raise
            time.sleep(delay * (attempt + 1))


def _relax_permissions(path: Path) -> None:
    """mkstemp 生成的文件默认 0600，输出后放宽为常规 0644（Windows 跳过）。"""
    if os.name == "nt":
        return
    try:
        os.chmod(path, 0o644)
    except OSError:
        pass


def copy_file_atomic(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=dst.parent, prefix=".copy-", suffix=".tmp")
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        shutil.copy2(src, tmp_path)
        _org_replace_file(tmp_path, dst)
        _relax_permissions(dst)
    finally:
        if tmp_path.exists():
            try:
                _org_remove_file(tmp_path)
            except OSError:
                pass
