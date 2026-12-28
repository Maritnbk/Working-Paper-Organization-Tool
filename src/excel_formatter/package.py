"""xlsx 包的读入、改写与回写。

Python 标准库的 zipfile 不支持原地更新（ZipArchiveMode.Update），
因此这里先把整个包读入内存，改写后再按原顺序整体写出。
"""

from __future__ import annotations

import os
import tempfile
import time
import zipfile
from typing import Dict, List, Optional


class ZipEntry:
    """包内部件的轻量描述。"""

    __slots__ = ("name", "data", "compress_type", "date_time", "external_attr")

    def __init__(self, name: str, data: bytes, compress_type: int, date_time, external_attr: int) -> None:
        self.name = name
        self.data = data
        self.compress_type = compress_type
        self.date_time = date_time
        self.external_attr = external_attr

    @property
    def file_size(self) -> int:
        return len(self.data)


def _retryable_file_lock(error: OSError) -> bool:
    return isinstance(error, PermissionError) or getattr(error, "winerror", None) in (5, 32, 33)


def replace_file(source: str, destination: str, attempts: int = 10, delay: float = 0.15) -> None:
    """原子替换文件；Windows 上遇到短暂占用（杀毒/索引）时重试。"""
    for attempt in range(attempts):
        try:
            os.replace(source, destination)
            return
        except OSError as error:
            if attempt == attempts - 1 or not _retryable_file_lock(error):
                raise
            time.sleep(delay * (attempt + 1))


def remove_file(path: str, attempts: int = 10, delay: float = 0.15) -> None:
    """删除临时文件；Windows 上遇到短暂占用时重试。"""
    for attempt in range(attempts):
        try:
            os.remove(path)
            return
        except FileNotFoundError:
            return
        except OSError as error:
            if attempt == attempts - 1 or not _retryable_file_lock(error):
                raise
            time.sleep(delay * (attempt + 1))


class Package:
    """可改写的 xlsx 包，接口对齐参考项目的 ZipArchive 用法。"""

    def __init__(self, entries: Dict[str, ZipEntry]) -> None:
        self._entries = entries

    # ------------------------------------------------------------ 读入
    @classmethod
    def open(cls, path: str) -> "Package":
        entries: Dict[str, ZipEntry] = {}
        with zipfile.ZipFile(path) as archive:
            for info in archive.infolist():
                if info.is_dir():
                    continue
                entries[info.filename] = ZipEntry(
                    name=info.filename,
                    data=archive.read(info.filename),
                    compress_type=info.compress_type,
                    date_time=info.date_time,
                    external_attr=info.external_attr,
                )
        return cls(entries)

    # ------------------------------------------------------------ 查询
    def namelist(self) -> List[str]:
        return list(self._entries.keys())

    def __contains__(self, name: str) -> bool:
        return name in self._entries

    def get_entry(self, name: str) -> Optional[ZipEntry]:
        return self._entries.get(name)

    def read(self, name: str) -> bytes:
        entry = self._entries.get(name)
        if entry is None:
            raise KeyError(name)
        return entry.data

    # ------------------------------------------------------------ 改写
    def writestr(self, name: str, data: bytes) -> None:
        existing = self._entries.get(name)
        if existing is not None:
            # 保留原压缩方式与时间戳，仅替换内容，位置不变。
            existing.data = data
            return

        self._entries[name] = ZipEntry(
            name=name,
            data=data,
            compress_type=zipfile.ZIP_DEFLATED,
            date_time=(1980, 1, 1, 0, 0, 0),
            external_attr=0o600 << 16,
        )

    # ------------------------------------------------------------ 回写
    def save(self, path: str) -> None:
        directory = os.path.dirname(os.path.abspath(path)) or "."
        handle, temp_path = tempfile.mkstemp(dir=directory, prefix=".pkg-", suffix=".tmp")
        os.close(handle)
        try:
            with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as archive:
                for entry in self._entries.values():
                    info = zipfile.ZipInfo(entry.name, date_time=entry.date_time)
                    info.compress_type = entry.compress_type
                    info.external_attr = entry.external_attr
                    archive.writestr(info, entry.data)

            replace_file(temp_path, path)
            temp_path = ""
        finally:
            if temp_path and os.path.exists(temp_path):
                try:
                    remove_file(temp_path)
                except OSError:
                    pass
