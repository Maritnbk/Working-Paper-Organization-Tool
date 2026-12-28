"""文件命名、自然排序与输出名去重。"""

from __future__ import annotations

import re
from pathlib import Path

from .config import OUTPUT_SUFFIX

_OUTPUT_NAME_RE = re.compile(r"-已排版(?:_\d+)?$")


def natural_key(name: str):
    """自然排序：2 < 10，忽略大小写。"""
    return [int(t) if t.isdigit() else t.casefold() for t in re.split(r"(\d+)", name)]


def is_output_name(name: str) -> bool:
    stem = Path(name).stem
    return bool(_OUTPUT_NAME_RE.search(stem))


def unique_output_path(out_dir: Path, base: str, ext: str, reserved: set[Path]) -> Path:
    candidate = out_dir / f"{base}{ext}"
    n = 2
    while candidate in reserved or candidate.exists():
        candidate = out_dir / f"{base}_{n}{ext}"
        n += 1
    reserved.add(candidate)
    return candidate
