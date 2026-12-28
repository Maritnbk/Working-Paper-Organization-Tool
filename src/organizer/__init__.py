"""底稿资料整理器包。"""

from __future__ import annotations

import os
import sys
from pathlib import Path


def _bootstrap_local_libs() -> None:
    """把仓库根目录的 .pylibs 加入 sys.path，便于免安装运行。"""
    root = Path(__file__).resolve().parents[2]
    libs = root / ".pylibs"
    if os.name == "nt" and not any(libs.rglob("*.pyd")):
        return
    if libs.is_dir() and str(libs) not in sys.path:
        sys.path.insert(0, str(libs))


_bootstrap_local_libs()
