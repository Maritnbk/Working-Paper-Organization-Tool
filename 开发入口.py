#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""开发入口：把 src 与 .pylibs 加入 sys.path 后运行 organizer 包。"""
from __future__ import annotations

import os
import sys
from pathlib import Path


def main() -> int:
    root = Path(__file__).resolve().parent
    paths = [root / "src"]
    libs = root / ".pylibs"
    if libs.is_dir() and not (os.name == "nt" and not any(libs.rglob("*.pyd"))):
        paths.append(libs)
    for path in paths:
        if path.is_dir() and str(path) not in sys.path:
            sys.path.insert(0, str(path))
    from organizer.cli import main as organizer_main

    return organizer_main()


if __name__ == "__main__":
    sys.exit(main())
