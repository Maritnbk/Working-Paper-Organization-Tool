#!/usr/bin/env python3
"""构建 Windows 单文件 exe（阶段 1 起使用）。

在 Windows 项目根目录执行：
    python tools\\build_windows.py

依赖版本见 requirements-build.txt。
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
NAME = "底稿资料整理"

HIDDEN_IMPORTS = [
    "xlrd",
    "xlrd.compdoc",
    "xlrd.biffh",
    "xlrd.formula",
    "xlwt",
    "fitz",
    "lxml.etree",
]

# 这些模块不是运行所需，但 PyInstaller 会通过 PyMuPDF/Pillow/lxml 的可选 import 或 hook 收集进来。
EXCLUDES = [
    # PyMuPDF 的 table.py 在 to_pandas() 内 import pandas，PyInstaller 会静态收集整个 pandas/numpy 生态。
    "pandas",
    "numpy",
    # 随 pandas 链被带入、应用未使用的第三方包。
    "pygments",
    "setuptools",
    "_pytest",
    "pytest",
    "openpyxl",
    "bs4",
    "soupsieve",
    "yaml",
    "dateutil",
    "packaging",
    "tzdata",
    "pyparsing",
    "six",
    "et_xmlfile",
    "webencodings",
    "chardet",
    "charset_normalizer",
    "idna",
    "certifi",
    "urllib3",
    "requests",
    # Pillow 可选扩展：应用不支持 AVIF，也未使用 ImageFont。
    "PIL._avif",
    "PIL.AvifImagePlugin",
    "PIL._imagingft",
    # 只使用 lxml.etree。
    "lxml.objectify",
    "lxml.html",
    "lxml.isoschematron",
    "lxml.builder",
    # 未使用。
    "tkinter.test",
    "turtle",
]


def build_command() -> list[str]:
    data_sep = ";" if os.name == "nt" else ":"
    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--windowed",
        "--name",
        NAME,
        "--icon",
        "icon/icon.ico",
        "--add-data",
        f"icon/icon.png{data_sep}.",
        "--add-data",
        f"icon/brand.png{data_sep}.",
        "--paths",
        "src",
    ]
    for module in HIDDEN_IMPORTS:
        cmd += ["--hidden-import", module]
    for module in EXCLUDES:
        cmd += ["--exclude-module", module]
    cmd.append("gui_app.py")
    return cmd


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--dry-run", action="store_true", help="只打印命令，不执行构建")
    args = parser.parse_args()

    cmd = build_command()
    print(" ".join(cmd))
    if args.dry_run:
        return 0

    result = subprocess.run(cmd, cwd=ROOT)
    if result.returncode != 0:
        return result.returncode

    exe = ROOT / "dist" / f"{NAME}.exe"
    if exe.exists():
        print(f"构建完成：{exe}（{exe.stat().st_size:,} bytes）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
