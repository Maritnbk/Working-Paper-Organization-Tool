#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""底稿资料整理.py — 底稿资料转换与整理单文件工具。

功能：
- Excel（.xls/.xlsx）：按 Excel-Report-Formatting-Tool 的规则重排为 A4 打印版式，输出 .xlsx；
- 图片（jpg/jpeg/png/bmp/tif/tiff/webp/gif）：逐张转为 A4 竖向 PDF（横向默认顺时针旋转 90°）；
- PDF：逐页放入 A4 竖向 PDF（横向页默认顺时针旋转 90°）；
- Word（doc/docx/docm/dot/dotx/rtf/odt）：不转换，原样复制；
- 其它类型：跳过并在汇总中报告；
- 输出命名：Excel/图片/PDF 为“原名称-已排版”，Word 保持原名；
- 输出目录：默认 {输入目录}-已排版/，可用 -o 指定；保持原文件夹层级与顺序；
- 源文件只读，不覆盖；失败不中断，最后汇总。

依赖：lxml、PyMuPDF、Pillow、xlrd、xlwt（可用同目录 .pylibs 免安装）。
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import sys
import tempfile
from dataclasses import dataclass, field
from pathlib import Path


def _bootstrap_local_libs() -> None:
    """把脚本同目录的 .pylibs 加入模块搜索路径（免安装依赖）。"""
    if getattr(sys, "frozen", False):
        return
    script_dir = Path(__file__).resolve().parent
    local_libs = script_dir / ".pylibs"
    # Linux 构建的 .pylibs 在 Windows 上不可用（扩展名为 .so）；若其中
    # 没有 Windows 扩展（.pyd），则跳过，避免覆盖 Windows 已安装的依赖。
    if os.name == "nt" and not any(local_libs.rglob("*.pyd")):
        return
    if local_libs.is_dir() and str(local_libs) not in sys.path:
        sys.path.insert(0, str(local_libs))


_bootstrap_local_libs()
