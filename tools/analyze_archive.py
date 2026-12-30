#!/usr/bin/env python3
"""按包汇总 PyInstaller 归档体积。

用法：
    pyi-archive_viewer -r dist/底稿资料整理.exe > archive-recursive.txt
    python tools/analyze_archive.py archive-recursive.txt

输出：外层归档分组、PYZ 模块分组、合并后的分组，以及最大的若干条目。
"""
from __future__ import annotations

import argparse
import collections
import re
from pathlib import Path

OUTER_RE = re.compile(
    r"\s*(\d+),\s*(\d+),\s*(\d+),\s*(\d+),\s*'(.)',\s*'(.*)'\s*$"
)
PYZ_RE = re.compile(r"\s*(\d+),\s*(\d+),\s*(\d+),\s*'(.*)'\s*$")


def _read_text(path: Path) -> str:
    data = path.read_bytes()
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16")
    return data.decode("utf-8-sig", errors="replace")


def _outer_group(name: str) -> str:
    path = name.replace("\\", "/")
    top = path.split("/")[0]
    if top == "pymupdf":
        return "PyMuPDF"
    if top == "numpy" or top == "numpy.libs" or top.startswith("numpy-"):
        return "numpy"
    if top == "pandas" or top == "pandas.libs" or top.startswith("pandas-"):
        return "pandas"
    if top == "PIL" or top.startswith("pillow"):
        return "Pillow"
    if top == "lxml":
        return "lxml"
    if top in ("xlrd", "xlwt") or top.startswith(("xlrd-", "xlwt-")):
        return top
    if top in ("tcl", "tk", "_tcl_data", "_tk_data") or top.startswith(("tcl", "tk")):
        return "Tcl/Tk"
    if top in ("icon.png", "icon.ico"):
        return "icon resource"
    if top == "PYZ.pyz":
        return "PYZ (bytecode)"
    if top in (
        "python314.dll",
        "MSVCP140.dll",
        "VCRUNTIME140.dll",
        "VCRUNTIME140_1.dll",
    ):
        return "Python/VC runtime"
    if top in ("libcrypto-3.dll", "libssl-3.dll", "sqlite3.dll"):
        return "OpenSSL/sqlite3"
    return "其他"


def _pyz_group(name: str) -> str:
    top = name.split(".")[0]
    mapping = {
        "pandas": "pandas",
        "numpy": "numpy",
        "pymupdf": "PyMuPDF",
        "fitz": "PyMuPDF",
        "PIL": "Pillow",
        "lxml": "lxml",
        "xlrd": "xlrd",
        "xlwt": "xlwt",
        "tkinter": "Tcl/Tk",
        "_tkinter": "Tcl/Tk",
    }
    if top in mapping:
        return mapping[top]
    if top in (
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
    ):
        return "其他第三方"
    return "标准库/其他"


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("listing", type=Path)
    parser.add_argument("--top", type=int, default=20)
    args = parser.parse_args()

    lines = _read_text(args.listing).splitlines()
    pyz_start = next(
        (
            i
            for i, line in enumerate(lines)
            if line.startswith("Contents of") and "PYZ" in line
        ),
        None,
    )
    if pyz_start is None:
        raise SystemExit("找不到 PYZ 段；请确认是 pyi-archive_viewer -r 的输出")

    outer: list[tuple[int, str, str]] = []
    for line in lines[:pyz_start]:
        match = OUTER_RE.match(line)
        if match:
            _pos, length, _ulen, _comp, typecode, name = match.groups()
            outer.append((int(length), typecode, name.replace("\\\\", "\\")))

    pyz: list[tuple[int, str]] = []
    for line in lines[pyz_start + 2 :]:
        match = PYZ_RE.match(line)
        if match:
            _typecode, _pos, length, name = match.groups()
            pyz.append((int(length), name))

    def mib(value: int) -> float:
        return value / (1024 * 1024)

    print(f"外层条目: {len(outer)}，合计 {mib(sum(x[0] for x in outer)):.2f} MiB")
    outer_agg = collections.Counter()
    for length, _tc, name in outer:
        outer_agg[_outer_group(name)] += length
    for name, value in outer_agg.most_common():
        print(f"  {mib(value):7.2f} MiB  {name}")

    print(f"\nPYZ 模块: {len(pyz)}，合计 {mib(sum(x[0] for x in pyz)):.2f} MiB")
    pyz_agg = collections.Counter()
    for length, name in pyz:
        pyz_agg[_pyz_group(name)] += length
    for name, value in pyz_agg.most_common(15):
        print(f"  {mib(value):7.2f} MiB  {name}")

    combined = collections.Counter()
    for length, _tc, name in outer:
        if name == "PYZ.pyz":
            continue
        combined[_outer_group(name)] += length
    for length, name in pyz:
        combined[_pyz_group(name)] += length
    print("\n合并（外层去掉 PYZ 壳 + PYZ 模块）：")
    for name, value in combined.most_common():
        print(f"  {mib(value):7.2f} MiB  {name}")

    print(f"\n最大的 {args.top} 个外层条目：")
    for length, _tc, name in sorted(outer, reverse=True)[: args.top]:
        print(f"  {mib(length):7.2f} MiB  {name}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
