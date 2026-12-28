#!/usr/bin/env python3
"""拼装最终的单文件工具：header + 压平后的 Excel 引擎 + 压平后的整理器。"""
from __future__ import annotations

import ast
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
TOOLS_DIR = HERE / "tools"
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import merge_excel  # noqa: E402
import merge_organizer  # noqa: E402


def _top_level_defs(code: str) -> set[str]:
    tree = ast.parse(code)
    names: set[str] = set()
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            names.add(node.name)
        elif isinstance(node, ast.Assign):
            for t in node.targets:
                for n in ast.walk(t):
                    if isinstance(n, ast.Name):
                        names.add(n.id)
        elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
            names.add(node.target.id)
    return names


def main() -> None:
    header = (HERE / "tools" / "header_section.py").read_text(encoding="utf-8")
    excel, _ = merge_excel.build_section()
    organizer, organizer_defs = merge_organizer.build_section()

    excel_defs = _top_level_defs(excel)
    collisions = excel_defs & organizer_defs
    if collisions:
        raise RuntimeError(f"Excel 段与整理器段存在顶层重名：{sorted(collisions)}")

    parts = [
        header.rstrip() + "\n",
        "\n# ============================================================================\n"
        "# Excel 排版引擎（参考 Excel-Report-Formatting-Tool，已融合为单命名空间）\n"
        "# ============================================================================\n\n",
        excel.rstrip() + "\n",
        "\n# ============================================================================\n"
        "# 整理器（参考 Audit-Working-Paper-Organization-Tool，PDF/图片转换与调度）\n"
        "# ============================================================================\n\n",
        organizer.rstrip() + "\n",
        '\nif __name__ == "__main__":\n    sys.exit(main())\n',
    ]
    out_text = "".join(parts)
    out_path = HERE / "底稿资料整理.py"
    out_path.write_text(out_text, encoding="utf-8")
    print(f"wrote {out_path} ({len(out_text.splitlines())} lines)")


if __name__ == "__main__":
    main()
