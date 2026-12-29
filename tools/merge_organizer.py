#!/usr/bin/env python3
"""把 src/organizer 包压平成单个命名空间代码段（供单文件构建使用）。

整理器模块按依赖顺序拼接：
- 去掉模块 docstring、__future__ 导入、包内相对导入；
- 去掉对 excel_formatter 的导入（单文件中 Excel 段已在前）；
- 保留标准库/第三方导入，重复导入无害；
- 不做重命名，构建时会检查与 Excel 段的重名冲突。
"""
from __future__ import annotations

import ast
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
SRC_DIR = HERE / "src"
ORGANIZER_DIR = SRC_DIR / "organizer"
BUILD_DIR = HERE / "build"

# 依赖顺序：被依赖的在前
MODULES = [
    "config",
    "naming",
    "fs",
    "converters.pdf",
    "converters.image",
    "converters.excel",
    "scanner",
    "pipeline",
    "version",
    "updater",
    "cli",
]


def _module_path(mod: str) -> Path:
    return ORGANIZER_DIR.joinpath(*mod.split(".")).with_suffix(".py")


def _top_level_defs(tree: ast.Module) -> set[str]:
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


class _OrganizerFlatten(ast.NodeTransformer):
    """去掉相对导入与 excel_formatter 导入。"""

    def visit_ImportFrom(self, node):
        if node.module == "__future__":
            return None
        if node.level and node.level > 0:
            return None
        if node.module == "excel_formatter":
            return None
        return node


def build_section() -> tuple[str, set[str]]:
    chunks: list[str] = []
    all_defs: set[str] = set()
    for mod in MODULES:
        path = _module_path(mod)
        tree = ast.parse(path.read_text(encoding="utf-8"))
        # 去掉模块 docstring
        if (
            tree.body
            and isinstance(tree.body[0], ast.Expr)
            and isinstance(tree.body[0].value, ast.Constant)
            and isinstance(tree.body[0].value.value, str)
        ):
            tree.body = tree.body[1:]
        tree = _OrganizerFlatten().visit(tree)
        defs = _top_level_defs(tree)
        dup = all_defs & defs
        if dup:
            raise RuntimeError(f"整理器模块间存在顶层重名：{sorted(dup)}（{mod}）")
        all_defs |= defs
        ast.fix_missing_locations(tree)
        code = ast.unparse(tree)
        chunks.append(f"# ===== 整理器模块：{mod}.py =====\n{code}\n")
    return "\n".join(chunks), all_defs


def main() -> None:
    out, defs = build_section()
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    out_path = BUILD_DIR / "merged_organizer_section.py"
    out_path.write_text(out, encoding="utf-8")
    print(f"wrote {out_path} ({len(out.splitlines())} lines, {len(defs)} top-level defs)")


if __name__ == "__main__":
    main()
