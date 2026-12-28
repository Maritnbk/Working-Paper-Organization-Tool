#!/usr/bin/env python3
"""把 src/excel_formatter 下的各模块压平成单个命名空间代码段。

方案：
- 顶层重名符号按模块加前缀（第一个出现的模块保留原名），并同步改名其引用；
- 相对导入改写为赋值语句；
- 每个模块末尾生成一个 types.SimpleNamespace，把原模块属性映射到压平后的全局名，
  这样 `ooxml.qn` 之类的属性访问保持不变，不会与函数局部变量冲突。
"""
from __future__ import annotations

import ast
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
EXCEL_DIR = HERE / "src" / "excel_formatter"
BUILD_DIR = HERE / "build"

# 依赖顺序：被依赖的在前
MODULES = [
    "rules",
    "ooxml",
    "package",
    "theme",
    "styles",
    "analysis",
    "number_format",
    "layout",
    "printer_settings",
    "row_height",
    "text_block",
    "text_overflow",
    "xls_support",
    "planner",
    "validator",
    "formatter",
]


def collect_target_names(targets):
    out = []
    for t in targets:
        if isinstance(t, ast.Name):
            out.append(t.id)
        elif isinstance(t, (ast.Tuple, ast.List)):
            out.extend(collect_target_names(t.elts))
    return out


def top_level_names(tree: ast.Module):
    names = set()
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            names.add(node.name)
        elif isinstance(node, ast.Assign):
            names.update(collect_target_names(node.targets))
        elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
            names.add(node.target.id)
    return names


def top_level_import_names(tree: ast.Module):
    """返回模块级 import 引入的本地名（含 try/if 块内，不含函数/类内部）。"""
    out = set()

    def walk(stmts):
        for node in stmts:
            if isinstance(node, ast.Import):
                for a in node.names:
                    out.add(a.asname or a.name.split(".")[0])
            elif isinstance(node, ast.ImportFrom) and node.module != "__future__":
                for a in node.names:
                    if a.name != "*":
                        out.add(a.asname or a.name)
            elif isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                continue
            else:
                for field in ("body", "orelse", "finalbody"):
                    sub = getattr(node, field, None)
                    if isinstance(sub, list):
                        walk(sub)
                for handler in getattr(node, "handlers", []) or []:
                    walk(handler.body)

    walk(tree.body)
    return out


def parse_modules():
    trees = {}
    defs = {}
    for mod in MODULES:
        src = (EXCEL_DIR / f"{mod}.py").read_text(encoding="utf-8")
        tree = ast.parse(src)
        trees[mod] = tree
        defs[mod] = top_level_names(tree)
    return trees, defs


class ImportsToAssignments(ast.NodeTransformer):
    """把相对导入替换为赋值语句；去掉 __future__ 导入。"""

    def __init__(self, flat_name, ns_name):
        self.flat_name = flat_name
        self.ns_name = ns_name

    def visit_ImportFrom(self, node):
        if node.module == "__future__":
            return None
        if not (node.level and node.level > 0):
            return node
        if node.module is None:
            # from . import a, b
            out = []
            for a in node.names:
                local = a.asname or a.name
                out.append(
                    ast.copy_location(
                        ast.Assign(
                            targets=[ast.Name(id=local, ctx=ast.Store())],
                            value=ast.Name(id=self.ns_name(a.name), ctx=ast.Load()),
                        ),
                        node,
                    )
                )
            return out
        out = []
        for a in node.names:
            local = a.asname or a.name
            target = self.flat_name(node.module, a.name)
            out.append(
                ast.copy_location(
                    ast.Assign(
                        targets=[ast.Name(id=local, ctx=ast.Store())],
                        value=ast.Name(id=target, ctx=ast.Load()),
                    ),
                    node,
                )
            )
        return out


class RenameRefs(ast.NodeTransformer):
    def __init__(self, local_names):
        self.local_names = local_names

    def visit_Name(self, node):
        if node.id in self.local_names:
            node.id = self.local_names[node.id]
        return node


def build_section() -> tuple[str, dict]:
    trees, defs = parse_modules()

    owner = {}
    rename = {}
    for mod in MODULES:
        for name in defs[mod]:
            if name in owner:
                rename[(mod, name)] = f"_{mod}__{name}"
            else:
                owner[name] = mod
                rename[(mod, name)] = name

    def flat_name(mod, name):
        return rename.get((mod, name), name)

    # 先解析每个模块的导入别名，构建命名空间属性映射
    ns_attrs = {}
    for mod in MODULES:
        tree = trees[mod]
        attrs = {name: flat_name(mod, name) for name in defs[mod]}
        for name in top_level_import_names(tree):
            if name not in attrs:
                # 顶层 import 的模块/名字在压平命名空间中同名可用
                attrs[name] = name
        for node in tree.body:
            if isinstance(node, ast.ImportFrom) and node.level and node.level > 0:
                if node.module is None:
                    for a in node.names:
                        local = a.asname or a.name
                        attrs[local] = f"_ns_{a.name}"
                else:
                    for a in node.names:
                        local = a.asname or a.name
                        attrs[local] = flat_name(node.module, a.name)
        ns_attrs[mod] = attrs

    chunks = []
    for mod in MODULES:
        tree = trees[mod]
        # 本模块顶层定义的重命名（只改重名符号；相对导入已被改写为赋值，无需改引用）
        local_names = {}
        for name in defs[mod]:
            flat = flat_name(mod, name)
            if flat != name:
                local_names[name] = flat

        tree = ImportsToAssignments(flat_name, lambda m: f"_ns_{m}").visit(tree)
        if local_names:
            tree = RenameRefs(local_names).visit(tree)

        # NodeTransformer 不改 FunctionDef/ClassDef 的 name 字符串，这里补上顶层定义的重命名
        renamed_defs = {n for n in defs[mod] if flat_name(mod, n) != n}
        for node in tree.body:
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)) and node.name in renamed_defs:
                node.name = flat_name(mod, node.name)

        # 去掉模块顶层 docstring
        if (
            tree.body
            and isinstance(tree.body[0], ast.Expr)
            and isinstance(tree.body[0].value, ast.Constant)
            and isinstance(tree.body[0].value.value, str)
        ):
            tree.body = tree.body[1:]

        # 末尾追加命名空间对象
        kwargs = []
        for attr in sorted(ns_attrs[mod]):
            value = ns_attrs[mod][attr]
            kwargs.append(ast.keyword(arg=attr, value=ast.Name(id=value, ctx=ast.Load())))
        ns_assign = ast.Assign(
            targets=[ast.Name(id=f"_ns_{mod}", ctx=ast.Store())],
            value=ast.Call(
                func=ast.Attribute(
                    value=ast.Name(id="types", ctx=ast.Load()), attr="SimpleNamespace", ctx=ast.Load()
                ),
                args=[],
                keywords=kwargs,
            ),
        )
        tree.body.append(ns_assign)

        ast.fix_missing_locations(tree)
        code = ast.unparse(tree)
        chunks.append(f"# ===== 来源模块：{mod}.py =====\n{code}\n")

    out = "\n".join(chunks)
    out = "import types\n\n" + out
    return out, rename


def main():
    out, rename = build_section()
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    out_path = BUILD_DIR / "merged_excel_section.py"
    out_path.write_text(out, encoding="utf-8")
    print(f"wrote {out_path} ({len(out.splitlines())} lines)")
    print("renamed:")
    for (mod, name), flat in rename.items():
        if flat != name:
            print(f"  {mod}.{name} -> {flat}")


if __name__ == "__main__":
    main()
