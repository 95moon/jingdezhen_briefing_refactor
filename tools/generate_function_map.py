"""精确提取生产 Python 模块的函数清单与模块级导入依赖图。

从 Python 源码提取函数定义、起止行和模块导入关系。查到定义位置后，还要沿调用语句确认运行时的执行顺序。

本脚本严格只读：仅通过 ast.parse() 静态解析源码，不执行 import，不修改业务源码与测试。
定位：高精度的“全量函数索引 + 模块依赖图”生成器，不做容易误报的启发式副作用/测试猜测。
"""

from __future__ import annotations

# 标准库
import argparse
import ast
import json
from collections import defaultdict
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Sequence

PROJECT_ROOT = Path(__file__).resolve().parents[1]
EXCLUDE_DIRS = {
    ".git",
    ".venv",
    "venv",
    "__pycache__",
    "tests",
    "tools",
    "node_modules",
    "dist",
    "build",
    "legacy",
    "运行日志",
    "briefing_outputs",
    "每日简报归档",
    "每日图表归档",
    "每周图表归档",
    "噪声每日图表归档",
}


@dataclass(frozen=True)
class FunctionEntry:
    """记录源码中一个函数的位置。qualname 包含所属类或外层函数名，line 和 end_line 标出定义范围。"""

    qualname: str
    file: str
    line: int
    end_line: int
    length: int
    kind: str  # top_level | method | nested
    owner: str | None
    name: str
    signature: str
    returns: str
    docstring: str
    decorators: tuple[str, ...]


# ── 生产文件范围、模块名、签名与导入定位 ──
def discover_production_files(root: Path) -> list[Path]:
    """发现工作区内全部生产 Python 模块（排除测试、工具与产物目录）。"""
    return [
        path
        for path in sorted(root.rglob("*.py"))
        if not any(part in EXCLUDE_DIRS for part in path.relative_to(root).parts)
    ]


def module_name_for(root: Path, path: Path) -> str:
    """由相对路径构造模块名。"""
    rel = path.relative_to(root).with_suffix("")
    return ".".join(rel.parts)


def format_signature(node: ast.FunctionDef | ast.AsyncFunctionDef) -> tuple[str, str]:
    """格式化函数参数列表与返回类型注解。"""

    parts: list[str] = [
        arg.arg for arg in node.args.args if arg.arg not in ("self", "cls")
    ]
    if node.args.vararg:
        parts.append(f"*{node.args.vararg.arg}")
    if node.args.kwonlyargs:
        if not node.args.vararg:
            parts.append("*")
        parts.extend(arg.arg for arg in node.args.kwonlyargs)
    if node.args.kwarg:
        parts.append(f"**{node.args.kwarg.arg}")
    params = ", ".join(parts)
    if len(params) > 76:
        params = params[:73] + "..."
    ret = ast.unparse(node.returns) if node.returns else "未标注"
    if len(ret) > 48:
        ret = ret[:45] + "..."
    return f"({params})", ret


def first_docstring_line(node: ast.AST) -> str:
    """取文档字符串第一行作为摘要。"""
    doc = ast.get_docstring(node)
    if not doc:
        return ""
    return doc.strip().splitlines()[0].strip()


def resolve_import_from(
    current_rel: str, node: ast.ImportFrom, known_modules: dict[str, str],
    short_to_full: dict[str, str]) -> str | None:
    """精确解析绝对与相对 ImportFrom 语句对应的项目内模块路径。"""

    mod = node.module or ""
    if node.level > 0:
        cur_parts = list(Path(current_rel).with_suffix("").parts)
        # level=1 表示当前目录，level=2 表示上一级目录
        base_parts = cur_parts[: -node.level]
        target_parts = base_parts + ([p for p in mod.split(".") if p] if mod else [])
        candidate = ".".join(target_parts)
        if candidate in known_modules:
            return known_modules[candidate]
        for alias in node.names:
            sub_candidate = ".".join(target_parts + [alias.name])
            if sub_candidate in known_modules:
                return known_modules[sub_candidate]
        return None
    return known_modules.get(mod) or short_to_full.get(mod)


# ── 模块依赖和函数树分析 ──
def collect_module_dependencies(
    current_rel: str, tree: ast.Module, known_modules: dict[str, str],
    short_to_full: dict[str, str]) -> list[str]:
    """收集当前模块静态 import 的项目内部模块列表。"""
    deps: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                resolved = known_modules.get(alias.name) or short_to_full.get(alias.name)
                if resolved and resolved != current_rel:
                    deps.add(resolved)
        elif isinstance(node, ast.ImportFrom):
            resolved = resolve_import_from(current_rel, node, known_modules, short_to_full)
            if resolved and resolved != current_rel:
                deps.add(resolved)
    return sorted(deps)


def collect_functions_in_tree(rel: str, tree: ast.Module) -> list[FunctionEntry]:
    """完整递归遍历 AST（包含 If/Try/For/With 等控制流块），零遗漏收集全部函数定义。"""

    entries: list[FunctionEntry] = []

    def walk_node(
        container: ast.AST, *, owner_class: str | None = None,
        owner_func: str | None = None) -> None:
        """从模块根节点递归进入类和函数，把带归属关系的条目收集到外层列表。"""

        for child in ast.iter_child_nodes(container):
            if isinstance(child, ast.ClassDef):
                walk_node(child, owner_class=child.name, owner_func=None)
            elif isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef)):
                if owner_func is not None:
                    kind = "nested"
                    owner = owner_func
                    qual = f"{rel}::{owner_func}.<locals>.{child.name}"
                    next_func = f"{owner_func}.<locals>.{child.name}"
                elif owner_class is not None:
                    kind = "method"
                    owner = owner_class
                    qual = f"{rel}::{owner_class}.{child.name}"
                    next_func = f"{owner_class}.{child.name}"
                else:
                    kind = "top_level"
                    owner = None
                    qual = f"{rel}::{child.name}"
                    next_func = child.name

                sig, ret = format_signature(child)
                entries.append(
                    FunctionEntry(
                        qualname=qual, file=rel, line=child.lineno,
                        end_line=child.end_lineno or child.lineno,
                        length=(child.end_lineno or child.lineno) - child.lineno + 1, kind=kind,
                        owner=owner, name=child.name, signature=sig,
                        returns=ret, docstring=first_docstring_line(child),
                        decorators=tuple(ast.unparse(d) for d in child.decorator_list))
                )
                walk_node(child, owner_class=None, owner_func=next_func)
            else:
                # 关键：继续深入 If / Try / For / With 等语句块，避免遗漏条件定义或嵌套闭包
                walk_node(child, owner_class=owner_class, owner_func=owner_func)

    walk_node(tree)
    return entries


def analyze_project(root: Path) -> dict[str, object]:
    """执行全项目只读 AST 解析，返回精确函数清单与模块依赖图。"""

    files = discover_production_files(root)
    known_modules: dict[str, str] = {}
    short_to_full: dict[str, str] = {}
    trees: dict[str, ast.Module] = {}

    for path in files:
        rel = str(path.relative_to(root)).replace("\\", "/")
        mod = module_name_for(root, path)
        known_modules[mod] = rel
        short_to_full.setdefault(path.stem, rel)
        trees[rel] = ast.parse(path.read_text(encoding="utf-8"))

    module_deps: dict[str, list[str]] = {}
    all_entries: list[FunctionEntry] = []

    for path in files:
        rel = str(path.relative_to(root)).replace("\\", "/")
        module_ast = trees[rel]
        module_deps[rel] = collect_module_dependencies(rel, module_ast, known_modules, short_to_full)
        all_entries.extend(collect_functions_in_tree(rel, module_ast))

    all_entries.sort(key=lambda item: (item.file, item.line))
    kind_counts = {
        "top_level": sum(1 for e in all_entries if e.kind == "top_level"),
        "method": sum(1 for e in all_entries if e.kind == "method"),
        "nested": sum(1 for e in all_entries if e.kind == "nested"),
    }
    return {
        "file_count": len(files),
        "total_functions": len(all_entries),
        "kind_counts": kind_counts,
        "module_dependencies": module_deps,
        "functions": [asdict(entry) for entry in all_entries],
    }


# ── 导航输出、参数与入口。保留递归遍历局部函数 ──
def render_markdown_index(data: dict[str, object]) -> str:
    """渲染独立的全量函数索引文档（docs/FUNCTION_INDEX.md）。"""

    funcs: list[dict[str, object]] = data["functions"]  # type: ignore[assignment]
    counts: dict[str, int] = data["kind_counts"]  # type: ignore[assignment]
    by_file: dict[str, list[dict[str, object]]] = defaultdict(list)
    for item in funcs:
        by_file[str(item["file"])].append(item)

    kind_label = {"top_level": "顶层", "method": "方法", "nested": "嵌套"}
    lines = [
        "# 全项目生产函数完整索引（AST 自动生成）",
        "",
        f"> **统计基线**：**{data['file_count']} 个生产模块 / {data['total_functions']} 个函数**"
        f"（{counts['top_level']} 个顶层函数 + {counts['method']} 个类方法 + {counts['nested']} 个嵌套函数/闭包）。",
        ">",
        "> **生成方式**：`python tools/generate_function_map.py --index-out docs/FUNCTION_INDEX.md`（严格只读，零启发式猜测；文档说明列仅展示源码真实 docstring 首行，无 docstring 时标 `—`）。",
        ">",
        "> **早期架构与调用分析**：见根目录 [FUNCTION_MAP.md](../FUNCTION_MAP.md)。",
        "",
    ]

    for file_rel in sorted(by_file.keys()):
        file_function_entries = by_file[file_rel]
        lines.append(f"## `{file_rel}`（{len(file_function_entries)} 个函数）\n")
        lines.append("| 行号 | 函数名 | 类型 | 参数与返回值 | 源码 Docstring 首行 |")
        lines.append("| :---: | :--- | :---: | :--- | :--- |")
        for item in file_function_entries:
            name = str(item["name"])
            if item["kind"] == "method":
                display_name = f"`{item['owner']}.{name}`"
            elif item["kind"] == "nested":
                display_name = f"`{item['owner']} → {name}`"
            else:
                display_name = f"`{name}`"
            sig = f"`{item['signature']} -> {item['returns']}`".replace("|", "\\|")
            doc = str(item["docstring"]).replace("|", "\\|") if item["docstring"] else "—"
            lines.append(
                f"| L{item['line']} | {display_name} | {kind_label[str(item['kind'])]} | {sig} | {doc} |")
        lines.append("")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    """声明扫描根目录和可选输出路径。"""
    parser = argparse.ArgumentParser(description="生成项目精确函数清单与模块依赖数据。")
    parser.add_argument("--root", type=Path, default=PROJECT_ROOT, help="项目根目录路径")
    parser.add_argument("--json-out", type=Path, help="导出完整 JSON 分析结果路径")
    parser.add_argument("--index-out", type=Path, help="导出独立 Markdown 函数索引路径")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    """执行静态分析，按指定路径写文件并打印统计。"""

    args = build_parser().parse_args(argv)
    project_analysis = analyze_project(args.root.resolve())
    if args.json_out:
        args.json_out.parent.mkdir(parents=True, exist_ok=True)
        args.json_out.write_text(
            json.dumps(project_analysis, ensure_ascii=False, indent=2), encoding="utf-8")
    if args.index_out:
        args.index_out.parent.mkdir(parents=True, exist_ok=True)
        args.index_out.write_text(render_markdown_index(project_analysis), encoding="utf-8")
    print(
        json.dumps(
            {
                "file_count": project_analysis["file_count"],
                "total_functions": project_analysis["total_functions"],
                "kind_counts": project_analysis["kind_counts"],
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
