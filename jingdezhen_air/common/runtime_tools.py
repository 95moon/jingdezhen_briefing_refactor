# 导读：为需要运行 JavaScript 的业务入口定位本机 Node.js。
"""Resolve the Node.js runtime shared by local workbook scripts."""

import os
import shutil
from pathlib import Path


def find_node_executable() -> str | None:
    """优先使用显式配置，其次使用工作环境附带的 Node，再查询 PATH。"""
    configured = os.environ.get("JDZ_NODE", "").strip()
    if configured:
        configured_path = Path(configured).expanduser()
        if configured_path.is_file():
            return str(configured_path.resolve())
        return shutil.which(configured)

    bundled = Path.home() / ".cache" / "codex-runtimes" / "codex-primary-runtime" / "dependencies" / "node" / "bin"
    executable = bundled / ("node.exe" if os.name == "nt" else "node")
    return str(executable) if executable.is_file() else shutil.which("node")
