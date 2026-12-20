# 导读：为需要运行 JavaScript 的业务入口定位本机 Node.js。
"""定位 chart_runtime 下台账导入/导出脚本（.mjs）所需的 Node.js 可执行文件。

需要运行 JavaScript 的任务会先调用 find_node_executable()。若找不到 Node.js，先核对本机安装位置和程序搜索的目录。
"""

# 标准库
import os
import shutil
from pathlib import Path


def find_node_executable() -> str | None:
    """按“环境变量 JDZ_NODE → Codex 内置 Node 缓存 → 系统 PATH”顺序定位 Node.js，找不到返回 None。

    返回值说明：
    - 找到时返回可执行文件的绝对路径字符串；一个都没有时返回 None，由调用模块决定是否报错。
    - 支持 JDZ_NODE 直接配置可执行文件路径，或配置成命令名交给 shutil.which 查找。

    返回示例：
        环境变量 JDZ_NODE 指向 C:/nodejs/node.exe 且存在时返回 "C:////nodejs////node.exe"；
        PATH 中也没有 node 时返回 None。
    """

    # ── 1/3 优先读取环境变量 JDZ_NODE（显式配置优先级最高） ──
    configured = os.environ.get("JDZ_NODE", "").strip()
    if configured:
        configured_path = Path(configured).expanduser()
        if configured_path.is_file():
            return str(configured_path.resolve())
        # 配置值不是文件路径时（如只写命令名 node），退回 PATH 查找
        return shutil.which(configured)

    # ── 2/3 其次检查工作环境附带的 Codex 内置 Node 缓存目录 ──
    bundled = Path.home() / ".cache" / "codex-runtimes" / "codex-primary-runtime" / "dependencies" / "node" / "bin"
    executable = bundled / ("node.exe" if os.name == "nt" else "node")

    # ── 3/3 缓存目录里没有可执行文件时，最后从系统 PATH 查找 node ──
    return str(executable) if executable.is_file() else shutil.which("node")
