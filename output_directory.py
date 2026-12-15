# 导读：共享结果目录打开工具，在图表生成成功后非阻断地弹出本次输出文件夹，不影响任务退出码。
"""Open a successfully generated chart run directory without changing task status."""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path
from typing import Sequence


SUPPRESS_AUTO_OPEN_ENV = "JINGDEZHEN_SUPPRESS_AUTO_OPEN"


# ── 系统打开目录及独立入口。说明返回结果和脚本退出码 ──
# [周图导航·结束] 周图生成成功后可调用此共享函数打开结果目录；只准备材料时不走这里。
def open_output_directory(path: str | Path) -> bool:
    """Open *path* in Explorer; report failure without raising it to the caller."""
    output_dir = Path(path).expanduser().resolve()
    if os.environ.get(SUPPRESS_AUTO_OPEN_ENV, "").strip().lower() in {
        "1",
        "true",
        "yes",
    }:
        return True
    try:
        if not output_dir.is_dir():
            raise FileNotFoundError(output_dir)
        startfile = getattr(os, "startfile", None)
        if startfile is not None:
            startfile(str(output_dir))
        else:
            subprocess.Popen(
                ["explorer.exe", str(output_dir)],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
    except Exception:
        print(
            f"图表已生成，但自动打开目录失败，请手动打开：{output_dir}",
            file=sys.stderr,
        )
        return False
    return True


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="打开本次图表结果目录。")
    parser.add_argument("path", type=Path)
    options = parser.parse_args(argv)
    open_output_directory(options.path)
    # 打开资源管理器只是生成后的便利操作，失败不得改变出图成功状态。
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
