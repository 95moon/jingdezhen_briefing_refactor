"""Open a successfully generated chart run directory without changing task status.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块只有一个用途：出图成功后，在资源管理器（Windows）里自动打开结果目录，
方便用户查看生成的 Excel 和图片。

它是"便利操作"，失败不影响出图结果——所以 open_output_directory 内部吞掉异常，
返回 bool 表示是否成功打开，而不会把错误抛给调用方导致整个任务被误判失败。
============================================================================
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
from pathlib import Path
from typing import Sequence


SUPPRESS_AUTO_OPEN_ENV = "JINGDEZHEN_SUPPRESS_AUTO_OPEN"  # 环境变量名：设成 1/true/yes 时禁止自动打开


# [BEGINNER-GUIDE] 函数 open_output_directory()
# 作用：在资源管理器里打开指定目录；打开失败只打印提示、不抛异常（避免影响出图成功状态）。
# 谁调用：generate_daily_charts.py / generate_weekly_charts.py 的 main()（出图成功后）。
# 输入：path 要打开的目录路径（字符串或 Path）。
# 返回结果：bool——打开成功返回 True，失败返回 False（但仍不中断任务）。
def open_output_directory(path: str | Path) -> bool:
    """Open *path* in Explorer; report failure without raising it to the caller."""
    # 步骤1：把传入路径规整成绝对路径（expanduser 展开 ~，resolve 转绝对路径）。
    output_dir = Path(path).expanduser().resolve()
    # 步骤2：若环境变量 JINGDEZHEN_SUPPRESS_AUTO_OPEN 被设成 1/true/yes，则跳过打开（返回 True）。
    if os.environ.get(SUPPRESS_AUTO_OPEN_ENV, "").strip().lower() in {
        "1",
        "true",
        "yes",
    }:
        return True
    try:
        # 步骤3：目录不存在则抛 FileNotFoundError。
        if not output_dir.is_dir():
            raise FileNotFoundError(output_dir)
        # 步骤4：Windows 用 os.startfile 打开；非 Windows 用 explorer.exe 子进程打开。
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
        # 步骤5：打开失败只打印提示到 stderr，并返回 False（不向上抛异常）。
        print(
            f"图表已生成，但自动打开目录失败，请手动打开：{output_dir}",
            file=sys.stderr,
        )
        return False
    return True


# [BEGINNER-GUIDE] 函数 main()
# 作用：命令行入口——解析一个"目录路径"参数，调用 open_output_directory 打开它。
# 谁调用：命令行直接运行（`python output_directory.py <目录>`）。
# 输入：argv 命令行参数；为 None 时读 sys.argv。
# 返回结果：退出码 0（无论打开成功与否都返回 0，因为打开只是便利操作）。
def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="打开本次图表结果目录。")
    parser.add_argument("path", type=Path)
    options = parser.parse_args(argv)
    open_output_directory(options.path)
    # 打开资源管理器只是生成后的便利操作，失败不得改变出图成功状态。
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
