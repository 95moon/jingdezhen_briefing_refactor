from __future__ import annotations

import threading
import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch

import download_center


# [BEGINNER-GUIDE] 类 DownloadCenterParallelTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class DownloadCenterParallelTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_air_downloaders_start_in_parallel()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 Barrier()、assertEqual()、wait()、SimpleNamespace()、TemporaryDirectory()、object()、run_parallel()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：SimpleNamespace() 的结果。
    def test_air_downloaders_start_in_parallel(self) -> None:
        barrier = threading.Barrier(3, timeout=2)

        # [BEGINNER-GUIDE] 函数 fake_run()
        # 内部流程：主要使用 wait()、SimpleNamespace()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：可能返回：SimpleNamespace() 的结果。
        def fake_run(command, **kwargs):
            barrier.wait()
            return SimpleNamespace(returncode=0)

        with TemporaryDirectory() as folder, patch.object(
            download_center, "LOG_ROOT", Path(folder)
        ), patch.object(download_center.subprocess, "run", side_effect=fake_run), patch.object(
            download_center, "run_visible", return_value=0
        ):
            result = download_center.run_parallel(date(2026, 8, 25))

        self.assertEqual(result, 0)

    # [BEGINNER-GUIDE] 函数 test_failed_parallel_item_is_retried_serially()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、SimpleNamespace()、append()、TemporaryDirectory()、object()、run_parallel()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：SimpleNamespace() 的结果、计算结果。
    def test_failed_parallel_item_is_retried_serially(self) -> None:
        # [BEGINNER-GUIDE] 函数 fake_run()
        # 内部流程：主要使用 SimpleNamespace()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：可能返回：SimpleNamespace() 的结果。
        def fake_run(command, **kwargs):
            script = Path(command[3]).name
            code = 3 if script == "generate_daily_charts.py" else 0
            return SimpleNamespace(returncode=code)

        visible_calls: list[str] = []

        # [BEGINNER-GUIDE] 函数 fake_visible()
        # 内部流程：主要使用 append()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：可能返回：计算结果。
        def fake_visible(label, command):
            visible_calls.append(label)
            return 0

        with TemporaryDirectory() as folder, patch.object(
            download_center, "LOG_ROOT", Path(folder)
        ), patch.object(download_center.subprocess, "run", side_effect=fake_run), patch.object(
            download_center, "run_visible", side_effect=fake_visible
        ):
            result = download_center.run_parallel(date(2026, 8, 25))

        self.assertEqual(result, 0)
        self.assertEqual(visible_calls, ["噪声数据", "每日图表串行重试"])

    # [BEGINNER-GUIDE] 函数 test_failed_serial_retry_keeps_overall_failure()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、SimpleNamespace()、TemporaryDirectory()、object()、run_parallel()、Path()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：SimpleNamespace() 的结果、计算结果。
    def test_failed_serial_retry_keeps_overall_failure(self) -> None:
        # [BEGINNER-GUIDE] 函数 fake_run()
        # 内部流程：主要使用 SimpleNamespace()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：可能返回：SimpleNamespace() 的结果。
        def fake_run(command, **kwargs):
            script = Path(command[3]).name
            code = 3 if script == "generate_weekly_charts.py" else 0
            return SimpleNamespace(returncode=code)

        # [BEGINNER-GUIDE] 函数 fake_visible()
        # 返回结果：可能返回：计算结果。
        def fake_visible(label, command):
            return 3 if label == "每周图表串行重试" else 0

        with TemporaryDirectory() as folder, patch.object(
            download_center, "LOG_ROOT", Path(folder)
        ), patch.object(download_center.subprocess, "run", side_effect=fake_run), patch.object(
            download_center, "run_visible", side_effect=fake_visible
        ):
            result = download_center.run_parallel(date(2026, 8, 25))

        self.assertEqual(result, 3)


if __name__ == "__main__":
    unittest.main()
