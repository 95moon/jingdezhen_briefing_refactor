from __future__ import annotations

import io
import os
import unittest
from contextlib import redirect_stderr
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from output_directory import SUPPRESS_AUTO_OPEN_ENV, main, open_output_directory


# [BEGINNER-GUIDE] 类 OutputDirectoryTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class OutputDirectoryTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_existing_result_directory_is_opened_with_startfile()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assert_called_once_with()、TemporaryDirectory()、resolve()、object()、assertTrue()、Path()、open_output_directory()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_existing_result_directory_is_opened_with_startfile(self) -> None:
        with TemporaryDirectory() as temporary:
            expected = Path(temporary).resolve()
            with patch.object(os, "startfile", create=True) as startfile:
                self.assertTrue(open_output_directory(expected))

        startfile.assert_called_once_with(str(expected))

    # [BEGINNER-GUIDE] 函数 test_open_failure_warns_but_cli_still_succeeds()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、TemporaryDirectory()、resolve()、StringIO()、strip()、object()、redirect_stderr()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_open_failure_warns_but_cli_still_succeeds(self) -> None:
        with TemporaryDirectory() as temporary:
            expected = Path(temporary).resolve()
            warning = io.StringIO()
            with (
                patch.object(
                    os,
                    "startfile",
                    side_effect=OSError("Explorer unavailable"),
                    create=True,
                ),
                redirect_stderr(warning),
            ):
                self.assertEqual(main([str(expected)]), 0)

        self.assertEqual(
            warning.getvalue().strip(),
            f"图表已生成，但自动打开目录失败，请手动打开：{expected}",
        )

    # [BEGINNER-GUIDE] 函数 test_suite_mode_can_suppress_individual_explorer_windows()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assert_not_called()、TemporaryDirectory()、resolve()、object()、assertTrue()、Path()、open_output_directory()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_suite_mode_can_suppress_individual_explorer_windows(self) -> None:
        with TemporaryDirectory() as temporary:
            expected = Path(temporary).resolve()
            with (
                patch.dict(os.environ, {SUPPRESS_AUTO_OPEN_ENV: "1"}),
                patch.object(os, "startfile", create=True) as startfile,
            ):
                self.assertTrue(open_output_directory(expected))

        startfile.assert_not_called()


if __name__ == "__main__":
    unittest.main()
