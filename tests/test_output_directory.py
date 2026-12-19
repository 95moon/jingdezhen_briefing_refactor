from __future__ import annotations

import io
import os
import unittest
from contextlib import redirect_stderr
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from jingdezhen_air.common.output_directory import SUPPRESS_AUTO_OPEN_ENV, main, open_output_directory


class OutputDirectoryTests(unittest.TestCase):
    # 验证对已有结果目录调用系统打开操作。
    def test_existing_result_directory_is_opened_with_startfile(self) -> None:
        with TemporaryDirectory() as temporary:
            expected = Path(temporary).resolve()
            with patch.object(os, "startfile", create=True) as startfile:
                self.assertTrue(open_output_directory(expected))

        startfile.assert_called_once_with(str(expected))

    # 验证打开失败只警告且命令仍成功。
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

    # 验证套件可抑制各任务单独打开窗口。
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
