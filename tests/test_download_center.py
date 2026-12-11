from __future__ import annotations

import os
import threading
import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch

import download_center


class DownloadCenterParallelTests(unittest.TestCase):
    def test_air_downloaders_start_in_parallel(self) -> None:
        barrier = threading.Barrier(3, timeout=2)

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

    def test_failed_parallel_item_is_retried_serially(self) -> None:
        def fake_run(command, **kwargs):
            script = Path(command[3]).name
            code = 3 if script == "generate_daily_charts.py" else 0
            return SimpleNamespace(returncode=code)

        visible_calls: list[str] = []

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

    def test_failed_serial_retry_keeps_overall_failure(self) -> None:
        def fake_run(command, **kwargs):
            script = Path(command[3]).name
            code = 3 if script == "generate_weekly_charts.py" else 0
            return SimpleNamespace(returncode=code)

        def fake_visible(label, command):
            return 3 if label == "每周图表串行重试" else 0

        with TemporaryDirectory() as folder, patch.object(
            download_center, "LOG_ROOT", Path(folder)
        ), patch.object(download_center.subprocess, "run", side_effect=fake_run), patch.object(
            download_center, "run_visible", side_effect=fake_visible
        ):
            result = download_center.run_parallel(date(2026, 8, 25))

        self.assertEqual(result, 3)


class DownloadCenterCommandTests(unittest.TestCase):
    """Verify date flags passed by download_center.build_commands()."""

    def test_build_commands_pass_statistical_and_report_dates(self) -> None:
        """Ensure commands pass cutoff as --date and report_date as --report-date."""
        command_map = download_center.build_commands(date(2026, 9, 10))
        expected_flags = [
            ("简报", "--date", "2026-09-09"),
            ("每日图表", "--date", "2026-09-09"),
            ("每日图表", "--report-date", "2026-09-10"),
            ("每周图表", "--report-date", "2026-09-10"),
            ("噪声", "--report-date", "2026-09-10"),
        ]
        for label, flag, expected in expected_flags:
            with self.subTest(label=label, flag=flag):
                cmd = command_map[label]
                self.assertIn(flag, cmd)
                idx = cmd.index(flag)
                self.assertLess(idx + 1, len(cmd))
                self.assertEqual(cmd[idx + 1], expected)

    def test_task_label_constants_match_commands_and_menu(self) -> None:
        """Ensure task label constants stay aligned across commands and menu mapping."""
        command_map = download_center.build_commands(date(2026, 9, 10))
        self.assertEqual(
            tuple(command_map.keys()),
            download_center.ALL_TASK_LABELS,
        )
        self.assertEqual(
            tuple(download_center.MENU_TASK_LABELS.values()),
            download_center.ALL_TASK_LABELS,
        )

    def test_build_subprocess_env_sets_utf8_without_mutating_os_environ(self) -> None:
        """Ensure build_subprocess_env returns a copy with PYTHONUTF8=1."""
        with patch.dict(os.environ, {"EXISTING_VAR": "ok"}, clear=True):
            env = download_center.build_subprocess_env()
            self.assertEqual(env["PYTHONUTF8"], "1")
            self.assertEqual(env["EXISTING_VAR"], "ok")
            self.assertNotIn("PYTHONUTF8", os.environ)
            env["NEW_TEMP_VAR"] = "x"
            self.assertNotIn("NEW_TEMP_VAR", os.environ)

    def test_main_returns_env_not_ready_when_python_missing(self) -> None:
        """Ensure main returns EXIT_ENV_NOT_READY when PYTHON executable is missing."""
        with TemporaryDirectory() as folder, patch.object(
            download_center, "PYTHON", Path(folder) / "missing_python.exe"
        ):
            code = download_center.main()

        self.assertEqual(code, download_center.EXIT_ENV_NOT_READY)
        self.assertEqual(code, 2)

    def test_run_logged_returns_subprocess_exit_code_and_writes_log(self) -> None:
        """Ensure _run_logged runs command with log file and returns its exit code."""
        def fake_run(command, **kwargs):
            kwargs["stdout"].write("ok line\n")
            return SimpleNamespace(returncode=0)

        with TemporaryDirectory() as folder, patch.object(
            download_center.subprocess, "run", side_effect=fake_run
        ):
            log_dir = Path(folder)
            code = download_center._run_logged("简报", ["echo", "hi"], log_dir=log_dir)

            self.assertEqual(code, 0)
            log_text = (log_dir / "第一轮_简报.log").read_text(encoding="utf-8")
            self.assertIn("ok line", log_text)

    def test_run_logged_returns_failed_exit_code_on_launch_error(self) -> None:
        """Ensure _run_logged logs startup errors and returns EXIT_TASK_FAILED."""
        with TemporaryDirectory() as folder, patch.object(
            download_center.subprocess, "run", side_effect=OSError("spawn failed")
        ):
            log_dir = Path(folder)
            code = download_center._run_logged("简报", ["bad"], log_dir=log_dir)

            self.assertEqual(code, download_center.EXIT_TASK_FAILED)
            log_text = (log_dir / "第一轮_简报.log").read_text(encoding="utf-8")
            self.assertIn("简报下载器启动失败：spawn failed", log_text)

    def test_retry_failed_tasks_skips_visible_when_all_succeeded(self) -> None:
        """Ensure _retry_failed_tasks returns a copy without retrying when all passed."""
        command_map = {label: [label] for label in download_center.ALL_TASK_LABELS}
        first_results = {label: 0 for label in download_center.ALL_TASK_LABELS}

        with patch.object(download_center, "run_visible") as mock_visible:
            final_results = download_center._retry_failed_tasks(
                command_map,
                first_results,
            )

        mock_visible.assert_not_called()
        self.assertEqual(final_results, first_results)
        self.assertIsNot(final_results, first_results)

    def test_retry_failed_tasks_retries_only_failures_without_mutating_input(self) -> None:
        """Ensure _retry_failed_tasks retries only failed labels in order."""
        command_map = {label: [label] for label in download_center.ALL_TASK_LABELS}
        first_results = {
            download_center.BRIEFING_TASK_LABEL: 0,
            download_center.DAILY_CHART_TASK_LABEL: 3,
            download_center.WEEKLY_CHART_TASK_LABEL: 0,
            download_center.NOISE_TASK_LABEL: 3,
        }
        snapshot = dict(first_results)
        visible_calls: list[str] = []

        def fake_visible(label: str, command: list[str]) -> int:
            visible_calls.append(label)
            return 0 if label.startswith(download_center.DAILY_CHART_TASK_LABEL) else 3

        with patch.object(
            download_center, "run_visible", side_effect=fake_visible
        ):
            final_results = download_center._retry_failed_tasks(
                command_map,
                first_results,
            )

        self.assertEqual(first_results, snapshot)
        self.assertEqual(
            visible_calls,
            ["每日图表串行重试", "噪声串行重试"],
        )
        self.assertEqual(final_results[download_center.DAILY_CHART_TASK_LABEL], 0)
        self.assertEqual(final_results[download_center.NOISE_TASK_LABEL], 3)

    def test_dispatch_menu_choice_runs_visible_for_single_task(self) -> None:
        """Ensure single-task choices run visibly without invoking run_parallel."""
        target_date = date(2026, 9, 10)
        with patch.object(
            download_center, "run_visible", return_value=0
        ) as mock_visible, patch.object(
            download_center, "run_parallel"
        ) as mock_parallel:
            code = download_center._dispatch_menu_choice("1", target_date)

        self.assertEqual(code, 0)
        mock_parallel.assert_not_called()
        mock_visible.assert_called_once()
        label_arg, cmd_arg = mock_visible.call_args[0]
        self.assertEqual(label_arg, download_center.BRIEFING_TASK_LABEL)
        self.assertIn("generate_briefing.py", cmd_arg[3])

    def test_dispatch_menu_choice_calls_build_commands_once_for_parallel(self) -> None:
        """Ensure parallel menu choice builds commands once via run_parallel."""
        target_date = date(2026, 9, 10)
        real_commands = download_center.build_commands(target_date)
        with TemporaryDirectory() as folder, patch.object(
            download_center, "LOG_ROOT", Path(folder)
        ), patch.object(
            download_center, "build_commands", return_value=real_commands
        ) as mock_build, patch.object(
            download_center.subprocess,
            "run",
            return_value=SimpleNamespace(returncode=0),
        ), patch.object(
            download_center, "run_visible", return_value=0
        ):
            code = download_center._dispatch_menu_choice(
                download_center.MENU_PARALLEL_CHOICE,
                target_date,
            )

        self.assertEqual(code, 0)
        mock_build.assert_called_once_with(target_date)

    def test_run_visible_returns_failed_exit_code_on_launch_error(self) -> None:
        """Ensure run_visible catches OSError and returns EXIT_TASK_FAILED."""
        with patch.object(
            download_center.subprocess, "run", side_effect=OSError("missing python")
        ):
            code = download_center.run_visible("简报", ["bad"])

        self.assertEqual(code, download_center.EXIT_TASK_FAILED)

    def test_run_logged_returns_failed_exit_code_when_log_cannot_open(self) -> None:
        """Ensure _run_logged returns EXIT_TASK_FAILED if opening log fails."""
        with TemporaryDirectory() as folder, patch.object(
            download_center.subprocess, "run"
        ) as mock_run:
            log_dir = Path(folder)
            (log_dir / "第一轮_简报.log").mkdir()
            code = download_center._run_logged("简报", ["echo"], log_dir=log_dir)

        self.assertEqual(code, download_center.EXIT_TASK_FAILED)
        mock_run.assert_not_called()


if __name__ == "__main__":
    unittest.main()
