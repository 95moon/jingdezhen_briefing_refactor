from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

import jingdezhen_air.workflows.launcher as briefing_launcher
import jingdezhen_air.workflows.download_center as download_center
from jingdezhen_air.portal.access_lock import (
    AIR_PLATFORM,
    PROVINCIAL_NOISE_PLATFORM,
    platform_access,
)


CHILD_CODE = r"""
import json, os, sys, time
from pathlib import Path
from jingdezhen_air.portal.access_lock import platform_access
platform, trace_dir = sys.argv[1], Path(sys.argv[2])
trace = trace_dir / f'{os.getpid()}.jsonl'
with platform_access(platform, timeout_seconds=10):
    with trace.open('a', encoding='utf-8') as stream:
        stream.write(json.dumps({'event':'enter','platform':platform,'at':time.time()}) + '\n')
    time.sleep(0.25)
    with trace.open('a', encoding='utf-8') as stream:
        stream.write(json.dumps({'event':'exit','platform':platform,'at':time.time()}) + '\n')
"""


# 根据起止记录计算并发峰值。
def maximum_concurrency(records: list[dict], platform: str | None = None) -> int:
    selected = [item for item in records if platform is None or item["platform"] == platform]
    active = maximum = 0
    for item in sorted(selected, key=lambda value: (value["at"], value["event"] == "enter")):
        active += 1 if item["event"] == "enter" else -1
        maximum = max(maximum, active)
    return maximum


class FormalSchedulingTests(unittest.TestCase):
    # 建立隔离的任务调度测试环境。
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)
        self.old_lock_root = os.environ.get("JINGDEZHEN_PLATFORM_LOCK_ROOT")
        os.environ["JINGDEZHEN_PLATFORM_LOCK_ROOT"] = str(self.root / "locks")

    # 恢复测试环境并释放资源。
    def tearDown(self) -> None:
        if self.old_lock_root is None:
            os.environ.pop("JINGDEZHEN_PLATFORM_LOCK_ROOT", None)
        else:
            os.environ["JINGDEZHEN_PLATFORM_LOCK_ROOT"] = self.old_lock_root
        self.temporary.cleanup()

    # 验证每日三任务中空气串行且噪声可并行。
    def test_menu_four_keeps_three_tasks_air_serial_noise_parallel(self) -> None:
        active = {AIR_PLATFORM: 0, PROVINCIAL_NOISE_PLATFORM: 0}
        maximum = dict(active)
        cross_platform_overlap = False
        guard = threading.Lock()

        # 模拟日任务并记录执行区间。
        def task(platform: str, output: str):
            nonlocal cross_platform_overlap
            with platform_access(platform):
                with guard:
                    active[platform] += 1
                    maximum[platform] = max(maximum[platform], active[platform])
                    cross_platform_overlap |= all(value > 0 for value in active.values())
                time.sleep(0.18)
                with guard:
                    active[platform] -= 1
            return 0, Path(output)

        with (
            patch.object(briefing_launcher, "ensure_air_session", return_value=0),
            patch.object(
                briefing_launcher,
                "generate_short_report_for_date",
                side_effect=lambda *_args, **_kwargs: task(AIR_PLATFORM, "short"),
            ),
            patch.object(
                briefing_launcher,
                "generate_daily_charts_for_date",
                side_effect=lambda *_args, **_kwargs: task(AIR_PLATFORM, "daily"),
            ),
            patch.object(
                briefing_launcher,
                "prepare_noise_status_for_date",
                side_effect=lambda *_args, **_kwargs: task(PROVINCIAL_NOISE_PLATFORM, "noise"),
            ),
            patch.object(briefing_launcher, "open_output_directory"),
        ):
            result = briefing_launcher.run_full_suite(date(2026, 8, 31), include_weekly=False)

        self.assertEqual(result, 0)
        self.assertEqual(maximum[AIR_PLATFORM], 1)
        self.assertEqual(maximum[PROVINCIAL_NOISE_PLATFORM], 1)
        self.assertTrue(cross_platform_overlap)

    # 验证全部日任务完成后才启动周图。
    def test_menu_five_runs_weekly_only_after_all_daily_tasks(self) -> None:
        completed: set[str] = set()
        guard = threading.Lock()

        # 记录日任务完成时机。
        def daily_task(name: str):
            time.sleep(0.03)
            with guard:
                completed.add(name)
            return 0, Path(name)

        # 在周任务启动时检查日任务状态。
        def weekly_task(*_args, **_kwargs):
            self.assertEqual(completed, {"short", "daily", "noise"})
            return 0, Path("weekly")

        with (
            patch.object(briefing_launcher, "ensure_air_session", return_value=0),
            patch.object(briefing_launcher, "generate_short_report_for_date", side_effect=lambda *_a, **_k: daily_task("short")),
            patch.object(briefing_launcher, "generate_daily_charts_for_date", side_effect=lambda *_a, **_k: daily_task("daily")),
            patch.object(briefing_launcher, "prepare_noise_status_for_date", side_effect=lambda *_a, **_k: daily_task("noise")),
            patch.object(briefing_launcher, "generate_weekly_charts_for_date", side_effect=weekly_task) as weekly,
            patch.object(briefing_launcher, "open_output_directory"),
        ):
            result = briefing_launcher.run_full_suite(date(2026, 8, 31), include_weekly=True)

        self.assertEqual(result, 0)
        weekly.assert_called_once()

    # 验证下载中心子进程遵守平台互斥。
    def test_download_center_children_keep_air_serial_and_noise_parallel(self) -> None:
        traces = self.root / "traces"
        traces.mkdir()
        command_map = {
            "简报": [sys.executable, "-c", CHILD_CODE, AIR_PLATFORM, str(traces)],
            "每日图表": [sys.executable, "-c", CHILD_CODE, AIR_PLATFORM, str(traces)],
            "每周图表": [sys.executable, "-c", CHILD_CODE, AIR_PLATFORM, str(traces)],
            "噪声": [sys.executable, "-c", CHILD_CODE, PROVINCIAL_NOISE_PLATFORM, str(traces)],
        }

        # 替代可见任务进程并记录调度情况。
        def visible(_label: str, command: list[str]) -> int:
            return subprocess.run(
                command,
                cwd=Path(__file__).resolve().parents[1],
                env=os.environ.copy(),
                check=False,
            ).returncode

        with (
            patch.object(download_center, "LOG_ROOT", self.root / "logs"),
            patch.object(download_center, "build_commands", return_value=command_map),
            patch.object(download_center, "run_visible", side_effect=visible),
        ):
            result = download_center.run_parallel(date(2026, 8, 31))

        records = [
            json.loads(line)
            for path in traces.glob("*.jsonl")
            for line in path.read_text(encoding="utf-8").splitlines()
        ]
        self.assertEqual(result, 0)
        self.assertEqual(maximum_concurrency(records, AIR_PLATFORM), 1)
        self.assertEqual(maximum_concurrency(records, PROVINCIAL_NOISE_PLATFORM), 1)
        self.assertGreaterEqual(maximum_concurrency(records), 2)


if __name__ == "__main__":
    unittest.main()
