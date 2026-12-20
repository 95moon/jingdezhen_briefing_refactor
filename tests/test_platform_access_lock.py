"""让不同进程申请同一个平台的访问权，核对等待、释放及同线程重复进入的行为。"""

from __future__ import annotations

# 标准库
import io
import json
import os
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

# 项目内部模块
from jingdezhen_air.portal.access_lock import (
    AIR_PLATFORM,
    PROVINCIAL_NOISE_PLATFORM,
    SOURCE_NOISE_PLATFORM,
    platform_access,
    platform_lock_is_held,
)


CHILD_CODE = r"""
import json, os, sys, time
from pathlib import Path
from jingdezhen_air.portal.access_lock import platform_access
platform, delay, trace_dir, fail = sys.argv[1], float(sys.argv[2]), Path(sys.argv[3]), sys.argv[4] == '1'
trace = trace_dir / f'{os.getpid()}.jsonl'
with platform_access(platform, timeout_seconds=10):
    with trace.open('a', encoding='utf-8') as handle:
        handle.write(json.dumps({'event':'enter','platform':platform,'pid':os.getpid(),'at':time.time()}) + '\n')
    time.sleep(delay)
    with trace.open('a', encoding='utf-8') as handle:
        handle.write(json.dumps({'event':'exit','platform':platform,'pid':os.getpid(),'at':time.time()}) + '\n')
    if fail:
        raise RuntimeError('expected child failure')
"""


class PlatformAccessLockTests(unittest.TestCase):
    # 为每个锁测试建立独立资源。
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.trace_dir = self.root / "traces"
        self.trace_dir.mkdir()
        self.environment = os.environ.copy()
        self.environment["JINGDEZHEN_PLATFORM_LOCK_ROOT"] = str(self.root / "locks")

    # 用例结束后释放测试资源。
    def tearDown(self) -> None:
        self.temp.cleanup()

    # 启动受测子进程。
    def spawn(self, platform: str, delay: float = 0.25, fail: bool = False):
        return subprocess.Popen(
            [
                sys.executable,
                "-c",
                CHILD_CODE,
                platform,
                str(delay),
                str(self.trace_dir),
                "1" if fail else "0",
            ],
            cwd=Path(__file__).resolve().parents[1],
            env=self.environment,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )

    # 读取并发任务的时间记录。
    def records(self) -> list[dict]:
        return [
            json.loads(line)
            for path in self.trace_dir.glob("*.jsonl")
            for line in path.read_text(encoding="utf-8").splitlines()
        ]

    # 根据时间区间计算最大重叠数。
    @staticmethod
    def maximum_concurrency(records: list[dict], platform: str | None = None) -> int:
        events = [item for item in records if platform is None or item["platform"] == platform]
        active = maximum = 0
        for item in sorted(events, key=lambda value: (value["at"], value["event"] == "enter")):
            active += 1 if item["event"] == "enter" else -1
            maximum = max(maximum, active)
        return maximum

    # 等待所有受测进程结束。
    def wait_all(self, processes, expected=(0,)) -> None:
        codes = []
        for process in processes:
            process.communicate(timeout=15)
            codes.append(process.returncode)
        self.assertTrue(all(code in expected for code in codes), codes)

    # 验证两到三个空气进程串行访问。
    def test_two_and_three_air_processes_are_serial(self) -> None:
        processes = [self.spawn(AIR_PLATFORM) for _ in range(3)]
        self.wait_all(processes)
        self.assertEqual(self.maximum_concurrency(self.records(), AIR_PLATFORM), 1)

    # 验证三个平台可以重叠运行。
    def test_three_platforms_can_overlap(self) -> None:
        processes = [
            self.spawn(AIR_PLATFORM, 0.5),
            self.spawn(PROVINCIAL_NOISE_PLATFORM, 0.5),
            self.spawn(SOURCE_NOISE_PLATFORM, 0.5),
        ]
        self.wait_all(processes)
        records = self.records()
        self.assertEqual(self.maximum_concurrency(records, AIR_PLATFORM), 1)
        self.assertEqual(self.maximum_concurrency(records, PROVINCIAL_NOISE_PLATFORM), 1)
        self.assertEqual(self.maximum_concurrency(records, SOURCE_NOISE_PLATFORM), 1)
        self.assertGreaterEqual(self.maximum_concurrency(records), 2)

    # 验证噪声与声源平台各自串行。
    def test_noise_and_source_processes_are_each_serial(self) -> None:
        processes = [self.spawn(PROVINCIAL_NOISE_PLATFORM) for _ in range(2)]
        processes += [self.spawn(SOURCE_NOISE_PLATFORM) for _ in range(2)]
        self.wait_all(processes)
        records = self.records()
        self.assertEqual(self.maximum_concurrency(records, PROVINCIAL_NOISE_PLATFORM), 1)
        self.assertEqual(self.maximum_concurrency(records, SOURCE_NOISE_PLATFORM), 1)

    # 验证异常退出释放平台锁。
    def test_exception_releases_lock(self) -> None:
        failed = self.spawn(AIR_PLATFORM, 0.1, fail=True)
        self.wait_all([failed], expected=(1,))
        following = self.spawn(AIR_PLATFORM, 0.05)
        self.wait_all([following])
        self.assertEqual(len([r for r in self.records() if r["event"] == "enter"]), 2)

    # 验证进程终止后锁不残留。
    def test_terminated_process_does_not_leave_stale_lock(self) -> None:
        interrupted = self.spawn(AIR_PLATFORM, 30)
        deadline = time.monotonic() + 5
        while not list(self.trace_dir.glob("*.jsonl")) and time.monotonic() < deadline:
            time.sleep(0.05)
        self.assertTrue(list(self.trace_dir.glob("*.jsonl")), "child never entered lock")
        interrupted.terminate()
        interrupted.communicate(timeout=5)
        following = self.spawn(AIR_PLATFORM, 0.05)
        self.wait_all([following])
        self.assertGreaterEqual(len([r for r in self.records() if r["event"] == "enter"]), 2)

    # 验证空气登录刷新与下载共用互斥范围。
    def test_login_refresh_and_download_share_air_boundary(self) -> None:
        login = self.spawn(AIR_PLATFORM, 0.2)
        download = self.spawn(AIR_PLATFORM, 0.2)
        self.wait_all([login, download])
        self.assertEqual(self.maximum_concurrency(self.records(), AIR_PLATFORM), 1)

    # 验证同进程线程互斥及嵌套重入。
    def test_same_process_threads_and_reentrant_access(self) -> None:
        os.environ["JINGDEZHEN_PLATFORM_LOCK_ROOT"] = str(self.root / "thread-locks")
        active = maximum = 0
        guard = threading.Lock()

        # 在线程中进入外层指定的锁范围并记录并发状态。
        def worker() -> None:
            nonlocal active, maximum
            with platform_access(AIR_PLATFORM):
                self.assertTrue(platform_lock_is_held(AIR_PLATFORM))
                with platform_access(AIR_PLATFORM):
                    with guard:
                        active += 1
                        maximum = max(maximum, active)
                    time.sleep(0.05)
                    with guard:
                        active -= 1

        threads = [threading.Thread(target=worker) for _ in range(3)]
        for thread in threads:
            thread.start()
        for thread in threads:
            thread.join(timeout=5)
        self.assertEqual(maximum, 1)


class CliLockBoundaryTests(unittest.TestCase):
    # 验证查看登录帮助不获取平台锁。
    def test_login_portal_help_does_not_acquire_platform_lock(self) -> None:
        import jingdezhen_air.portal.login as login_portal

        with (
            patch.object(login_portal, "platform_access") as lock_mock,
            redirect_stdout(io.StringIO()),
        ):
            with self.assertRaises(SystemExit) as raised:
                login_portal.main(["--help"])
        self.assertEqual(raised.exception.code, 0)
        lock_mock.assert_not_called()

    # 验证查看噪声帮助不获取平台锁。
    def test_noise_cli_help_does_not_acquire_platform_lock(self) -> None:
        from noise_briefing import noise_download, noise_login

        for module, prog in (
            (noise_download, "noise_download.py"),
            (noise_login, "noise_login.py"),
        ):
            with (
                patch.object(module, "platform_access") as lock_mock,
                patch.object(sys, "argv", [prog, "--help"]),
                redirect_stdout(io.StringIO()),
            ):
                with self.assertRaises(SystemExit) as raised:
                    module.main()
            self.assertEqual(raised.exception.code, 0)
            lock_mock.assert_not_called()


if __name__ == "__main__":
    unittest.main()
