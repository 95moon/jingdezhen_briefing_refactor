from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

from platform_access_lock import (
    AIR_PLATFORM,
    PROVINCIAL_NOISE_PLATFORM,
    SOURCE_NOISE_PLATFORM,
    platform_access,
    platform_lock_is_held,
)


CHILD_CODE = r"""
import json, os, sys, time
from pathlib import Path
from platform_access_lock import platform_access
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


# [BEGINNER-GUIDE] 类 PlatformAccessLockTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class PlatformAccessLockTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 setUp()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、mkdir()、copy()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.trace_dir = self.root / "traces"
        self.trace_dir.mkdir()
        self.environment = os.environ.copy()
        self.environment["JINGDEZHEN_PLATFORM_LOCK_ROOT"] = str(self.root / "locks")

    # [BEGINNER-GUIDE] 函数 tearDown()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 cleanup()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def tearDown(self) -> None:
        self.temp.cleanup()

    # [BEGINNER-GUIDE] 函数 spawn()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 Popen()、resolve()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：Popen() 的结果。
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

    # [BEGINNER-GUIDE] 函数 records()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 loads()、glob()、splitlines()、read_text()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：计算结果。
    def records(self) -> list[dict]:
        return [
            json.loads(line)
            for path in self.trace_dir.glob("*.jsonl")
            for line in path.read_text(encoding="utf-8").splitlines()
        ]

    # [BEGINNER-GUIDE] 函数 maximum_concurrency()
    # 返回结果：可能返回：变量 maximum。
    @staticmethod
    def maximum_concurrency(records: list[dict], platform: str | None = None) -> int:
        events = [item for item in records if platform is None or item["platform"] == platform]
        active = maximum = 0
        for item in sorted(events, key=lambda value: (value["at"], value["event"] == "enter")):
            active += 1 if item["event"] == "enter" else -1
            maximum = max(maximum, active)
        return maximum

    # [BEGINNER-GUIDE] 函数 wait_all()
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertTrue()、communicate()、append()、all()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def wait_all(self, processes, expected=(0,)) -> None:
        codes = []
        for process in processes:
            process.communicate(timeout=15)
            codes.append(process.returncode)
        self.assertTrue(all(code in expected for code in codes), codes)

    # [BEGINNER-GUIDE] 函数 test_two_and_three_air_processes_are_serial()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 wait_all()、assertEqual()、spawn()、maximum_concurrency()、records()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_two_and_three_air_processes_are_serial(self) -> None:
        processes = [self.spawn(AIR_PLATFORM) for _ in range(3)]
        self.wait_all(processes)
        self.assertEqual(self.maximum_concurrency(self.records(), AIR_PLATFORM), 1)

    # [BEGINNER-GUIDE] 函数 test_three_platforms_can_overlap()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 wait_all()、records()、assertEqual()、assertGreaterEqual()、spawn()、maximum_concurrency()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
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

    # [BEGINNER-GUIDE] 函数 test_noise_and_source_processes_are_each_serial()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 wait_all()、records()、assertEqual()、spawn()、maximum_concurrency()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noise_and_source_processes_are_each_serial(self) -> None:
        processes = [self.spawn(PROVINCIAL_NOISE_PLATFORM) for _ in range(2)]
        processes += [self.spawn(SOURCE_NOISE_PLATFORM) for _ in range(2)]
        self.wait_all(processes)
        records = self.records()
        self.assertEqual(self.maximum_concurrency(records, PROVINCIAL_NOISE_PLATFORM), 1)
        self.assertEqual(self.maximum_concurrency(records, SOURCE_NOISE_PLATFORM), 1)

    # [BEGINNER-GUIDE] 函数 test_exception_releases_lock()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 spawn()、wait_all()、assertEqual()、records()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_exception_releases_lock(self) -> None:
        failed = self.spawn(AIR_PLATFORM, 0.1, fail=True)
        self.wait_all([failed], expected=(1,))
        following = self.spawn(AIR_PLATFORM, 0.05)
        self.wait_all([following])
        self.assertEqual(len([r for r in self.records() if r["event"] == "enter"]), 2)

    # [BEGINNER-GUIDE] 函数 test_terminated_process_does_not_leave_stale_lock()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 spawn()、assertTrue()、terminate()、communicate()、wait_all()、assertGreaterEqual()、monotonic()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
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

    # [BEGINNER-GUIDE] 函数 test_login_refresh_and_download_share_air_boundary()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 spawn()、wait_all()、assertEqual()、maximum_concurrency()、records()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_login_refresh_and_download_share_air_boundary(self) -> None:
        login = self.spawn(AIR_PLATFORM, 0.2)
        download = self.spawn(AIR_PLATFORM, 0.2)
        self.wait_all([login, download])
        self.assertEqual(self.maximum_concurrency(self.records(), AIR_PLATFORM), 1)

    # [BEGINNER-GUIDE] 函数 test_same_process_threads_and_reentrant_access()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 Lock()、assertEqual()、Thread()、start()、join()、platform_access()、assertTrue()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_same_process_threads_and_reentrant_access(self) -> None:
        os.environ["JINGDEZHEN_PLATFORM_LOCK_ROOT"] = str(self.root / "thread-locks")
        active = maximum = 0
        guard = threading.Lock()

        # [BEGINNER-GUIDE] 函数 worker()
        # 内部流程：主要使用 platform_access()、assertTrue()、platform_lock_is_held()、sleep()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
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


if __name__ == "__main__":
    unittest.main()
