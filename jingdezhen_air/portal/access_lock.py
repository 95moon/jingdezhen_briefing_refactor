# 导读：三大外部业务平台的轻量跨进程与同线程可重入互斥锁，防止并发访问相互挤掉登录会话。
"""Lightweight cross-process mutexes for the three external business platforms."""

from __future__ import annotations

import os
import threading
import time
from contextlib import contextmanager
from functools import wraps
from pathlib import Path
from typing import Callable, Iterator, TypeVar

from jingdezhen_air.config.paths import PROJECT_ROOT


AIR_PLATFORM = "air"
PROVINCIAL_NOISE_PLATFORM = "provincial_noise"
SOURCE_NOISE_PLATFORM = "source_noise"

_PLATFORM_LABELS = {
    AIR_PLATFORM: "空气平台",
    PROVINCIAL_NOISE_PLATFORM: "省噪声平台",
    SOURCE_NOISE_PLATFORM: "声源平台",
}
_PROJECT = PROJECT_ROOT
_DEFAULT_LOCK_ROOT = _PROJECT / "private" / "platform_access_locks"
_LOCAL_LOCKS = {name: threading.RLock() for name in _PLATFORM_LABELS}
_THREAD_STATE = threading.local()
_Result = TypeVar("_Result")


class PlatformAccessTimeout(TimeoutError):
    """Raised when another process keeps a platform busy beyond the limit."""


# ── 锁文件位置、占用深度和取得释放 ──
def _lock_root() -> Path:
    """根据环境设置或默认位置选择锁目录。"""
    override = os.environ.get("JINGDEZHEN_PLATFORM_LOCK_ROOT", "").strip()
    return Path(override).resolve() if override else _DEFAULT_LOCK_ROOT


def _try_lock(handle) -> bool:
    """按操作系统尝试非阻塞文件锁。"""
    handle.seek(0)
    if os.name == "nt":
        import msvcrt

        try:
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            return True
        except OSError:
            return False

    import fcntl

    try:
        fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        return True
    except BlockingIOError:
        return False


def _unlock(handle) -> None:
    """释放当前系统使用的文件锁。"""
    handle.seek(0)
    if os.name == "nt":
        import msvcrt

        msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        return

    import fcntl

    fcntl.flock(handle.fileno(), fcntl.LOCK_UN)


def _depths() -> dict[str, int]:
    """取得本线程各平台的重入次数。"""
    depths = getattr(_THREAD_STATE, "depths", None)
    if depths is None:
        depths = {}
        _THREAD_STATE.depths = depths
    return depths


def _acquire_file_lock(
    platform: str,
    *,
    label: str,
    timeout_seconds: float,
    poll_seconds: float,
):
    """打开平台锁文件并限时等待加锁成功。"""
    lock_dir = _lock_root()
    lock_dir.mkdir(parents=True, exist_ok=True)
    lock_path = lock_dir / f"{platform}.lock"
    lock_file = lock_path.open("a+b")
    # msvcrt.locking 要求锁文件至少有 1 字节可锁。
    if lock_file.tell() == 0:
        lock_file.write(b"0")
        lock_file.flush()

    started = time.monotonic()
    waiting_announced = False
    try:
        while not _try_lock(lock_file):
            wait_seconds = time.monotonic() - started
            if not waiting_announced and wait_seconds >= 0.5:
                print(f"[{label}] 等待其他平台任务完成……", flush=True)
                waiting_announced = True
            if wait_seconds >= timeout_seconds:
                raise PlatformAccessTimeout(
                    f"[{label}] 等待访问权超过{timeout_seconds:g}秒。"
                )
            time.sleep(poll_seconds)
        return lock_file
    except BaseException:
        lock_file.close()
        raise


# ── 上下文管理、持有状态与装饰器。保留原嵌套层级及异常释放 ──
@contextmanager
def platform_access(
    platform: str,
    *,
    timeout_seconds: float = 900.0,
    poll_seconds: float = 0.1,
) -> Iterator[None]:
    """按平台串行访问，同一线程嵌套进入时复用外层锁。"""
    if platform not in _PLATFORM_LABELS:
        raise ValueError(f"未知平台锁：{platform}")
    if timeout_seconds <= 0:
        raise ValueError("平台锁等待时间必须大于0。")

    label = _PLATFORM_LABELS[platform]
    with _LOCAL_LOCKS[platform]:
        depths = _depths()
        # 同线程重入直接递增深度，避免重复申请文件锁造成自锁。
        if depths.get(platform, 0):
            depths[platform] += 1
            try:
                yield
            finally:
                depths[platform] -= 1
            return

        handle = _acquire_file_lock(
            platform,
            label=label,
            timeout_seconds=timeout_seconds,
            poll_seconds=poll_seconds,
        )
        print(f"[{label}] 已获得访问权", flush=True)
        depths[platform] = 1
        try:
            yield
        finally:
            depths.pop(platform, None)
            try:
                _unlock(handle)
                print(f"[{label}] 平台操作完成，已释放", flush=True)
            finally:
                handle.close()


def platform_lock_is_held(platform: str) -> bool:
    """检查当前线程是否已持有指定平台锁。"""

    return bool(_depths().get(platform, 0))


def platform_locked(platform: str) -> Callable[[Callable[..., _Result]], Callable[..., _Result]]:
    """为指定平台创建加锁装饰器。"""

    def decorate(function: Callable[..., _Result]) -> Callable[..., _Result]:
        """应用装饰器时接收业务函数，返回保留平台和原函数的包装函数。"""
        @wraps(function)
        def wrapped(*args, **kwargs):
            """调用被装饰函数时才进入平台锁，转交参数并返回原函数的结果。"""
            with platform_access(platform):
                return function(*args, **kwargs)

        return wrapped

    return decorate
