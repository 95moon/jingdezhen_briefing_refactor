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


AIR_PLATFORM = "air"
PROVINCIAL_NOISE_PLATFORM = "provincial_noise"
SOURCE_NOISE_PLATFORM = "source_noise"

_PLATFORM_LABELS = {
    AIR_PLATFORM: "空气平台",
    PROVINCIAL_NOISE_PLATFORM: "省噪声平台",
    SOURCE_NOISE_PLATFORM: "声源平台",
}
_PROJECT = Path(__file__).resolve().parent
_DEFAULT_LOCK_ROOT = _PROJECT / "private" / "platform_access_locks"
_LOCAL_LOCKS = {name: threading.RLock() for name in _PLATFORM_LABELS}
_THREAD_STATE = threading.local()
_Result = TypeVar("_Result")


class PlatformAccessTimeout(TimeoutError):
    """Raised when another process keeps a platform busy beyond the limit."""


def _lock_root() -> Path:
    override = os.environ.get("JINGDEZHEN_PLATFORM_LOCK_ROOT", "").strip()
    return Path(override).resolve() if override else _DEFAULT_LOCK_ROOT


def _try_lock(handle) -> bool:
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
    handle.seek(0)
    if os.name == "nt":
        import msvcrt

        msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        return

    import fcntl

    fcntl.flock(handle.fileno(), fcntl.LOCK_UN)


def _depths() -> dict[str, int]:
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
    """Open the platform lock file and wait until the OS lock is acquired."""
    root = _lock_root()
    root.mkdir(parents=True, exist_ok=True)
    lock_path = root / f"{platform}.lock"
    handle = lock_path.open("a+b")
    # msvcrt.locking 要求锁文件至少有 1 字节可锁。
    if handle.tell() == 0:
        handle.write(b"0")
        handle.flush()

    started = time.monotonic()
    waiting_announced = False
    try:
        while not _try_lock(handle):
            elapsed = time.monotonic() - started
            if not waiting_announced and elapsed >= 0.5:
                print(f"[{label}] 等待其他平台任务完成……", flush=True)
                waiting_announced = True
            if elapsed >= timeout_seconds:
                raise PlatformAccessTimeout(
                    f"[{label}] 等待访问权超过{timeout_seconds:g}秒。"
                )
            time.sleep(poll_seconds)
        return handle
    except BaseException:
        handle.close()
        raise


@contextmanager
def platform_access(
    platform: str,
    *,
    timeout_seconds: float = 900.0,
    poll_seconds: float = 0.1,
) -> Iterator[None]:
    """Serialize real access to one platform across threads and Python processes.

    The lock file is only the stable identity of an operating-system lock.  Its
    continued existence does not mean the platform is busy; Windows/POSIX
    releases the actual lock automatically when a process exits.
    """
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
    """Return whether the current thread is inside the named platform section."""

    return bool(_depths().get(platform, 0))


def platform_locked(platform: str) -> Callable[[Callable[..., _Result]], Callable[..., _Result]]:
    """Decorate one complete browser/login operation with a platform mutex."""

    def decorate(function: Callable[..., _Result]) -> Callable[..., _Result]:
        @wraps(function)
        def wrapped(*args, **kwargs):
            with platform_access(platform):
                return function(*args, **kwargs)

        return wrapped

    return decorate
