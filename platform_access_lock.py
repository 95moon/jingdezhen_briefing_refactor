"""Lightweight cross-process mutexes for the three external business platforms.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块提供"平台访问互斥锁"，保证同一时刻只有一个任务在操作某个外部业务平台，
避免并发运行（多进程/多线程）时互相干扰（比如两个任务同时登录同一平台会冲突）。

支持的三个平台：空气平台(air)、省噪声平台、声源平台。

【锁的层次】
  1. 线程级锁：threading.RLock —— 同进程内多线程串行；
  2. 进程级锁：文件锁(Windows 用 msvcrt，Linux 用 fcntl) —— 跨进程串行。

【关键 API】
  platform_access(platform)  上下文管理器：进入即加锁，退出即解锁
  platform_locked(platform)  装饰器：给"一次完整的浏览器/登录操作"整体加锁
  platform_lock_is_held()    判断当前线程是否已持有某平台锁（避免重复加锁死锁）
============================================================================
"""

from __future__ import annotations

import os
import threading
import time
from contextlib import contextmanager
from functools import wraps
from pathlib import Path
from typing import Callable, Iterator, TypeVar


AIR_PLATFORM = "air"                             # 空气平台标识（generate_daily_charts 用它加锁）
PROVINCIAL_NOISE_PLATFORM = "provincial_noise"   # 省噪声平台标识
SOURCE_NOISE_PLATFORM = "source_noise"           # 声源平台标识

_PLATFORM_LABELS = {
    AIR_PLATFORM: "空气平台",
    PROVINCIAL_NOISE_PLATFORM: "省噪声平台",
    SOURCE_NOISE_PLATFORM: "声源平台",
}
_PROJECT = Path(__file__).resolve().parent
_DEFAULT_LOCK_ROOT = _PROJECT / "private" / "platform_access_locks"   # 锁文件默认存放目录
_LOCAL_LOCKS = {name: threading.RLock() for name in _PLATFORM_LABELS} # 每个平台一把线程锁
_THREAD_STATE = threading.local()   # 线程本地存储：记录当前线程持有的锁深度（支持重入）
_Result = TypeVar("_Result")        # 泛型类型变量，用于装饰器保持被装饰函数的返回类型


# [BEGINNER-GUIDE] 类 PlatformAccessTimeout
# 作用：平台访问超时异常，继承 TimeoutError。当另一个进程长时间占用平台超过限制时抛出。
class PlatformAccessTimeout(TimeoutError):
    """Raised when another process keeps a platform busy beyond the limit."""


# [BEGINNER-GUIDE] 函数 _lock_root()
# 作用：返回锁文件存放目录——优先用环境变量 JINGDEZHEN_PLATFORM_LOCK_ROOT 指定的目录，
#       否则用默认目录 private/platform_access_locks。
# 返回结果：锁根目录路径（Path）。
def _lock_root() -> Path:
    override = os.environ.get("JINGDEZHEN_PLATFORM_LOCK_ROOT", "").strip()
    return Path(override).resolve() if override else _DEFAULT_LOCK_ROOT


# [BEGINNER-GUIDE] 函数 _try_lock()
# 作用：尝试对已打开的文件句柄加"非阻塞"排它锁。成功返回 True，已被占用返回 False。
#       跨平台：Windows 用 msvcrt.locking，Linux/macOS 用 fcntl.flock（都在用到时才 import）。
# 输入：handle 一个已打开的二进制文件对象。
# 返回结果：bool（是否成功拿到锁）。
def _try_lock(handle) -> bool:
    handle.seek(0)   # 先回到文件开头（锁针对文件首字节）
    if os.name == "nt":   # Windows
        import msvcrt

        try:
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)   # 非阻塞锁定 1 字节
            return True
        except OSError:
            return False

    import fcntl   # POSIX（Linux/macOS）

    try:
        fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        return True
    except BlockingIOError:
        return False


# [BEGINNER-GUIDE] 函数 _unlock()
# 作用：释放文件句柄上的锁（_try_lock 的反操作）。
# 输入：handle 已加锁的文件对象。
# 返回结果：无。
def _unlock(handle) -> None:
    handle.seek(0)
    if os.name == "nt":
        import msvcrt

        msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        return

    import fcntl

    fcntl.flock(handle.fileno(), fcntl.LOCK_UN)


# [BEGINNER-GUIDE] 函数 _depths()
# 作用：取当前线程的"锁深度"字典（threading.local 存储，线程隔离）。
#       记录每个平台被当前线程嵌套加锁了几层，用于支持同一线程内的重入。
# 返回结果：dict[平台, 深度]。
def _depths() -> dict[str, int]:
    depths = getattr(_THREAD_STATE, "depths", None)
    if depths is None:
        depths = {}
        _THREAD_STATE.depths = depths
    return depths


# [BEGINNER-GUIDE] 函数 platform_access()
# 作用：跨线程+跨进程的"平台访问互斥"上下文管理器。用 with platform_access("air"): 包裹
#       一段平台操作，保证同一时刻只有一个进程在操作该平台。
# 输入：platform 平台名；timeout_seconds 最长等待秒数(默认900)；poll_seconds 轮询间隔(默认0.1)。
# 返回结果：无（作为上下文管理器 yield，退出时自动释放锁）。
# 关键点：锁文件只是操作系统锁的"稳定身份标识"；文件存在不代表平台忙——
#         进程退出时 OS 会自动释放锁，所以锁文件残留不会造成永久死锁。
@contextmanager
def platform_access(
    platform: str,                      # 平台名（air / provincial_noise / source_noise）。
    *,
    timeout_seconds: float = 900.0,     # 等待锁的最长秒数，超过则抛 PlatformAccessTimeout。
    poll_seconds: float = 0.1,          # 未拿到锁时轮询重试的间隔秒数。
) -> Iterator[None]:
    """Serialize real access to one platform across threads and Python processes.

    The lock file is only the stable identity of an operating-system lock.  Its
    continued existence does not mean the platform is busy; Windows/POSIX
    releases the actual lock automatically when a process exits.
    """

    # 步骤1：校验平台名合法、等待时间 > 0。
    if platform not in _PLATFORM_LABELS:
        raise ValueError(f"未知平台锁：{platform}")
    if timeout_seconds <= 0:
        raise ValueError("平台锁等待时间必须大于0。")

    label = _PLATFORM_LABELS[platform]
    local_lock = _LOCAL_LOCKS[platform]
    # 步骤2：先拿"线程级锁"，保证同进程内多线程串行。
    with local_lock:
        depths = _depths()
        # 步骤3：若当前线程已持有该平台锁（depth>0），说明是嵌套重入——直接深度+1，
        #       不再重复拿进程锁（避免死锁），yield 后深度-1。
        if depths.get(platform, 0):
            depths[platform] += 1
            try:
                yield
            finally:
                depths[platform] -= 1
            return

        # 步骤4：准备进程级锁文件（确保目录存在、文件有内容）。
        root = _lock_root()
        root.mkdir(parents=True, exist_ok=True)
        lock_path = root / f"{platform}.lock"
        handle = lock_path.open("a+b")
        if handle.tell() == 0:
            handle.write(b"0")
            handle.flush()

        started = time.monotonic()
        waiting_announced = False
        acquired = False
        try:
            # 步骤5：循环尝试拿进程锁；拿不到就等待并计时，超时抛 PlatformAccessTimeout。
            while not acquired:
                acquired = _try_lock(handle)
                if acquired:
                    break
                elapsed = time.monotonic() - started
                if not waiting_announced and elapsed >= 0.5:
                    print(f"[{label}] 等待其他平台任务完成……", flush=True)
                    waiting_announced = True
                if elapsed >= timeout_seconds:
                    raise PlatformAccessTimeout(
                        f"[{label}] 等待访问权超过{timeout_seconds:g}秒。"
                    )
                time.sleep(poll_seconds)

            # 步骤6：拿到锁，标记深度=1，执行用户代码（yield），结束后清除深度。
            print(f"[{label}] 已获得访问权", flush=True)
            depths[platform] = 1
            try:
                yield
            finally:
                depths.pop(platform, None)
        finally:
            # 步骤7：无论成功失败，释放进程锁并关闭文件句柄。
            try:
                if acquired:
                    _unlock(handle)
                    print(f"[{label}] 平台操作完成，已释放", flush=True)
            finally:
                handle.close()


# [BEGINNER-GUIDE] 函数 platform_lock_is_held()
# 作用：判断当前线程是否正处于某个平台的访问区间内（即已持有该平台锁）。
# 谁调用：需要避免在同一线程里重复加锁的调用方（检测是否已锁）。
# 输入：platform 平台名。
# 返回结果：bool。
def platform_lock_is_held(platform: str) -> bool:
    """Return whether the current thread is inside the named platform section."""

    return bool(_depths().get(platform, 0))


# [BEGINNER-GUIDE] 函数 platform_locked()
# 作用：装饰器工厂——给某个函数"整段加平台锁"。用法：
#           @platform_locked(AIR_PLATFORM)
#           def download_text_report(...): ...
#       等价于每次调用该函数时自动套一层 platform_access 锁。
# 谁调用：generate_daily_charts.py 里对 download_text_report 加锁。
# 输入：platform 平台名。
# 返回结果：装饰器函数 decorate。
def platform_locked(platform: str) -> Callable[[Callable[..., _Result]], Callable[..., _Result]]:
    """Decorate one complete browser/login operation with a platform mutex."""

    # 内部工具 decorate()：接收被装饰函数，返回包了一层锁的新函数 wrapped。
    def decorate(function: Callable[..., _Result]) -> Callable[..., _Result]:
        # 内部工具 wrapped()：实际被调用的函数——先进入 platform_access 锁，再执行原函数。
        @wraps(function)
        def wrapped(*args, **kwargs):
            with platform_access(platform):
                return function(*args, **kwargs)

        return wrapped

    return decorate
