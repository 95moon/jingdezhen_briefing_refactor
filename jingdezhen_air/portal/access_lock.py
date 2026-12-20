# 导读：三大外部业务平台的轻量跨进程与同线程可重入互斥锁，防止并发访问相互挤掉登录会话。
"""三大外部业务平台的轻量互斥锁：同平台跨进程串行、同线程可重入，避免并发访问互相挤掉登录会话。

日图和周图可能同时访问空气平台。只有取得同一平台访问权的任务才能开始操作，退出时释放访问权。不同平台各用一把锁。

功能区目录（与下方 # ── 1/2 ～ 2/2 ── 一一对应）：
- 1/2 锁文件与重入助手区：内部使用，负责锁文件路径、加锁/解锁、记录重入深度
- 2/2 对外加锁入口区：platform_access()（with 语句上下文锁）、platform_lock_is_held()、
      platform_locked()（装饰器锁）
"""

from __future__ import annotations

# 标准库
import os
import threading
import time
from contextlib import contextmanager
from functools import wraps
from pathlib import Path
from collections.abc import Generator
from typing import Callable, TypeVar

# config/paths.py 让多个任务找到同一份台账和缓存。
from jingdezhen_air.config.paths import PROJECT_ROOT

AIR_PLATFORM = "air"  # 空气水质平台
PROVINCIAL_NOISE_PLATFORM = "provincial_noise"  # 省噪声平台
SOURCE_NOISE_PLATFORM = "source_noise"  # 声源平台

# 平台代号到中文提示名的映射，用于打印“已获得访问权/已释放”等提示
_PLATFORM_LABELS = {
    AIR_PLATFORM: "空气平台", PROVINCIAL_NOISE_PLATFORM: "省噪声平台", SOURCE_NOISE_PLATFORM: "声源平台"}
_PROJECT = PROJECT_ROOT  # 仓库根目录
_DEFAULT_LOCK_ROOT = _PROJECT / "private" / "platform_access_locks"  # 默认锁文件目录 private/platform_access_locks
_LOCAL_LOCKS = {name: threading.RLock() for name in _PLATFORM_LABELS}  # 进程内每平台一把可重入线程锁
_THREAD_STATE = threading.local()  # 按线程保存各平台已持有锁的次数
_Result = TypeVar("_Result")  # 供 platform_locked 装饰器保留被装饰函数的返回类型


class PlatformAccessTimeout(TimeoutError):
    """等待其他进程释放同一平台锁超过 timeout_seconds 时抛出；调用方可据此提示“平台忙”并重试。"""


# ── 1/2 锁文件与重入助手区（锁路径、加解锁与重入深度） ──
def _lock_root() -> Path:
    """供 _acquire_file_lock() 调用：读取环境变量 JINGDEZHEN_PLATFORM_LOCK_ROOT 覆盖锁目录，未设置时用默认目录。

    参数与返回：
    - 不接收参数；返回锁目录的绝对 Path（默认位于项目根目录的 private/platform_access_locks）。

    返回示例：
        设置 JINGDEZHEN_PLATFORM_LOCK_ROOT=D:/temp_locks 时返回 Path("D:/temp_locks")；
        未设置时返回 _DEFAULT_LOCK_ROOT。
    """
    override = os.environ.get("JINGDEZHEN_PLATFORM_LOCK_ROOT", "").strip()  # 统一变量名，便于测试临时改锁目录
    return Path(override).resolve() if override else _DEFAULT_LOCK_ROOT


def _try_lock(handle) -> bool:
    """在已打开的锁文件上尝试加一次非阻塞排他锁，成功返回 True，正被其他进程占用返回 False。

    参数说明：
    - handle：_acquire_file_lock() 打开的锁文件对象（.lock 文件，已写入 1 个占位字节）。

    说明：
    - Windows 用 msvcrt.locking 锁第 1 个字节，Linux/macOS 用 fcntl.flock 锁整个文件。
    """

    # Windows 的 msvcrt 按当前文件位置加锁，先回到文件开头才能锁第 1 字节
    handle.seek(0)
    if os.name == "nt":
        import msvcrt
        try:
            # LK_NBLCK 非阻塞：被占用时立即抛 OSError，不卡住调用线程
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            return True
        except OSError:
            return False
    import fcntl
    try:
        # LOCK_EX 排他 + LOCK_NB 非阻塞；被占用时抛 BlockingIOError
        fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        return True
    except BlockingIOError:
        return False


def _unlock(handle) -> None:
    """释放 _try_lock() 给锁文件加上的排他锁（按当前操作系统调用对应解锁接口）。

    参数说明：
    - handle：仍处于打开状态的锁文件对象；解锁后由调用方负责 close。
    """
    handle.seek(0)  # 与加锁时一致，回到第 1 字节位置再解锁
    if os.name == "nt":
        import msvcrt
        msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        return
    import fcntl
    fcntl.flock(handle.fileno(), fcntl.LOCK_UN)


def _depths() -> dict[str, int]:
    """取得当前线程各平台的重入次数字典（线程本地变量，首次访问时初始化为空字典）。

    返回示例：
        首次进入时返回 {}；进入一次 air 平台锁后返回 {"air": 1}。
    """
    depths = getattr(_THREAD_STATE, "depths", None)
    if depths is None:
        depths = {}
        _THREAD_STATE.depths = depths
    return depths


def _acquire_file_lock(platform: str, *, label: str, timeout_seconds: float, poll_seconds: float):
    """供 platform_access() 调用：打开 private/platform_access_locks 下的平台锁文件，轮询加锁直到成功或超时。

    参数说明：
    - platform：平台代号（如 "air"），决定锁文件名 air.lock。
    - label：中文平台名（如 "空气平台"），只用于打印等待和超时提示。
    - timeout_seconds：最长等待秒数，超过即抛 PlatformAccessTimeout。
    - poll_seconds：每轮重试间隔秒数。

    返回：已成功加锁、仍处于打开状态的锁文件对象，由调用方在释放时关闭。
    """

    # ── 1/3 定位并打开锁文件；空文件先写 1 个字节，满足 Windows 按字节加锁的要求 ──
    lock_dir = _lock_root()
    lock_dir.mkdir(parents=True, exist_ok=True)
    lock_path = lock_dir / f"{platform}.lock"
    lock_file = lock_path.open("a+b")
    # msvcrt.locking 要求锁文件至少有 1 字节可锁。
    if lock_file.tell() == 0:
        lock_file.write(b"0")
        lock_file.flush()

    # ── 2/3 轮询尝试加锁：等待超过 0.5 秒只提示一次，防止长时间等待时完全没反馈 ──
    started = time.monotonic()
    waiting_announced = False  # 是否已打印“等待其他平台任务完成”提示，避免每轮重复刷屏
    try:
        while not _try_lock(lock_file):
            wait_seconds = time.monotonic() - started
            # 等满 0.5 秒仍未拿到锁才提示，短暂竞争不打扰用户
            if not waiting_announced and wait_seconds >= 0.5:
                print(f"[{label}] 等待其他平台任务完成……", flush=True)
                waiting_announced = True
            # 超过最长等待时间则放弃并抛出专用超时异常
            if wait_seconds >= timeout_seconds:
                raise PlatformAccessTimeout(f"[{label}] 等待访问权超过{timeout_seconds:g}秒。")
            time.sleep(poll_seconds)

        # ── 3/3 加锁成功，把已上锁的文件句柄交给 platform_access() 持有 ──
        return lock_file
    except BaseException:
        # 包括超时、Ctrl+C 等任何中断，先关闭文件句柄再原样抛出，避免句柄泄漏
        lock_file.close()
        raise


# ── 2/2 对外加锁入口区（platform_access、状态查询与装饰器） ──
@contextmanager
def platform_access(
    platform: str, *, timeout_seconds: float = 900.0, poll_seconds: float = 0.1) -> Generator[None, None, None]:
    """上下文管理器：在 with 块内独占指定平台的跨进程访问权，同一线程嵌套进入时只递增重入次数。

    参数说明：
    - platform：平台代号，只能是 "air" / "provincial_noise" / "source_noise" 之一。
    - timeout_seconds：等待其他进程释放锁的最长秒数，默认 900 秒（15 分钟）。
    - poll_seconds：轮询重试间隔，默认 0.1 秒。

    使用示例：
        with platform_access(AIR_PLATFORM):
            page.click("查询")  # 同一时刻只有一个进程在操作空气平台，避免挤掉登录会话
    """

    # ── 1/4 校验平台代号和超时参数，参数不合法立即抛 ValueError ──
    if platform not in _PLATFORM_LABELS:
        raise ValueError(f"未知平台锁：{platform}")
    if timeout_seconds <= 0:
        raise ValueError("平台锁等待时间必须大于0。")
    label = _PLATFORM_LABELS[platform]
    with _LOCAL_LOCKS[platform]:
        depths = _depths()

        # ── 2/4 同线程重入：已持有该平台文件锁时只把深度 +1，退出时 -1，不再重复抢文件锁 ──
        # 同线程重入直接递增深度，避免重复申请文件锁造成自锁。
        if depths.get(platform, 0):
            depths[platform] += 1
            try:
                yield
            finally:
                depths[platform] -= 1
            return

        # ── 3/4 本线程首次进入：取得跨进程文件锁，并记录已持有 1 层 ──
        handle = _acquire_file_lock(
            platform, label=label, timeout_seconds=timeout_seconds, poll_seconds=poll_seconds)
        print(f"[{label}] 已获得访问权", flush=True)
        depths[platform] = 1
        try:
            yield

        # ── 4/4 无论 with 块正常结束还是抛异常，都清掉重入标记、解锁并关闭锁文件 ──
        finally:
            depths.pop(platform, None)
            try:
                _unlock(handle)
                print(f"[{label}] 平台操作完成，已释放", flush=True)
            finally:
                handle.close()


def platform_lock_is_held(platform: str) -> bool:
    """检查当前线程是否已持有指定平台锁（重入深度大于 0），供调试或避免重复加锁判断。

    参数说明：
    - platform：平台代号（如 "air"）。

    返回示例：
        在 platform_access("air") 的 with 块内调用返回 True；块外返回 False。
    """
    return bool(_depths().get(platform, 0))


def platform_locked(platform: str) -> Callable[[Callable[..., _Result]], Callable[..., _Result]]:
    """让访问同一平台的任务排队。定义函数时只记住平台名，实际调用下载函数时才申请锁。

    读 @platform_locked(AIR_PLATFORM) 时，先把平台名代入 platform_locked() 得到 decorate。decorate 接收原函数，返回 wrapped。调用 wrapped 时才进入 with platform_access(platform)。

    参数说明：
    - platform：平台代号（如 AIR_PLATFORM），每次调用被装饰函数时都按该平台加锁。

    使用示例：
        @platform_locked(AIR_PLATFORM)
        def download_daily_report(start_date, end_date):
            return read_report(start_date, end_date)  # 函数执行期间持有空气平台锁

    装饰器本身不改变原函数参数，调用时原样转发并返回原函数结果。
    """

    def decorate(function: Callable[..., _Result]) -> Callable[..., _Result]:
        """接收业务函数，用 @wraps 保留原函数元信息后返回带平台锁的包装函数。"""
        @wraps(function)
        def wrapped(*args, **kwargs):
            """调用被装饰函数时才进入平台锁，转交全部参数并返回原函数结果。"""
            with platform_access(platform):
                return function(*args, **kwargs)
        return wrapped
    return decorate
