# 导读：本地台账的原子写入及跨进程写锁。
"""为台账写入提供同目录临时替换和跨进程互斥。

写锁让同一时间只有一个任务更新台账。临时文件写完后再替换正式文件，避免其他任务读到只写了一半的内容。
"""

from __future__ import annotations

# 标准库
import errno
import json
import os
import time
from contextlib import contextmanager
from pathlib import Path
from tempfile import NamedTemporaryFile
from collections.abc import Generator


def write_json_atomically(path: Path, payload: dict[str, object] | list[dict[str, object]]) -> None:
    """先完整写入同目录临时文件，再一次性替换正式 JSON 文件，防止中途报错或断电写坏台账。

    参数说明：
    - path：目标正式 JSON 文件路径（如 D:\\...\\county_daily_ledger.json）。
    - payload：要写入的数据，支持字典或“字典组成的列表”。

    临时文件示例：
        同目录下先生成 county_daily_ledger.json.xxxx.tmp，写完再替换正式文件，最后清理残留。
    """

    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None  # 提前占位，防止创建临时文件前就报错导致 finally 找不到变量
    try:

        # ── 1/2 写入同目录临时文件（确保与正式文件在同一磁盘分区，后续替换才能一步完成） ──
        with NamedTemporaryFile(
            mode="w", encoding="utf-8", dir=path.parent,
            prefix=f"{path.name}.", suffix=".tmp", delete=False,
        ) as stream:
            temporary = Path(stream.name)
            json.dump(payload, stream, ensure_ascii=False, indent=2)

        # ── 2/2 临时文件完整写好后，一次性替换正式文件 ──
        temporary.replace(path)  # 把 .tmp 改名并覆盖为正式文件 path（原 .tmp 文件名随之消失）
    finally:
        # 无论成功还是报错（如替换失败或 json 序列化出错），都尝试删掉未清理的临时文件
        if temporary is not None:
            temporary.unlink(missing_ok=True)  # 删除残留 .tmp（已替换消失时安静跳过，不报错）


@contextmanager
def ledger_write_lock(path: Path) -> Generator[None, None, None]:
    """跨进程互斥写锁：配合 with 使用，保护台账的“读取 → 修改 → 写回”整段操作不被并发覆盖。

    参数说明：
    - path：要保护的台账文件路径（如 D:\\...\\county_daily_ledger.json）。
    - 实际加锁的是旁边的 .write.lock 文件（如 county_daily_ledger.json.write.lock），
      因为正式文件会被 temporary.replace(path) 换掉，不能直接锁正式文件本身。

    超时行为：
    - 若其他进程占用锁超过 180 秒，抛出 TimeoutError。
    - 正常退出 with 块或进程意外退出时，操作系统自动释放文件锁。
    """

    # ── 1/3 准备独立的 .write.lock 锁文件，并确保至少有 1 个字节供 Windows 锁字节使用 ──
    path = path.resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.with_suffix(path.suffix + ".write.lock").open("a+b") as stream:  # 二进制追加+读写模式：不存在则新建，且不清空旧内容
        if stream.tell() == 0:  # a+b 打开时指针在末尾，位置为 0 说明是新建的空文件
            stream.write(b"0")
            stream.flush()

        # ── 2/3 按操作系统选择非阻塞加锁函数，并循环重试（最长等待 180 秒） ──
        if os.name == "nt":
            import msvcrt
            def try_lock():
                """供下方重试循环调用：Windows 下尝试非阻塞锁住锁文件的第 1 个字节。"""
                stream.seek(0)  # 指针移回第 0 字节（locking 从当前位置起锁）
                msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)  # 非阻塞锁 1 字节；被占用时立刻抛 OSError，不卡住
        else:
            import fcntl
            def try_lock():
                """供下方重试循环调用：非 Windows 系统下尝试对锁文件加非阻塞排他锁。"""
                fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)  # 排他锁+非阻塞；被占用时立刻抛 OSError
        deadline = time.monotonic() + 180  # 最长等待 180 秒
        while True:
            try:
                try_lock()
            except OSError as exc:
                # 只对“文件正被占用”这类错误重试；其他 I/O 错误直接原样抛出
                if exc.errno not in {errno.EACCES, errno.EAGAIN, errno.EDEADLK}:
                    raise
                if time.monotonic() >= deadline:
                    raise TimeoutError(f"等待台账写入锁超时：{path}") from exc
                time.sleep(0.1)  # 等待 0.1 秒后重试
            else:
                break

        # ── 3/3 拿到锁后交回执行权给 with 块内的代码；退出 with 块关闭文件时自动解锁 ──
        yield
