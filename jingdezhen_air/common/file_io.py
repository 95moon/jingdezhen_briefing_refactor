# 导读：本地台账的原子写入及跨进程写锁。
"""为台账写入提供同目录临时替换和跨进程互斥。"""

from __future__ import annotations

import errno
import json
import os
import time
from contextlib import contextmanager
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Iterator


def write_json_atomically(path: Path, payload: dict[str, object] | list[dict[str, object]]) -> None:
    """只在完整写好同目录临时文件后才替换正式文件。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with NamedTemporaryFile(
            mode="w", encoding="utf-8", dir=path.parent,
            prefix=f"{path.name}.", suffix=".tmp", delete=False,
        ) as stream:
            temporary = Path(stream.name)
            json.dump(payload, stream, ensure_ascii=False, indent=2)
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


@contextmanager
def ledger_write_lock(path: Path) -> Iterator[None]:
    """锁定台账的读改写事务，进程退出后系统自动释放。"""
    path = path.resolve()
    path.parent.mkdir(parents=True, exist_ok=True)
    # 锁定独立且不删除的路径。正式文件会换名，不能直接锁它。
    with path.with_suffix(path.suffix + ".write.lock").open("a+b") as stream:
        if stream.tell() == 0:
            stream.write(b"0")
            stream.flush()
        if os.name == "nt":
            import msvcrt

            def try_lock():
                """Windows 下由重试循环调用，尝试锁住外层文件的首字节。"""
                stream.seek(0)
                msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            def try_lock():
                """非 Windows 系统由同一循环调用，尝试对外层文件加排他锁。"""
                fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)

        deadline = time.monotonic() + 180
        while True:
            try:
                try_lock()
            except OSError as exc:
                if exc.errno not in {errno.EACCES, errno.EAGAIN, errno.EDEADLK}:
                    raise
                if time.monotonic() >= deadline:
                    raise TimeoutError(f"等待台账写入锁超时：{path}") from exc
                time.sleep(0.1)
            else:
                break
        yield
