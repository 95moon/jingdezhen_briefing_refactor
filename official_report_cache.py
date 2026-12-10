"""Small local-first cache for unchanged official platform Excel exports.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块实现"官方报表的本地优先缓存"：同一份官方 Excel 报表，只要内容没变，
下次就直接复用本地文件，不再访问平台下载。这是"同比报表/小时质控"能离线复用的
关键机制（区别于"城市日值每次都下载当天"，见 generate_daily_charts.py）。

【核心数据流 acquire_official_report()，按优先级取报表】
  1. 手工文件   manual_directory 下有同名文件 → 校验后复用；
  2. 长期缓存   索引里有精确请求的记录 → 校验后复用；
  3. 历史归档   历史目录里有同名文件 → 校验后登记复用；
  4. 在线下载   都找不到 → 调 downloader 下载，校验后登记入缓存。
每次命中都会把文件复制到本次归档 destination，并返回"来源状态"。

【缓存索引结构】
  index["requests"][请求键] = {cached_file, sha256, origin, query, ...}
  请求键 = "category:sha256(查询参数)"，保证相同查询命中同一份缓存。
============================================================================
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Iterable


OFFICIAL_XLS_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")  # 旧版 .xls(BIFF8) 文件的固定魔数


# [BEGINNER-GUIDE] 类 OfficialReportCacheError
# 作用：官方报表缓存的专用异常，继承 RuntimeError。当缓存/手工提供的官方导出文件
#       无效或无法校验时抛出。
class OfficialReportCacheError(RuntimeError):
    """Raised when a cached or manually supplied official export is invalid."""


# [BEGINNER-GUIDE] 函数 is_official_xls()
# 作用：判断文件是否"平台官方导出的旧版 .xls"——通过读文件前 8 字节与 BIFF8 魔数比对。
# 谁调用：各类校验/缓存函数（作为"是不是官方文件"的快速判断）。
# 返回结果：bool。
def is_official_xls(path: Path) -> bool:
    try:
        return path.is_file() and path.read_bytes()[:8] == OFFICIAL_XLS_SIGNATURE
    except OSError:
        return False


# [BEGINNER-GUIDE] 函数 file_sha256()
# 作用：计算文件的 SHA-256 哈希（按 1MB 分块读，避免大文件一次性载入内存）。
#       哈希用于判断两份文件内容是否一致（内容没变就不用重新下载）。
# 返回结果：16 进制哈希字符串。
def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


# [BEGINNER-GUIDE] 函数 _new_index()
# 作用：返回一个空的缓存索引结构（version/updated_at/requests/change_history）。
# 返回结果：dict。
def _new_index() -> dict[str, object]:
    return {"version": 1, "updated_at": None, "requests": {}, "change_history": []}


# [BEGINNER-GUIDE] 函数 load_report_cache_index()
# 作用：从磁盘读取缓存索引 JSON；文件不存在返回空索引；读取后校验格式并补齐可缺省键。
# 谁调用：register_official_report / _cached_entry 等。
# 返回结果：索引 dict（可能为新建空索引）。
# 外部行为：读取 JSON 文件。
def load_report_cache_index(path: Path) -> dict[str, object]:
    if not path.is_file():
        return _new_index()
    payload = json.loads(path.read_text(encoding="utf-8"))
    if payload.get("version") != 1 or not isinstance(payload.get("requests"), dict):
        raise OfficialReportCacheError(f"官方报表缓存索引格式不正确：{path}")
    payload.setdefault("change_history", [])
    return payload


# [BEGINNER-GUIDE] 函数 save_report_cache_index()
# 作用：把缓存索引原子写回磁盘（先写临时文件再 replace，避免中途失败损坏）。
# 返回结果：无；副作用是写 JSON 文件。
def save_report_cache_index(path: Path, payload: dict[str, object]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    payload["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)


# [BEGINNER-GUIDE] 函数 report_request_key()
# 作用：由"类别 + 查询参数"生成唯一的请求键，作为缓存索引的 key。
#       查询参数先转成稳定的 JSON 字符串（排序键、紧凑分隔符），再取 SHA-256，
#       保证参数相同就命中同一份缓存。
# 返回结果：形如 "category:哈希" 的字符串。
def report_request_key(category: str, query: dict[str, object]) -> str:
    serialized = json.dumps(query, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return f"{category}:{hashlib.sha256(serialized.encode('utf-8')).hexdigest()}"


# [BEGINNER-GUIDE] 函数 _validate_official_file()
# 作用：校验一个文件"既是官方 BIFF8 Excel、又能通过内容校验器"。不符则抛错。
# 返回结果：无；校验失败抛 OfficialReportCacheError。
def _validate_official_file(
    path: Path, validator: Callable[[Path], object]
) -> None:
    if not is_official_xls(path):
        raise OfficialReportCacheError(f"不是平台官方导出的BIFF8 Excel：{path}")
    result = validator(path)
    if result is False:
        raise OfficialReportCacheError(f"官方Excel内容校验未通过：{path}")


# [BEGINNER-GUIDE] 函数 register_official_report()
# 作用：校验一份官方报表并登记进缓存索引——算哈希、复制到缓存目录、写索引条目，
#       若同一请求之前登记过且内容变了，记录变更历史。
# 谁调用：acquire_official_report（命中手工/历史/下载后登记）。
# 返回结果：登记的缓存条目 dict。
def register_official_report(
    *,
    index_path: Path,                        # 缓存索引文件路径。
    cache_root: Path,                        # 缓存文件根目录。
    category: str,                           # 报表类别（如 dust_reference）。
    query: dict[str, object],                # 查询参数（决定请求键）。
    source_path: Path,                       # 待登记的源文件。
    validator: Callable[[Path], object],     # 内容校验器。
    origin: str,                             # 来源标签（manual/download/archive 等）。
) -> dict[str, object]:
    """Validate and register one untouched official XLS for an exact request."""
    # 步骤1：解析绝对路径，校验文件合法。
    source_path = source_path.resolve()
    _validate_official_file(source_path, validator)
    # 步骤2：算哈希，复制到"缓存根/类别/哈希_原名"（哈希去重，内容相同不重复存）。
    digest = file_sha256(source_path)
    category_dir = cache_root.resolve() / category
    category_dir.mkdir(parents=True, exist_ok=True)
    cached_path = category_dir / f"{digest[:16]}_{source_path.name}"
    if not cached_path.is_file():
        shutil.copy2(source_path, cached_path)

    # 步骤3：读索引，取该请求键的旧记录，构造新条目。
    index = load_report_cache_index(index_path)
    key = report_request_key(category, query)
    requests = index["requests"]
    previous = requests.get(key)
    registered_at = datetime.now(timezone.utc).astimezone().isoformat()
    entry = {
        "category": category,
        "query": query,
        "cached_file": str(cached_path.resolve()),
        "sha256": digest,
        "origin": origin,
        "source_file": str(source_path),
        "registered_at": registered_at,
    }
    # 步骤4：若旧记录哈希不同（内容变了），记一条变更历史。
    if isinstance(previous, dict) and previous.get("sha256") != digest:
        index["change_history"].append(
            {
                "request_key": key,
                "category": category,
                "query": query,
                "changed_at": registered_at,
                "previous_sha256": previous.get("sha256"),
                "new_sha256": digest,
                "previous_cached_file": previous.get("cached_file"),
                "new_cached_file": str(cached_path.resolve()),
                "origin": origin,
            }
        )
    # 步骤5：写回条目，保存索引，返回条目。
    requests[key] = entry
    save_report_cache_index(index_path, index)
    return entry


# [BEGINNER-GUIDE] 函数 _cached_entry()
# 作用：从缓存索引里查"精确请求"对应的条目，并重新校验其缓存文件仍有效。
# 返回结果：缓存条目 dict；没有或校验失败返回 None。
def _cached_entry(
    *,
    index_path: Path,
    category: str,
    query: dict[str, object],
    validator: Callable[[Path], object],
) -> dict[str, object] | None:
    index = load_report_cache_index(index_path)
    entry = index["requests"].get(report_request_key(category, query))
    if not isinstance(entry, dict):
        return None
    cached_path = Path(str(entry.get("cached_file", "")))
    try:
        _validate_official_file(cached_path, validator)
    except (OSError, OfficialReportCacheError, ValueError):
        return None
    return entry


# [BEGINNER-GUIDE] 函数 get_cached_official_report()
# 作用：只读地取"精确请求"的缓存条目（不复制、不扫描、不下载）。
#       供离线模式（--ledger-only）复用本地缓存。
# 谁调用：daily_ledger_only.load_ledger_only_materials（离线取剔沙报表）。
# 返回结果：元组 (缓存文件路径, 审计信息 dict)；没有则抛 OfficialReportCacheError。
def get_cached_official_report(
    *,
    index_path: Path,
    category: str,
    query: dict[str, object],
    validator: Callable[[Path], object],
) -> tuple[Path, dict[str, object]]:
    """Read one exact validated cache entry without copying, scanning or downloading."""
    entry = _cached_entry(
        index_path=index_path,
        category=category,
        query=query,
        validator=validator,
    )
    if entry is None:
        raise OfficialReportCacheError(
            "本地官方报表缓存缺少或无法校验精确请求："
            f"{category}/{json.dumps(query, ensure_ascii=False, sort_keys=True)}"
        )
    cached_path = Path(str(entry["cached_file"])).resolve()
    return cached_path, {
        "status": "read_exact_long_term_cache_offline",
        "request_key": report_request_key(category, query),
        "cached_file": str(cached_path),
        "downloaded": False,
        "offline": True,
    }


# [BEGINNER-GUIDE] 函数 _historical_candidates()
# 作用：在若干历史根目录里递归查找"同名文件"，返回按修改时间倒序排列的候选列表
#       （排除目标文件本身，用于从旧归档里捞同名报表复用）。
# 返回结果：候选文件路径列表（新的在前）。
def _historical_candidates(
    roots: Iterable[Path], filename: str, destination: Path
) -> list[Path]:
    candidates: list[Path] = []
    destination_resolved = destination.resolve()
    for root in roots:
        if not root.is_dir():
            continue
        for candidate in root.rglob(filename):
            try:
                if candidate.resolve() != destination_resolved and candidate.is_file():
                    candidates.append(candidate)
            except OSError:
                continue
    return sorted(
        candidates,
        key=lambda item: (item.stat().st_mtime_ns, str(item)),
        reverse=True,
    )


# [BEGINNER-GUIDE] 函数 acquire_official_report()
# 作用：按"手工文件 → 长期缓存 → 历史归档 → 在线下载"的顺序取得并校验一份官方报表，
#       每次命中都复制到本次归档 destination，返回"来源状态"。这是本地优先复用的核心。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段1/2/5 取报表）。
# 返回结果：元组 (报表文件路径 destination, 来源审计 dict)。
def acquire_official_report(
    *,
    index_path: Path,                       # 缓存索引文件路径。
    cache_root: Path,                       # 缓存文件根目录。
    category: str,                          # 报表类别。
    query: dict[str, object],               # 查询参数（决定请求键）。
    destination: Path,                      # 本次归档里报表的目标位置。
    validator: Callable[[Path], object],    # 内容校验器。
    downloader: Callable[[Path], Path],     # 在线下载函数（本地都没有时才调用）。
    manual_directory: Path | None = None,   # 手工文件目录（可选）。
    historical_roots: Iterable[Path] = (),  # 历史归档根目录（用于捞旧同名文件）。
) -> tuple[Path, dict[str, object]]:
    """Use manual/cache/history first, otherwise download, while always archiving.

    Manually supplied files must keep the exact official filename expected for
    this request.  Their BIFF signature and contents are validated by the same
    parser used for automatic downloads.
    """
    # 步骤0：确保目标目录存在。
    destination.parent.mkdir(parents=True, exist_ok=True)

    # 步骤1：优先手工文件——手工目录下有同名文件，校验后登记并复制，直接返回。
    if manual_directory is not None:
        manual_path = manual_directory / destination.name
        if manual_path.is_file():
            entry = register_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category=category,
                query=query,
                source_path=manual_path,
                validator=validator,
                origin="manual_official_export",
            )
            shutil.copy2(Path(str(entry["cached_file"])), destination)
            return destination, {
                "status": "reused_manual_official_export",
                "downloaded": False,
                "request_key": report_request_key(category, query),
                "cached_file": entry["cached_file"],
            }

    # 步骤2：查长期缓存——索引里有精确请求且校验通过，复制并返回。
    entry = _cached_entry(
        index_path=index_path,
        category=category,
        query=query,
        validator=validator,
    )
    if entry is not None:
        shutil.copy2(Path(str(entry["cached_file"])), destination)
        return destination, {
            "status": "reused_long_term_cache",
            "downloaded": False,
            "request_key": report_request_key(category, query),
            "cached_file": entry["cached_file"],
        }

    # 步骤3：查历史归档——历史目录里有同名文件，逐个尝试校验登记，命中即复用。
    for candidate in _historical_candidates(
        historical_roots, destination.name, destination
    ):
        try:
            entry = register_official_report(
                index_path=index_path,
                cache_root=cache_root,
                category=category,
                query=query,
                source_path=candidate,
                validator=validator,
                origin="existing_daily_archive",
            )
        except (OSError, OfficialReportCacheError, ValueError):
            continue
        shutil.copy2(Path(str(entry["cached_file"])), destination)
        return destination, {
            "status": "reused_existing_archive",
            "downloaded": False,
            "request_key": report_request_key(category, query),
            "cached_file": entry["cached_file"],
            "historical_source": str(candidate.resolve()),
        }

    # 步骤4：都没有 → 在线下载（downloader 把文件落到 destination 或别处）。
    downloaded_path = downloader(destination)
    if downloaded_path.resolve() != destination.resolve():
        shutil.copy2(downloaded_path, destination)
    # 步骤5：下载结果登记入缓存，返回"已下载并缓存"状态。
    entry = register_official_report(
        index_path=index_path,
        cache_root=cache_root,
        category=category,
        query=query,
        source_path=destination,
        validator=validator,
        origin="automatic_download",
    )
    return destination, {
        "status": "downloaded_and_cached",
        "downloaded": True,
        "request_key": report_request_key(category, query),
        "cached_file": entry["cached_file"],
    }
