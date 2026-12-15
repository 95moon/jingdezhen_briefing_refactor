# 导读：官方平台未变 Excel 导出件的本地优先缓存，按人工目录→长期缓存→历史归档→在线下载顺序复用。
"""Small local-first cache for unchanged official platform Excel exports.

Reuses validated exports in order: manual files, long-term cache, historical archives, then download.
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import uuid
from datetime import datetime, timezone
from pathlib import Path

from typing import Callable, Iterable

from local_file_io import ledger_write_lock, write_json_atomically


OFFICIAL_XLS_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")  # 旧版 .xls(BIFF8) 文件的固定魔数


class OfficialReportCacheError(RuntimeError):
    """Raised when a cached or manually supplied official export is invalid."""


# 含 OfficialReportCacheError / DailyChartError / WeeklyChartError（均继承 RuntimeError）
_CACHE_VALIDATION_ERRORS = (OSError, ValueError, RuntimeError)


# ── 文件格式与内容摘要 ──
# ── 校验官方格式：只读文件头 8 字节魔数判断是否为原生 .xls，异常返回 False ──
def is_official_xls(path: Path) -> bool:
    try:
        # 先确认是普通文件（排除目录路径导致 open 报错），再只读前 8 字节魔数避免整文件读入内存
        if not path.is_file():
            return False
        with path.open("rb") as stream:
            return stream.read(8) == OFFICIAL_XLS_SIGNATURE
    except OSError:
        return False


# ── 计算文件指纹：按 1MB 分块读取文件，返回 64 位 SHA-256 十六进制字符串 ──
def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


# ── 索引生命周期与请求标识 ──
# ── 创建空索引：返回初始缓存账本结构（requests 映射 + 变更历史） ──
def _new_index() -> dict[str, object]:
    return {"version": 1, "updated_at": None, "requests": {}, "change_history": []}


# ── 读取索引账本：加载并校验 index.json，不存在时返回空索引 ──
def load_report_cache_index(path: Path) -> dict[str, object]:
    try:
        cache_index_data = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return _new_index()
    except (OSError, ValueError) as exc:
        raise OfficialReportCacheError(f"无法读取官方报表缓存索引：{path}") from exc
    if (
        not isinstance(cache_index_data, dict)
        or cache_index_data.get("version") != 1
        or not isinstance(cache_index_data.get("requests"), dict)
        or not isinstance(cache_index_data.get("change_history", []), list)
    ):
        raise OfficialReportCacheError(f"官方报表缓存索引格式不正确：{path}")
    cache_index_data.setdefault("change_history", [])
    return cache_index_data


# ── 原子保存索引：更新时间戳后先写 .tmp 临时文件再替换 index.json ──
def save_report_cache_index(path: Path, payload: dict[str, object]) -> None:
    payload["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    write_json_atomically(path, payload)


# ── 生成请求键：将分类与查询条件序列化后做 SHA-256，作为缓存唯一键 ──
def report_request_key(category: str, query: dict[str, object]) -> str:
    serialized = json.dumps(query, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return f"{category}:{hashlib.sha256(serialized.encode('utf-8')).hexdigest()}"


# ── 校验、复制和登记 ──
# ── 校验官方文件：先验 .xls 魔数再跑业务 validator，不通过则抛错 ──
def _validate_official_file(
    path: Path, validator: Callable[[Path], object]
) -> None:
    if not is_official_xls(path):
        raise OfficialReportCacheError(f"不是平台官方导出的BIFF8 Excel：{path}")
    validation_result = validator(path)
    if validation_result is False:
        raise OfficialReportCacheError(f"官方Excel内容校验未通过：{path}")


# ── 原子复制校验：先写同目录临时文件并核对 SHA-256，再原子替换目标缓存 ──
def _copy_verified_file(
    source_path: Path, target_path: Path, *, expected_digest: str
) -> None:
    # 取材目标可能就是缓存原件。核对指纹后直接使用，不复制到自身。
    if target_path.is_file() and source_path.samefile(target_path):
        if file_sha256(target_path) != expected_digest:
            raise OfficialReportCacheError(f"缓存文件完整性校验失败：{target_path}")
        return
    # 使用“同目录 + 进程号 + 随机UUID”临时文件名，避免多任务并发写盘时撞名
    temporary = target_path.with_name(
        f"{target_path.name}.{os.getpid()}.{uuid.uuid4().hex}.tmp"
    )
    try:
        # 1. 先复制到临时文件，此时正式目标缓存尚未被改动
        shutil.copy2(source_path, temporary)
        # 2. 落盘后再次核对 SHA-256，确保没有写盘截断或静默损坏
        if file_sha256(temporary) != expected_digest:
            raise OfficialReportCacheError(
                f"缓存文件复制后完整性校验失败：{target_path}"
            )
        # 3. 确认临时文件完整后原子改名替换正式缓存
        temporary.replace(target_path)
    finally:
        # 4. 无论成功（已改名）还是中途失败，都确保不残留 .tmp 临时文件
        temporary.unlink(missing_ok=True)


# ── 注册官方缓存：校验源文件、存入 cache_root 并更新 index.json 与变更历史 ──
def register_official_report(
    *,
    index_path: Path,
    cache_root: Path,
    category: str,
    query: dict[str, object],
    source_path: Path,
    validator: Callable[[Path], object],
    origin: str,
) -> dict[str, object]:
    """Validate and register one untouched official XLS for an exact request."""
    source_path = source_path.resolve()
    _validate_official_file(source_path, validator)
    digest = file_sha256(source_path)
    category_dir = (cache_root / category).resolve()
    category_dir.mkdir(parents=True, exist_ok=True)
    digest_prefix = f"{digest[:16]}_"
    if source_path.parent == category_dir and source_path.name.startswith(digest_prefix):
        # 直接登记缓存原件时保留原路径，避免再次加上同一指纹前缀。
        cached_path = source_path
    else:
        cached_path = category_dir / f"{digest_prefix}{source_path.name}"
    # 缓存不存在或指纹失配时，才用已经校验的源文件补齐。
    if not cached_path.is_file() or file_sha256(cached_path) != digest:
        _copy_verified_file(source_path, cached_path, expected_digest=digest)

    request_key = report_request_key(category, query)
    registered_at = datetime.now(timezone.utc).astimezone().isoformat()
    report_cache_entry = {
        "category": category,
        "query": query,
        "cached_file": str(cached_path.resolve()),
        "sha256": digest,
        "origin": origin,
        "source_file": str(source_path),
        "registered_at": registered_at,
    }
    # 同类报表的运行共用一个索引。锁住整个读改写，避免并行登记互相覆盖。
    with ledger_write_lock(index_path):
        index = load_report_cache_index(index_path)
        requests = index["requests"]
        previous = requests.get(request_key)
        if isinstance(previous, dict) and previous.get("sha256") != digest:
            index["change_history"].append(
                {
                    "request_key": request_key,
                    "category": category,
                    "query": query,
                    "changed_at": registered_at,
                    "previous_sha256": previous.get("sha256"),
                    "new_sha256": digest,
                    "previous_cached_file": previous.get("cached_file"),
                    "new_cached_file": report_cache_entry["cached_file"],
                    "origin": origin,
                }
            )
        requests[request_key] = report_cache_entry
        save_report_cache_index(index_path, index)
    return report_cache_entry


# ── 查精确缓存与历史候选 ──
# ── 查找有效缓存：按请求键查索引并重新校验磁盘文件，无效则返回 None ──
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
        # 即便报表仍能解析，也必须匹配登记时的官方原件。
        if file_sha256(cached_path) != entry.get("sha256"):
            return None
        _validate_official_file(cached_path, validator)
    except _CACHE_VALIDATION_ERRORS:
        return None
    return entry


# ── 纯离线读取：仅查长期缓存精确匹配项（不联网不复制），缺失或无效直接报错 ──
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


# ── 查找历史候选：在历史目录中递归搜索同名文件，排除目标本身并按修改时间倒序返回 ──
def _find_historical_candidates(
    roots: Iterable[Path], filename: str, destination: Path
) -> list[Path]:
    candidates: list[Path] = []
    destination_resolved = destination.resolve()
    for root in roots:
        # 跳过尚不存在的历史根目录，避免 rglob 报错
        if not root.is_dir():
            continue
        for candidate in root.rglob(filename):
            try:
                # 排除本次要写入的 destination 本身，只收真实存在的文件
                if candidate.resolve() != destination_resolved and candidate.is_file():
                    candidates.append(candidate)
            except OSError:
                # 个别损坏路径或权限异常跳过即可，不影响继续搜其他归档
                continue
    # 按修改时间从新到旧排序（时间相同再按路径字符串兜底），优先试最新归档
    return sorted(
        candidates,
        key=lambda item: (item.stat().st_mtime_ns, str(item)),
        reverse=True,
    )


# ── 取材审计和统一取得流程。注明实际返回路径与来源 ──
# ── 组装获取结果：统一构造返回给调用方的审计字典，避免 4 个出口重复拼装 ──
def _build_acquisition_audit(
    status: str,
    *,
    request_key: str,
    entry: dict[str, object],
    downloaded: bool = False,
    historical_source: Path | None = None,
) -> dict[str, object]:
    audit: dict[str, object] = {
        "status": status,
        "downloaded": downloaded,
        "request_key": request_key,
        "cached_file": entry["cached_file"],
    }
    # 仅“历史归档复用”分支需要额外记录来源归档路径
    if historical_source is not None:
        audit["historical_source"] = str(historical_source.resolve())
    return audit


# ── 获取官方报表：按“人工 → 长期缓存 → 历史归档 → 在线下载”顺序取数并归档 ──
# [周图导航·报表缓存] 上年同期和区县材料的在线取材入口。
# ├─ 人工文件、精确缓存或旧归档命中 → 校验并返回本次路径及来源。
# └─ 都不可用 → 才调用周图传入的 downloader；经校验后登记并返回。
def acquire_official_report(
    *,
    index_path: Path,
    cache_root: Path,
    category: str,
    query: dict[str, object],
    destination: Path,
    validator: Callable[[Path], object],
    downloader: Callable[[Path], Path],
    manual_directory: Path | None = None,
    historical_roots: Iterable[Path] = (),
) -> tuple[Path, dict[str, object]]:
    """Use manual/cache/history first, otherwise download, while always archiving.

    Manually supplied files must keep the exact official filename expected for
    this request.  Their BIFF signature and contents are validated by the same
    parser used for automatic downloads.
    """
    destination.parent.mkdir(parents=True, exist_ok=True)
    # 请求键在整个函数内只计算一次，供下面 4 个出口共用
    request_key = report_request_key(category, query)

    # 分支 1：优先检查人工放入目录；存在同名文件则校验并注册入长期缓存后复制使用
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
            _copy_verified_file(
                Path(str(entry["cached_file"])), destination, expected_digest=str(entry["sha256"])
            )
            return destination, _build_acquisition_audit(
                "reused_manual_official_export",
                request_key=request_key,
                entry=entry,
            )

    # 分支 2：查询长期缓存账本；命中且再次通过校验则直接复制到目标路径
    entry = _cached_entry(
        index_path=index_path,
        category=category,
        query=query,
        validator=validator,
    )
    if entry is not None:
        _copy_verified_file(
            Path(str(entry["cached_file"])), destination, expected_digest=str(entry["sha256"])
        )
        return destination, _build_acquisition_audit(
            "reused_long_term_cache",
            request_key=request_key,
            entry=entry,
        )

    # 分支 3：遍历历史归档按修改时间从新到旧查找；校验失败则跳过继续找下一份
    for candidate in _find_historical_candidates(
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
        except _CACHE_VALIDATION_ERRORS:
            continue
        _copy_verified_file(
            Path(str(entry["cached_file"])), destination, expected_digest=str(entry["sha256"])
        )
        return destination, _build_acquisition_audit(
            "reused_existing_archive",
            request_key=request_key,
            entry=entry,
            historical_source=candidate,
        )

    # 分支 4：本地全部未命中或已损坏，调用外部注入的 downloader 联网下载并注册缓存
    downloaded_path = downloader(destination)
    entry = register_official_report(
        index_path=index_path,
        cache_root=cache_root,
        category=category,
        query=query,
        source_path=downloaded_path,
        validator=validator,
        origin="automatic_download",
    )
    # 回调返回异地文件时，只有通过校验的报表才可以替换归档。
    if downloaded_path.resolve() != destination.resolve():
        _copy_verified_file(
            Path(str(entry["cached_file"])), destination, expected_digest=str(entry["sha256"])
        )
    return destination, _build_acquisition_audit(
        "downloaded_and_cached",
        request_key=request_key,
        entry=entry,
        downloaded=True,
    )
