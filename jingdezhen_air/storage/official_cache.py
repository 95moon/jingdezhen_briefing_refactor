# 导读：官方平台未变 Excel 导出件的本地优先缓存，按人工目录→长期缓存→历史归档→在线下载顺序复用。
"""平台官方报表本地优先缓存：按“人工目录 → 长期缓存 → 历史归档 → 在线下载”顺序复用已校验的原始导出件，并记录来源。

功能区目录（与下方 # ── 1/5 ～ 5/5 ── 一一对应）：
- 1/5 文件头与指纹区：校验原生 .xls 魔数与计算文件 SHA-256 指纹
- 2/5 缓存索引账本区：读写 index.json 索引账本与生成请求唯一键
- 3/5 校验与原子入库区：校验官方文件、同目录原子复制并登记缓存
- 4/5 本地缓存检索区：查精确缓存、纯离线读取与历史归档候选查找
- 5/5 统一取材入口区：acquire_official_report()（按四级顺序取数并附审计信息）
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

from jingdezhen_air.common.file_io import ledger_write_lock, write_json_atomically

OFFICIAL_XLS_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")  # 旧版 .xls(BIFF8) 文件的固定魔数


class OfficialReportCacheError(RuntimeError):
    """缓存索引损坏、官方文件格式/内容校验失败或缓存副本完整性校验不通过时抛出。"""


# 下游各模块的校验异常都继承 RuntimeError；缓存命中复验时若属于这些异常，一律按“本份缓存不可用”处理
# 含 OfficialReportCacheError / DailyChartError / WeeklyChartError（均继承 RuntimeError）
_CACHE_VALIDATION_ERRORS = (OSError, ValueError, RuntimeError)


# ── 1/5 文件头与指纹区（.xls 魔数校验与 SHA-256 计算） ──
# ── 校验官方格式：只读文件头 8 字节魔数判断是否为原生 .xls，异常返回 False ──
def is_official_xls(path: Path) -> bool:
    """只读文件前 8 字节判断是否为平台导出的原生 BIFF8 Excel（.xls），内容是否有效交给业务校验器。

    参数说明：
    - path：候选文件路径（可能是 web 接口临时保存的文件或缓存副本）。

    返回示例：
        文件头为 D0 CF 11 E0 A1 B1 1A E1 时返回 True；不存在、是目录或普通 .xlsx/.csv 均返回 False。
    """
    try:
        # 先确认是普通文件（排除目录路径导致 open 报错），再只读前 8 字节魔数避免整文件读入内存
        if not path.is_file():
            return False
        with path.open("rb") as stream:
            return stream.read(8) == OFFICIAL_XLS_SIGNATURE
    except OSError:
        return False  # 权限不足等读取异常统一视为“不是可用官方文件”


# ── 计算文件指纹：按 1MB 分块读取文件，返回 64 位 SHA-256 十六进制字符串 ──
def file_sha256(path: Path) -> str:
    """按 1MB 分块读取文件并计算 SHA-256，返回 64 位小写十六进制字符串，用于缓存文件登记与完整性复核。

    参数说明：
    - path：待计算指纹的本地文件（官方 .xls 原件或缓存副本）。

    返回示例：
        "9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08"
    """
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


# ── 2/5 缓存索引账本区（读写 index.json 与生成请求唯一键） ──
# ── 创建空索引：返回初始缓存账本结构（requests 映射 + 变更历史） ──
def _new_index() -> dict[str, object]:
    """供 load_report_cache_index() 调用：构造空缓存索引骨架（首次建档或索引文件不存在时使用）。

    返回示例：
        {"version": 1, "updated_at": None, "requests": {}, "change_history": []}
    """
    return {
        "version": 1,  # 索引格式版本，固定为 1
        "updated_at": None,  # 最近一次保存时间（ISO 字符串）
        "requests": {},  # 请求键 → 缓存条目（含 cached_file、sha256、category、origin 等登记字段）
        "change_history": [],  # 同一请求键换过指纹时的旧新对照记录
    }


# ── 读取索引账本：加载并校验 index.json，不存在时返回空索引 ──
def load_report_cache_index(path: Path) -> dict[str, object]:
    """读取并校验官方报表缓存索引；文件不存在返回空索引，JSON 损坏或字段结构不符则抛 OfficialReportCacheError。

    参数说明：
    - path：缓存索引 JSON 路径（如 长期数据缓存/每日五图/官方报表缓存索引.json）。

    返回示例：
        {"version": 1, "updated_at": "2026-12-19T09:30:48+08:00",
         "requests": {"daily_dust:d06387e158da885f4c93cf95ac89d616ea57066ca151439443b27291bfd4755a":
         {"cached_file": "长期数据缓存/每日五图/daily_dust/9f86d081884c7d65_剔沙审核.xls",
         "sha256": "9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08"}},
         "change_history": []}
    """
    try:
        cache_index_data = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return _new_index()  # 首次建档前索引文件尚不存在，按空索引继续
    except (OSError, ValueError) as exc:
        raise OfficialReportCacheError(f"无法读取官方报表缓存索引：{path}") from exc
    # 版本号、requests 字典、change_history 列表缺一不可，结构不符时拒绝使用，防止覆盖损坏文件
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
    """刷新索引的 updated_at 为当前本地时间，再原子写入 JSON，避免写到一半损坏索引。

    参数说明：
    - path：缓存索引 JSON 路径。
    - payload：完整索引字典（本函数会原地更新其 updated_at 字段）。

    副作用示例：写入后 payload["updated_at"] 形如 "2026-12-19T09:30:48+08:00"。
    """
    payload["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    write_json_atomically(path, payload)


# ── 生成请求键：将分类与查询条件序列化后做 SHA-256，作为缓存唯一键 ──
def report_request_key(category: str, query: dict[str, object]) -> str:
    """把报表分类和查询条件拼成稳定的缓存请求键：查询条件按键名排序序列化后取 SHA-256。

    参数说明：
    - category：报表分类（如 "daily_dust"、"province_hourly_qc"）。
    - query：查询条件字典（如 {"target_date": "2026-08-27"}），键顺序不同不影响结果。

    返回示例：
        "daily_dust:9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08"
    """
    serialized = json.dumps(query, ensure_ascii=False, sort_keys=True, separators=(",", ":"))  # 紧凑且键序固定
    return f"{category}:{hashlib.sha256(serialized.encode('utf-8')).hexdigest()}"


# ── 3/5 校验与原子入库区（业务校验、原子复制与登记缓存） ──
# ── 校验官方文件：先验 .xls 魔数再跑业务 validator，不通过则抛错 ──
def _validate_official_file(
    path: Path, validator: Callable[[Path], object]
) -> None:
    """先核对 .xls 文件头魔数，再调用调用方提供的业务校验器；返回 False 视为内容无效并抛错。

    参数说明：
    - path：待校验的官方导出文件或缓存副本路径。
    - validator：业务校验函数（如 validate_province_hourly_qc_export 的 partial 包装），输入 path。
    """
    if not is_official_xls(path):
        raise OfficialReportCacheError(f"不是平台官方导出的BIFF8 Excel：{path}")
    validation_result = validator(path)
    if validation_result is False:  # 业务校验器用 False 表示不合格；正常返回审计字典
        raise OfficialReportCacheError(f"官方Excel内容校验未通过：{path}")


# ── 原子复制校验：先写同目录临时文件并核对 SHA-256，再原子替换目标缓存 ──
def _copy_verified_file(
    source_path: Path, target_path: Path, *, expected_digest: str
) -> None:
    """把已校验的官方文件复制到目标路径：源与目标同一文件只核对指纹，否则先写临时副本再校验并替换。

    参数说明：
    - source_path：已通过业务校验的源文件（长期缓存原件或人工/历史文件）。
    - target_path：本次取材要写入的目标路径（不能与源文件是同名的不同硬链接等异常情况）。
    - expected_digest：源文件已登记的 SHA-256，用于验证复制副本未截断或损坏。
    """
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

        # ── 1/3 先复制到临时文件，此时正式目标缓存尚未被改动 ──
        shutil.copy2(source_path, temporary)

        # ── 2/3 写盘后再次核对 SHA-256，确保没有写盘截断或静默损坏 ──
        if file_sha256(temporary) != expected_digest:
            raise OfficialReportCacheError(
                f"缓存文件复制后完整性校验失败：{target_path}"
            )

        # ── 3/3 确认临时文件完整后原子改名替换正式缓存 ──
        temporary.replace(target_path)
    finally:
        # 无论成功（已改名）还是中途失败，都确保不残留 .tmp 临时文件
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
    """校验官方原件并复制进长期缓存目录，加锁更新索引；同一请求指纹变化时追加变更历史，返回本次登记条目。

    参数说明：
    - index_path / cache_root：缓存索引 JSON 路径与长期缓存根目录。
    - category / query：报表分类和查询条件，用于生成请求键。
    - source_path：待登记的已下载、人工或历史归档文件。
    - validator：业务校验函数，用于确认报表内容与查询条件匹配。
    - origin：来源标记（如 "manual_official_export"、"automatic_download"）。

    返回示例：
        {"category": "daily_dust", "query": {"start_date": "2026-08-27", "end_date": "2026-08-27"},
         "cached_file": "长期数据缓存/每日五图/daily_dust/9f86d081884c7d65_剔沙审核.xls",
         "sha256": "9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08",
         "origin": "automatic_download", "source_file": "下载数据/剔沙审核.xls",
         "registered_at": "2026-12-19T09:30:48+08:00"}
    """
    # ── 1/5 校验源文件身份与内容，计算完整 SHA-256 ──
    source_path = source_path.resolve()
    _validate_official_file(source_path, validator)
    digest = file_sha256(source_path)

    # ── 2/5 确定长期缓存目录和文件名：前 16 位指纹作前缀，防止同名不同内容互相覆盖 ──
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

    # ── 3/5 组装本次登记条目（记录分类、查询条件、缓存路径、指纹与来源） ──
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

    # ── 4/5 同类报表共用一个索引：持写锁读取索引，若同键旧指纹不同则先记一条变更历史 ──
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

        # ── 5/5 覆盖请求键对应条目并保存索引 ──
        requests[request_key] = report_cache_entry
        save_report_cache_index(index_path, index)
    return report_cache_entry


# ── 4/5 本地缓存检索区（精确缓存、纯离线读取与历史候选） ──
# ── 查找有效缓存：按请求键查索引并重新校验磁盘文件，无效则返回 None ──
def _cached_entry(
    *,
    index_path: Path,
    category: str,
    query: dict[str, object],
    validator: Callable[[Path], object],
) -> dict[str, object] | None:
    """按请求键在缓存索引中查找条目，并重新核对磁盘文件指纹与业务校验；未命中或文件失效返回 None。

    参数说明：
    - index_path：缓存索引 JSON 路径。
    - category / query：用于生成请求键的分类与查询条件。
    - validator：业务校验函数，保证缓存副本仍符合当前查询口径。

    返回示例（命中时）：
        {"cached_file": "长期数据缓存/每日五图/daily_dust/9f86d081884c7d65_剔沙审核.xls",
         "sha256": "9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08",
         "category": "daily_dust", "origin": "existing_daily_archive"}
    """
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
        return None  # 缓存文件丢失、损坏或业务校验不通过，统一按未命中处理，让上层继续找别的来源
    return entry


# ── 纯离线读取：仅查长期缓存精确匹配项（不联网不复制），缺失或无效直接报错 ──
def get_cached_official_report(
    *,
    index_path: Path,
    category: str,
    query: dict[str, object],
    validator: Callable[[Path], object],
) -> tuple[Path, dict[str, object]]:
    """纯离线读取：按请求键查长期缓存并复验，命中返回 (缓存文件路径, 离线审计字典)，未命中或无效直接报错。

    参数说明：
    - index_path / category / query / validator：同 _cached_entry()；不触发任何联网下载。

    返回示例：
        (Path("长期数据缓存/每日五图/daily_dust/9f86d081884c7d65_剔沙审核.xls"),
         {"status": "read_exact_long_term_cache_offline",
          "request_key": "daily_dust:d06387e158da885f4c93cf95ac89d616ea57066ca151439443b27291bfd4755a",
          "cached_file": "长期数据缓存/每日五图/daily_dust/9f86d081884c7d65_剔沙审核.xls",
          "downloaded": False, "offline": True})
    """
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
    """在若干历史归档根目录下递归查找同名报表文件，排除本次目标路径后按修改时间从新到旧返回。

    参数说明：
    - roots：历史归档根目录集合（如 每日图表归档、历史归档 等）。
    - filename：要查找的文件名（如 剔沙审核_新标准_年同期_2025-01-01_2025-08-27.xls）。
    - destination：本次要写入的目标路径，指向自身的候选不算历史文件。

    返回示例：
        [Path("每日图表归档/2026-08-28/20260828_080905/下载数据/剔沙审核_新标准_年同期_2025-01-01_2025-08-27.xls")]
    """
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
    # 按修改时间从新到旧排序（时间相同再按路径字符串比较避免顺序漂移），优先试最新归档
    return sorted(
        candidates,
        key=lambda item: (item.stat().st_mtime_ns, str(item)),
        reverse=True,
    )


# ── 5/5 统一取材入口区（四级顺序取材与来源审计字典组装） ──
# ── 组装获取结果：统一构造返回给调用方的审计字典，避免 4 个出口重复拼装 ──
def _build_acquisition_audit(
    status: str,
    *,
    request_key: str,
    entry: dict[str, object],
    downloaded: bool = False,
    historical_source: Path | None = None,
) -> dict[str, object]:
    """把命中分支的请求键、缓存条目和下载标记整理成统一取材审计字典，避免四个返回出口各拼一遍。

    参数说明：
    - status：本次结果状态（如 "reused_long_term_cache"、"downloaded_and_cached"）。
    - request_key：request_key() 生成的请求键。
    - entry：register_official_report() 返回的缓存登记条目。
    - downloaded：本次是否走过下载（历史归档/人工/缓存复用为 False）。
    - historical_source：仅从历史归档复用时传入候选文件路径，其余分支为 None。

    返回示例：
        {"status": "reused_existing_archive", "downloaded": False,
         "request_key": "daily_dust:d06387e158da885f4c93cf95ac89d616ea57066ca151439443b27291bfd4755a",
         "cached_file": "长期数据缓存/每日五图/daily_dust/9f86d081884c7d65_剔沙审核.xls",
         "historical_source": "每日图表归档/2026-08-28/20260828_080905/下载数据/剔沙审核_新标准_年同期_2025-01-01_2025-08-27.xls"}
    """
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
# 公共入口：上年同期、区县累计等官方 Excel 报表的在线/离线统一取材入口。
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
    """按“人工目录 → 长期缓存 → 历史归档 → 在线下载”顺序取得指定查询的官方报表，返回 (目标文件路径, 来源审计字典)。

    参数说明：
    - index_path / cache_root：长期缓存索引与缓存根目录。
    - category / query：报表分类与查询条件，共同决定请求键。
    - destination：本次取材要落到的目标文件路径（父目录会自动创建）。
    - validator：业务校验函数，所有候选文件都要先通过它。
    - downloader：前三种来源都失败时才调用的下载回调，接收 destination 返回实际文件路径。
    - manual_directory：可选人工放入目录，同名文件优先采用。
    - historical_roots：历史归档根目录集合，按修改时间从新到旧尝试。

    返回示例：
        (Path("每日图表归档/2026-08-28/20260828_080905/下载数据/剔沙审核_新标准_年同期_2025-01-01_2025-08-27.xls"),
         {"status": "reused_long_term_cache", "downloaded": False,
          "request_key": "daily_dust:d06387e158da885f4c93cf95ac89d616ea57066ca151439443b27291bfd4755a",
          "cached_file": "长期数据缓存/每日五图/daily_dust/9f86d081884c7d65_剔沙审核.xls"})
    """
    destination.parent.mkdir(parents=True, exist_ok=True)
    # 请求键在整个函数内只计算一次，供下面 4 个出口共用
    request_key = report_request_key(category, query)

    # ── 1/4 人工目录优先：存在同名文件时校验、登记进长期缓存，再用已校验副本覆盖目标文件 ──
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

    # ── 2/4 长期缓存：按请求键命中且复验通过，直接把缓存副本复制到目标路径 ──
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

    # ── 3/4 历史归档：按修改时间从新到旧逐个校验登记，失败就跳过继续找下一份 ──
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

    # ── 4/4 在线下载：本地三种来源都没拿到可用件，调用 downloader 下载并登记进长期缓存 ──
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
