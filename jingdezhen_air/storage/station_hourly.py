# 导读：四站 6 项污染物小时长期台账，隔离保留平台原始标记与人工质控动作并维护可追溯审计记录。
"""景德镇四国控站小时长期台账：按站点与整点时标保存 6 项污染物原始读数、平台质控标记及人工审核动作，并记录来源导出件。

功能区目录（与下方 # ── 1/8 ～ 8/8 ── 一一对应）：
- 1/8 台账文件读写区：新建、读取与原子保存四站小时台账 JSON
- 2/8 表头与字段解析区：解析 Excel 表头、整点时间、原始标记与数值
- 3/8 官方表导入合并区：读取官方小时报表并合并入台账原始层
- 4/8 人工质控与有效值区：记录人工操作、取有效值与保留原始证据
- 5/8 人工确认表导入导出区：年度人工确认工作簿的导入与导出
- 6/8 小时窗口检查区：检查 24 小时窗口完整性、输出与纯本地读取
- 7/8 图表窗口排序区：把完整小时窗口排成每日图表需要的顺序
- 8/8 历史补数与窗口取材区：历史归档扫描、手动补数与正式窗口取材
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import re
import shutil
import subprocess
from copy import deepcopy
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path

from functools import partial
from jingdezhen_air.common.excel_io import find_excel_column_index, find_excel_header_row, parse_hourly_time, read_xls_matrix
from jingdezhen_air.common.runtime_tools import find_node_executable

from jingdezhen_air.common.file_io import ledger_write_lock, write_json_atomically
from typing import Callable, Iterable, Sequence

from jingdezhen_air.storage.official_cache import is_official_xls

POLLUTANTS = ("PM2.5", "PM10", "SO2", "NO2", "CO", "O3")  # 四站小时台账保存的 6 项污染物列
MANUAL_ACTIONS = ("normal", "exclude", "replace")  # 人工动作：正常取值、剔除不用、替换为指定值


class StationHourlyLedgerError(RuntimeError):
    """四站小时台账读取、官方表解析、人工动作校验或窗口完整性检查失败时抛出。"""


# ── 1/8 台账文件读写区（读写四站小时台账） ──
def _new_ledger() -> dict[str, object]:
    """供 load_hourly_ledger() 调用：创建空小时台账骨架（文件不存在或首次建档时使用）。

    返回示例：
        {"version": 1, "updated_at": None, "records": {}, "official_exports": {},
         "source_registry": {}, "change_history": []}
    """
    return {
        "version": 1,  # 台账格式版本，当前固定为 1
        "updated_at": None,  # 最近保存时间（ISO 字符串）
        "records": {},  # 站点→整点时标→{"pollutants": 6 项污染物单元格, "source_exports": 来源导出编号列表}
        "official_exports": {},  # 来源文件 SHA-256 → 导出登记信息（缓存路径、站点、起止时间）
        "source_registry": {},  # 原文件路径 → 文件大小/修改时间/摘要，用于避免重复解析同一文件
        "change_history": [],  # 平台原始值变化及人工审核动作留痕
    }


def load_hourly_ledger(path: Path) -> dict[str, object]:
    """读取四站小时台账；缺文件返回空台账，存在则校验版本与 records 结构、补齐缺失字段并逐单元格补齐人工状态。

    参数说明：
    - path：四站小时长期台账 JSON 路径（如 空气质量数据台账/系统台账/景德镇四国控站小时台账.json）。

    返回示例：
        {"version": 1, "updated_at": "2026-12-19T09:30:48+08:00",
         "records": {"部陶研所": {"2026-08-27T01:00:00": {"pollutants": {"PM2.5": {"value": 12.0,
         "effective_value": 12.0, "manual_action": "normal"}}}}},
         "official_exports": {}, "source_registry": {}, "change_history": []}
    """
    if not path.is_file():
        return _new_ledger()
    payload = json.loads(path.read_text(encoding="utf-8"))
    # 版本或 records 类型不符时拒绝继续，避免把损坏结构写回磁盘
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise StationHourlyLedgerError(f"四站小时台账格式不正确：{path}")
    # 早期台账可能缺少这些字段，读取时补默认值兼容
    payload.setdefault("official_exports", {})
    payload.setdefault("source_registry", {})
    payload.setdefault("change_history", [])
    # 逐站逐时次逐污染物补人工动作/替换值默认项并重算有效值，保证内存结构一致
    for station_records in payload["records"].values():
        for record in station_records.values():
            for cell in record.get("pollutants", {}).values():
                _normalize_ledger_cell(cell)
    return payload


def save_hourly_ledger(path: Path, ledger: dict[str, object]) -> None:
    """刷新小时台账的 updated_at 为当前本地时间，再原子写入 JSON 文件。

    参数说明：
    - path：目标台账 JSON 路径。
    - ledger：完整小时台账字典（本函数原地更新其 updated_at 字段）。

    副作用示例：写入后 ledger["updated_at"] 形如 "2026-12-19T09:30:48+08:00"。
    """
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    write_json_atomically(path, ledger)


# ── 2/8 表头与字段解析区（表头、小时、原始字段及数值解析） ──
# 把找不到表头/列时的异常类型绑定为本台账专用异常
find_hourly_header = partial(find_excel_header_row, error_type=StationHourlyLedgerError)
find_hourly_column = partial(find_excel_column_index, error_type=StationHourlyLedgerError)


def _plain_number(value: object) -> float | None:
    """只接受“纯数字”形式的有限数值：布尔值、空串、带标记文本（如 526(H)）和 NaN/Inf 一律返回 None。

    参数说明：
    - value：单元格原值，可能是 int/float 数字，也可能是 Excel 读出的字符串。

    返回示例：
        _plain_number(12.0) == 12.0；_plain_number(" 28.5 ") == 28.5；
        _plain_number("526(H)") is None；_plain_number(True) is None。
    """
    if isinstance(value, bool):  # bool 是 int 子类，必须先排除，避免 True 被当成 1.0
        return None
    if isinstance(value, (int, float)):
        number = float(value)
        return number if math.isfinite(number) else None  # 过滤 NaN/Inf，避免污染统计
    text = str(value or "").strip()
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None  # 含字母/标记的文本不是纯数字，交给 _reported_number 再提取
    return number if math.isfinite(number) else None


def _reported_number(value: object) -> float | None:
    """解析平台报表数值：纯数字直接返回，带质控标记时提取其中第一个数字部分，提不到返回 None。

    参数说明：
    - value：单元格原值（如 12.0、"526(H)"、"—"）。

    返回示例：
        _reported_number("526(H)") == 526.0；_reported_number("—") is None。
    """
    direct = _plain_number(value)
    if direct is not None:
        return direct
    # 用正则取第一个整数/小数（兼容负号与 .5 写法），例如 "526(H)" 取 526、"<0.5" 取 0.5
    match = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", str(value or ""))
    if match is None:
        return None
    number = float(match.group(0))
    return number if math.isfinite(number) else None


def _pollutant_cell(value: object) -> dict[str, object]:
    """把单个污染物单元格整理成台账存储结构：区分原始文本、纯数字、报表数值、质控标记，并计算有效值。

    参数说明：
    - value：官方小时表单元格值（纯数字如 28.0，或带质控标记如 "526(H)"、"—"）。

    字段说明：
    - value：报表可读数值（从文本中提取出的数字）；heatmap_value/raw_numeric：仅纯数字时才有值，供热力图使用。
    - quality_marker/quality_flag：去掉数字后的剩余标记（如 "(H)"）；is_plain_numeric：是否为纯数字。
    - manual_action/manual_value/manual_note：人工审核动作及备注，初始为 normal/None/""。
    - effective_value：按人工动作计算后的最终参与统计值。

    返回示例：
        _pollutant_cell("526(H)") 中 value=526.0、heatmap_value=None、quality_marker="(H)"、
        is_plain_numeric=False、effective_value=None（带标记值默认不当纯数字参与热力图）。
    """
    # ── 1/3 解析单元格文本，分别得到原始文本、纯数字和报表可读数值 ──
    raw_text = str(value if value is not None else "").strip()
    plain = _plain_number(value)  # 热力图仅使用纯数字；带标记值（如 526(H)）保留在 value 与 quality_marker 中。
    reported = _reported_number(value)
    marker: str | None = None

    # ── 2/3 若非纯数字，则把数字之外的部分识别为质控标记；完全没有数字时整个文本就是标记（如 "—"） ──
    # 若无法作为纯数字，则把"数字之外的部分"识别为质控标记（如 526(H) 里的 "(H)"）。
    if plain is None and raw_text:
        match = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", raw_text)
        if match is None:
            marker = raw_text
        else:
            marker = (raw_text[: match.start()] + raw_text[match.end() :]).strip() or None

    # ── 3/3 组装单元格字典并计算初始有效值（默认 normal 动作，取纯数字） ──
    cell = {
        "value": reported,
        "heatmap_value": plain,
        "raw_numeric": plain,
        "raw_text": raw_text,
        "quality_flag": marker,
        "quality_marker": marker,
        "is_plain_numeric": plain is not None,
        "manual_action": "normal",
        "manual_value": None,
        "manual_note": "",
    }
    cell["effective_value"] = effective_hourly_value(cell)
    return cell


# ── 3/8 官方表导入合并区（官方报表导入与来源合并） ──
def parse_four_station_official_export(
    path: Path,
    *,
    expected_stations: Sequence[str],
) -> list[dict[str, object]]:
    """解析平台导出的四站小时值 Excel，核对站点集合与重复时次，返回可入账的记录列表。

    参数说明：
    - path：四站小时值官方导出 .xls（如 下载数据/四国控站小时值_2026-08-27_01至2026-08-28_07.xls）。
    - expected_stations：期望的四个站点名（如 ("部陶研所", "老干部活动中心", "青少年活动中心", "兽医站")）。

    返回示例：
        [{"station": "部陶研所", "time": "2026-08-27T01:00:00",
          "pollutants": {"PM2.5": {"value": 12.0, "heatmap_value": 12.0, "is_plain_numeric": True,
          "manual_action": "normal", "effective_value": 12.0, "quality_marker": None}}}]
    """
    # ── 1/4 校验官方 BIFF8 格式，读整表并定位站点/时间/6 项污染物列 ──
    if not is_official_xls(path):
        raise StationHourlyLedgerError(f"不是平台官方导出的BIFF8 Excel：{path}")
    matrix = read_xls_matrix(path)
    header_index, headers = find_hourly_header(matrix, ("站点", "时间", *POLLUTANTS))
    station_index = find_hourly_column(headers, ("站点", "站点名称"))
    time_index = find_hourly_column(headers, ("时间", "数据时间"))
    pollutant_indexes = {
        pollutant: find_hourly_column(headers, (pollutant,)) for pollutant in POLLUTANTS
    }

    # ── 2/4 逐行读取表头以下数据区，跳过列数不够、站点为空或时间无法解析的行 ──
    expected_set = set(expected_stations)
    observed_stations: set[str] = set()  # 文件中实际出现的全部站点，用于核对是否恰好目标站
    seen: set[tuple[str, datetime]] = set()  # 已见过的 (站点, 时标)，拒绝重复行
    records: list[dict[str, object]] = []
    for row in matrix[header_index + 1 :]:
        # 末尾短行可能不足最大列下标，直接跳过避免 IndexError
        if max(station_index, time_index, *pollutant_indexes.values()) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_hourly_time(row[time_index])
        if not station or observation_time is None:
            continue
        observed_stations.add(station)
        if station not in expected_set:
            continue  # 非目标站只记入 observed_stations，最后统一判断范围是否有多余站点
        key = (station, observation_time)
        # 站点和观测时间共同标识一条记录，重复行不能用于填补其他时次。
        if key in seen:
            raise StationHourlyLedgerError(
                f"官方小时Excel存在重复记录：{station}/{observation_time.isoformat()}"
            )
        seen.add(key)

        # ── 3/4 把这一行 6 项污染物都转成单元格字典，累积进 records ──
        records.append(
            {
                "station": station,
                "time": observation_time.isoformat(),
                "pollutants": {
                    pollutant: _pollutant_cell(row[column])
                    for pollutant, column in pollutant_indexes.items()
                },
            }
        )

    # ── 4/4 核对站点集合与目标完全一致，且至少解析出 1 条记录 ──
    if observed_stations != expected_set:
        missing = sorted(expected_set - observed_stations)
        unexpected = sorted(observed_stations - expected_set)
        details = []
        if missing:
            details.append("缺少" + "、".join(missing))
        if unexpected:
            details.append("包含非目标站" + "、".join(unexpected[:5]))  # 多余站最多列前 5 个
        raise StationHourlyLedgerError(
            "官方小时Excel站点范围不是景德镇四国控站：" + "；".join(details)
        )
    if not records:
        raise StationHourlyLedgerError("官方小时Excel没有可入账的四站小时记录。")
    return records


def _sha256(path: Path) -> str:
    """供 import_four_station_official_export() 调用：按 1MB 分块计算报表文件 SHA-256（用于缓存前缀与导出登记去重）。

    返回示例：
        "9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08"
    """
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def merge_hourly_records(
    ledger: dict[str, object],
    records: Sequence[dict[str, object]],
    *,
    export_id: str,
    imported_at: str,
) -> dict[str, int]:
    """把一份解析出的四站小时记录合入内存台账：新增站时次、比较平台原始读数改值，并保留已有的人工审核动作。

    参数说明：
    - ledger：小时台账字典（原地更新 records 与 change_history）。
    - records：parse_four_station_official_export() 返回的记录列表。
    - export_id：本次来源导出文件的 SHA-256，写入记录的 source_exports。
    - imported_at：本次导入时间（ISO 字符串）。

    返回示例：
        {"inserted": 124, "changed": 0, "unchanged": 0} 表示 4 站×31 小时全部首次入账。
    """
    # ── 1/4 准备三项计数、记录表与变更历史列表 ──
    inserted = changed = unchanged = 0  # 新增/改值/未变条数
    ledger_records = ledger.setdefault("records", {})
    history = ledger.setdefault("change_history", [])

    # ── 2/4 逐条站时记录复制单元格并补齐人工状态字段 ──
    for item in records:
        station = str(item["station"])
        observation_time = str(item["time"])
        station_records = ledger_records.setdefault(station, {})
        previous = station_records.get(observation_time)
        pollutants = deepcopy(item["pollutants"])
        for cell in pollutants.values():
            _normalize_ledger_cell(cell)

        # ── 3/4 新站时次直接累计来源；已有站时次对比原始读数并继承旧的人工动作 ──
        if previous is None:
            inserted += 1
            source_exports = [export_id]
        else:
            source_exports = list(previous.get("source_exports", []))
            if export_id not in source_exports:
                source_exports.append(export_id)  # 同一时次可能由多次导出共同覆盖，保留全部来源编号
            previous_pollutants = previous.get("pollutants", {})
            previous_raw = {
                key: _raw_cell_snapshot(cell)
                for key, cell in previous_pollutants.items()
            }
            new_raw = {
                key: _raw_cell_snapshot(cell) for key, cell in pollutants.items()
            }
            # 对已有站点时次逐项比较原始读数，人工操作与平台更新分别保留。
            for pollutant, cell in pollutants.items():
                previous_cell = previous_pollutants.get(pollutant, {})
                # 人工动作属于用户审核结果，平台重导原始值后仍需沿用，不能重置为 normal
                cell["manual_action"] = _normalize_manual_action(
                    previous_cell.get("manual_action")
                )
                cell["manual_value"] = previous_cell.get("manual_value")
                cell["manual_note"] = str(
                    previous_cell.get("manual_note") or ""
                )
                cell["effective_value"] = effective_hourly_value(cell)
            if previous_raw == new_raw:
                unchanged += 1
            else:
                changed += 1
                history.append(
                    {
                        "change_type": "official_raw_update",
                        "station": station,
                        "time": observation_time,
                        "changed_at": imported_at,
                        "previous_pollutants": previous_raw,
                        "new_pollutants": new_raw,
                        "previous_source_export": previous.get("latest_source_export"),
                        "new_source_export": export_id,
                    }
                )

        # ── 4/4 用本次记录覆盖该站时次，并返回三项变更计数 ──
        station_records[observation_time] = {
            "pollutants": pollutants,
            "latest_source_export": export_id,
            "source_exports": source_exports,
            "updated_at": imported_at,
        }
    return {"inserted": inserted, "changed": changed, "unchanged": unchanged}


def import_four_station_official_export(
    *,
    ledger_path: Path,
    cache_root: Path,
    source_path: Path,
    expected_stations: Sequence[str],
    origin: str,
) -> dict[str, object]:
    """把一份四站小时官方导出件导入台账：已导入过的原文件直接复用登记，否则解析校验、复制进缓存并在写锁内合并保存。

    参数说明：
    - ledger_path：四站小时长期台账 JSON 路径。
    - cache_root：长期缓存根目录（下面按 四国控站小时/official 存副本）。
    - source_path：要导入的导出文件（已下载到本期目录或历史归档中的 .xls）。
    - expected_stations：期望站点清单（四个国控站名）。
    - origin：来源标记（如 "automatic_download"、"existing_daily_archive"、"manual_official_export"）。

    返回示例：
        {"status": "imported", "source_file": "四国控站小时值_2026-08-27_01至2026-08-28_07.xls",
         "cached_file": "长期数据缓存/每日五图/四国控站小时/official/9f86d081884c7d65_四国控站小时值_2026-08-27_01至2026-08-28_07.xls",
         "export_id": "9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08",
         "inserted": 124, "changed": 0, "unchanged": 0}
    """
    # ── 1/4 记录原文件大小与修改时间，若来源登记中同路径同指纹且缓存仍在，直接返回已导入 ──
    source_path = source_path.resolve()
    stat = source_path.stat()
    source_key = str(source_path)
    fingerprint = {"size": stat.st_size, "mtime_ns": stat.st_mtime_ns}  # 不读内容即可判断原文件是否换过
    ledger = load_hourly_ledger(ledger_path)
    previous_source = ledger["source_registry"].get(source_key)
    if isinstance(previous_source, dict) and all(
        previous_source.get(key) == value for key, value in fingerprint.items()
    ):
        cached = Path(str(previous_source.get("cached_file", "")))
        if cached.is_file():
            return {
                "status": "already_imported",
                "source_file": source_key,
                "cached_file": str(cached),
                "inserted": 0,
                "changed": 0,
                "unchanged": 0,
            }

    # ── 2/4 解析并校验整份导出表，再计算文件 SHA-256 作为缓存前缀和导出登记键 ──
    records = parse_four_station_official_export(
        source_path, expected_stations=expected_stations
    )
    digest = _sha256(source_path)

    # ── 3/4 写锁内重读台账，先复制原件到长期缓存，再合并记录并登记导出件与来源 ──
    # 解析期间其他任务可能已经写入新的小时或人工值，提交时重新读取。
    # 解析报表期间其他进程可能已经更新台账，持锁后再决定写入哪些记录。
    with ledger_write_lock(ledger_path):
        ledger = load_hourly_ledger(ledger_path)
        cache_dir = cache_root.resolve() / "四国控站小时" / "official"
        cache_dir.mkdir(parents=True, exist_ok=True)
        cached_path = cache_dir / f"{digest[:16]}_{source_path.name}"
        if not cached_path.is_file():
            shutil.copy2(source_path, cached_path)  # 同指纹缓存已存在时不覆盖，减少写入
        imported_at = datetime.now(timezone.utc).astimezone().isoformat()
        summary = merge_hourly_records(
            ledger, records, export_id=digest, imported_at=imported_at
        )
        times = sorted(str(item["time"]) for item in records)  # 排序后取最早/最晚时标登记窗口
        ledger["official_exports"][digest] = {
            "sha256": digest,
            "cached_file": str(cached_path.resolve()),
            "original_source_file": source_key,
            "original_name": source_path.name,
            "origin": origin,
            "registered_at": imported_at,
            "start_time": times[0],
            "end_time": times[-1],
            "stations": list(expected_stations),
            "record_count": len(records),
        }
        ledger["source_registry"][source_key] = {
            **fingerprint,
            "sha256": digest,
            "cached_file": str(cached_path.resolve()),
            "imported_at": imported_at,
        }
        save_hourly_ledger(ledger_path, ledger)

    # ── 4/4 返回本次导入摘要（状态 imported 含 export_id 与合并计数） ──
    return {
        "status": "imported",
        "source_file": source_key,
        "cached_file": str(cached_path.resolve()),
        "export_id": digest,
        **summary,
    }


# ── 4/8 人工质控与有效值区（人工操作、有效值与原始证据） ──
def _normalize_manual_action(value: object) -> str:
    """把人工动作文本规范为小写并校验只能是 normal/exclude/replace，空值按 normal，未知值直接抛错。

    参数说明：
    - value：台账或人工表里的 manual_action 原始值（可能为 None、空串或带大小写）。

    返回示例：
        _normalize_manual_action(" Exclude ") == "exclude"；_normalize_manual_action(None) == "normal"。
    """
    action = str(value or "normal").strip().lower()
    if not action:
        action = "normal"  # 空字符串同样视为不做人工处理
    if action not in MANUAL_ACTIONS:
        raise StationHourlyLedgerError(
            f"小时人工动作只允许normal/exclude/replace，收到：{value}"
        )
    return action


def _finite_manual_number(value: object) -> float | None:
    """解析人工替换值：None 或空串表示未填返回 None，其余必须能转成有限纯数字，否则抛台账异常。

    参数说明：
    - value：人工动作记录里的 manual_value（如 18.5、"21.0" 或 None）。

    返回示例：
        _finite_manual_number("18.5") == 18.5；_finite_manual_number(None) is None；
        _finite_manual_number("abc") 抛 StationHourlyLedgerError。
    """
    if value is None or value == "":
        return None  # 未填写替换值（normal/exclude 动作不需要）
    number = _plain_number(value)
    if number is None:
        raise StationHourlyLedgerError(f"小时人工替换值不是有效数字：{value}")
    return number


def effective_hourly_value(cell: dict[str, object]) -> float | None:
    """按单元格的人工动作计算最终参与统计的有效小时值：exclude 返回 None，replace 取人工值，normal 取纯数字原始值。

    参数说明：
    - cell：_pollutant_cell() 生成的污染物单元格字典（需含 manual_action/manual_value/raw_numeric）。

    返回示例：
        manual_action="normal" 且 raw_numeric=12.0 时返回 12.0；
        manual_action="exclude" 返回 None；manual_action="replace" 且 manual_value=21.0 返回 21.0。
    """
    action = _normalize_manual_action(cell.get("manual_action"))
    if action == "exclude":
        return None  # 人工剔除：不参与日均/制图统计
    if action == "replace":
        value = _finite_manual_number(cell.get("manual_value"))
        if value is None:
            raise StationHourlyLedgerError("小时人工动作replace缺少manual_value。")
        return value
    # normal：只认纯数字原始值（带质控标记的单元格 heatmap_value/raw_numeric 为 None，不算有效值）
    raw_numeric = cell.get("raw_numeric", cell.get("heatmap_value"))
    return _plain_number(raw_numeric)


def _normalize_ledger_cell(cell: dict[str, object]) -> None:
    """原地补齐旧台账单元格可能缺少的 raw_numeric/quality_marker/manual_* 字段，并重算 effective_value。

    参数说明：
    - cell：单个污染物单元格字典（来自 load_hourly_ledger() 或 merge_hourly_records()）。

    副作用示例：缺 manual_action 时补 "normal"，缺 manual_value 时补 None，并刷新 effective_value。
    """
    cell.setdefault("raw_numeric", cell.get("heatmap_value"))  # 兼容早期版本只存 heatmap_value 的单元格
    cell.setdefault("quality_marker", cell.get("quality_flag"))  # 兼容早期只存 quality_flag 的字段名
    cell["manual_action"] = _normalize_manual_action(cell.get("manual_action"))
    cell.setdefault("manual_value", None)
    cell.setdefault("manual_note", "")
    cell["effective_value"] = effective_hourly_value(cell)


def _raw_cell_snapshot(cell: dict[str, object]) -> dict[str, object]:
    """供 merge_hourly_records() 调用：只复制单元格的 7 个平台原始字段，用于比较新旧读数并写入变更历史。

    参数说明：
    - cell：单个污染物单元格字典；不含 manual_action/manual_value 等人工审核字段。

    返回示例：
        {"value": 526.0, "heatmap_value": None, "raw_numeric": None, "raw_text": "526(H)",
         "quality_flag": "(H)", "quality_marker": "(H)", "is_plain_numeric": False}
    """
    return {
        key: deepcopy(cell.get(key))
        for key in (
            "value",
            "heatmap_value",
            "raw_numeric",
            "raw_text",
            "quality_flag",
            "quality_marker",
            "is_plain_numeric",
        )
    }


def apply_manual_quality_actions(
    ledger: dict[str, object],
    actions: Sequence[dict[str, object]],
    *,
    source_workbook: Path,
    imported_at: str | None = None,
) -> dict[str, object]:
    """把人工审核工作簿导出的逐项动作应用到已入账小时单元格，登记变化历史并返回摘要与当前有效动作清单。

    参数说明：
    - ledger：小时台账字典（原地修改 records 对应单元格的人工字段与 effective_value）。
    - actions：人工变更列表，每项含 station/observation_datetime/pollutant/manual_action/manual_value/manual_note。
    - source_workbook：人工审核 Excel 路径，写入每条变化历史。
    - imported_at：可选应用时间（ISO 字符串），不传取当前本地时间。

    返回示例：
        {"status": "imported", "source_workbook": "空气质量数据台账/2026/景德镇四国控站小时值台账_2026.xlsx",
         "changed": 2, "unchanged": 369, "active_actions": [{"station": "部陶研所",
         "observation_datetime": "2026-08-27T03:00:00", "pollutant": "PM2.5", "manual_action": "replace",
         "manual_value": 21.0, "manual_note": "复核后替换", "effective_value": 21.0}]}
    """
    # ── 1/4 准备应用时间、历史列表、变更计数与当前仍有动作的清单 ──
    applied_at = imported_at or datetime.now(timezone.utc).astimezone().isoformat()
    history = ledger.setdefault("change_history", [])
    changed = unchanged = 0
    current_actions: list[dict[str, object]] = []

    # ── 2/4 逐项定位站时污染物单元格，校验动作与替换值合法性 ──
    for item in actions:
        station = str(item.get("station", "")).strip()
        observation_time = str(item.get("observation_datetime", "")).strip()
        pollutant = str(item.get("pollutant", "")).strip().upper()
        try:
            cell = ledger["records"][station][observation_time]["pollutants"][pollutant]
        except KeyError as exc:
            raise StationHourlyLedgerError(
                "小时人工记录找不到对应raw："
                f"{station}/{observation_time}/{pollutant}"
            ) from exc
        action = _normalize_manual_action(item.get("manual_action"))
        manual_value = _finite_manual_number(item.get("manual_value"))
        # 替换动作需要明确的人工数值，其他动作不能把旧替换值继续当作有效输入。
        if action == "replace" and manual_value is None:
            raise StationHourlyLedgerError(
                f"小时人工动作replace缺少替换值：{station}/{observation_time}/{pollutant}"
            )
        # 只有 replace 保留人工数值；normal/exclude 把 manual_value 清空，防止旧替换值残留误导
        if action != "replace":
            manual_value = None
        note = str(item.get("manual_note") or "").strip()

        # ── 3/4 记录改前人工状态，写入新动作并重算有效值；状态有变才追加变化历史 ──
        previous = {
            "manual_action": _normalize_manual_action(cell.get("manual_action")),
            "manual_value": cell.get("manual_value"),
            "manual_note": str(cell.get("manual_note") or ""),
            "effective_value": effective_hourly_value(cell),
        }
        cell["manual_action"] = action
        cell["manual_value"] = manual_value
        cell["manual_note"] = note
        cell["effective_value"] = effective_hourly_value(cell)
        current = {
            "manual_action": action,
            "manual_value": manual_value,
            "manual_note": note,
            "effective_value": cell["effective_value"],
        }
        if previous == current:
            unchanged += 1
        else:
            changed += 1
            history.append(
                {
                    "change_type": "manual_hourly_quality_control",
                    "station": station,
                    "time": observation_time,
                    "pollutant": pollutant,
                    "changed_at": applied_at,
                    "raw_text": cell.get("raw_text"),
                    "raw_numeric": cell.get("raw_numeric"),
                    "quality_marker": cell.get("quality_marker"),
                    "previous_manual": previous,
                    "new_manual": current,
                    "source_workbook": str(source_workbook.resolve()),
                }
            )

        # ── 4/4 汇总仍带人工动作或备注的单元格，供回写 Excel 时保留这些行 ──
        if action != "normal" or manual_value is not None or note:
            current_actions.append(
                {
                    "station": station,
                    "observation_datetime": observation_time,
                    "pollutant": pollutant,
                    **current,
                }
            )
    return {
        "status": "imported",
        "source_workbook": str(source_workbook.resolve()),
        "changed": changed,
        "unchanged": unchanged,
        "active_actions": current_actions,
    }


# ── 5/8 人工确认表导入导出区（年度人工确认工作簿导入导出） ──
def station_hourly_workbook_path(project_dir: Path, year: int) -> Path:
    """拼出指定年份四站小时人工审核工作簿的默认路径。

    返回示例：
        station_hourly_workbook_path(Path("D:/项目"), 2026)
        -> Path("D:/项目/空气质量数据台账/2026/景德镇四国控站小时值台账_2026.xlsx")
    """
    return (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"景德镇四国控站小时值台账_{year}.xlsx"
    )


def _find_node_executable() -> str:
    """供小时台账导入/导出函数调用：查找运行人工审核工作簿脚本所需的 Node.js，找不到时抛出本模块异常。"""
    node = find_node_executable()
    if node:
        return node
    raise StationHourlyLedgerError("没有找到Node.js，无法读写四站小时人工Excel台账。")


def import_excel_manual_quality_actions(
    *,
    project_dir: Path,
    ledger_path: Path,
    year: int,
    workbook_path: Path | None = None,
) -> dict[str, object]:
    """调用 Node 导入脚本从年度人工审核 Excel 读取人工动作差异，在台账写锁内应用并按需保存，返回变更摘要。

    参数说明：
    - project_dir / ledger_path / year：项目根目录、四站小时长期台账 JSON 与人工工作簿年份。
    - workbook_path：可选自定义人工审核工作簿路径；工作簿尚未创建时返回 workbook_not_created，不报错。

    返回示例：
        {"status": "imported", "source_workbook": "空气质量数据台账/2026/景德镇四国控站小时值台账_2026.xlsx",
         "changed": 2, "unchanged": 369, "active_actions": [{"station": "部陶研所",
         "observation_datetime": "2026-08-27T03:00:00", "pollutant": "PM2.5", "manual_action": "replace",
         "manual_value": 21.0, "manual_note": "复核后替换", "effective_value": 21.0}], "inspected_row_count": 371}
    """
    # ── 1/4 确定人工审核工作簿路径；不存在直接返回未创建摘要，台账必须已存在 ──
    workbook_path = workbook_path or station_hourly_workbook_path(project_dir, year)
    if not workbook_path.is_file():
        return {
            "status": "workbook_not_created",
            "source_workbook": str(workbook_path.resolve()),
            "changed": 0,
            "unchanged": 0,
            "active_actions": [],
        }
    if not ledger_path.is_file():
        raise StationHourlyLedgerError(f"缺少景德镇四国控站小时长期台账：{ledger_path}")

    # ── 2/4 定位 Node 导入脚本与 Node，准备带进程号的临时差异 JSON 与环境变量 ──
    importer = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "import_station_hourly_manual_ledger.mjs"
    )
    if not importer.is_file():
        raise StationHourlyLedgerError(f"缺少四站小时人工Excel导入器：{importer}")
    # 每次导入用带进程号的临时 JSON 承接 Node 计算结果，finally 里必定清理，避免跨进程撞名
    import_json = ledger_path.with_suffix(f".manual-import-{os.getpid()}.json")
    environment = os.environ.copy()
    environment.update(
        {
            "STATION_HOURLY_LEDGER_XLSX": str(workbook_path.resolve()),
            "STATION_HOURLY_LEDGER_JSON": str(ledger_path.resolve()),
            "STATION_HOURLY_MANUAL_IMPORT_JSON": str(import_json.resolve()),
        }
    )

    # ── 3/4 持台账写锁运行 Node 读取差异，重读台账应用人工动作；有变更才写回台账 ──
    # Node 对照当前台账计算人工差异，读取、计算和提交使用同一版台账。
    with ledger_write_lock(ledger_path):
        try:
            import_process_result = subprocess.run(
                [_find_node_executable(), str(importer)],
                cwd=project_dir,
                env=environment,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",  # Node 报错含非 UTF-8 字节时替换，保留可读信息
                check=False,  # 手动判断退出码与结果文件，统一转中文异常
            )
            if import_process_result.returncode != 0 or not import_json.is_file():
                detail = (import_process_result.stderr or import_process_result.stdout).strip()
                raise StationHourlyLedgerError(
                    "读取四站小时人工Excel台账失败。请先保存并关闭Excel后重试："
                    f"{detail[-700:]}"
                )
            manual_import_payload = json.loads(import_json.read_text(encoding="utf-8"))
            ledger = load_hourly_ledger(ledger_path)
            manual_update_summary = apply_manual_quality_actions(
                ledger,
                manual_import_payload.get("changes", []),
                source_workbook=workbook_path,
            )
            manual_update_summary["inspected_row_count"] = int(manual_import_payload.get("inspected_row_count", 0))
            if manual_update_summary["changed"]:
                save_hourly_ledger(ledger_path, ledger)  # 无变化不写盘，避免无谓刷新更新时间

            # ── 4/4 返回应用摘要；finally 无论成功或抛错都删掉临时 JSON ──
            return manual_update_summary
        finally:
            import_json.unlink(missing_ok=True)


def export_station_hourly_manual_workbook(
    *,
    project_dir: Path,
    ledger_path: Path,
    year: int,
    workbook_path: Path | None = None,
    preview_path: Path | None = None,
) -> Path:
    """调用 Node 导出脚本，把小时台账写成年度人工审核工作簿（可选另存预览文件），返回主工作簿路径。

    参数说明：
    - project_dir / ledger_path / year：项目根目录、四站小时长期台账 JSON 与工作簿年份。
    - workbook_path：可选自定义人工审核工作簿输出路径，不传用 station_hourly_workbook_path()。
    - preview_path：可选的附加预览输出路径，传入时通过环境变量 STATION_HOURLY_LEDGER_PREVIEW 交给脚本。

    返回示例：
        Path("D:/项目/空气质量数据台账/2026/景德镇四国控站小时值台账_2026.xlsx")
    """
    # ── 1/4 检查台账 JSON 是否存在，并确定人工工作簿与导出脚本路径 ──
    if not ledger_path.is_file():
        raise StationHourlyLedgerError(f"缺少景德镇四国控站小时长期台账：{ledger_path}")
    manual_workbook_path = workbook_path or station_hourly_workbook_path(project_dir, year)
    exporter = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "export_station_hourly_manual_ledger.mjs"
    )
    if not exporter.is_file():
        raise StationHourlyLedgerError(f"缺少四站小时人工Excel导出器：{exporter}")

    # ── 2/4 创建输出目录，组装环境变量；传了 preview_path 才附加预览路径 ──
    manual_workbook_path.parent.mkdir(parents=True, exist_ok=True)
    environment = os.environ.copy()
    environment.update(
        {
            "STATION_HOURLY_LEDGER_JSON": str(ledger_path.resolve()),
            "STATION_HOURLY_LEDGER_XLSX": str(manual_workbook_path.resolve()),
            "STATION_HOURLY_LEDGER_YEAR": str(year),
        }
    )
    if preview_path is not None:
        environment["STATION_HOURLY_LEDGER_PREVIEW"] = str(preview_path.resolve())

    # ── 3/4 运行 Node 导出脚本（check=False 由下方检查退出码与目标文件） ──
    completed = subprocess.run(
        [_find_node_executable(), str(exporter)],
        cwd=project_dir,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",  # 输出含非 UTF-8 字节时替换，避免解码失败
        check=False,
    )

    # ── 4/4 退出码非 0 或主工作簿未生成即失败，只取末尾 700 字报错 ──
    if completed.returncode != 0 or not manual_workbook_path.is_file():
        detail = (completed.stderr or completed.stdout).strip()
        raise StationHourlyLedgerError(f"四站小时人工Excel台账更新失败：{detail[-700:]}")
    return manual_workbook_path


# ── 6/8 小时窗口检查区（小时窗口、完整性、输出和仅本地读取） ──
def build_expected_window_hours(start_date: date, end_date: date) -> list[datetime]:
    """生成统计窗口应有的 31 个整点：从 start_date 01:00 起每小时一个，直到 end_date 07:00。

    参数说明：
    - start_date：统计日（首日）。
    - end_date：截止日；必须满足“首日 01:00 起连续 31 小时 = 截止日 07:00”，否则抛异常。

    返回示例：
        build_expected_window_hours(date(2026, 8, 27), date(2026, 8, 28)) 返回 31 项，首项为
        datetime(2026, 8, 27, 1, 0)，第二项为 datetime(2026, 8, 27, 2, 0)，末项为 datetime(2026, 8, 28, 7, 0)。
    """
    # 四站小时查询固定为 31 个整点：统计日 01:00～23:00 加次日 00:00～07:00
    hours = [
        datetime.combine(start_date, time(hour=1)) + timedelta(hours=index)
        for index in range(31)
    ]
    # 最后一个整点必须正好落在 end_date 07:00，否则说明起止日期不是相差一天的合法窗口
    if hours[-1] != datetime.combine(end_date, time(hour=7)):
        raise StationHourlyLedgerError("四站小时窗口必须为统计日01时至次日07时。")
    return hours


def query_hourly_records(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_time: datetime,
    end_time: datetime,
) -> dict[str, dict[datetime, dict[str, object]]]:
    """按站点和闭区间时间窗从台账复制小时记录（返回深拷贝，避免下游修改污染台账）。

    参数说明：
    - ledger：四站小时台账字典。
    - stations：要查询的站点名序列。
    - start_time / end_time：包含首尾的 datetime 窗口边界。

    返回示例：
        {"部陶研所": {datetime(2026, 8, 27, 1, 0): {"pollutants": {"PM2.5": {"value": 12.0,
         "effective_value": 12.0, "manual_action": "normal"}}, "latest_source_export": "9f86d081884c7d65"}}}
    """
    result: dict[str, dict[datetime, dict[str, object]]] = {}
    for station in stations:
        station_result: dict[datetime, dict[str, object]] = {}
        for time_key, record in ledger.get("records", {}).get(station, {}).items():
            observation_time = datetime.fromisoformat(time_key)
            if start_time <= observation_time <= end_time:
                station_result[observation_time] = deepcopy(record)
        result[station] = station_result
    return result


def check_hourly_window_coverage(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    require_source_files: bool = True,
) -> dict[str, object]:
    """检查指定窗口内“站点×小时”记录是否齐全，并按需核对每条记录指向的官方来源导出件是否仍在缓存磁盘上。

    参数说明：
    - ledger：四站小时台账字典。
    - stations：目标站点序列（通常四个国控站）。
    - start_date / end_date：窗口起止日期（必须构成 31 小时窗口）。
    - require_source_files：True（在线复用/出图）要求来源编号与缓存文件齐全；False（纯离线读取）只要求记录齐全。

    返回示例：
        {"complete": True, "record_complete": True, "requires_source_files": True,
         "expected_record_count": 124, "missing_record_count": 0, "missing_records": [],
         "source_exports": ["9f86d081884c7d659a2feaa0c55ad015a3bf4f1b2b0b822cd15d6c15b0f00a08"],
         "cached_source_files": ["长期数据缓存/每日五图/四国控站小时/official/9f86d081884c7d65_四国控站小时值_2026-08-27.xls"],
         "missing_source_exports": [], "missing_source_records": []}
    """
    # ── 1/3 生成 31 个预期整点，准备缺记录列表、来源编号集合与缺来源记录列表 ──
    hours = build_expected_window_hours(start_date, end_date)
    missing: list[dict[str, str]] = []
    export_ids: set[str] = set()
    missing_source_records = []

    # ── 2/3 逐站点逐整点检查台账记录，并收集其 latest_source_export 编号 ──
    for station in stations:
        station_records = ledger.get("records", {}).get(station, {})
        for observation_time in hours:
            record = station_records.get(observation_time.isoformat())
            if record is None:
                missing.append(
                    {"station": station, "time": observation_time.isoformat()}
                )
            elif record.get("latest_source_export"):
                export_ids.add(str(record["latest_source_export"]))
            else:
                # 有小时值但没有来源编号，离线仍可用，在线复用须补齐证据。
                missing_source_records.append({"station": station, "time": observation_time.isoformat()})

    # ── 3/3 核对用到的来源导出件：登记存在且缓存文件在磁盘上才算可用；汇总完整性各字段 ──
    # 除逐站逐时检查外，还需核实记录所指的来源文件是否可用。
    cached_sources = []
    missing_source_exports = []
    exports = ledger.get("official_exports", {})
    for export_id in sorted(export_ids):
        item = exports.get(export_id)
        cached = Path(str(item.get("cached_file", ""))) if isinstance(item, dict) else Path()
        if isinstance(item, dict) and cached.is_file():
            cached_sources.append(str(cached.resolve()))
        else:
            missing_source_exports.append(export_id)
    record_complete = not missing
    return {
        "complete": record_complete and (
            not require_source_files or not (missing_source_exports or missing_source_records)
        ),
        "record_complete": record_complete,
        "requires_source_files": require_source_files,
        "expected_record_count": len(stations) * len(hours),
        "missing_record_count": len(missing),
        "missing_records": missing,
        "source_exports": sorted(export_ids),
        "cached_source_files": cached_sources,
        "missing_source_exports": missing_source_exports,
        "missing_source_records": missing_source_records,
    }


def build_hourly_payload_from_ledger(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    require_source_files: bool = True,
) -> dict[str, object]:
    """检查窗口完整后，把台账数据排成每日图表使用的 6 项污染物小时输入结构。

    参数说明：
    - ledger：四站小时台账字典。
    - stations / start_date / end_date：目标站点与 31 小时窗口起止日期。
    - require_source_files：是否同时要求来源导出件仍在缓存中（True 为在线复用口径）。

    返回示例：
        {"start_date": "2026-08-27", "end_date": "2026-08-28", "stations": ["部陶研所", "老干部活动中心"],
         "hours": [{"time": "2026-08-27T01:00:00", "label": "01时"}, {"time": "2026-08-27T02:00:00", "label": "02时"}],
         "pollutants": {"PM2.5": [{"station": "部陶研所", "values": [12.0, 13.0]}, {"station": "老干部活动中心", "values": [15.0, 16.0]}]},
         "source": "站点监测数据查询／小时值／景德镇四个十五五国控站"}
    """
    status = check_hourly_window_coverage(
        ledger,
        stations=stations,
        start_date=start_date,
        end_date=end_date,
        require_source_files=require_source_files,
    )
    # 只要有一条记录缺失/缺来源编号/缓存文件丢失，就阻止组装，报出三类原因数量
    if not status["complete"]:
        raise StationHourlyLedgerError(
            f"四站小时台账窗口不完整：缺{status['missing_record_count']}条记录，"
            f"{len(status['missing_source_records'])}条无来源编号，"
            f"{len(status['missing_source_exports'])}份来源文件未找到。"
        )
    return _assemble_hourly_chart_payload(ledger, stations, start_date, end_date)


# ── 7/8 图表窗口排序区（把已确认完整的小时窗口排成每日图表需要的顺序） ──
def _assemble_hourly_chart_payload(
    ledger: dict[str, object], stations: Sequence[str], start_date: date, end_date: date,
) -> dict[str, object]:
    """把已确认完整的窗口按 31 小时顺序排成制图输入：每种污染物按站点列出有效值序列，并附时标与中文标签。

    参数说明：
    - ledger：已通过 check_hourly_window_coverage() 的小时台账字典（缺记录会在取值时报 KeyError）。
    - stations / start_date / end_date：目标站点与窗口起止日期。

    返回示例：
        {"start_date": "2026-08-27", "end_date": "2026-08-28", "stations": ["部陶研所", "老干部活动中心"],
         "hours": [{"time": "2026-08-27T01:00:00", "label": "01时"}, {"time": "2026-08-27T02:00:00", "label": "02时"}],
         "pollutants": {"PM2.5": [{"station": "部陶研所", "values": [12.0, 13.0]}, {"station": "老干部活动中心", "values": [15.0, 16.0]}]},
         "source": "站点监测数据查询／小时值／景德镇四个十五五国控站"}
    """
    hours = build_expected_window_hours(start_date, end_date)
    pollutants: dict[str, list[dict[str, object]]] = {}
    for pollutant in POLLUTANTS:
        pollutant_rows: list[dict[str, object]] = []
        for station in stations:
            station_records = ledger["records"][station]
            pollutant_rows.append(
                {
                    "station": station,
                    "values": [
                        effective_hourly_value(
                            station_records[item.isoformat()]["pollutants"][pollutant]
                        )
                        for item in hours
                    ],
                }
            )
        pollutants[pollutant] = pollutant_rows
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "stations": list(stations),
        "hours": [
            {"time": item.isoformat(), "label": f"{item:%H}时"} for item in hours
        ],
        "pollutants": pollutants,
        "source": "站点监测数据查询／小时值／景德镇四个十五五国控站",
    }


def get_hourly_payload_offline(
    *,
    ledger_path: Path,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
) -> tuple[dict[str, object], dict[str, object]]:
    """纯离线读取四站小时台账：只要求窗口内记录齐全（不要求来源文件仍在），返回制图输入与离线审计字典。

    参数说明：
    - ledger_path：四站小时长期台账 JSON 路径，文件不存在直接报错。
    - stations / start_date / end_date：目标站点与 31 小时窗口起止日期。

    返回示例：
        ({"start_date": "2026-08-27", "pollutants": {"PM2.5": [{"station": "部陶研所", "values": [12.0, 13.0]}]}},
         {"status": "read_continuous_hourly_ledger_offline", "offline": True, "downloaded": False,
          "ledger_file": "空气质量数据台账/系统台账/景德镇四国控站小时台账.json",
          "window": {"complete": True, "record_complete": True, "missing_record_count": 0}})
    """
    if not ledger_path.is_file():
        raise StationHourlyLedgerError(f"缺少景德镇四国控站小时长期台账：{ledger_path}")
    ledger = load_hourly_ledger(ledger_path)
    status = check_hourly_window_coverage(
        ledger,
        stations=stations,
        start_date=start_date,
        end_date=end_date,
        require_source_files=False,  # 离线只核对记录是否齐全，缓存原始文件缺失不影响出图
    )
    if not status["record_complete"]:
        samples = [
            f"{item['station']}/{item['time']}"
            for item in status["missing_records"][:5]
        ]  # 最多列 5 条缺失样本，避免报错过长
        suffix = "等" if status["missing_record_count"] > 5 else ""
        raise StationHourlyLedgerError(
            "景德镇四国控站小时长期台账窗口不完整，缺少"
            f"{'、'.join(samples)}{suffix}，共{status['missing_record_count']}条。"
        )
    payload = _assemble_hourly_chart_payload(ledger, stations, start_date, end_date)
    return payload, {
        "status": "read_continuous_hourly_ledger_offline",
        "offline": True,
        "downloaded": False,
        "ledger_file": str(ledger_path.resolve()),
        "window": status,
    }


# ── 8/8 历史补数与窗口取材区（历史归档、手动补数和正式窗口取材） ──
def bootstrap_hourly_ledger_from_archives(
    *,
    ledger_path: Path,
    cache_root: Path,
    archive_roots: Iterable[Path],
    expected_stations: Sequence[str],
) -> dict[str, object]:
    """扫描历史归档目录中的四国控站小时值文件，按修改时间从旧到新逐份导入台账，返回导入/跳过计数。

    参数说明：
    - ledger_path / cache_root：小时台账 JSON 与长期缓存根目录。
    - archive_roots：历史归档根目录集合，会递归查找 四国控站小时值_*.xls。
    - expected_stations：目标四站清单。

    返回示例：
        {"candidate_count": 3, "imported": 2, "skipped": 1}（跳过的是已导入过且未变更的文件）
    """
    candidates: list[Path] = []
    for root in archive_roots:
        if root.is_dir():
            candidates.extend(root.rglob("四国控站小时值_*.xls"))
    # 去重后按修改时间从旧到新导入，后归档覆盖前归档时能正确保留最新读数
    candidates = sorted(
        {item.resolve() for item in candidates if item.is_file()},
        key=lambda item: (item.stat().st_mtime_ns, str(item)),
    )
    imported = skipped = 0
    for candidate in candidates:
        result = import_four_station_official_export(
            ledger_path=ledger_path,
            cache_root=cache_root,
            source_path=candidate,
            expected_stations=expected_stations,
            origin="existing_daily_archive",
        )
        if result["status"] == "already_imported":
            skipped += 1
        else:
            imported += 1
    return {"candidate_count": len(candidates), "imported": imported, "skipped": skipped}


def import_manual_hourly_exports(
    *,
    ledger_path: Path,
    cache_root: Path,
    manual_directory: Path,
    expected_stations: Sequence[str],
) -> list[dict[str, object]]:
    """扫描人工放入目录中的四国控站小时 Excel，逐个导入台账并返回每份的导入结果。

    参数说明：
    - ledger_path / cache_root：小时台账 JSON 与长期缓存根目录。
    - manual_directory：维护人员手动放入官方导出文件的目录；目录不存在返回空列表。
    - expected_stations：目标四站清单。

    返回示例：
        [{"status": "imported", "source_file": "四国控站小时值_2026-08-27.xls",
          "inserted": 124, "changed": 0, "unchanged": 0}]
    """
    if not manual_directory.is_dir():
        return []
    results = []
    for path in sorted(manual_directory.glob("四国控站小时*.xls")):
        results.append(
            import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=path,
                expected_stations=expected_stations,
                origin="manual_official_export",
            )
        )
    return results


def _copy_window_sources(
    ledger: dict[str, object],
    *,
    status: dict[str, object],
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    destination: Path,
) -> list[Path]:
    """供 acquire_four_station_hourly_window() 调用：把覆盖本次窗口的官方来源表复制到运行目录，返回复制后的路径列表。

    复制规则：
    - 优先在台账 official_exports 中找站点集合相同、起止时间完全覆盖窗口且缓存文件仍在的导出件，取登记时间最新的一份；
    - 找不到整份覆盖的导出件时，回退复制窗口涉及的全部缓存来源文件（第一份用 destination 本身，其余加 _缓存来源N 后缀）。

    参数说明：
    - ledger：小时台账字典（读取 official_exports 登记）。
    - status：check_hourly_window_coverage() 的检查结果（回退分支读取 cached_source_files）。
    - stations / start_date / end_date：目标站点清单与窗口起止日期。
    - destination：第一份来源文件要复制成的目标路径。

    返回示例：
        [Path("每日图表归档/2026-08-28/20260828_080905/下载数据/四国控站小时值_2026-08-27_01至2026-08-28_07.xls")]
    """
    # ── 1/3 以窗口首日 01:00 与末日 07:00 为边界，筛选能整份覆盖的已登记导出件 ──
    destination.parent.mkdir(parents=True, exist_ok=True)
    start_key = datetime.combine(start_date, time(hour=1)).isoformat()
    end_key = datetime.combine(end_date, time(hour=7)).isoformat()
    exports = ledger.get("official_exports", {})
    complete_exports = [
        item
        for item in exports.values()
        if isinstance(item, dict)
        and set(item.get("stations", [])) == set(stations)
        and str(item.get("start_time", "")) <= start_key
        and str(item.get("end_time", "")) >= end_key
        and Path(str(item.get("cached_file", ""))).is_file()
    ]
    # 多个导出件都覆盖时，取最近登记的一份
    complete_exports.sort(key=lambda item: str(item.get("registered_at", "")), reverse=True)

    # ── 2/3 有整份覆盖件只取这一份；否则回退为窗口涉及的全部缓存来源文件 ──
    source_paths = (
        [Path(str(complete_exports[0]["cached_file"]))]
        if complete_exports
        else [Path(item) for item in status["cached_source_files"]]
    )
    if not source_paths:
        raise StationHourlyLedgerError("四站小时台账有数据但找不到对应官方原始文件。")

    # ── 3/3 逐个复制到运行目录：第一份用目标文件名，其余在文件名中加序号区分 ──
    copied: list[Path] = []
    for index, source in enumerate(source_paths, start=1):
        target = (
            destination
            if index == 1
            else destination.with_name(
                f"{destination.stem}_缓存来源{index}{destination.suffix}"
            )
        )
        shutil.copy2(source, target)
        copied.append(target)
    return copied


def acquire_four_station_hourly_window(
    *,
    ledger_path: Path,
    cache_root: Path,
    archive_roots: Iterable[Path],
    manual_directory: Path,
    destination: Path,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    downloader: Callable[[Path], Path],
    include_payload: bool = True,
) -> tuple[Path, dict[str, object] | None, dict[str, object]]:
    """获取覆盖指定 31 小时窗口的四站小时数据：先复用本地归档/人工文件，不够才下载，最后返回来源文件、制图输入与审计信息。

    参数说明：
    - ledger_path / cache_root：四站小时长期台账 JSON 与长期缓存根目录。
    - archive_roots：历史归档根目录集合；manual_directory：人工放入目录。
    - destination：本次来源文件写入磁盘的目标路径（下载或复制到此）。
    - stations / start_date / end_date：四站清单与统计窗口（31 小时）。
    - downloader：前三种本地来源不完整时才调用的下载回调，接收 destination 返回实际文件路径。
    - include_payload：是否同时组装制图输入字典（False 时返回的 payload 为 None，供只需取数的调用方省一次组装）。

    返回示例：
        (Path("每日图表归档/2026-08-28/20260828_080905/下载数据/四国控站小时值_2026-08-27_01至2026-08-28_07.xls"),
         {"start_date": "2026-08-27", "end_date": "2026-08-28",
          "pollutants": {"PM2.5": [{"station": "部陶研所", "values": [12.0, 13.0]}]}},
         {"status": "reused_continuous_hourly_ledger", "downloaded": False,
          "bootstrap": {"candidate_count": 3, "imported": 0, "skipped": 3}, "manual_import_count": 0,
          "window_before": {"complete": True, "missing_record_count": 0},
          "archived_official_sources": ["每日图表归档/2026-08-28/20260828_080905/下载数据/四国控站小时值_2026-08-27_01至2026-08-28_07.xls"]})
    """
    # ── 1/4 先导入历史归档与人工目录中已有的小时导出件 ──
    bootstrap = bootstrap_hourly_ledger_from_archives(
        ledger_path=ledger_path,
        cache_root=cache_root,
        archive_roots=archive_roots,
        expected_stations=stations,
    )
    manual_imports = import_manual_hourly_exports(
        ledger_path=ledger_path,
        cache_root=cache_root,
        manual_directory=manual_directory,
        expected_stations=stations,
    )

    # ── 2/4 重读台账检查窗口是否已完整；完整则复制来源文件、按需组装制图输入并返回复用结果 ──
    ledger = load_hourly_ledger(ledger_path)
    status_before = check_hourly_window_coverage(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    if status_before["complete"]:
        copied = _copy_window_sources(
            ledger,
            status=status_before,
            stations=stations,
            start_date=start_date,
            end_date=end_date,
            destination=destination,
        )
        payload = _assemble_hourly_chart_payload(ledger, stations, start_date, end_date) if include_payload else None
        return copied[0], payload, {
            "status": "reused_continuous_hourly_ledger",
            "downloaded": False,
            "bootstrap": bootstrap,
            "manual_import_count": len(manual_imports),
            "window_before": status_before,
            "archived_official_sources": [str(item.resolve()) for item in copied],
        }

    # ── 3/4 本地材料未覆盖整窗口才下载：回调可能返回其他路径，需复制到 destination 后导入台账 ──
    # 本地材料未满足窗口要求才调用下载器，下载完成后仍需重新核对台账。
    downloaded = downloader(destination)
    if downloaded.resolve() != destination.resolve():
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(downloaded, destination)
    imported = import_four_station_official_export(
        ledger_path=ledger_path,
        cache_root=cache_root,
        source_path=destination,
        expected_stations=stations,
        origin="automatic_download",
    )

    # ── 4/4 导入后再次检查窗口：仍不完整直接报错；完整则按需组装并返回下载结果 ──
    ledger = load_hourly_ledger(ledger_path)
    status_after = check_hourly_window_coverage(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    if not status_after["complete"]:
        raise StationHourlyLedgerError(
            "四站小时官方文件已下载，但导入后窗口仍不完整："
            f"缺{status_after['missing_record_count']}条记录，"
            f"{len(status_after['missing_source_records'])}条无来源编号，"
            f"{len(status_after['missing_source_exports'])}份来源文件未找到。"
        )
    payload = _assemble_hourly_chart_payload(ledger, stations, start_date, end_date) if include_payload else None
    return destination, payload, {
        "status": "downloaded_full_window_as_safe_fallback",
        "downloaded": True,
        "bootstrap": bootstrap,
        "manual_import_count": len(manual_imports),
        "window_before": status_before,
        "window_after": status_after,
        "import": imported,
        "fallback_reason": "现有下载器按完整31小时窗口稳定导出；台账按站点+实际小时去重。",
        "archived_official_sources": [str(destination.resolve())],
    }
