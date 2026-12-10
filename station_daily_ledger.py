"""Persistent platform-official PM2.5 daily ledger for Jingdezhen's four stations.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块维护"景德镇四国控站的官方 PM2.5 日均台账"——按站点、按日期保存平台官方的
PM2.5 日值。结构与城市日值台账(city_daily_ledger.py)类似，但只存 raw 来源、只存 PM2.5
一个指标（不存 o3/aqi），也不涉及月度审核切换。

【台账顶层结构】(new_station_daily_ledger 建立)
  records         {站点: {日期: {pm25_raw, source_kind, source_file, ...}}}
  change_history  每次"值改变"的变更记录

【主要函数】
  基础读写      new_station_daily_ledger / load_station_daily_ledger / save_station_daily_ledger
  数据合并      merge_station_daily_source
  完整性检查    missing_station_daily_dates / contiguous_date_ranges
  数据物化      materialize_station_daily
  Excel 交互    export_station_daily_workbook（调 Node.js 导出）
============================================================================
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Iterable, Sequence


# [BEGINNER-GUIDE] 类 StationDailyLedgerError
# 作用：四站官方日均台账的专用异常，继承 RuntimeError。当台账格式错误、来源不合法、
#       数据不完整、缺导出器等时抛出。
class StationDailyLedgerError(RuntimeError):
    """Raised when official station daily values cannot safely enter the ledger."""


# [BEGINNER-GUIDE] 函数 new_station_daily_ledger()
# 作用：返回空台账的初始结构。
# 返回结果：dict。
def new_station_daily_ledger() -> dict[str, object]:
    return {
        "version": 1,
        "updated_at": None,
        "records": {},
        "change_history": [],
    }


# [BEGINNER-GUIDE] 函数 load_station_daily_ledger()
# 作用：读台账 JSON；文件不存在返回空台账；读取后校验格式并补齐可选键。
# 返回结果：台账 dict。
# 外部行为：读取 JSON 文件。
def load_station_daily_ledger(path: Path) -> dict[str, object]:
    if not path.is_file():
        return new_station_daily_ledger()
    payload = json.loads(path.read_text(encoding="utf-8"))
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise StationDailyLedgerError(f"四站官方日均台账格式不正确：{path}")
    payload.setdefault("change_history", [])
    return payload


# [BEGINNER-GUIDE] 函数 save_station_daily_ledger()
# 作用：原子写回台账（先写临时文件再 replace）。
# 返回结果：无；副作用是写 JSON 文件。
def save_station_daily_ledger(path: Path, ledger: dict[str, object]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)


# [BEGINNER-GUIDE] 函数 station_daily_workbook_path()
# 作用：按项目根和年份拼接"四站 PM2.5 日均台账 Excel"的路径。
# 返回结果：Excel 路径（Path）。
def station_daily_workbook_path(project_dir: Path, year: int) -> Path:
    return (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"景德镇四国控站PM2.5日均台账_{year}.xlsx"
    )


# [BEGINNER-GUIDE] 函数 merge_station_daily_source()
# 作用：把一份官方站点日均导出按"站点+日期"合并进台账，值变化时记历史。
#       与 merge_source 类似，但只接受 raw 来源、只存 PM2.5 一个指标。
# 谁调用：下载四站官方日均后的写入流程。
# 返回结果：合并统计 dict（inserted/changed/unchanged 等）。
def merge_station_daily_source(
    ledger: dict[str, object],                # 台账（原地修改）。
    rows: dict[str, dict[date, float | None]],  # 待合并数据 {站点: {日期: pm25值}}。
    *,
    source_file: Path,                       # 来源文件。
    query_start: date,                       # 查询起始日（用于过滤区间）。
    query_end: date,                         # 查询截止日。
    source_kind: str = "raw",                # 来源类型（当前只支持 raw）。
    downloaded_at: str | None = None,        # 下载时间（缺省用当前时间）。
) -> dict[str, object]:
    """Merge one official daily export by station/date and retain changed values."""
    # 步骤1：校验来源必须为 raw、区间合法。
    if source_kind != "raw":
        raise StationDailyLedgerError("四站官方日均台账当前只接受raw来源。")
    if query_end < query_start:
        raise StationDailyLedgerError("四站官方日均查询截止日不能早于起始日。")
    changed_at = downloaded_at or datetime.now(timezone.utc).astimezone().isoformat()
    source = str(source_file.resolve())
    records = ledger.setdefault("records", {})
    history = ledger.setdefault("change_history", [])
    inserted = changed = unchanged = 0
    # 步骤2：逐站点、逐日期合并（只处理查询区间内的日期）。
    for station, station_rows in rows.items():
        station_records = records.setdefault(station, {})
        for observation_date, value in station_rows.items():
            if not query_start <= observation_date <= query_end:
                continue
            key = observation_date.isoformat()
            previous = station_records.get(key)
            numeric = None if value is None else float(value)
            # 步骤3：三分类统计（首次→inserted；值变→changed记历史；没变→unchanged）。
            if previous is None:
                inserted += 1
            elif previous.get("pm25_raw") != numeric:
                changed += 1
                history.append(
                    {
                        "station": station,
                        "observation_date": key,
                        "changed_at": changed_at,
                        "previous_pm25_raw": previous["pm25_raw"],
                        "new_pm25_raw": numeric,
                        "previous_source_file": previous.get("source_file"),
                        "new_source_file": source,
                    }
                )
            else:
                unchanged += 1
            # 步骤4：写回该站点该日期的记录。
            station_records[key] = {
                "station": station,
                "observation_date": key,
                "pm25_raw": numeric,
                "source_kind": source_kind,
                "source_file": source,
                "source_download_time": changed_at,
                "source_query_start": query_start.isoformat(),
                "source_query_end": query_end.isoformat(),
                "last_updated_at": changed_at,
            }
    # 步骤5：返回合并统计。
    return {
        "inserted": inserted,
        "changed": changed,
        "unchanged": unchanged,
        "source_file": source,
        "query_start": query_start.isoformat(),
        "query_end": query_end.isoformat(),
    }


# [BEGINNER-GUIDE] 函数 missing_station_daily_dates()
# 作用：检查区间内每天是否所有站点都有记录，返回缺失日期列表。
# 谁调用：materialize_station_daily（物化前查完整性）。
# 返回结果：缺失日期列表（空列表表示完整）。
def missing_station_daily_dates(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],   # 站点集合。
    start_date: date,          # 区间起始。
    end_date: date,            # 区间截止。
) -> list[date]:
    """Return dates for which at least one required station record is absent."""
    if end_date < start_date:
        raise StationDailyLedgerError("四站官方日均查询截止日不能早于起始日。")
    records = ledger.get("records", {})
    missing: list[date] = []
    day = start_date
    # 逐天检查：只要有一个站点缺该天记录，就记为缺失。
    while day <= end_date:
        key = day.isoformat()
        if any(key not in records.get(station, {}) for station in stations):
            missing.append(day)
        day += timedelta(days=1)
    return missing


# [BEGINNER-GUIDE] 函数 contiguous_date_ranges()
# 作用：把一组日期合并成"连续日期区间"列表（如 [1,2,3,5,6] → [(1,3),(5,6)]）。
#       用于把缺失的零散日期聚成几段，便于提示和后续批量补齐。
# 返回结果：list[(起始日, 结束日)]。
def contiguous_date_ranges(days: Iterable[date]) -> list[tuple[date, date]]:
    ordered = sorted(set(days))
    if not ordered:
        return []
    ranges: list[tuple[date, date]] = []
    start = previous = ordered[0]
    # 遍历：遇到不连续的日期，就把上一段收尾、开始新一段。
    for day in ordered[1:]:
        if day != previous + timedelta(days=1):
            ranges.append((start, previous))
            start = day
        previous = day
    ranges.append((start, previous))
    return ranges


# [BEGINNER-GUIDE] 函数 materialize_station_daily()
# 作用：把台账物化成 {站点: {日期: pm25值}}，物化前先校验区间完整。
# 谁调用：需要四站官方日均数据的地方（生成站点日均内容）。
# 返回结果：{站点: {日期: float|None}}。
def materialize_station_daily(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
) -> dict[str, dict[date, float | None]]:
    # 步骤1：先查缺失日期，有缺失直接抛错（不返回不完整数据）。
    missing = missing_station_daily_dates(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    if missing:
        sample = "、".join(item.isoformat() for item in missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise StationDailyLedgerError(
            f"四站官方日均台账缺少{sample}{suffix}，共{len(missing)}个日期。"
        )
    # 步骤2：逐站点逐日期取出 pm25_raw 值。
    records = ledger["records"]
    result: dict[str, dict[date, float | None]] = {}
    for station in stations:
        result[station] = {}
        day = start_date
        while day <= end_date:
            value = records[station][day.isoformat()].get("pm25_raw")
            result[station][day] = None if value is None else float(value)
            day += timedelta(days=1)
    return result


# [BEGINNER-GUIDE] 函数 _node_executable()
# 作用：找 node 可执行文件（优先项目自带 node.exe，否则系统 PATH 里的 node）。
# 返回结果：node 路径字符串；找不到抛 StationDailyLedgerError。
def _node_executable() -> str:
    bundled = (
        Path.home()
        / ".cache"
        / "codex-runtimes"
        / "codex-primary-runtime"
        / "dependencies"
        / "node"
        / "bin"
        / "node.exe"
    )
    node = str(bundled) if bundled.is_file() else shutil.which("node")
    if not node:
        raise StationDailyLedgerError("没有找到Node.js，无法更新四站官方日均Excel台账。")
    return node


# [BEGINNER-GUIDE] 函数 export_station_daily_workbook()
# 作用：把四站官方日均台账 JSON 导出为只读 Excel（供人工查看），JSON 仍是机器数据源。
#       通过环境变量把台账/输出路径传给 Node 导出脚本。
# 谁调用：需要导出四站日均 Excel 的地方。
# 返回结果：导出的 xlsx 路径（Path）。
# 外部行为：启动 Node 子进程写 Excel。
def export_station_daily_workbook(
    *,
    project_dir: Path,                    # 项目根目录。
    ledger_path: Path,                    # 台账 JSON 路径。
    year: int,                            # 年份。
    workbook_path: Path | None = None,    # 输出 Excel 路径（缺省按年拼）。
) -> Path:
    """Export a read-only review workbook; JSON remains the machine source."""
    # 步骤1：校验台账存在，确定输出路径与导出脚本。
    if not ledger_path.is_file():
        raise StationDailyLedgerError(f"缺少四站官方日均长期台账：{ledger_path}")
    output = workbook_path or station_daily_workbook_path(project_dir, year)
    exporter = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "export_station_daily_ledger.mjs"
    )
    if not exporter.is_file():
        raise StationDailyLedgerError(f"缺少四站官方日均Excel导出器：{exporter}")
    output.parent.mkdir(parents=True, exist_ok=True)
    # 步骤2：通过环境变量把台账/输出/年份传给 Node 导出脚本。
    environment = os.environ.copy()
    environment.update(
        {
            "STATION_DAILY_LEDGER_JSON": str(ledger_path.resolve()),
            "STATION_DAILY_LEDGER_XLSX": str(output.resolve()),
            "STATION_DAILY_LEDGER_YEAR": str(year),
        }
    )
    # 步骤3：启动 Node 导出脚本；returncode!=0 或输出不存在则抛错。
    completed = subprocess.run(
        [_node_executable(), str(exporter)],
        cwd=project_dir,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    if completed.returncode != 0 or not output.is_file():
        detail = (completed.stderr or completed.stdout).strip()
        raise StationDailyLedgerError(f"四站官方日均Excel台账更新失败：{detail[-700:]}")
    return output
