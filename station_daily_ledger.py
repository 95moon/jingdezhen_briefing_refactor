# 导读：景德镇四个国控站 PM2.5 原始日均长期台账，按连续缺段补齐站点日值且不做月审切换。
"""Persistent platform-official PM2.5 daily ledger for Jingdezhen's four stations.

Stores raw-only PM2.5 daily records per station and date without monthly review switching.
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Iterable, Sequence


class StationDailyLedgerError(RuntimeError):
    """Raised when official station daily values cannot safely enter the ledger."""


# ── 新建、读取与保存 ──
def new_station_daily_ledger() -> dict[str, object]:
    return {
        "version": 1,
        "updated_at": None,
        "records": {},
        "change_history": [],
    }


def load_station_daily_ledger(path: Path) -> dict[str, object]:
    if not path.is_file():
        return new_station_daily_ledger()
    payload = json.loads(path.read_text(encoding="utf-8"))
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise StationDailyLedgerError(f"四站官方日均台账格式不正确：{path}")
    payload.setdefault("change_history", [])
    return payload


def save_station_daily_ledger(path: Path, ledger: dict[str, object]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)


# ── 站日合并、找缺日、合并连续区间与取值 ──
def merge_station_daily_source(
    ledger: dict[str, object],
    rows: dict[str, dict[date, float | None]],
    *,
    source_file: Path,
    query_start: date,
    query_end: date,
    source_kind: str = "raw",
    downloaded_at: str | None = None,
) -> dict[str, object]:
    """Merge one official daily export by station/date and retain changed values."""
    if source_kind != "raw":
        raise StationDailyLedgerError("四站官方日均台账当前只接受raw来源。")
    if query_end < query_start:
        raise StationDailyLedgerError("四站官方日均查询截止日不能早于起始日。")
    changed_at = downloaded_at or datetime.now(timezone.utc).astimezone().isoformat()
    source = str(source_file.resolve())
    station_records_by_name = ledger.setdefault("records", {})
    history = ledger.setdefault("change_history", [])
    inserted = changed = unchanged = 0
    for station, station_rows in rows.items():
        station_records = station_records_by_name.setdefault(station, {})
        for observation_date, value in station_rows.items():
            if not query_start <= observation_date <= query_end:
                continue
            observation_date_iso = observation_date.isoformat()
            previous = station_records.get(observation_date_iso)
            pm25_daily_mean = None if value is None else float(value)
            if previous is None:
                inserted += 1
            elif previous.get("pm25_raw") != pm25_daily_mean:
                changed += 1
                history.append(
                    {
                        "station": station,
                        "observation_date": observation_date_iso,
                        "changed_at": changed_at,
                        "previous_pm25_raw": previous["pm25_raw"],
                        "new_pm25_raw": pm25_daily_mean,
                        "previous_source_file": previous.get("source_file"),
                        "new_source_file": source,
                    }
                )
            else:
                unchanged += 1
            station_records[observation_date_iso] = {
                "station": station,
                "observation_date": observation_date_iso,
                "pm25_raw": pm25_daily_mean,
                "source_kind": source_kind,
                "source_file": source,
                "source_download_time": changed_at,
                "source_query_start": query_start.isoformat(),
                "source_query_end": query_end.isoformat(),
                "last_updated_at": changed_at,
            }
    return {
        "inserted": inserted,
        "changed": changed,
        "unchanged": unchanged,
        "source_file": source,
        "query_start": query_start.isoformat(),
        "query_end": query_end.isoformat(),
    }


def find_missing_station_daily_dates(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
) -> list[date]:
    """Return dates for which at least one required station record is absent."""
    if end_date < start_date:
        raise StationDailyLedgerError("四站官方日均查询截止日不能早于起始日。")
    records = ledger.get("records", {})
    missing_dates: list[date] = []
    day = start_date
    while day <= end_date:
        key = day.isoformat()
        if any(key not in records.get(station, {}) for station in stations):
            missing_dates.append(day)
        day += timedelta(days=1)
    return missing_dates


def contiguous_date_ranges(days: Iterable[date]) -> list[tuple[date, date]]:
    ordered = sorted(set(days))
    if not ordered:
        return []
    ranges: list[tuple[date, date]] = []
    start = previous = ordered[0]
    for day in ordered[1:]:
        if day != previous + timedelta(days=1):
            ranges.append((start, previous))
            start = day
        previous = day
    ranges.append((start, previous))
    return ranges


def materialize_station_daily(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
) -> dict[str, dict[date, float | None]]:
    missing = find_missing_station_daily_dates(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    if missing:
        sample = "、".join(item.isoformat() for item in missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise StationDailyLedgerError(
            f"四站官方日均台账缺少{sample}{suffix}，共{len(missing)}个日期。"
        )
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


# ── 查看表路径、运行环境与导出 ──
def station_daily_workbook_path(project_dir: Path, year: int) -> Path:
    return (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"景德镇四国控站PM2.5日均台账_{year}.xlsx"
    )


def _find_node_executable() -> str:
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


def export_station_daily_workbook(
    *,
    project_dir: Path,
    ledger_path: Path,
    year: int,
    workbook_path: Path | None = None,
) -> Path:
    """Export a read-only review workbook; JSON remains the machine source."""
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
    environment = os.environ.copy()
    environment.update(
        {
            "STATION_DAILY_LEDGER_JSON": str(ledger_path.resolve()),
            "STATION_DAILY_LEDGER_XLSX": str(output.resolve()),
            "STATION_DAILY_LEDGER_YEAR": str(year),
        }
    )
    completed = subprocess.run(
        [_find_node_executable(), str(exporter)],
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
