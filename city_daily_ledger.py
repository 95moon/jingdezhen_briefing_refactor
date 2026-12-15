# 导读：城市日均污染物长期台账，分别保存原始值与审核值、按每月10日规则切换并支持人工覆盖。
"""Persistent ledger for platform city daily pollutant observations.

Stores raw and reviewed daily values separately, switches prior months to reviewed values
from the 10th of each month via explicit review flags, and supports Excel/JSON manual overrides.
"""

from __future__ import annotations

import json
import math
import os
import subprocess
from copy import deepcopy
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

from runtime_tools import find_node_executable
from typing import Callable, Iterable

from data_paths import system_ledger_root
from local_file_io import ledger_write_lock, write_json_atomically
from pollutant_source_policy import PREVIOUS_MONTH_RAW_THROUGH_DAY


POLLUTANT_KEYS = ("pm25", "o3", "aqi")


class CityDailyLedgerError(RuntimeError):
    """Raised when the persistent city daily ledger is incomplete or invalid."""


@dataclass
class CityDailySyncResult:
    ledger: dict[str, object]
    stations: list[dict[str, str]]
    updates: list[dict[str, object]]
    monthly_review_record: dict[str, object] | None
    raw_path: Path
    reviewed_path: Path | None


# ── 创建、读取与保存城市台账 ──
def new_ledger() -> dict[str, object]:
    return {
        "version": 1,
        "updated_at": None,
        "records": {},
        "monthly_review_records": {},
        "change_history": [],
    }


def load_ledger(path: Path) -> dict[str, object]:
    if not path.is_file():
        return new_ledger()
    payload = json.loads(path.read_text(encoding="utf-8"))
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise CityDailyLedgerError(f"城市日值台账格式不正确：{path}")
    payload.setdefault("change_history", [])
    payload.setdefault("monthly_review_records", {})
    return payload


def save_ledger(path: Path, ledger: dict[str, object]) -> None:
    """Atomically replace the ledger after a successful source merge."""
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    write_json_atomically(path, ledger)


# ── 归一来源值、合并与按来源找缺日 ──
def _normalized_values(record: dict[str, float | None]) -> dict[str, float | None]:
    return {
        key: None if record.get(key) is None else float(record[key])
        for key in POLLUTANT_KEYS
    }


def merge_city_daily_source(
    ledger: dict[str, object],
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    source_kind: str,
    source_file: Path,
    missing_only: bool = False,
) -> dict[str, object]:
    """Merge one raw/reviewed platform export and retain changed-value history."""
    if source_kind not in {"raw", "reviewed"}:
        raise ValueError("source_kind must be raw or reviewed")
    merged_at = datetime.now(timezone.utc).astimezone().isoformat()
    records = ledger.setdefault("records", {})
    history = ledger.setdefault("change_history", [])
    inserted = changed = unchanged = 0
    raw_month_latest: dict[date, date] = {}
    for city, observations in daily.items():
        city_records = records.setdefault(city, {})
        for observation_date, observation in observations.items():
            day_record = city_records.setdefault(observation_date.isoformat(), {})
            previous = day_record.get(source_kind)
            if missing_only and previous is not None:
                continue
            # 简报来源未读取 O₃ 时，保留同一来源层最后入账的值。
            previous_values = previous["values"] if previous else {}
            daily_pollutant_values = _normalized_values({**previous_values, **observation})
            snapshot = {
                "values": daily_pollutant_values,
                "downloaded_at": merged_at,
                "source_file": str(source_file.resolve()),
            }
            if previous is None:
                inserted += 1
            elif previous.get("values") != daily_pollutant_values:
                changed += 1
                history.append(
                    {
                        "city": city,
                        "date": observation_date.isoformat(),
                        "source_kind": source_kind,
                        "changed_at": merged_at,
                        "previous_values": deepcopy(previous.get("values")),
                        "new_values": deepcopy(daily_pollutant_values),
                        "source_file": str(source_file.resolve()),
                    }
                )
            else:
                unchanged += 1
            day_record[source_kind] = snapshot
            if source_kind == "raw":
                month_start = observation_date.replace(day=1)
                raw_month_latest[month_start] = max(
                    observation_date,
                    raw_month_latest.get(month_start, observation_date),
                )
    for month_start, latest_raw_date in raw_month_latest.items():
        record_pending_monthly_review(
            ledger,
            month_start=month_start,
            latest_raw_date=latest_raw_date,
            source_file=source_file,
        )
    return {
        "source_kind": source_kind,
        "source_file": str(source_file.resolve()),
        "inserted": inserted,
        "changed": changed,
        "unchanged": unchanged,
    }


def find_missing_city_daily_dates(
    ledger: dict[str, object],
    *,
    cities: Iterable[str],
    start_date: date,
    end_date: date,
    source_kind: str,
) -> list[date]:
    records = ledger.get("records", {})
    city_list = tuple(cities)
    missing: list[date] = []
    day = start_date
    while day <= end_date:
        day_key = day.isoformat()
        if any(
            source_kind not in records.get(city, {}).get(day_key, {})
            for city in city_list
        ):
            missing.append(day)
        day += timedelta(days=1)
    return missing


# ── 月度审核待办、到期判断与完成登记 ──
# 每月审核切换到期日为次月 10 日。
def _next_month_review_due(month_start: date) -> date:
    if month_start.month == 12:
        return date(month_start.year + 1, 1, PREVIOUS_MONTH_RAW_THROUGH_DAY + 1)
    return date(month_start.year, month_start.month + 1, PREVIOUS_MONTH_RAW_THROUGH_DAY + 1)


def record_pending_monthly_review(
    ledger: dict[str, object],
    *,
    month_start: date,
    latest_raw_date: date,
    source_file: Path,
) -> dict[str, object]:
    """Ensure a raw month has an explicit pending-review flag in the ledger."""
    key = month_start.strftime("%Y-%m")
    records = ledger.setdefault("monthly_review_records", {})
    existing = records.get(key)
    # 已完成审核的月份保持 completed，不退回 pending。
    if isinstance(existing, dict) and existing.get("status") == "completed":
        return existing
    updated_at = datetime.now(timezone.utc).astimezone().isoformat()
    pending_review_record = {
        **(existing if isinstance(existing, dict) else {}),
        "month": key,
        "status": "pending",
        "refresh_required": True,
        "review_due_date": _next_month_review_due(month_start).isoformat(),
        "latest_raw_date": max(
            latest_raw_date.isoformat(),
            existing.get("latest_raw_date", "") if isinstance(existing, dict) else "",
        ),
        "last_raw_update_at": updated_at,
        "raw_source_file": str(source_file.resolve()),
        "completed_at": None,
    }
    records[key] = pending_review_record
    return pending_review_record


def has_completed_monthly_review(
    ledger: dict[str, object], *, month_start: date
) -> bool:
    record = ledger.get("monthly_review_records", {}).get(
        month_start.strftime("%Y-%m")
    )
    return isinstance(record, dict) and record.get("status") == "completed"


def monthly_review_refresh_required(
    ledger: dict[str, object], *, month_start: date, as_of_date: date
) -> bool:
    """Read the explicit ledger flag; never infer review state from data rows."""
    record = ledger.get("monthly_review_records", {}).get(
        month_start.strftime("%Y-%m")
    )
    if not isinstance(record, dict):
        return False
    due = date.fromisoformat(str(record["review_due_date"]))
    return (
        record.get("status") == "pending"
        and record.get("refresh_required") is True
        and as_of_date >= due
    )


def record_completed_monthly_review(
    ledger: dict[str, object],
    *,
    month_start: date,
    month_end: date,
    source_file: Path,
    city_count: int,
    record_origin: str = "monthly_refresh",
) -> dict[str, object]:
    """Write an explicit review completion record after completeness checks."""
    key = month_start.strftime("%Y-%m")
    existing = ledger.setdefault("monthly_review_records", {}).get(key)
    record = {
        **(existing if isinstance(existing, dict) else {}),
        "month": month_start.strftime("%Y-%m"),
        "status": "completed",
        "refresh_required": False,
        "review_due_date": _next_month_review_due(month_start).isoformat(),
        "completed_at": datetime.now(timezone.utc).astimezone().isoformat(),
        "period_start": month_start.isoformat(),
        "period_end": month_end.isoformat(),
        "covered_days": (month_end - month_start).days + 1,
        "city_count": city_count,
        "source_kind": "reviewed",
        "record_origin": record_origin,
        "source_file": str(source_file.resolve()),
    }
    ledger["monthly_review_records"][key] = record
    return record


# ── 每日简报与日图：准备当日原始和到期月审，合并后一次提交 ──
def sync_city_daily_ledger(
    path: Path,
    *,
    target_date: date,
    policy_date: date,
    cities: Iterable[str],
    raw_pollutants: tuple[str, ...],
    download: Callable[..., tuple[Path, list[dict[str, str]]]],
    read_daily: Callable[..., dict[str, dict[date, dict[str, float | None]]]],
) -> CityDailySyncResult:
    city_list = tuple(cities)
    raw_path, stations = download(
        start_date=target_date, end_date=target_date,
        verity_state="0", file_tag="raw_daily_update",
    )
    raw_daily = read_daily(raw_path, start_date=target_date, end_date=target_date)
    if any(
        raw_daily.get(city, {}).get(target_date, {}).get(pollutant) is None
        for city in city_list for pollutant in raw_pollutants
    ):
        raise CityDailyLedgerError(f"{target_date}城市日均原始数据不完整，未写入台账。")

    previous_end = target_date.replace(day=1) - timedelta(days=1)
    previous_start = previous_end.replace(day=1)
    reviewed_path = None
    if previous_start.year == target_date.year and monthly_review_refresh_required(
        load_ledger(path), month_start=previous_start, as_of_date=policy_date,
    ):
        reviewed_path, reviewed_stations = download(
            start_date=previous_start, end_date=previous_end,
            verity_state="1", file_tag="reviewed_monthly_update",
        )
        if reviewed_stations != stations:
            raise CityDailyLedgerError("月度审核更新与当日原始数据的国控站清单不一致。")
        reviewed_daily = read_daily(reviewed_path, start_date=previous_start, end_date=previous_end)
        reviewed_days = {
            previous_start + timedelta(days=offset)
            for offset in range((previous_end - previous_start).days + 1)
        }
        if any(reviewed_days.difference(reviewed_daily.get(city, {})) for city in city_list):
            raise CityDailyLedgerError(f"{previous_start:%Y年%m月}审核文件不完整，本次未登记为审核完成。")

    # 下载不占台账锁。提交时重读，保留其他进程刚写入的数据和月审状态。
    with ledger_write_lock(path):
        ledger = load_ledger(path)
        updates = [merge_city_daily_source(ledger, raw_daily, source_kind="raw", source_file=raw_path)]
        if reviewed_path is not None and monthly_review_refresh_required(
            ledger, month_start=previous_start, as_of_date=policy_date,
        ):
            updates.append(merge_city_daily_source(
                ledger, reviewed_daily, source_kind="reviewed", source_file=reviewed_path,
            ))
            record_completed_monthly_review(
                ledger, month_start=previous_start, month_end=previous_end,
                source_file=reviewed_path, city_count=len(city_list),
            )
        monthly_review_record = ledger["monthly_review_records"].get(previous_start.strftime("%Y-%m"))
        save_ledger(path, ledger)
    return CityDailySyncResult(ledger, stations, updates, monthly_review_record, raw_path, reviewed_path)


# ── 按日期选择来源层，再应用已批准的人工记录 ──
# [周图导航·城市取值] 根据日期分界选用审核或原始日值；周图随后处理人工修正。
def materialize_city_daily(
    ledger: dict[str, object],
    *,
    cities: Iterable[str],
    start_date: date,
    end_date: date,
    raw_start: date,
) -> dict[str, dict[date, dict[str, float | None]]]:
    """Build the effective series using reviewed history and raw recent data."""
    records = ledger.get("records", {})
    city_daily_pollutants: dict[str, dict[date, dict[str, float | None]]] = {}
    missing: list[str] = []
    for city in cities:
        city_result: dict[date, dict[str, float | None]] = {}
        day = start_date
        while day <= end_date:
            # 关键口径：raw_start 及之后用原始值，此前用审核值。
            source_kind = "raw" if day >= raw_start else "reviewed"
            selected_source_record = records.get(city, {}).get(day.isoformat(), {}).get(source_kind)
            if selected_source_record is None:
                missing.append(f"{city}/{day}/{source_kind}")
            else:
                city_result[day] = deepcopy(selected_source_record["values"])
            day += timedelta(days=1)
        city_daily_pollutants[city] = city_result
    if missing:
        sample = "、".join(missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise CityDailyLedgerError(f"城市日值台账缺少{sample}{suffix}，共{len(missing)}项。")
    return city_daily_pollutants


def apply_manual_corrections(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
    corrections_path: Path,
    start_date: date | None = None,
) -> list[dict[str, object]]:
    """应用已经由小时原始值核实的人工质控修正，并严格核对原值。"""

    if not corrections_path.is_file():
        return []
    payload = json.loads(corrections_path.read_text(encoding="utf-8"))
    applied: list[dict[str, object]] = []
    for item in payload.get("corrections", []):
        correction_date = date.fromisoformat(str(item["date"]))
        # 当前年份已确认的历史修正必须持续进入后续累计计算；未来日期和
        # 其他年份不属于本次载荷，直接跳过。
        if correction_date.year != target_date.year or correction_date > target_date:
            continue
        # 周图只准备当前日历窗口；窗口之前的历史修正与本次七图无关。
        # 每日图不传 start_date，仍保持从年初累计应用的原行为。
        if start_date is not None and correction_date < start_date:
            continue
        city = str(item["city"])
        pollutant = str(item["pollutant"])
        expected_original = float(item["original_value"])
        accepted_originals = {
            float(value)
            for value in item.get("accepted_original_values", [expected_original])
        }
        corrected = float(item["corrected_value"])
        record = daily.get(city, {}).get(correction_date)
        if record is None or pollutant not in record:
            raise CityDailyLedgerError(
                f"人工质控修正找不到对应数据：{city}/{correction_date}/{pollutant}。"
            )
        actual = record[pollutant]
        if actual is None:
            raise CityDailyLedgerError(
                f"人工质控修正对应原值为空：{city}/{correction_date}/{pollutant}。"
            )
        if not any(
            math.isclose(float(actual), candidate, abs_tol=1e-9)
            for candidate in accepted_originals
        ):
            if math.isclose(float(actual), corrected, abs_tol=1e-9):
                status = "source_already_corrected"
            else:
                raise CityDailyLedgerError(
                    f"人工质控修正原值不一致：{city}/{correction_date}/{pollutant}，"
                    f"配置期望{expected_original}，平台实际{actual}。"
                )
        else:
            record[pollutant] = corrected
            status = (
                "applied"
                if math.isclose(float(actual), expected_original, abs_tol=1e-9)
                else "applied_over_reviewed_revision"
            )
        applied.append(
            {
                **item,
                "status": status,
                "source_value": actual,
                "corrections_file": str(corrections_path.resolve()),
            }
        )
    return applied


# ── Excel 确认值导入、应用和查看表导出 ──
# [周图导航·人工值导入] 在线准备调用：导入人工确认值，供后面的有效值步骤使用。
def import_excel_manual_overrides(
    *,
    project_dir: Path,
    ledger_path: Path,
    corrections_path: Path,
    overrides_path: Path,
    year: int,
    workbook_path: Path | None = None,
) -> dict[str, object]:
    """Read user edits from the annual ledger workbook before source refresh."""
    workbook_path = workbook_path or (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )
    if not workbook_path.is_file():
        return {"overrides": [], "change_history": [], "status": "workbook_not_created"}
    importer = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "import_city_daily_manual_overrides.mjs"
    )
    if not importer.is_file():
        raise CityDailyLedgerError(f"缺少城市日值台账人工值导入器：{importer}")
    node = find_node_executable()
    if not node:
        raise CityDailyLedgerError("没有找到Node.js，无法读取城市日值台账Excel。")
    environment = os.environ.copy()
    environment.update(
        {
            "CITY_LEDGER_XLSX": str(workbook_path.resolve()),
            "CITY_LEDGER_JSON": str(ledger_path.resolve()),
            "CITY_CORRECTIONS_JSON": str(corrections_path.resolve()),
            "CITY_MANUAL_OVERRIDES_JSON": str(overrides_path.resolve()),
        }
    )
    # 各年度工作簿共用一份人工确认 JSON，因此跨年度也使用同一把锁。
    with ledger_write_lock(overrides_path):
        completed = subprocess.run(
            [node, str(importer)],
            cwd=project_dir,
            env=environment,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )
        if completed.returncode != 0 or not overrides_path.is_file():
            detail = (completed.stderr or completed.stdout).strip()
            raise CityDailyLedgerError(
                "读取城市日值台账人工修改失败。请先保存并关闭Excel后重试："
                f"{detail[-500:]}"
            )
        imported_overrides = json.loads(overrides_path.read_text(encoding="utf-8"))
        imported_overrides["status"] = "imported"
        return imported_overrides


# [周图导航·人工值应用] 在 JSON 质控修正之后覆盖相同城市、日期和指标的匹配记录。
def apply_excel_manual_overrides(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    overrides_path: Path,
    target_date: date,
    start_date: date | None = None,
) -> list[dict[str, object]]:
    """Apply Excel-managed effective values with the highest priority."""
    if not overrides_path.is_file():
        return []
    payload = json.loads(overrides_path.read_text(encoding="utf-8"))
    applied: list[dict[str, object]] = []
    for item in payload.get("overrides", []):
        override_date = date.fromisoformat(str(item["date"]))
        if override_date.year != target_date.year or override_date > target_date:
            continue
        if start_date is not None and override_date < start_date:
            continue
        city = str(item["city"])
        pollutant = str(item["pollutant"])
        record = daily.get(city, {}).get(override_date)
        if record is None or pollutant not in record:
            raise CityDailyLedgerError(
                f"Excel台账人工值找不到对应数据：{city}/{override_date}/{pollutant}。"
            )
        previous_value = record[pollutant]
        record[pollutant] = float(item["confirmed_value"])
        applied.append(
            {
                **item,
                "value_before_excel_override": previous_value,
                "status": "applied_from_excel_ledger",
            }
        )
    return applied


def export_excel_view(
    *,
    project_dir: Path,
    ledger_path: Path,
    corrections_path: Path,
    year: int,
) -> Path:
    """Export the persistent JSON ledger as a human-readable annual workbook."""
    exporter = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "export_city_daily_ledger.mjs"
    )
    if not exporter.is_file():
        raise CityDailyLedgerError(f"缺少城市日值台账Excel导出器：{exporter}")
    node = find_node_executable()
    if not node:
        raise CityDailyLedgerError("没有找到Node.js，无法更新城市日值台账Excel。")
    output = (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )
    output.parent.mkdir(parents=True, exist_ok=True)
    environment = os.environ.copy()
    environment.update(
        {
            "CITY_LEDGER_JSON": str(ledger_path.resolve()),
            "CITY_CORRECTIONS_JSON": str(corrections_path.resolve()),
            "CITY_LEDGER_XLSX": str(output.resolve()),
            "CITY_LEDGER_YEAR": str(year),
        }
    )
    ledger_root = system_ledger_root(project_dir)
    county_ledger = ledger_root / "景德镇县区日值更新台账.json"
    if county_ledger.is_file():
        environment["COUNTY_LEDGER_JSON"] = str(county_ledger.resolve())
    manual_overrides = ledger_root / "所有地市日数据人工确认.json"
    environment["CITY_MANUAL_OVERRIDES_JSON"] = str(manual_overrides.resolve())
    with ledger_write_lock(manual_overrides):
        completed = subprocess.run(
            [node, str(exporter)],
            cwd=project_dir,
            env=environment,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )
        (output.parent / "台账Excel更新日志.txt").write_text(
            completed.stdout + completed.stderr, encoding="utf-8"
        )
        if completed.returncode != 0 or not output.is_file():
            detail = (completed.stderr or completed.stdout).strip()
            raise CityDailyLedgerError(f"城市日值台账Excel更新失败：{detail[-500:]}")
        return output
