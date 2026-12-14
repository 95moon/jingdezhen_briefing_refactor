"""Business rules for the city daily ledger; no ledger or Excel file I/O."""

from __future__ import annotations

import math
from copy import deepcopy
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Iterable

POLLUTANT_KEYS = ("pm25", "o3", "aqi")


class CityDailyLedgerError(RuntimeError):
    """Raised when city daily ledger data is incomplete or inconsistent."""


def new_ledger() -> dict[str, object]:
    return {
        "version": 1,
        "updated_at": None,
        "records": {},
        "monthly_review_records": {},
        "change_history": [],
    }


def _normalized_values(record: dict[str, float | None]) -> dict[str, float | None]:
    return {
        key: None if record.get(key) is None else float(record[key])
        for key in POLLUTANT_KEYS
    }


def _next_month_review_due(month_start: date) -> date:
    if month_start.month == 12:
        return date(month_start.year + 1, 1, 10)
    return date(month_start.year, month_start.month + 1, 10)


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
    if isinstance(existing, dict) and existing.get("status") == "completed":
        return existing
    updated_at = datetime.now(timezone.utc).astimezone().isoformat()
    record = {
        **(existing if isinstance(existing, dict) else {}),
        "month": key,
        "status": "pending",
        "refresh_required": True,
        "review_due_date": _next_month_review_due(month_start).isoformat(),
        "latest_raw_date": latest_raw_date.isoformat(),
        "last_raw_update_at": updated_at,
        "raw_source_file": str(source_file.resolve()),
        "completed_at": None,
    }
    records[key] = record
    return record


def merge_source(
    ledger: dict[str, object],
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    source_kind: str,
    source_file: Path,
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
            values = _normalized_values(observation)
            previous = day_record.get(source_kind)
            snapshot = {
                "values": values,
                "downloaded_at": merged_at,
                "source_file": str(source_file.resolve()),
            }
            if previous is None:
                inserted += 1
            elif previous.get("values") != values:
                changed += 1
                history.append(
                    {
                        "city": city,
                        "date": observation_date.isoformat(),
                        "source_kind": source_kind,
                        "changed_at": merged_at,
                        "previous_values": deepcopy(previous.get("values")),
                        "new_values": deepcopy(values),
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


def missing_dates(
    ledger: dict[str, object],
    *,
    cities: Iterable[str],
    start_date: date,
    end_date: date,
    source_kind: str,
) -> list[date]:
    records = ledger.get("records", {})
    missing: list[date] = []
    day = start_date
    while day <= end_date:
        day_key = day.isoformat()
        if any(
            source_kind not in records.get(city, {}).get(day_key, {})
            for city in cities
        ):
            missing.append(day)
        day = day.fromordinal(day.toordinal() + 1)
    return missing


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


def materialize(
    ledger: dict[str, object],
    *,
    cities: Iterable[str],
    start_date: date,
    end_date: date,
    raw_start: date,
) -> dict[str, dict[date, dict[str, float | None]]]:
    """Build the effective series using reviewed history and raw recent data."""
    records = ledger.get("records", {})
    result: dict[str, dict[date, dict[str, float | None]]] = {}
    missing: list[str] = []
    for city in cities:
        city_result: dict[date, dict[str, float | None]] = {}
        day = start_date
        while day <= end_date:
            source_kind = "raw" if day >= raw_start else "reviewed"
            snapshot = records.get(city, {}).get(day.isoformat(), {}).get(source_kind)
            if snapshot is None:
                missing.append(f"{city}/{day}/{source_kind}")
            else:
                city_result[day] = deepcopy(snapshot["values"])
            day = day.fromordinal(day.toordinal() + 1)
        result[city] = city_result
    if missing:
        sample = "、".join(missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise CityDailyLedgerError(f"城市日值台账缺少{sample}{suffix}，共{len(missing)}项。")
    return result


def apply_manual_correction_records(
    daily: dict[str, dict[date, dict[str, float | None]]],
    corrections: Iterable[dict[str, object]],
    *,
    target_date: date,
) -> list[dict[str, object]]:
    """Apply explicitly approved corrections after raw/reviewed source selection."""
    applied: list[dict[str, object]] = []
    for item in corrections:
        correction_date = date.fromisoformat(str(item["date"]))
        if correction_date.year != target_date.year or correction_date > target_date:
            continue
        city = str(item["city"])
        pollutant = str(item["pollutant"])
        corrected = float(item["corrected_value"])
        accepted = {
            float(value)
            for value in item.get(
                "accepted_original_values", [item["original_value"]]
            )
        }
        record = daily.get(city, {}).get(correction_date)
        if record is None or record.get(pollutant) is None:
            raise CityDailyLedgerError(
                f"人工修正找不到对应台账值：{city}/{correction_date}/{pollutant}。"
            )
        actual = float(record[pollutant])
        if not math.isclose(actual, corrected, abs_tol=1e-9) and not any(
            math.isclose(actual, value, abs_tol=1e-9) for value in accepted
        ):
            raise CityDailyLedgerError(
                f"人工修正与台账来源值不一致：{city}/{correction_date}/{pollutant}={actual}。"
            )
        record[pollutant] = corrected
        applied.append({**item, "source_value": actual, "status": "applied"})
    return applied


def apply_excel_manual_override_records(
    daily: dict[str, dict[date, dict[str, float | None]]],
    overrides: Iterable[dict[str, object]],
    *,
    target_date: date,
    start_date: date | None = None,
) -> list[dict[str, object]]:
    """Apply Excel-managed effective values with the highest priority."""
    applied: list[dict[str, object]] = []
    for item in overrides:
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
