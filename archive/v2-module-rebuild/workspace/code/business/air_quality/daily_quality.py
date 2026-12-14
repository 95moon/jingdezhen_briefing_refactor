"""Rules for applying and reviewing daily city air-quality values."""

from __future__ import annotations

import json
import math
from datetime import date, timedelta
from pathlib import Path
from statistics import median
from typing import Iterable


CITY_DAILY_QC_HISTORY_DAYS = 14
CITY_DAILY_QC_MIN_HISTORY = 7
CITY_DAILY_QC_RULES = {
    "pm25": {
        "label": "PM2.5",
        "minimum_jump": 15.0,
        "minimum_ratio": 2.5,
        "minimum_robust_z": 5.0,
    },
    "o3": {
        "label": "O3",
        "minimum_jump": 60.0,
        "minimum_ratio": 1.8,
        "minimum_robust_z": 5.0,
    },
    "aqi": {
        "label": "AQI",
        "minimum_jump": 45.0,
        "minimum_ratio": 1.8,
        "minimum_robust_z": 5.0,
    },
}


def apply_city_daily_quality_corrections(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
    corrections_path: Path,
    start_date: date | None = None,
    error_type: type[Exception] = RuntimeError,
) -> list[dict[str, object]]:
    """Apply approved corrections only when the current source value is recognized."""
    if not corrections_path.is_file():
        return []
    payload = json.loads(corrections_path.read_text(encoding="utf-8"))
    applied: list[dict[str, object]] = []
    for item in payload.get("corrections", []):
        correction_date = date.fromisoformat(str(item["date"]))
        if correction_date.year != target_date.year or correction_date > target_date:
            continue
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
            raise error_type(
                f"人工质控修正找不到对应数据：{city}/{correction_date}/{pollutant}。"
            )
        actual = record[pollutant]
        if actual is None:
            raise error_type(
                f"人工质控修正对应原值为空：{city}/{correction_date}/{pollutant}。"
            )
        if not any(
            math.isclose(float(actual), candidate, abs_tol=1e-9)
            for candidate in accepted_originals
        ):
            if math.isclose(float(actual), corrected, abs_tol=1e-9):
                status = "source_already_corrected"
            else:
                raise error_type(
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
                "corrections_file": str(corrections_path.resolve()),
            }
        )
    return applied


def assess_city_daily_quality(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
    city_names: Iterable[str],
    history_days: int = CITY_DAILY_QC_HISTORY_DAYS,
    minimum_history: int = CITY_DAILY_QC_MIN_HISTORY,
    rules: dict[str, dict[str, float | str]] | None = None,
) -> dict[str, object]:
    """Flag unusual rises against recent median/MAD without changing source data."""
    active_rules = CITY_DAILY_QC_RULES if rules is None else rules
    history_start = target_date - timedelta(days=history_days)
    alerts: list[dict[str, object]] = []
    checks: list[dict[str, object]] = []
    for city in city_names:
        city_daily = daily.get(city, {})
        current = city_daily.get(target_date)
        if current is None:
            continue
        for pollutant, rule in active_rules.items():
            raw_value = current.get(pollutant)
            if raw_value is None or float(raw_value) <= 0:
                continue
            history = [
                float(record[pollutant])
                for day, record in city_daily.items()
                if history_start <= day < target_date
                and record.get(pollutant) is not None
                and float(record[pollutant]) > 0
            ]
            if len(history) < minimum_history:
                continue
            baseline = float(median(history))
            mad = float(median(abs(value - baseline) for value in history))
            value = float(raw_value)
            jump = value - baseline
            ratio = value / baseline if baseline > 0 else math.inf
            robust_z = jump / (1.4826 * mad) if mad > 0 else None
            triggered = (
                jump >= float(rule["minimum_jump"])
                and ratio >= float(rule["minimum_ratio"])
                and (
                    robust_z is None
                    or robust_z >= float(rule["minimum_robust_z"])
                )
            )
            check = {
                "city": city,
                "date": target_date.isoformat(),
                "pollutant": str(rule["label"]),
                "value": value,
                "history_start": history_start.isoformat(),
                "history_end": (target_date - timedelta(days=1)).isoformat(),
                "history_count": len(history),
                "history_median": baseline,
                "history_mad": mad,
                "increase_from_median": jump,
                "ratio_to_median": round(ratio, 3),
                "robust_z": round(robust_z, 3) if robust_z is not None else None,
                "triggered": triggered,
            }
            checks.append(check)
            if triggered:
                alerts.append(
                    {
                        **check,
                        "severity": "blocking",
                        "recommended_action": (
                            "核对该市国控站小时原始值、平台质控标记和运维记录；"
                            "确认无效后由数据源修正或按确认口径重算，确认真实后再放行。"
                        ),
                    }
                )

    return {
        "status": "blocked" if alerts else "passed",
        "target_date": target_date.isoformat(),
        "policy": {
            "history_days": history_days,
            "minimum_history_days": minimum_history,
            "method": "近期中位数+MAD稳健筛查；绝对增量、倍数、稳健Z分数同时超阈值",
            "automatic_exclusion": False,
            "rules": active_rules,
        },
        "alert_count": len(alerts),
        "alerts": alerts,
        "checks": checks,
    }
