"""Assemble the daily five-chart payload from prepared air-quality data."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Callable


@dataclass(frozen=True)
class DailyPayloadDependencies:
    """Functions and paths supplied by the runtime entry point."""

    apply_city_daily_quality_corrections: Callable[..., list[dict[str, object]]]
    apply_excel_manual_overrides: Callable[..., list[dict[str, object]]]
    assess_city_daily_quality: Callable[..., dict[str, object]]
    write_station_hourly_daily_quality_control: Callable[..., object]
    write_city_daily_quality_control: Callable[..., object]
    parse_dust_accumulation: Callable[..., list[dict[str, object]]]
    build_accumulation_rows_from_daily: Callable[..., list[dict[str, object]]]
    build_jingdezhen_ganzhou_pm25_difference: Callable[..., dict[str, object]]
    build_daily_rows: Callable[..., list[dict[str, object]]]
    daily_qc_corrections_path: Path
    city_daily_manual_overrides_path: Path
    daily_chart_error: type[Exception]
    city_daily_ledger_error: type[Exception]
    previous_month_raw_through_day: int
    generated_at: Callable[[], str]


def build_payload_from_prepared_daily_data(
    *,
    target_date: date,
    run_dir: Path,
    decision_date: date,
    reviewed_end: date | None,
    raw_start: date,
    daily: dict[str, dict[date, dict[str, float | None]]],
    hourly: dict[str, object],
    prior_year_dust_path: Path,
    prior_month_dust_path: Path,
    station_hourly_quality_control: dict[str, object],
    excel_manual_import: dict[str, object],
    source_files: dict[str, object],
    local_data_reuse: dict[str, object],
    data_mode: str,
    reviewed_start: date | None,
    allow_daily_qc_alerts: bool = False,
    dependencies: "DailyPayloadDependencies",
) -> dict[str, object]:
    """Build one payload from prepared data without downloading or rendering files."""
    year_start = date(target_date.year, 1, 1)
    month_start = date(target_date.year, target_date.month, 1)
    applied_daily_corrections = dependencies.apply_city_daily_quality_corrections(
        daily, target_date=target_date
    )
    try:
        applied_excel_overrides = dependencies.apply_excel_manual_overrides(
            daily,
            overrides_path=dependencies.city_daily_manual_overrides_path,
            target_date=target_date,
        )
    except dependencies.city_daily_ledger_error as exc:
        raise dependencies.daily_chart_error(str(exc)) from exc
    daily_quality_control = dependencies.assess_city_daily_quality(
        daily, target_date=target_date
    )
    daily_quality_control["applied_corrections"] = (
        applied_daily_corrections + applied_excel_overrides
    )
    if (
        applied_daily_corrections or applied_excel_overrides
    ) and not daily_quality_control["alert_count"]:
        daily_quality_control["status"] = "passed_after_correction"
    daily_quality_control["manual_override"] = bool(
        daily_quality_control["alert_count"] and allow_daily_qc_alerts
    )
    if daily_quality_control["manual_override"]:
        daily_quality_control["status"] = "allowed_after_review"
    station_hourly_quality_control["manual_override"] = bool(
        station_hourly_quality_control.get("blocks_output")
        and allow_daily_qc_alerts
    )
    if station_hourly_quality_control["manual_override"]:
        station_hourly_quality_control["status"] = "allowed_after_review"
        station_hourly_quality_control["blocks_output"] = False
    # 质控是台账旁证和复核提示，不作为停止出图的理由。
    if station_hourly_quality_control.get("blocks_output"):
        station_hourly_quality_control["blocks_output"] = False
        station_hourly_quality_control["status"] = (
            "review_required_but_output_allowed"
        )
    if daily_quality_control["alert_count"] and not allow_daily_qc_alerts:
        daily_quality_control["status"] = "review_required_but_output_allowed"
    dependencies.write_station_hourly_daily_quality_control(
        run_dir, station_hourly_quality_control
    )
    dependencies.write_city_daily_quality_control(run_dir, daily_quality_control)

    prior_year_rows = dependencies.parse_dust_accumulation(prior_year_dust_path)
    prior_month_rows = dependencies.parse_dust_accumulation(prior_month_dust_path)
    year_rows = dependencies.build_accumulation_rows_from_daily(
        daily,
        prior_year_rows,
        start_date=year_start,
        end_date=target_date,
    )
    month_rows = dependencies.build_accumulation_rows_from_daily(
        daily,
        prior_month_rows,
        start_date=month_start,
        end_date=target_date,
    )
    pm25_difference = dependencies.build_jingdezhen_ganzhou_pm25_difference(
        daily,
        start_date=year_start,
        end_date=target_date,
    )
    payload_source_files = dict(source_files)
    payload_source_files.update(
        {
            "quality_corrections": (
                str(dependencies.daily_qc_corrections_path.resolve())
                if applied_daily_corrections
                else None
            ),
            "excel_ledger_manual_overrides": (
                str(dependencies.city_daily_manual_overrides_path.resolve())
                if applied_excel_overrides
                else None
            ),
            "prior_year_dust": str(prior_year_dust_path.resolve()),
            "prior_month_dust": str(prior_month_dust_path.resolve()),
        }
    )
    return {
        "generated_at": dependencies.generated_at(),
        "data_mode": data_mode,
        "source_files": payload_source_files,
        "current_year_daily_periods": {
            "reviewed_start": reviewed_start.isoformat() if reviewed_start else None,
            "reviewed_end": reviewed_end.isoformat() if reviewed_end else None,
            "raw_start": raw_start.isoformat(),
            "raw_end": target_date.isoformat(),
            "previous_month_kept_raw": (
                decision_date.day <= dependencies.previous_month_raw_through_day
            ),
            "previous_month_raw_through_day": dependencies.previous_month_raw_through_day,
        },
        "year": {
            "start_date": year_start.isoformat(),
            "end_date": target_date.isoformat(),
            "current_year": target_date.year,
            "prior_year": target_date.year - 1,
            "source": (
                f"本年：所有地市日数据更新台账，审核至{reviewed_end or '无审核段'}＋"
                f"原始{raw_start}至{target_date}，按台账有效版本计算；"
                "上年同期：新标准剔沙审核报表"
            ),
            "rows": year_rows,
        },
        "month": {
            "start_date": month_start.isoformat(),
            "end_date": target_date.isoformat(),
            "current_year": target_date.year,
            "prior_year": target_date.year - 1,
            "source": (
                "本月：所有地市日数据更新台账原始（实况），按日均值计算；"
                "上年同月：新标准剔沙审核报表"
            ),
            "rows": month_rows,
        },
        "daily": {
            "date": target_date.isoformat(),
            "source": "所有地市日数据更新台账／原始（实况）／十五五国控站",
            "rows": dependencies.build_daily_rows(daily, target_date=target_date),
        },
        "station_hourly_quality_control": station_hourly_quality_control,
        "city_daily_quality_control": daily_quality_control,
        "city_daily_corrections": applied_daily_corrections,
        "city_daily_excel_overrides": applied_excel_overrides,
        "city_daily_excel_import": {
            "status": excel_manual_import.get("status"),
            "override_count": len(excel_manual_import.get("overrides", [])),
        },
        "local_data_reuse": local_data_reuse,
        "hourly": hourly,
        "jingdezhen_ganzhou_pm25_difference": pm25_difference,
    }
