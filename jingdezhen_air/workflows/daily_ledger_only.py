# 导读：每日五图纯离线重生成时的本地材料收集器，一次性检查并汇总全部缺失文件而不触发联网下载。
"""离线重建每日五图时收集本地材料问题，不触发平台下载。

功能区目录（与下方 # ── 1/2 ～ 2/2 ── 一一对应）：
- 1/2 离线路径与查询区：定位年度人工确认工作簿与官方报表查询条件
- 2/2 本地材料汇总区：收集并检查本地城市/小时/官方表缺失情况（不联网下载）
"""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path
from typing import Callable, Iterable, Sequence

from jingdezhen_air.storage.city_daily import (
    CityDailyLedgerError,
    import_excel_manual_overrides,
    load_ledger,
    materialize_city_daily,
)
from jingdezhen_air.storage.official_validators import validate_dust_reference_export
from jingdezhen_air.storage.official_cache import OfficialReportCacheError, get_cached_official_report
from jingdezhen_air.storage.station_hourly import (
    StationHourlyLedgerError,
    get_hourly_payload_offline,
    import_excel_manual_quality_actions,
    station_hourly_workbook_path,
)

DUST_REPORT_PATH = "/Page/CityPollutantAnChangeNSD_Copy_2"  # 平台内剔沙报表页面路径
DUST_NS_TYPE = "2"                                          # 剔沙报表的类型标识


class DailyLedgerOnlyError(RuntimeError):
    """Raised with the complete local-material problem list; never falls online."""

    def __init__(self, problems: Sequence[str]):
        """汇总本地缺项和校验错误，交由日图入口报告。"""
        self.problems = list(problems)
        detail = "\n".join(f"- {item}" for item in self.problems)
        super().__init__(f"离线重生成缺少或无法读取必要本地材料：\n{detail}")


# ── 1/2 离线路径与查询区（定位年度工作簿与官方报表查询条件） ──
def city_ledger_workbook_path(project_dir: Path, year: int) -> Path:
    """拼出年度城市人工台账路径。"""
    return (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )


def build_dust_reference_query(
    *, report_type: str,
    start_date: date,
    end_date: date,
) -> dict[str, object]:
    """构造沙尘参考表的日期查询条件。"""
    return {
        "report_type": report_type,
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "verity_state": "1",           # 审核口径
        "ns_type": DUST_NS_TYPE,
        "report_path": DUST_REPORT_PATH,
    }


# ── 2/2 本地材料汇总区（汇总本地材料及缺项，不转在线下载） ──
def load_ledger_only_materials(
    *,
    target_date: date,
    year_start: date,
    raw_start: date,
    prior_year_start: date,
    prior_month_start: date,
    prior_target_date: date,
    project_dir: Path,
    city_ledger_path: Path,
    corrections_path: Path,
    overrides_path: Path,
    report_cache_index_path: Path,
    hourly_ledger_path: Path,
    cities: Iterable[str],
    stations: Sequence[str],
    dust_structure_parser: Callable[[Path], Sequence[object]],
    city_workbook_path: Path | None = None,
    station_hourly_manual_workbook_path: Path | None = None,
) -> dict[str, object]:
    """分别核对本地日值、参考表和小时资料，集中报告缺项。"""
    material_errors: list[str] = []
    workbook_path = city_workbook_path or city_ledger_workbook_path(
        project_dir, target_date.year
    )
    excel_import: dict[str, object] | None = None
    city_daily_pollutants = None
    prior_year_path = None
    prior_month_path = None
    hourly = None
    offline_audit: dict[str, object] = {}
    city_daily_ledger = None
    if not city_ledger_path.is_file():
        material_errors.append(f"缺少城市日值长期台账：{city_ledger_path}")
    else:
        try:
            city_daily_ledger = load_ledger(city_ledger_path)
        except (OSError, ValueError, CityDailyLedgerError) as exc:
            material_errors.append(f"城市日值长期台账无法读取：{exc}")
    if not workbook_path.is_file():
        material_errors.append(f"缺少城市日值Excel人工有效值台账：{workbook_path}")
    elif city_daily_ledger is not None:
        try:
            excel_import = import_excel_manual_overrides(
                project_dir=project_dir,
                ledger_path=city_ledger_path,
                corrections_path=corrections_path,
                overrides_path=overrides_path,
                year=target_date.year,
                workbook_path=workbook_path,
            )
        except (OSError, ValueError, CityDailyLedgerError) as exc:
            material_errors.append(f"城市日值Excel人工有效值无法读取：{exc}")
    if city_daily_ledger is not None:
        try:
            city_daily_pollutants = materialize_city_daily(
                city_daily_ledger,
                cities=cities,
                start_date=year_start,
                end_date=target_date,
                raw_start=raw_start,
            )
        except (OSError, ValueError, CityDailyLedgerError) as exc:
            material_errors.append(f"城市日值长期台账effective data不完整：{exc}")
    reference_specs = (
        (
            "prior_year_dust",
            prior_year_start,
            "上年同期剔沙审核累计报表",
        ),
        (
            "prior_month_dust",
            prior_month_start,
            "上年同月剔沙审核累计报表",
        ),
    )
    reference_results: dict[str, Path] = {}
    # 两个参考时段分别查缓存，不能用其中一个时段的结果代替另一个。
    for report_type, start, label in reference_specs:
        query = build_dust_reference_query(
            report_type=report_type,
            start_date=start,
            end_date=prior_target_date,
        )
        try:
            cached_path, audit = get_cached_official_report(
                index_path=report_cache_index_path,
                category="dust_reference",
                query=query,
                validator=lambda path, requested_start=start: validate_dust_reference_export(
                    path,
                    start_date=requested_start,
                    end_date=prior_target_date,
                    structure_parser=dust_structure_parser,
                ),
            )
            reference_results[report_type] = cached_path
            offline_audit[report_type] = audit
        except (OSError, ValueError, OfficialReportCacheError) as exc:
            material_errors.append(
                f"缺少 {start.isoformat()} 至 {prior_target_date.isoformat()} "
                f"{label}：{exc}"
            )
    hourly_workbook_path = (
        station_hourly_manual_workbook_path
        or station_hourly_workbook_path(project_dir, target_date.year)
    )
    try:
        hourly_excel_import = import_excel_manual_quality_actions(
            project_dir=project_dir,
            ledger_path=hourly_ledger_path,
            year=target_date.year,
            workbook_path=hourly_workbook_path,
        )
        offline_audit["four_station_hourly_manual_excel"] = hourly_excel_import
    except (OSError, ValueError, StationHourlyLedgerError) as exc:
        material_errors.append(f"景德镇四国控站小时人工Excel无法读取：{exc}")
    try:
        hourly, hourly_audit = get_hourly_payload_offline(
            ledger_path=hourly_ledger_path,
            stations=stations,
            start_date=target_date,
            end_date=target_date + timedelta(days=1),
        )
        offline_audit["four_station_hourly"] = hourly_audit
    except (OSError, ValueError, StationHourlyLedgerError) as exc:
        material_errors.append(f"景德镇四国控站小时长期数据不可用：{exc}")
    # 各类输入都检查完再统一报错，避免每次补数只能看到第一个缺项。
    if material_errors:
        raise DailyLedgerOnlyError(material_errors)
    prior_year_path = reference_results["prior_year_dust"]
    prior_month_path = reference_results["prior_month_dust"]
    return {
        "daily": city_daily_pollutants,
        "hourly": hourly,
        "prior_year_dust_path": prior_year_path,
        "prior_month_dust_path": prior_month_path,
        "city_ledger_workbook": workbook_path.resolve(),
        "station_hourly_manual_workbook": hourly_workbook_path.resolve(),
        "excel_manual_import": excel_import,
        "offline_audit": offline_audit,
    }
