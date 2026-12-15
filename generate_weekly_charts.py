# 导读：每周七图主模块，负责汇总城市/四站/区县/噪声周报数据并驱动周图 Excel 模板生成与导出。
# 业务目录（搜带方括号的正文标记）
# W01 运行与目录
# W02 日期和报表清单
# W03 本地文件复用
# W04 本年城市日值
# W05 上年同期和日历
# W06 四站日均
# W07 区县累计
# W08 噪声达标率
# W09 取材与组装
# W10 材料检查
# W11 出图与入口

"""Generate the seven weekly air/noise chart archives from the original Excel templates."""

from __future__ import annotations

import traceback

import argparse
import calendar
import json
import math
import os
import re
import shutil
import subprocess
import sys
import time
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

from excel_helpers import find_excel_column_index, find_excel_header_row, read_xls_matrix
from statistics import fmean
from typing import Any, Callable, Generic, Iterable, Sequence, TypeVar

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

from platform_access_lock import AIR_PLATFORM, platform_locked
from local_file_io import ledger_write_lock
from city_daily_ledger import (
    CityDailyLedgerError,
    apply_excel_manual_overrides,
    export_excel_view as export_city_daily_excel_view,
    import_excel_manual_overrides,
    load_ledger as load_city_daily_ledger,
    materialize_city_daily as materialize_city_daily,
    merge_city_daily_source as merge_city_daily_source,
    find_missing_city_daily_dates as missing_city_daily_dates,
    save_ledger as save_city_daily_ledger,
)

from generate_briefing import (
    CITY_NAMES,
    COUNTY_SELECTOR_URL,
    EXPECTED_NATIONAL_STATION_COUNT,
    download_city_daily_data,
    parse_exported_date,
    rank_eq,
    validate_portal_page,
)
from generate_daily_charts import (
    CITY_DAILY_MANUAL_OVERRIDES_PATH,
    DAILY_QC_CORRECTIONS_PATH,
    STATE_PATH,
    TARGET_STATIONS,
    DailyChartError,
    apply_city_daily_quality_corrections,
    download_text_report,
    new_run_directory,
    normalize_text,
    parse_city_daily,
    parse_flagged_number,
    select_target_stations,
)
from pollutant_source_policy import (
    PREVIOUS_MONTH_RAW_THROUGH_DAY,
    split_reviewed_and_raw_periods,
)
from noise_briefing.report_rules import parse_noise_level
from noise_briefing.weekly_periods import build_weekly_noise_report_segments
from official_report_cache import OFFICIAL_XLS_SIGNATURE, OfficialReportCacheError, acquire_official_report
from data_paths import (
    CITY_DAILY_LEDGER_PATH,
    STATION_DAILY_LEDGER_PATH,
    WEEKLY_LOCAL_CACHE_ROOT,
    WEEKLY_OFFICIAL_CACHE_INDEX_PATH,
)
from station_daily_ledger import (
    contiguous_date_ranges,
    export_station_daily_workbook,
    load_station_daily_ledger,
    materialize_station_daily,
    merge_station_daily_source,
    find_missing_station_daily_dates,
    save_station_daily_ledger,
)
from output_directory import open_output_directory


PROJECT = Path(__file__).resolve().parent
OUTPUT_ROOT = PROJECT / "每周图表归档"
AIR_TEMPLATE = PROJECT / "templates" / "空气质量模板-hbk.xlsx"
NOISE_TEMPLATE = PROJECT / "templates" / "噪声模板-hbk.xlsx"
MASTER_TEMPLATE = PROJECT / "templates" / "周图日历模板-hbk.xlsx"
UPDATER = PROJECT / "chart_runtime" / "update_weekly_excel_native.ps1"
WPS_RANGE_EXPORTER = PROJECT / "chart_runtime" / "export_wps_range_picture.ps1"
NOISE_STATE = PROJECT / "noise_briefing" / "private" / "noise_storage_state.json"
NOISE_DOWNLOADER = PROJECT / "noise_briefing" / "noise_download.py"
NOISE_MENU = PROJECT / "noise_briefing" / "noise_menu.py"
SHANGHAI = timezone(timedelta(hours=8))
CITY_ORDER = tuple(CITY_NAMES.values())
TARGET_CITY = "景德镇市"
JDZ_NOISE_SITES = (
    "昌江区高新区",
    "昌江区西郊街道",
    "昌江区新枫街道",
    "景兴大道",
    "珠山区里村街道",
    "珠山区新厂街道",
    "珠山区新村街道",
)

QUIET_OUTPUT = False


STATION_PARENT_LABELS = ("数据查询",)
STATION_CHILD_LABELS = ("站点",)
STATION_REPORT_LABELS = ("站点监测数据查询",)
COUNTY_PARENT_LABELS = ("分析报表",)
COUNTY_CHILD_LABELS = ("县区报表",)
COUNTY_REPORT_LABELS = (
    "区县浓度及同比变化情况表(PM2.5保留一位小数)",
    "区县浓度及同比变化情况表（PM2.5保留一位小数）",
)
COUNTY_COMPARISON_REPORT_PATH = "Page/DistrictPollutantAnChange_Copy_1"


class WeeklyChartError(RuntimeError):
    pass


_Material = TypeVar("_Material")


# ── 周图日期：统一计算自然周、本年月历和上年同月取材范围 ──
@dataclass(frozen=True)
class _WeeklyDates:
    report_date: date
    cutoff: date
    week_start: date
    calendar_start: date
    calendar_reviewed: tuple[date, date] | None
    calendar_raw: tuple[date, date]
    prior_cutoff: date
    prior_month_start: date
    prior_month_end: date


WEEKLY_NOISE_SOURCES = {
    "审核": "本年审核（截止日前两日以前）",
    "原始": "本年原始（截止日最近两日）",
}


class _CitySnapshotError(WeeklyChartError):
    def __init__(self, path: Path, reason: Exception) -> None:
        super().__init__(f"城市日值快照不可用：{path}。{reason}")
        self.path = path


# ── 材料交接：业务输入与来源记录分开，组合时仍保留各自原有字段 ──
_CityDaily = dict[str, dict[date, dict[str, float | None]]]
_StationDaily = dict[str, dict[date, float | None]]


@dataclass(frozen=True)
class _MaterialResult(Generic[_Material]):
    # data 可以是已读日值，也可以是留到组装时解析的官方表路径。
    data: _Material
    audit: dict[str, Any]


@dataclass(frozen=True)
class _NoiseResult:
    records: list[dict[str, Any]]
    source_archive: Path


# ── [W01] 运行与目录 ──
def progress(message: str = "", *, flush: bool = False) -> None:
    """Write optional diagnostic progress without cluttering the launcher UI."""
    if not QUIET_OUTPUT:
        print(message, flush=flush)


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成景德镇空气质量与噪声每周7图归档。")
    parser.add_argument(
        "--report-date",
        type=date.fromisoformat,
        help="汇报日 YYYY-MM-DD；默认使用北京时间今天。",
    )
    parser.add_argument("--state", type=Path, default=STATE_PATH)
    parser.add_argument("--output-root", type=Path, default=OUTPUT_ROOT)
    parser.add_argument("--show-browser", action="store_true")
    parser.add_argument(
        "--sample",
        action="store_true",
        help="不访问网站，使用模板中的示例数值验证Excel更新和截图。",
    )
    parser.add_argument(
        "--download-only",
        action="store_true",
        help="只下载并整理每周7图所需数据，不更新Excel、不导出图片。",
    )
    parser.add_argument(
        "--existing-run-dir",
        type=Path,
        help=(
            "只使用指定归档中的“原始数据”生成，不访问网站。参数既可指向"
            "本次归档文件夹，也可直接指向其“原始数据”子文件夹。"
        ),
    )
    parser.add_argument(
        "--quiet",
        action="store_true",
        help="只显示必要的成功或失败结果；详细状态仍写入归档日志。",
    )
    return parser.parse_args(argv)


def resolve_existing_run_dir(path: Path) -> Path:
    """Normalize the folder used by the manual/offline recovery workflow."""
    resolved = path.expanduser().resolve()
    if resolved.name == "原始数据":
        resolved = resolved.parent
    if not (resolved / "原始数据").is_dir():
        raise WeeklyChartError(
            "所选目录中没有“原始数据”文件夹：" + str(resolved)
        )
    return resolved


# ── [W02] 日期和报表清单 ──
def get_last_completed_sunday(report_date: date) -> date:
    """Return the most recent Sunday that finished before the report date."""
    days_back = report_date.isoweekday() % 7
    if days_back == 0:
        days_back = 7
    return report_date - timedelta(days=days_back)


def previous_year_date(value: date) -> date:
    try:
        return value.replace(year=value.year - 1)
    except ValueError:
        return value.replace(year=value.year - 1, month=2, day=28)


def _calculate_weekly_material_dates(report_date: date) -> _WeeklyDates:
    # 先确定自然周，再推导本年月历和上年同月的取材范围。
    cutoff = get_last_completed_sunday(report_date)
    week_start = cutoff - timedelta(days=6)
    month_start = cutoff.replace(day=1)
    calendar_start = month_start - timedelta(days=month_start.weekday())
    calendar_reviewed, calendar_raw = split_reviewed_and_raw_periods(
        calendar_start, cutoff
    )
    prior_cutoff = previous_year_date(cutoff)
    prior_month_start = prior_cutoff.replace(day=1)
    prior_month_end = date(
        prior_cutoff.year,
        prior_cutoff.month,
        calendar.monthrange(prior_cutoff.year, prior_cutoff.month)[1],
    )
    return _WeeklyDates(
        report_date=report_date,
        cutoff=cutoff,
        week_start=week_start,
        calendar_start=calendar_start,
        calendar_reviewed=calendar_reviewed,
        calendar_raw=calendar_raw,
        prior_cutoff=prior_cutoff,
        prior_month_start=prior_month_start,
        prior_month_end=prior_month_end,
    )


# [W02.01] 手补说明和自动检查都需要中文用途与规定文件名
def build_required_weekly_report_filenames(report_date: date) -> list[tuple[str, str]]:
    """按汇报日返回每份周图官方报表的中文用途和文件名，供补数说明和材料检查共用。"""
    dates = _calculate_weekly_material_dates(report_date)
    cutoff = dates.cutoff
    calendar_reviewed = dates.calendar_reviewed
    calendar_raw = dates.calendar_raw
    result: list[tuple[str, str]] = []
    # 跨月日历只有在需要审核段时才列出对应的手工文件。
    if calendar_reviewed is not None:
        result.append(
            (
                "本年城市日均审核（日历图上月日期）",
                "city_daily_weekly_current_calendar_reviewed_"
                f"{calendar_reviewed[0]}_{calendar_reviewed[1]}.xls",
            )
        )
    result.extend([
        (
            "本年城市日均原始（日历图及上周城市图）",
            "city_daily_weekly_current_calendar_raw_"
            f"{calendar_raw[0]}_{calendar_raw[1]}.xls",
        ),
        (
            "上年同月完整月份城市日均审核（日历图）",
            "city_daily_weekly_prior_full_month_reviewed_"
            f"{dates.prior_month_start}_{dates.prior_month_end}.xls",
        ),
        (
            "景德镇四国控站上周日均原始（站点表及距平图）",
            f"四国控站日均原始_{dates.week_start}_{cutoff}.xls",
        ),
        (
            "全省区县累计同比原始（区县累计表）",
            f"区县累计同比_原始_{date(cutoff.year, 1, 1)}_{cutoff}.xls",
        ),
    ])
    for kind, filename, _, _ in build_weekly_noise_report_segments(cutoff):
        label = "噪声本年审核段" if kind == "审核" else "噪声本年末两日原始段"
        result.append((label, filename))
    return result


def write_weekly_manual_input_guide(run_dir: Path, report_date: date) -> None:
    raw_dir = run_dir / "原始数据"
    raw_dir.mkdir(parents=True, exist_ok=True)
    lines = [
        "每周七图手动补数说明",
        "=" * 30,
        f"汇报日：{report_date}",
        f"最近完整自然周截止日：{get_last_completed_sunday(report_date)}",
        "",
        "自动下载失败时，把手动导出的文件放入本目录，并改成以下精确文件名：",
        *(
            f"{index}. {label}\n   {filename}"
            for index, (label, filename) in enumerate(
                build_required_weekly_report_filenames(report_date), start=1
            )
        ),
        "",
        "national_stations.json 不是手动恢复的必需文件。",
        "补齐后从 START_BRIEFING 选择“使用已下载/手动补充数据生成每周七图”。",
        "该功能只读取本文件夹，不登录网站，也不会重新下载。",
    ]
    (raw_dir / "手动补数说明.txt").write_text(
        "\n".join(lines) + "\n", encoding="utf-8"
    )


# ── [W03] 本地文件复用 ──
def _has_valid_download_file_format(candidate_path: Path) -> bool:
    """Only reuse complete files from an earlier run for the same report date."""
    if not candidate_path.is_file():
        return False
    try:
        file_bytes = candidate_path.read_bytes()
        if candidate_path.suffix.lower() in {".xls", ".xlsx"}:
            # 两个平台都存在“扩展名是 .xlsx、内容却是旧版 BIFF8/OLE”
            # 的导出文件，因此按文件签名校验，不能只按扩展名判断。
            return len(file_bytes) >= 1_000 and (
                file_bytes.startswith(bytes.fromhex("D0CF11E0A1B11AE1"))
                or file_bytes.startswith(b"PK")
            )
        if candidate_path.suffix.lower() == ".json":
            json.loads(file_bytes.decode("utf-8"))
            return True
    except (OSError, UnicodeDecodeError, json.JSONDecodeError):
        return False
    return candidate_path.stat().st_size >= 1_000


# ── 同日复用：先查本期，再复制第一份通过检查的旧材料 ──
def _find_or_reuse_same_day_file(
    run_dir: Path,
    filename: str,
    read_candidate_data: Callable[[Path], _Material] | None = None,
) -> tuple[Path, _Material | None] | None:
    """Return the local path and any data produced while checking the selected file."""
    current_run_file_path = run_dir / "原始数据" / filename

    def read_candidate(path: Path) -> tuple[Path, _Material | None] | None:
        # 文件格式不符或内容读不通，才尝试下一个候选。
        if not _has_valid_download_file_format(path):
            return None
        try:
            candidate_read_result = read_candidate_data(path) if read_candidate_data is not None else None
        except Exception:
            return None
        if candidate_read_result is False:
            return None
        return current_run_file_path, candidate_read_result

    current = read_candidate(current_run_file_path)
    if current is not None:
        return current
    day_dir = run_dir.parent
    if not day_dir.is_dir():
        return None
    current_run = run_dir.resolve()
    previous_runs = sorted(
        (
            item
            for item in day_dir.iterdir()
            if item.is_dir() and item.resolve() != current_run
        ),
        key=lambda item: item.name,
        reverse=True,
    )
    for previous_run in previous_runs:
        candidate = previous_run / "原始数据" / filename
        selected = read_candidate(candidate)
        if selected is None:
            progress(
                "      已跳过内容日期或站点范围不符的旧缓存："
                f"{previous_run.name}\\{filename}",
                flush=True,
            )
            continue
        current_run_file_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(candidate, current_run_file_path)
        progress(f"      已复用当天先前成功下载：{filename}", flush=True)
        return selected
    return None


def _download_with_retry(label: str, action):
    """Retry only the failed item once; completed items remain on disk."""
    last_error: Exception | None = None
    for attempt in range(1, 3):
        try:
            return action()
        except Exception as error:  # Preserve the original domain exception.
            last_error = error
            if attempt == 2:
                raise
            progress(
                f"      {label}第1次失败：{error}\n"
                "      5秒后只重试这一项，不会重下前面的文件……",
                flush=True,
            )
            time.sleep(5)
    raise last_error or WeeklyChartError(f"{label}失败。")


# ── 手补材料：当前和同日归档都没有可用文件时，给出一个补数提示 ──
def require_local_weekly_file(
    run_dir: Path, filename: str, validate: Callable[[Path], bool] | None = None
) -> Path:
    material = _find_or_reuse_same_day_file(run_dir, filename, validate)
    if material is not None:
        return material[0]
    raise WeeklyChartError(
        "手动补数目录缺少文件："
        + filename
        + "。请查看“原始数据\\手动补数说明.txt”。"
    )


def _locate_official_report_and_record_source(run_dir: Path, filename: str) -> _MaterialResult[Path]:
    # 上年同期与区县保留原有文件查找规则，组装时再读取正式统计值。
    path = require_local_weekly_file(run_dir, filename)
    return _MaterialResult(
        data=path,
        audit={
            "status": "existing_run_official_file",
            "source_file": str(path.resolve()),
        },
    )


# ── [W04] 本年城市日值 ──
def validate_city_daily_range(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    start_date: date,
    end_date: date,
) -> None:
    missing: list[str] = []
    for city in CITY_ORDER:
        day = start_date
        while day <= end_date:
            if day not in daily.get(city, {}):
                missing.append(f"{city}/{day}")
            day += timedelta(days=1)
    if missing:
        sample = "、".join(missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise WeeklyChartError(
            f"城市日值官方文件缺少{sample}{suffix}，共{len(missing)}条。"
        )


# [周图导航·城市补缺] 按审核段和原始段找缺日，调用传入的下载函数，校验报表和站点名单；合并台账并输出来源值快照。
def prepare_city_daily_from_ledger(
    *,
    ledger_path: Path,
    raw_dir: Path,
    reviewed_period: tuple[date, date] | None,
    raw_period: tuple[date, date],
    downloader: Callable[
        [str, date, date], tuple[Path, list[dict[str, str]]]
    ],
) -> tuple[
    dict[str, dict[date, dict[str, float | None]]],
    list[dict[str, str]],
    dict[str, Any],
]:
    """Use weekly raw/reviewed source layers without daily manual/effective rules."""
    ledger = load_city_daily_ledger(ledger_path)
    periods = [("reviewed", reviewed_period), ("raw", raw_period)]
    missing_by_kind: dict[str, list[date]] = {}
    downloaded_batches: list[tuple[str, Path, _CityDaily]] = []
    national_stations: list[dict[str, str]] | None = None
    for source_kind, period in periods:
        if period is None:
            continue
        missing = missing_city_daily_dates(
            ledger,
            cities=CITY_ORDER,
            start_date=period[0],
            end_date=period[1],
            source_kind=source_kind,
        )
        missing_by_kind[source_kind] = missing
        for range_start, range_end in contiguous_date_ranges(missing):
            downloaded, stations = downloader(source_kind, range_start, range_end)
            parsed = parse_city_daily([downloaded])
            validate_city_daily_range(
                parsed, start_date=range_start, end_date=range_end
            )
            # 首段确定站点清单，后续各段先核对清单，再合并这一段。
            if national_stations is None:
                national_stations = stations
            elif national_stations != stations:
                raise WeeklyChartError("城市日值补下载使用的国控站清单不一致。")
            parsed_period = {
                city: {day: values for day, values in rows.items() if range_start <= day <= range_end}
                for city, rows in parsed.items()
            }
            downloaded_batches.append((source_kind, downloaded, parsed_period))
    updates: list[dict[str, object]] = []
    if downloaded_batches:
        # 整批站点校验通过再写入。重新读盘，只补其他流程尚未登记的记录。
        with ledger_write_lock(ledger_path):
            ledger = load_city_daily_ledger(ledger_path)
            for source_kind, downloaded, parsed in downloaded_batches:
                updates.append(merge_city_daily_source(
                    ledger, parsed, source_kind=source_kind, source_file=downloaded, missing_only=True,
                ))
            if any(update["inserted"] for update in updates):
                save_city_daily_ledger(ledger_path, ledger)
    downloaded_files = [str(path.resolve()) for _, path, _ in downloaded_batches]
    start_date = reviewed_period[0] if reviewed_period is not None else raw_period[0]
    daily = materialize_city_daily(
        ledger,
        cities=CITY_ORDER,
        start_date=start_date,
        end_date=raw_period[1],
        raw_start=raw_period[0],
    )
    snapshot = {
        "data_type": "weekly_city_daily_raw_reviewed_source_layers",
        "ledger_file": str(ledger_path.resolve()),
        "reviewed_period": (
            [reviewed_period[0].isoformat(), reviewed_period[1].isoformat()]
            if reviewed_period is not None
            else None
        ),
        "raw_period": [raw_period[0].isoformat(), raw_period[1].isoformat()],
        "effective_or_manual_values_applied": False,
        "missing_dates_before_update": {
            key: [day.isoformat() for day in value]
            for key, value in missing_by_kind.items()
        },
        "downloaded_files": downloaded_files,
        "updates": updates,
        "records": {
            city: {
                day.isoformat(): values for day, values in city_rows.items()
            }
            for city, city_rows in daily.items()
        },
    }
    snapshot_path = raw_dir / "本年城市日值来源层台账快照.json"
    snapshot_path.write_text(
        json.dumps(snapshot, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return daily, national_stations or [], {
        "status": "downloaded_missing_ranges" if downloaded_files else "reused_long_term_ledger",
        "ledger_file": str(ledger_path.resolve()),
        "snapshot_file": str(snapshot_path.resolve()),
        "missing_ranges": {
            key: [
                [start.isoformat(), end.isoformat()]
                for start, end in contiguous_date_ranges(value)
            ]
            for key, value in missing_by_kind.items()
        },
        "downloaded_files": downloaded_files,
        "updates": updates,
        "uses_excel_manual_effective": False,
        "uses_json_manual_corrections": False,
    }


# [周图导航·城市有效值] 来源值上先应用已确认 JSON 修正，再应用 Excel 人工值；保存最终有效值快照。
def apply_weekly_city_effective_values(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    raw_dir: Path,
    start_date: date,
    target_date: date,
    reviewed_period: tuple[date, date] | None,
    raw_period: tuple[date, date],
    excel_manual_import: dict[str, object],
    corrections_path: Path = DAILY_QC_CORRECTIONS_PATH,
    overrides_path: Path = CITY_DAILY_MANUAL_OVERRIDES_PATH,
) -> tuple[Path, dict[str, object]]:
    """Apply the same Python correction/Excel priority used by daily charts."""
    applied_corrections = apply_city_daily_quality_corrections(
        daily,
        target_date=target_date,
        corrections_path=corrections_path,
        start_date=start_date,
    )
    try:
        applied_excel_overrides = apply_excel_manual_overrides(
            daily,
            overrides_path=overrides_path,
            target_date=target_date,
            start_date=start_date,
        )
    except CityDailyLedgerError as exc:
        raise WeeklyChartError(str(exc)) from exc
    snapshot = {
        "data_type": "weekly_city_daily_effective",
        "reviewed_period": (
            [reviewed_period[0].isoformat(), reviewed_period[1].isoformat()]
            if reviewed_period is not None
            else None
        ),
        "raw_period": [raw_period[0].isoformat(), raw_period[1].isoformat()],
        "effective_or_manual_values_applied": True,
        "effective_priority": [
            "platform_raw_or_reviewed_source_layer",
            "approved_json_quality_correction",
            "excel_manual_effective_value",
        ],
        "city_daily_corrections": applied_corrections,
        "city_daily_excel_overrides": applied_excel_overrides,
        "city_daily_excel_import": {
            "status": excel_manual_import.get("status"),
            "override_count": len(excel_manual_import.get("overrides", [])),
        },
        "records": {
            city: {
                day.isoformat(): values for day, values in city_rows.items()
            }
            for city, city_rows in daily.items()
        },
    }
    snapshot_path = raw_dir / "本年城市日值有效值台账快照.json"
    snapshot_path.write_text(
        json.dumps(snapshot, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return snapshot_path, {
        "effective_snapshot_file": str(snapshot_path.resolve()),
        "uses_excel_manual_effective": True,
        "uses_json_manual_corrections": True,
        "applied_correction_count": len(applied_corrections),
        "applied_excel_override_count": len(applied_excel_overrides),
        "excel_import_status": excel_manual_import.get("status"),
    }


def reuse_historical_national_stations(raw_dir: Path) -> list[dict[str, str]]:
    """Copy the newest validated national-station selector log into this run."""
    candidates = sorted(
        OUTPUT_ROOT.glob("**/原始数据/national_stations.json"),
        key=lambda item: (item.stat().st_mtime_ns, str(item)),
        reverse=True,
    )
    for candidate in candidates:
        try:
            payload = json.loads(candidate.read_text(encoding="utf-8"))
            stations = list(payload.get("stations", []))
        except (OSError, ValueError):
            continue
        if (
            len(stations) == EXPECTED_NATIONAL_STATION_COUNT
            and all(item.get("code") and item.get("name") for item in stations)
        ):
            destination = raw_dir / "national_stations.json"
            if candidate.resolve() != destination.resolve():
                shutil.copy2(candidate, destination)
            return stations
    return []


# [W04.01] 材料检查与离线生成共用的快照读取。
# ── 城市材料：按优先级读取本期快照，没有快照才交给调用方查 Excel ──
# [周图导航·城市快照] 离线生成和材料检查共用。
# ├─ 有效值快照存在 → 读取并校验；坏文件抛出 _CitySnapshotError。
# ├─ 有效值不存在 → 用同样规则查审核＋原始快照。
# └─ 两者均不存在 → 返回 None，让调用方查 Excel。
def _read_local_city_snapshot(
    raw_dir: Path,
    *,
    reviewed_period: tuple[date, date] | None,
    raw_period: tuple[date, date],
    week_start: date,
) -> tuple[Path, dict[str, dict[date, dict[str, float | None]]], bool] | None:
    expected_reviewed = (
        [day.isoformat() for day in reviewed_period] if reviewed_period else None
    )
    expected_raw = [day.isoformat() for day in raw_period]
    start_date = reviewed_period[0] if reviewed_period else raw_period[0]

    # 有效值优先。只有路径确实不存在，才尝试下一种材料。
    for filename, data_type, is_effective_snapshot in (
        ("本年城市日值有效值台账快照.json", "weekly_city_daily_effective", True),
        ("本年城市日值来源层台账快照.json", "weekly_city_daily_raw_reviewed_source_layers", False),
    ):
        city_snapshot_path = raw_dir / filename
        try:
            city_snapshot_path.lstat()
        except FileNotFoundError:
            continue
        except OSError as error:
            raise _CitySnapshotError(city_snapshot_path, error) from error

        try:
            city_snapshot_dict = json.loads(city_snapshot_path.read_text(encoding="utf-8"))
            # 类型和日期要相符。历史布尔字段与类型矛盾时也必须拒绝。
            if (
                city_snapshot_dict["data_type"] != data_type
                or city_snapshot_dict["reviewed_period"] != expected_reviewed
                or city_snapshot_dict["raw_period"] != expected_raw
                or city_snapshot_dict["effective_or_manual_values_applied"] is not is_effective_snapshot
            ):
                raise WeeklyChartError("快照类型、人工值标记或日期与本期口径不符。")

            # 将 JSON 日期转回 date，并为每一天复制一份指标字典。
            city_daily_pollutants = {}
            snapshot_records_by_city = city_snapshot_dict["records"]
            if not isinstance(snapshot_records_by_city, dict):
                raise WeeklyChartError("快照的 records 必须是城市记录对象。")
            for city, pollutant_records_by_date_text in snapshot_records_by_city.items():
                if not isinstance(pollutant_records_by_date_text, dict):
                    raise WeeklyChartError(f"{city} 的日值记录必须是日期对象。")
                city_daily_pollutants[city] = {}
                for day, daily_pollutant_values in pollutant_records_by_date_text.items():
                    if not isinstance(daily_pollutant_values, dict):
                        raise WeeklyChartError(f"{city} {day} 的指标必须是对象。")
                    # 快照声明的区间与实际记录都要核对，避免月末前带入未来日期。
                    record_date = date.fromisoformat(day)
                    if not start_date <= record_date <= raw_period[1]:
                        raise WeeklyChartError(f"{city} {day} 超出本期城市日值范围。")
                    # 日历允许空值，周排名需要的 PM2.5 仍由下方周统计检查。
                    for field in ("pm25", "o3"):
                        indicator_value = daily_pollutant_values.get(field)
                        if indicator_value is None:
                            continue
                        try:
                            finite = math.isfinite(float(indicator_value))
                        except (TypeError, ValueError, OverflowError):
                            finite = False
                        # 布尔值能被 float 转为 0 或 1，但不是监测值。
                        if isinstance(indicator_value, bool) or not finite:
                            raise WeeklyChartError(f"{city} {day} 的 {field} 不是有效数值。")
                    city_daily_pollutants[city][record_date] = dict(daily_pollutant_values)
            validate_city_daily_range(city_daily_pollutants, start_date=start_date, end_date=raw_period[1])
            # 日期齐全仍可能缺周排名所需的 PM2.5。
            calculate_city_daily_ranks_and_weekly_means(city_daily_pollutants, week_start)
        except (OSError, ValueError, KeyError, TypeError, WeeklyChartError) as error:
            # 已选快照读坏了，报出具体文件，不能用来源层或 Excel 掩盖。
            raise _CitySnapshotError(city_snapshot_path, error) from error
        return city_snapshot_path, city_daily_pollutants, is_effective_snapshot
    return None


# ── 离线城市：读取本期快照或同日可复用的官方表 ──
# [周图导航·离线城市] _read_local_city_snapshot() 有值就直接使用；两类快照都没有才找 Excel。
def _load_current_city_daily(
    *,
    calendar_raw,
    calendar_reviewed,
    run_dir,
    week_start,
) -> _MaterialResult[_CityDaily]:
    def valid_city_week_cache(path: Path) -> bool:
        """The city file must really cover every city/day of the target week."""
        daily = parse_city_daily([path])
        calculate_city_daily_ranks_and_weekly_means(daily, week_start)
        return True

    current_paths: list[Path] = []
    raw = run_dir / "原始数据"
    snapshot = _read_local_city_snapshot(
        raw, reviewed_period=calendar_reviewed, raw_period=calendar_raw,
        week_start=week_start,
    )
    # 本期存在快照就直接使用其数据和来源，保留归档原有的审计字段。
    if snapshot is not None:
        snapshot_path, current_daily, effective = snapshot
        city_reuse = {
            "status": "existing_run_effective_snapshot" if effective else "existing_run_local_snapshot",
            "effective_snapshot_file" if effective else "snapshot_file": str(snapshot_path.resolve()),
            "uses_excel_manual_effective": effective,
            "uses_json_manual_corrections": effective,
        }
    else:
        if calendar_reviewed is not None:
            progress(
                f"  1a/5 核对城市日均审核数据（日历上月日期，"
                f"{calendar_reviewed[0]}至{calendar_reviewed[1]}）……"
            )
            reviewed_name = (
                "city_daily_weekly_current_calendar_reviewed_"
                f"{calendar_reviewed[0]}_{calendar_reviewed[1]}.xls"
            )
            reviewed_path = require_local_weekly_file(run_dir, reviewed_name)
            current_paths.append(reviewed_path)
        progress(
            f"  {'1b/5' if calendar_reviewed is not None else '1/5'} "
            f"核对城市日均原始数据（{calendar_raw[0]}至{calendar_raw[1]}）……"
        )
        raw_name = (
            "city_daily_weekly_current_calendar_raw_"
            f"{calendar_raw[0]}_{calendar_raw[1]}.xls"
        )
        raw_path = require_local_weekly_file(run_dir, raw_name, valid_city_week_cache)
        current_paths.append(raw_path)
        current_daily = parse_city_daily(current_paths)
        city_reuse = {
            "status": "existing_run_official_files",
            "source_files": [str(path.resolve()) for path in current_paths],
        }
    return _MaterialResult(data=current_daily, audit=city_reuse)


# ── 在线城市：补长期台账，应用确认值并保存本期快照 ──
# [周图导航·在线城市] 导入人工值，调用 prepare_city_daily_from_ledger() 补平台数据，再应用修正生成有效值。
def _prepare_current_city_daily(
    *,
    calendar_raw,
    calendar_reviewed,
    calendar_start,
    cutoff,
    raw,
    show_browser,
    state,
) -> tuple[_MaterialResult[_CityDaily], list[dict[str, str]]]:
    progress("  1/5 检查本年城市日值raw/reviewed长期台账，仅补缺失日期……")
    try:
        excel_manual_import = import_excel_manual_overrides(
            project_dir=PROJECT,
            ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH,
            year=cutoff.year,
        )
    except CityDailyLedgerError as exc:
        raise WeeklyChartError(str(exc)) from exc

    def download_missing_city_range(
        source_kind: str, range_start: date, range_end: date
    ) -> tuple[Path, list[dict[str, str]]]:
        return _download_with_retry(
            f"城市日均{source_kind}缺失数据（{range_start}至{range_end}）",
            lambda: download_city_daily_data(
                state_path=state,
                output_dir=raw,
                start_date=range_start,
                end_date=range_end,
                expected_stations=EXPECTED_NATIONAL_STATION_COUNT,
                show_browser=show_browser,
                verity_state="1" if source_kind == "reviewed" else "0",
                file_tag=f"weekly_missing_{source_kind}",
                ns_type="2",
            ),
        )

    current_daily, national_stations, city_reuse = prepare_city_daily_from_ledger(
        ledger_path=CITY_DAILY_LEDGER_PATH,
        raw_dir=raw,
        reviewed_period=calendar_reviewed,
        raw_period=calendar_raw,
        downloader=download_missing_city_range,
    )
    effective_snapshot_path, effective_audit = apply_weekly_city_effective_values(
        current_daily,
        raw_dir=raw,
        start_date=calendar_start,
        target_date=cutoff,
        reviewed_period=calendar_reviewed,
        raw_period=calendar_raw,
        excel_manual_import=excel_manual_import,
        corrections_path=DAILY_QC_CORRECTIONS_PATH,
        overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH,
    )
    city_reuse.update(effective_audit)
    try:
        city_ledger_excel = export_city_daily_excel_view(
            project_dir=PROJECT,
            ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH,
            year=cutoff.year,
        )
    except CityDailyLedgerError as exc:
        raise WeeklyChartError(str(exc)) from exc
    city_reuse["ledger_excel"] = str(city_ledger_excel.resolve())
    city_reuse["effective_snapshot_file"] = str(
        effective_snapshot_path.resolve()
    )
    if not national_stations:
        national_stations = reuse_historical_national_stations(raw)
    # 全国站点清单只交给在线四站补下载，城市组装只用日值和审计。
    return _MaterialResult(data=current_daily, audit=city_reuse), national_stations


def calculate_city_daily_ranks_and_weekly_means(
    daily: dict[str, dict[date, dict[str, float | None]]],
    week_start: date,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    dates = [week_start + timedelta(days=index) for index in range(7)]
    weekly_pm25_mean_rows: list[dict[str, Any]] = []
    daily_pm25_rank_rows: list[dict[str, Any]] = []
    for day in dates:
        pm25_by_city: dict[str, float] = {}
        for city in CITY_ORDER:
            value = daily.get(city, {}).get(day, {}).get("pm25")
            if value is None:
                raise WeeklyChartError(f"{city}缺少{day}的PM2.5日均值。")
            pm25_by_city[city] = float(value)
        target_city_pm25 = pm25_by_city[TARGET_CITY]
        daily_pm25_rank_rows.append(
            {
                "date": day.isoformat(),
                "weekday": day.isoweekday(),
                "values": pm25_by_city,
                "target": target_city_pm25,
                "target_rank": rank_eq(target_city_pm25, pm25_by_city.values()),
            }
        )
    for city in CITY_ORDER:
        city_week_pm25_values = [item["values"][city] for item in daily_pm25_rank_rows]
        weekly_pm25_mean_rows.append({"city": city, "mean": fmean(city_week_pm25_values)})
    all_city_day_pm25_values = [value for item in daily_pm25_rank_rows for value in item["values"].values()]
    weekly_pm25_mean_rows.append({"city": "全省", "mean": fmean(all_city_day_pm25_values)})
    weekly_pm25_mean_rows.sort(
        key=lambda item: (
            -item["mean"],
            item["city"],
        )
    )
    return daily_pm25_rank_rows, weekly_pm25_mean_rows


# ── [W05] 上年同期和日历 ──
def build_prior_city_month_cache_query(start_date: date, end_date: date) -> dict[str, object]:
    return {
        "report_type": "city_daily_status",
        "purpose": "weekly_calendar_prior_full_month",
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "verity_state": "1",
        "ns_type": "1",
        "station_category": "155",
        "station_type": "national",
        "expected_station_count": EXPECTED_NATIONAL_STATION_COUNT,
    }


# ── 在线去年日历：从官方缓存取得完整同月审核表，缺失才下载 ──
# [周图导航·上年同月] 在线通过 acquire_official_report() 取完整月份审核表。
def _prepare_prior_city_month(
    *,
    prior_month_end,
    prior_month_start,
    raw,
    show_browser,
    state,
) -> _MaterialResult[Path]:
    progress("  2/5 下载上年同月完整月份城市日均审核数据……")
    prior_name = (
        "city_daily_weekly_prior_full_month_reviewed_"
        f"{prior_month_start}_{prior_month_end}.xls"
    )

    def validate_prior_city_month(path: Path) -> None:
        validate_city_daily_range(
            parse_city_daily([path]), start_date=prior_month_start, end_date=prior_month_end
        )

    def download_prior_city_month(_destination: Path) -> Path:
        downloaded, _ = _download_with_retry(
            "上年同月城市日均审核数据",
            lambda: download_city_daily_data(
                state_path=state,
                output_dir=raw,
                start_date=prior_month_start,
                end_date=prior_month_end,
                expected_stations=EXPECTED_NATIONAL_STATION_COUNT,
                show_browser=show_browser,
                verity_state="1",
                file_tag="weekly_prior_full_month_reviewed_download",
                ns_type="1",
            ),
        )
        return downloaded

    try:
        path, audit = acquire_official_report(
            index_path=WEEKLY_OFFICIAL_CACHE_INDEX_PATH,
            cache_root=WEEKLY_LOCAL_CACHE_ROOT,
            category="weekly_prior_city_full_month_reviewed",
            query=build_prior_city_month_cache_query(
                prior_month_start, prior_month_end
            ),
            destination=raw / prior_name,
            validator=validate_prior_city_month,
            downloader=download_prior_city_month,
            historical_roots=[OUTPUT_ROOT],
        )
    except OfficialReportCacheError as exc:
        raise WeeklyChartError(str(exc)) from exc
    # 此处交回通过缓存校验的文件，日历统计仍由组装阶段处理。
    return _MaterialResult(data=path, audit=audit)


def extract_calendar_pollutant_values(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    year: int,
    month: int,
    pollutant: str,
    include_leading_days: bool = False,
) -> dict[str, float]:
    month_start = date(year, month, 1)
    range_start = (
        month_start - timedelta(days=month_start.weekday())
        if include_leading_days
        else month_start
    )
    range_end = date(year, month, calendar.monthrange(year, month)[1])
    calendar_values_by_date: dict[str, float] = {}
    for day, record in daily.get(TARGET_CITY, {}).items():
        if range_start <= day <= range_end and record.get(pollutant) is not None:
            calendar_values_by_date[day.isoformat()] = float(record[pollutant])  # type: ignore[arg-type]
    return calendar_values_by_date


# ── [W06] 四站日均 ──
def parse_station_daily(path: Path) -> dict[str, dict[date, float | None]]:
    matrix = read_xls_matrix(path)
    header_index, headers = find_excel_header_row(
        matrix, ("站点", "日期", "PM2.5"), normalize=normalize_text, error_type=WeeklyChartError,
    )
    station_index = find_excel_column_index(headers, ("站点", "站点名称"), error_type=WeeklyChartError)
    date_index = find_excel_column_index(headers, ("日期", "数据时间"), error_type=WeeklyChartError)
    pm25_index = find_excel_column_index(headers, ("PM2.5",), error_type=WeeklyChartError)
    result: dict[str, dict[date, float | None]] = defaultdict(dict)
    for row in matrix[header_index + 1 :]:
        if max(station_index, date_index, pm25_index) >= len(row):
            continue
        station = str(row[station_index]).strip()
        if station not in TARGET_STATIONS:
            station = next(
                (
                    str(value).strip()
                    for value in row[:5]
                    if str(value).strip() in TARGET_STATIONS
                ),
                "",
            )
        day = parse_exported_date(row[date_index])
        value = parse_flagged_number(row[pm25_index])
        if station and day is not None:
            if day in result[station]:
                raise WeeklyChartError(f"{station}在{day}出现重复日均值。")
            result[station][day] = None if value is None else float(value)
    return result


def validate_station_week_file(path: Path, week_start: date) -> bool:
    """Verify a station export before it can be cached or used downstream."""
    rows = parse_station_daily(path)
    build_station_week_payload(rows, week_start)
    return True


def validate_station_daily_range(
    path: Path,
    *,
    start_date: date,
    end_date: date,
) -> dict[str, dict[date, float | None]]:
    """Require one official row per station/date, while allowing a real blank value."""
    rows = parse_station_daily(path)
    missing: list[str] = []
    for station in TARGET_STATIONS:
        day = start_date
        while day <= end_date:
            if day not in rows.get(station, {}):
                missing.append(f"{station}/{day}")
            day += timedelta(days=1)
    if missing:
        sample = "、".join(missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise WeeklyChartError(
            f"四站官方日均文件缺少{sample}{suffix}，共{len(missing)}条。"
        )
    return rows


# [周图导航·四站补缺] 【第 1 步】 查台账缺日 → 【第 2 步】 旧归档仅补未登记记录 → 【第 3 步】 下载剩余缺段 → 【第 4 步】 写日值快照并返回日值及来源。
def prepare_station_daily_from_ledger(
    *,
    ledger_path: Path,
    raw_dir: Path,
    start_date: date,
    end_date: date,
    downloader: Callable[[date, date, Path], Path],
    project_dir: Path | None = None,
    export_excel: bool = False,
    historical_roots: Iterable[Path] = (),
) -> tuple[dict[str, dict[date, float | None]], dict[str, Any]]:
    """Use official station daily records locally first and download missing dates only."""
    ledger = load_station_daily_ledger(ledger_path)
    missing = find_missing_station_daily_dates(
        ledger,
        stations=TARGET_STATIONS,
        start_date=start_date,
        end_date=end_date,
    )
    initial_missing = missing  # 后续重新计算缺日，不修改这份初始清单。
    historical_imports: list[str] = []
    historical_candidates: list[Path] = []
    if missing:
        # 台账已经齐全时，不扫描历史归档。
        for root in historical_roots:
            if root.is_dir():
                historical_candidates.extend(root.glob("**/四国控站日均原始_*.xls"))
        historical_candidates.sort(
            key=lambda item: (item.stat().st_mtime_ns, str(item)), reverse=True
        )
    for candidate in historical_candidates:
        if not missing:
            break
        matched = re.fullmatch(
            r"四国控站日均原始_(\d{4}-\d{2}-\d{2})_(\d{4}-\d{2}-\d{2})\.xls",
            candidate.name,
        )
        if not matched:
            continue
        candidate_start = date.fromisoformat(matched.group(1))
        candidate_end = date.fromisoformat(matched.group(2))
        if not any(candidate_start <= day <= candidate_end for day in missing):
            continue
        try:
            parsed = validate_station_daily_range(
                candidate, start_date=candidate_start, end_date=candidate_end
            )
        except Exception:
            continue
        with ledger_write_lock(ledger_path):
            # 解析完再加锁读取最新台账，历史件只填未登记的站日。
            ledger = load_station_daily_ledger(ledger_path)
            records = ledger["records"]
            additions = {}
            for station, rows in parsed.items():
                known_days = records.get(station, {})
                additions[station] = {}
                for day, value in rows.items():
                    if day.isoformat() not in known_days:
                        additions[station][day] = value
            if any(additions.values()):
                merge_station_daily_source(
                    ledger,
                    additions,
                    source_file=candidate,
                    query_start=candidate_start,
                    query_end=candidate_end,
                )
                save_station_daily_ledger(ledger_path, ledger)
                historical_imports.append(str(candidate.resolve()))
        missing = find_missing_station_daily_dates(
            ledger,
            stations=TARGET_STATIONS,
            start_date=start_date,
            end_date=end_date,
        )
    missing_ranges = contiguous_date_ranges(missing)
    updates: list[dict[str, object]] = []
    downloaded_files: list[str] = []
    for range_start, range_end in missing_ranges:
        filename = f"四国控站日均原始_{range_start}_{range_end}.xls"
        destination = raw_dir / filename
        downloaded = downloader(range_start, range_end, destination)
        parsed = validate_station_daily_range(
            downloaded, start_date=range_start, end_date=range_end
        )
        # 平台操作在锁外。合并时重新读，保留等待下载期间其他任务提交的日期。
        with ledger_write_lock(ledger_path):
            ledger = load_station_daily_ledger(ledger_path)
            updates.append(
                merge_station_daily_source(
                    ledger,
                    parsed,
                    source_file=downloaded,
                    query_start=range_start,
                    query_end=range_end,
                )
            )
            save_station_daily_ledger(ledger_path, ledger)
        downloaded_files.append(str(downloaded.resolve()))
    rows = materialize_station_daily(
        ledger,
        stations=TARGET_STATIONS,
        start_date=start_date,
        end_date=end_date,
    )
    snapshot = {
        "data_type": "platform_official_station_pm25_daily_raw",
        "ledger_file": str(ledger_path.resolve()),
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "missing_dates_before_update": [item.isoformat() for item in initial_missing],
        "missing_dates_after_historical_import": [
            item.isoformat() for item in missing
        ],
        "downloaded_files": downloaded_files,
        "historical_imports": historical_imports,
        "updates": updates,
        "records": {
            station: {
                day.isoformat(): value for day, value in station_rows.items()
            }
            for station, station_rows in rows.items()
        },
    }
    snapshot_path = raw_dir / f"四国控站官方日均台账快照_{start_date}_{end_date}.json"
    snapshot_path.write_text(
        json.dumps(snapshot, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    if export_excel and ledger_path.is_file() and project_dir is not None:
        export_station_daily_workbook(
            project_dir=project_dir,
            ledger_path=ledger_path,
            year=end_date.year,
        )
    return rows, {
        "status": "downloaded_missing_ranges" if missing_ranges else "reused_long_term_ledger",
        "ledger_file": str(ledger_path.resolve()),
        "snapshot_file": str(snapshot_path.resolve()),
        "missing_ranges": [
            [range_start.isoformat(), range_end.isoformat()]
            for range_start, range_end in missing_ranges
        ],
        "downloaded_files": downloaded_files,
        "historical_imports": historical_imports,
        "updates": updates,
    }


def read_station_daily_run_snapshot(
    path: Path, *, start_date: date, end_date: date
) -> dict[str, dict[date, float | None]] | None:
    # 检查和离线生成都只在快照确实缺失时才选 Excel。
    try:
        path.lstat()
    except FileNotFoundError:
        return None
    except OSError as error:
        raise WeeklyChartError(f"无法检查四站快照：{path}。{error}") from error

    try:
        station_snapshot_dict = json.loads(path.read_text(encoding="utf-8"))
        # 先核对自然周，再保留单站空白并检查是否有整天缺测。
        if (
            station_snapshot_dict.get("data_type") != "platform_official_station_pm25_daily_raw"
            or station_snapshot_dict.get("start_date") != start_date.isoformat()
            or station_snapshot_dict.get("end_date") != end_date.isoformat()
        ):
            raise WeeklyChartError("四站官方日均台账快照与本次自然周不匹配。")
        station_daily_pm25 = {}
        for station, station_rows in station_snapshot_dict["records"].items():
            station_daily_pm25[station] = {}
            for day, pm25_value in station_rows.items():
                observation_date = date.fromisoformat(day)
                # 空值表示单站缺测；布尔值和非有限数会污染周统计，必须拒绝。
                if pm25_value is None:
                    station_daily_pm25[station][observation_date] = None
                    continue
                pm25 = float(pm25_value)
                if isinstance(pm25_value, bool) or not math.isfinite(pm25):
                    raise WeeklyChartError(f"{station} {day} 的 PM2.5 不是有效数值。")
                station_daily_pm25[station][observation_date] = pm25
        build_station_week_payload(station_daily_pm25, start_date)
    except (
        OSError, ValueError, TypeError, KeyError, AttributeError, OverflowError, WeeklyChartError
    ) as error:
        # 坏快照必须指出具体文件，不能让同目录的官方表掩盖错误。
        raise WeeklyChartError(f"四站快照不可用：{path}。{error}") from error
    return station_daily_pm25


# ── 离线四站：读取本期快照或同日可复用的官方表 ──
# [周图导航·离线四站] 读取归档中的日值快照或官方工作簿，返回四站日均及来源。
def _load_weekly_station_daily(
    *, cutoff, run_dir, week_start,
) -> _MaterialResult[_StationDaily]:
    raw = run_dir / "原始数据"

    progress(
        f"  3/5 核对景德镇四国控站上周日均原始数据"
        f"（{week_start}至{cutoff}）……"
    )
    station_name = f"四国控站日均原始_{week_start}_{cutoff}.xls"
    station_reuse: dict[str, Any]
    station_snapshot_path = (
        raw / f"四国控站官方日均台账快照_{week_start}_{cutoff}.json"
    )
    # 优先读取本期台账快照，只有缺失才查找同日官方表。
    station_records = read_station_daily_run_snapshot(
        station_snapshot_path, start_date=week_start, end_date=cutoff
    )
    if station_records is not None:
        station_reuse = {
            "status": "existing_run_local_snapshot",
            "snapshot_file": str(station_snapshot_path.resolve()),
        }
    else:
        station_path = require_local_weekly_file(
            run_dir, station_name, lambda path: validate_station_week_file(path, week_start)
        )
        station_records = parse_station_daily(station_path)
        station_reuse = {
            "status": "existing_run_official_file",
            "source_file": str(station_path.resolve()),
        }
    return _MaterialResult(data=station_records, audit=station_reuse)


# ── 在线四站：使用长期台账，只下载缺失的日期 ──
# [周图导航·在线四站] 从台账和旧档补齐最近完整周的原始 PM2.5；缺日期才走下载回调。
def _prepare_weekly_station_daily(
    *,
    cutoff,
    national_stations,
    raw,
    show_browser,
    state,
    week_start,
) -> _MaterialResult[_StationDaily]:
    progress(
        f"  3/5 下载景德镇四国控站上周日均原始数据"
        f"（{week_start}至{cutoff}）……"
    )

    def download_missing_station_range(
        range_start: date, range_end: date, destination: Path
    ) -> Path:
        if not national_stations:
            raise WeeklyChartError(
                "缺少全国国控站清单，无法自动选择景德镇四国控站。"
            )
        station_codes, station_names = select_target_stations(national_stations)

        def perform_download() -> Path:
            downloaded = download_text_report(
                state_path=state,
                output_path=destination,
                parent_labels=STATION_PARENT_LABELS,
                intermediate_labels=STATION_CHILD_LABELS,
                report_labels=STATION_REPORT_LABELS,
                start_date=range_start,
                end_date=range_end,
                verity_state="0",
                show_browser=show_browser,
                station_codes=station_codes,
                station_names=station_names,
                ns_type="2",
                select_daily=True,
            )
            try:
                validate_station_daily_range(
                    downloaded, start_date=range_start, end_date=range_end
                )
            except Exception as error:
                downloaded.unlink(missing_ok=True)
                raise WeeklyChartError(
                    "平台导出的四国控站文件内容与请求不一致，"
                    "可能仍是默认日期或全省站点，已删除错误文件。"
                ) from error
            return downloaded

        return _download_with_retry(
            f"景德镇四国控站官方日均原始数据（{range_start}至{range_end}）",
            perform_download,
        )

    station_records, station_reuse = prepare_station_daily_from_ledger(
        ledger_path=STATION_DAILY_LEDGER_PATH,
        raw_dir=raw,
        start_date=week_start,
        end_date=cutoff,
        downloader=download_missing_station_range,
        project_dir=PROJECT,
        export_excel=True,
        historical_roots=[OUTPUT_ROOT],
    )
    return _MaterialResult(data=station_records, audit=station_reuse)


def build_station_week_payload(
    rows: dict[str, dict[date, float | None]], week_start: date
) -> tuple[list[dict[str, Any]], list[dict[str, str]]]:
    """Build seven station-day rows while preserving legitimate station gaps.

    A station record whose PM2.5 value is exported as ``—`` is a real missing
    observation, not a failed download.  Keep it as ``None`` so Excel displays
    a blank and averages only the valid stations/days.  Stop only when an
    entire day has no valid national-station observation at all.
    """
    station_days: list[dict[str, Any]] = []
    missing_records: list[dict[str, str]] = []
    for index in range(7):
        day = week_start + timedelta(days=index)
        values: dict[str, float | None] = {}
        for station in TARGET_STATIONS:
            value = rows.get(station, {}).get(day)
            values[station] = value
            if value is None:
                missing_records.append(
                    {"station": station, "date": day.isoformat()}
                )
        if not any(value is not None for value in values.values()):
            raise WeeklyChartError(
                f"{day}四个国控站均无有效PM2.5日均值，无法计算距平。"
            )
        station_days.append({"date": day.isoformat(), "values": values})
    return station_days, missing_records


# ── [W07] 区县累计 ──
@platform_locked(AIR_PLATFORM)
def load_county_comparison_stations(
    *, state_path: Path, output_dir: Path, show_browser: bool
) -> list[dict[str, str]]:
    """读取全省县区同比报表所需的十五五国控＋省控站点。

    城市日均选择器中的“国控站”只覆盖城市评价站。县区累计同比表还
    需要县级省控站；若只把前者传给报表，景德镇导出结果会缺少浮梁县
    和乐平市。这里改用县区站点选择器，分别读取国控、省控后合并。
    """
    if not state_path.is_file():
        raise WeeklyChartError("尚未找到空气质量平台登录会话，请先在主菜单进入“登录数据平台”完成登录。")
    output_dir.mkdir(parents=True, exist_ok=True)
    groups: dict[str, list[dict[str, str]]] = {}
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not show_browser)
        context = browser.new_context(
            storage_state=str(state_path),
            locale="zh-CN",
            timezone_id="Asia/Shanghai",
        )
        try:
            page = context.new_page()
            response = page.goto(
                COUNTY_SELECTOR_URL, wait_until="networkidle", timeout=45_000
            )
            validate_portal_page(
                page, response, "县区站点选择器", "input[name=StationCategory]"
            )
            category = page.locator("input[name=StationCategory]")
            if category.input_value() != "155":
                page.locator('#StationCategory a[value="155"]').click()
                page.wait_for_timeout(800)
            if category.input_value() != "155":
                raise WeeklyChartError("县区站点选择器未能锁定“十五五”。")

            for station_type, label in (("1", "国控"), ("2", "省控")):
                page.locator(
                    f'#StationTypeId a[value="{station_type}"]'
                ).click()
                page.wait_for_timeout(1_000)
                if (
                    page.locator("input[name=StationTypeId]").input_value()
                    != station_type
                ):
                    raise WeeklyChartError(
                        f"县区站点选择器未能切换到“{label}”。"
                    )
                raw_stations = page.locator("input[name=Station]").evaluate_all(
                    "els => els.map(e => ({code:String(e.value),"
                    "name:String(e.getAttribute('txt'))}))"
                )
                normalized = [
                    {"code": str(item["code"]), "name": str(item["name"])}
                    for item in raw_stations
                    if item.get("code") and item.get("name")
                ]
                if not normalized:
                    raise WeeklyChartError(
                        f"县区站点选择器没有返回十五五{label}站。"
                    )
                groups[label] = normalized
        finally:
            context.close()
            browser.close()

    combined: list[dict[str, str]] = []
    seen: set[str] = set()
    for label in ("国控", "省控"):
        for item in groups[label]:
            if item["code"] in seen:
                continue
            seen.add(item["code"])
            combined.append(item)
    if any(re.fullmatch(r"\d{4}A", item["code"]) is None for item in combined):
        raise WeeklyChartError("县区同比报表站点编码格式异常，已停止下载。")
    (output_dir / "county_comparison_stations.json").write_text(
        json.dumps(
            {
                "station_category": "十五五（155）",
                "included_station_types": ["国控（1）", "省控（2）"],
                "national_count": len(groups["国控"]),
                "provincial_count": len(groups["省控"]),
                "count": len(combined),
                "stations": groups,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    return combined


def build_county_comparison_cache_query(
    start_date: date, end_date: date
) -> dict[str, object]:
    """Exact current query identity for the existing county cumulative export."""
    return {
        "report_type": "county_cumulative_comparison_official_export",
        "report_path": COUNTY_COMPARISON_REPORT_PATH,
        "parent_labels": list(COUNTY_PARENT_LABELS),
        "intermediate_labels": list(COUNTY_CHILD_LABELS),
        "report_labels": list(COUNTY_REPORT_LABELS),
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "verity_state": "0",
        "ns_type": "2",
        "region_scope": "江西省全部区县",
        "station_category": "155",
        "station_types": ["national", "provincial"],
    }


def parse_county_comparison(path: Path) -> list[dict[str, Any]]:
    """Parse the province-wide county comparison export used by the weekly table.

    The legacy report has two heading rows followed by fixed four-column pollutant
    groups.  PM2.5 is the sixth group and the good-day rate follows it.  Province
    ranks are recalculated from the complete exported table so that the workbook
    remains auditable even when the portal does not export its display rank.
    """
    matrix = read_xls_matrix(path)
    header_index: int | None = None
    for index, row in enumerate(matrix[:30]):
        normalized = [normalize_text(value) for value in row]
        if any("设区市" in value for value in normalized) and any(
            "县" in value or "区" in value for value in normalized[1:3]
        ):
            header_index = index
            break
    if header_index is None:
        raise WeeklyChartError("区县累计同比报表没有找到表头。")

    parsed: list[dict[str, Any]] = []
    for raw in matrix[header_index + 2 :]:
        if len(raw) < 29:
            continue
        city = str(raw[0] or "").strip()
        county = str(raw[1] or "").strip()
        if not city or not county or county == "赣江新区":
            continue
        pm25 = parse_flagged_number(raw[22])
        prior_pm25 = parse_flagged_number(raw[23])
        pm25_change = parse_flagged_number(raw[24])
        good_rate = parse_flagged_number(raw[26])
        prior_good_rate = parse_flagged_number(raw[27])
        good_change = parse_flagged_number(raw[28])
        if pm25 is None or good_rate is None:
            continue
        parsed.append(
            {
                "city": city,
                "county": county,
                "pm25": float(pm25),
                "prior_pm25": None if prior_pm25 is None else float(prior_pm25),
                "pm25_change": None if pm25_change is None else float(pm25_change),
                "good_rate": float(good_rate),
                "prior_good_rate": (
                    None if prior_good_rate is None else float(prior_good_rate)
                ),
                "good_change": None if good_change is None else float(good_change),
            }
        )
    if not parsed:
        raise WeeklyChartError("区县累计同比报表没有可计算的数据行。")

    pm25_values = [item["pm25"] for item in parsed]
    good_values = [item["good_rate"] for item in parsed]
    pm25_changes = [
        item["pm25_change"] for item in parsed if item["pm25_change"] is not None
    ]
    good_changes = [
        item["good_change"] for item in parsed if item["good_change"] is not None
    ]
    for item in parsed:
        item["pm25_province_rank"] = rank_eq(item["pm25"], pm25_values)
        item["good_province_rank"] = rank_eq(
            item["good_rate"], good_values, ascending=False
        )
        item["pm25_change_province_rank"] = (
            None
            if item["pm25_change"] is None
            else rank_eq(item["pm25_change"], pm25_changes)
        )
        item["good_change_province_rank"] = (
            None
            if item["good_change"] is None
            else rank_eq(item["good_change"], good_changes, ascending=False)
        )

    target_order = ("浮梁县", "乐平市", "昌江区", "珠山区")
    selected = [
        next(
            (
                item
                for item in parsed
                if item["city"] == TARGET_CITY and item["county"] == county
            ),
            None,
        )
        for county in target_order
    ]
    missing = [
        county for county, item in zip(target_order, selected, strict=True) if item is None
    ]
    if missing:
        raise WeeklyChartError("区县累计同比报表缺少：" + "、".join(missing))
    selected_rows = [dict(item) for item in selected if item is not None]
    for metric, descending, key in (
        ("pm25", False, "pm25_city_rank"),
        ("good_rate", True, "good_city_rank"),
    ):
        values = [float(item[metric]) for item in selected_rows]
        for item in selected_rows:
            item[key] = rank_eq(float(item[metric]), values, ascending=not descending)
    return selected_rows


# ── 在线区县：按区间复用官方累计同比报表，缺失才下载 ──
# [周图导航·区县] 在线通过 acquire_official_report() 取得年初至截止日的累计同比报表。
def _prepare_county_comparison(*, cutoff, raw, show_browser, state) -> _MaterialResult[Path]:
    county_start = date(cutoff.year, 1, 1)
    progress(
        "  4/5 下载“区县浓度及同比变化情况表(PM2.5保留一位小数)”"
        f"（十五五国控＋省控，原始实况，{county_start}至{cutoff}）……"
    )
    county_name = f"区县累计同比_原始_{county_start}_{cutoff}.xls"

    def download_county_comparison(destination: Path) -> Path:
        county_stations = _download_with_retry(
            "全省区县站点清单",
            lambda: load_county_comparison_stations(
                state_path=state,
                output_dir=raw,
                show_browser=show_browser,
            ),
        )
        return _download_with_retry(
            "全省区县累计同比报表",
            lambda: download_text_report(
                state_path=state,
                output_path=destination,
                parent_labels=COUNTY_PARENT_LABELS,
                intermediate_labels=COUNTY_CHILD_LABELS,
                report_labels=COUNTY_REPORT_LABELS,
                start_date=county_start,
                end_date=cutoff,
                verity_state="0",
                show_browser=show_browser,
                station_codes=[item["code"] for item in county_stations],
                station_names=[item["name"] for item in county_stations],
                ns_type="2",
                direct_report_path=COUNTY_COMPARISON_REPORT_PATH,
            ),
        )

    try:
        path, audit = acquire_official_report(
            index_path=WEEKLY_OFFICIAL_CACHE_INDEX_PATH,
            cache_root=WEEKLY_LOCAL_CACHE_ROOT,
            category="weekly_county_cumulative_comparison",
            query=build_county_comparison_cache_query(county_start, cutoff),
            destination=raw / county_name,
            validator=parse_county_comparison,
            downloader=download_county_comparison,
            historical_roots=[OUTPUT_ROOT],
        )
    except OfficialReportCacheError as exc:
        raise WeeklyChartError(str(exc)) from exc
    return _MaterialResult(data=path, audit=audit)


# ── [W08] 噪声达标率 ──
def parse_noise_query_rows(path: Path, source: str) -> list[dict[str, Any]]:
    """Parse station-report or noise-query exports into the template A:W schema."""
    # 平台既会返回真正的 OOXML，也会把 BIFF8 工作簿命名为 .xlsx。
    # 必须按文件签名选择读取器，不能按扩展名判断。
    with path.open("rb") as stream:
        signature = stream.read(8)
    if signature.startswith(b"PK"):
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            values = [
                list(row)
                for row in workbook.worksheets[0].iter_rows(values_only=True)
            ]
        finally:
            workbook.close()
    elif signature == OFFICIAL_XLS_SIGNATURE:
        values = read_xls_matrix(path)
    else:
        raise WeeklyChartError(f"噪声文件不是有效的 Excel：{path.name}")
    if not values:
        return []
    header_index: int | None = None
    headers: list[str] = []
    for index, raw in enumerate(values[:20]):
        normalized = [normalize_text(value) for value in raw]
        if (
            any(value == "站点" or "站点名称" in value for value in normalized)
            and any(value in {"时间", "数据时间", "日期"} for value in normalized)
            and any(value.startswith("LN") for value in normalized)
            and any("站点类型" in value for value in normalized)
        ):
            header_index = index
            headers = normalized
            break
    if header_index is None:
        raise WeeklyChartError(
            f"噪声日均值文件缺少站点、时间、站点类型或Ln字段：{path.name}"
        )

    aliases = {
        "城市": ("城市",),
        "区县": ("区县", "区域"),
        "站点": ("站点", "站点名称"),
        "唯一编码": ("唯一编码",),
        "站点类型": ("站点类型",),
        "时间": ("时间", "数据时间", "日期"),
        "Ld(dB)": ("Ld(dB)", "Ld"),
        "VDR(d)(%)": ("VDR(d)(%)",),
        "Ln(dB)": ("Ln(dB)", "Ln"),
        "VDR(n)(%)": ("VDR(n)(%)",),
        "Ln-max(dB)": ("Ln-max(dB)",),
        "VDR(%)": ("VDR(%)",),
        "Ldn(dB)": ("Ldn(dB)", "Ldn"),
        "L5(dB)": ("L5(dB)", "L5"),
        "L10(dB)": ("L10(dB)", "L10"),
        "L50(dB)": ("L50(dB)", "L50"),
        "L90(dB)": ("L90(dB)", "L90"),
        "L95(dB)": ("L95(dB)", "L95"),
        "Lmin(dB)": ("Lmin(dB)", "Lmin"),
        "Lmax(dB)": ("Lmax(dB)", "Lmax"),
        "SD(无量纲)": ("SD(无量纲)", "SD"),
        "风速(m/s)": ("风速(m/s)", "风速"),
        "降水量(mm)": ("降水量(mm)", "降水量"),
    }

    def find_index(options: tuple[str, ...]) -> int | None:
        for option in options:
            for index, header in enumerate(headers):
                if header == normalize_text(option):
                    return index
        return None

    indexes = {name: find_index(options) for name, options in aliases.items()}
    required = ("城市", "区县", "站点", "唯一编码", "站点类型", "时间", "Ln(dB)")
    missing = [name for name in required if indexes[name] is None]
    if missing:
        raise WeeklyChartError(
            f"噪声日均值文件缺少字段：{'、'.join(missing)}（{path.name}）"
        )

    def serialized(value: Any) -> Any:
        if isinstance(value, datetime):
            return value.isoformat()
        if isinstance(value, date):
            return value.isoformat()
        return value

    station_type_codes = {
        "1类功能区": 4,
        "2类功能区": 5,
        "3类功能区": 6,
        "4A类功能区": 7,
    }

    def station_type_code(value: Any) -> int | None:
        try:
            code = int(float(value))
        except (TypeError, ValueError):
            code = station_type_codes.get(normalize_text(value))
        return code if code in {4, 5, 6, 7} else None

    result: list[dict[str, Any]] = []
    for raw in values[header_index + 1 :]:
        record = {
            name: serialized(raw[index]) if index is not None and index < len(raw) else None
            for name, index in indexes.items()
        }
        site = str(record["站点"] or "").strip()
        if site not in JDZ_NOISE_SITES:
            continue
        day = parse_exported_date(record["时间"])
        if day is None:
            continue
        station_type = station_type_code(record["站点类型"])
        if station_type is None:
            raise WeeklyChartError(
                f"噪声文件中的站点类型无法识别：{site}（{path.name}）"
            )
        # A02：把去空格后的规范站名写回记录，避免后续按精确站名统计达标率时漏算
        record["站点"] = site
        record["时间"] = day.isoformat()
        record["站点类型"] = station_type
        # 49(R)、55(R) 等平台标记仍然是有效监测值，不能因 float 转换
        # 失败而从达标率中悄悄排除。
        record["Ln(dB)"] = parse_noise_level(record["Ln(dB)"])
        record["source"] = source
        result.append(record)
    return result


def merge_noise_records(
    reviewed_current: Sequence[dict[str, Any]],
    raw_current: Sequence[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Merge source segments; raw data wins if an overlap ever occurs."""
    merged: dict[tuple[str, str], dict[str, Any]] = {}
    for records in (reviewed_current, raw_current):
        for record in records:
            key = (str(record["站点"]), str(record["时间"]))
            merged[key] = dict(record)
    return sorted(
        merged.values(),
        key=lambda item: (str(item["时间"]), str(item["站点"])),
    )


def validate_noise_coverage(
    rows: Sequence[dict[str, Any]],
    *,
    start: date,
    end: date,
) -> dict[date, list[str]]:
    """Allow one disconnected site per day; reject broader data loss."""
    expected_days = {
        start + timedelta(days=offset)
        for offset in range((end - start).days + 1)
    }
    observed: set[tuple[str, date]] = set()
    for row in rows:
        day = parse_exported_date(row.get("时间"))
        site = str(row.get("站点") or "").strip()
        if site in JDZ_NOISE_SITES and day in expected_days:
            observed.add((site, day))
    missing_by_day: dict[date, list[str]] = {}
    for day in sorted(expected_days):
        missing = [site for site in JDZ_NOISE_SITES if (site, day) not in observed]
        if missing:
            missing_by_day[day] = missing
    if not missing_by_day:
        return {}
    blocking = {
        day: sites for day, sites in missing_by_day.items() if len(sites) >= 2
    }
    if not blocking:
        return missing_by_day
    details = []
    for day, sites in list(blocking.items())[:5]:
        details.append(f"{day.isoformat()} 缺少{len(sites)}站（{'、'.join(sites)}）")
    if len(blocking) > 5:
        details.append(f"另有{len(blocking) - 5}个日期不完整")
    raise WeeklyChartError(
        "噪声周表数据不完整，已停止生成：" + "；".join(details)
    )


def noise_file_has_coverage(path: Path, start: date, end: date) -> bool:
    """Return whether a cached weekly noise segment is safe to reuse."""
    try:
        rows = parse_noise_query_rows(path, "缓存完整性检查")
        validate_noise_coverage(rows, start=start, end=end)
        return True
    except (OSError, WeeklyChartError):
        return False


def calculate_noise_rates(
    rows: list[dict[str, Any]],
    *,
    cutoff: date,
) -> tuple[dict[str, float], dict[str, dict[str, Any]]]:
    sites = {
        "珠山区": ("珠山区新厂街道", "珠山区里村街道", "珠山区新村街道"),
        "昌江区": ("昌江区西郊街道", "昌江区新枫街道"),
        "高新区": ("昌江区高新区",),
        "昌南新区": ("景兴大道",),
    }
    thresholds = {4: 45.0, 5: 50.0, 6: 55.0, 7: 55.0}
    year_start = date(cutoff.year, 1, 1)
    missing_by_day = validate_noise_coverage(rows, start=year_start, end=cutoff)
    calendar_days = (cutoff - year_start).days + 1
    site_rates: dict[str, float] = {}
    checks: dict[str, dict[str, Any]] = {}
    for site in {item for group in sites.values() for item in group}:
        valid = 0
        invalid = 0
        exceedances = 0
        for row in rows:
            day = parse_exported_date(row.get("时间"))
            if row.get("站点") != site or day is None or not year_start <= day <= cutoff:
                continue
            try:
                station_type = int(float(row["站点类型"]))
            except (TypeError, ValueError):
                raise WeeklyChartError(f"噪声站点类型无法识别：{site} {day}。")
            threshold = thresholds.get(station_type)
            if threshold is None:
                raise WeeklyChartError(f"噪声站点类型无法识别：{site} {day}。")
            ln_value = parse_noise_level(row.get("Ln(dB)"))
            if ln_value is None:
                invalid += 1
                continue
            valid += 1
            exceedances += int(ln_value > threshold)
        # 已出现的记录仍沿用原Excel口径；平台完全缺少的站点日按断网缺测，
        # 不补值，也不进入该站点累计达标率的分母。
        missing_dates = sorted(
            day.isoformat()
            for day, missing_sites in missing_by_day.items()
            if site in missing_sites
        )
        calculation_days = calendar_days - len(missing_dates)
        if calculation_days <= 0:
            raise WeeklyChartError(f"噪声站点没有可计算日期：{site}。")
        compliant_day_count = calculation_days - exceedances
        site_rates[site] = compliant_day_count / calculation_days * 100
        checks[site] = {
            "累计日历天数": calendar_days,
            "记录天数": valid + invalid,
            "缺测天数": len(missing_dates),
            "缺测日期": missing_dates,
            "计算分母天数": calculation_days,
            "有效天数": valid,
            "无效值天数": invalid,
            "不达标天数": exceedances,
            "按缺测剔除口径达标天数": compliant_day_count,
            "达标率": site_rates[site],
        }
    district_rates = {
        district: fmean(site_rates[site] for site in members)
        for district, members in sites.items()
    }
    return district_rates, checks


# [周图导航·噪声子进程] 【第 1 步】 启动 noise_menu.py --ensure-audit-session；失败则终止。
# ↓ 【第 2 步】 启动 noise_download.py --only weekly-compliance，回收报表路径供周图使用。
def run_noise_download(cutoff: date, run_dir: Path) -> tuple[list[Path], Path]:
    environment = os.environ.copy()
    environment["PYTHONUTF8"] = "1"
    download_arguments = [
        sys.executable,
        str(NOISE_DOWNLOADER),
        "--report-date",
        (cutoff + timedelta(days=1)).isoformat(),
        "--only",
        "weekly-compliance",
        "--weekly-cutoff",
        cutoff.isoformat(),
    ]

    # Noise authentication is on demand: keep the user inside weekly chart preparation.
    # The login helper reuses encrypted credentials when available and prompts
    # in this same console when a CAPTCHA or credentials are required.
    progress("      正在检查噪声平台会话；失效时将在当前窗口按需登录……")
    logged_in = subprocess.run(
        [sys.executable, str(NOISE_MENU), "--ensure-audit-session"],
        cwd=PROJECT,
        env=environment,
        check=False,
    )
    if logged_in.returncode != 0:
        raise WeeklyChartError("噪声平台按需登录未完成，无法继续下载。")
    progress("      噪声平台会话可用，继续下载第5项……")

    completed = subprocess.run(
        download_arguments,
        cwd=PROJECT,
        env=environment,
        text=True,
        encoding="utf-8",
        capture_output=True,
        check=False,
    )
    (run_dir / "噪声下载日志.txt").write_text(
        completed.stdout + "\n" + completed.stderr, encoding="utf-8"
    )
    if completed.returncode != 0:
        raise WeeklyChartError(
            "噪声周表达标率数据下载失败，请查看“噪声下载日志.txt”。"
        )
    matched = re.search(r"ARCHIVE=(.+)", completed.stdout)
    if not matched:
        raise WeeklyChartError("噪声下载程序没有返回归档目录。")
    archive = Path(matched.group(1).strip())
    patterns = (
        "噪声日均值_审核_本年截至末两日前_*.xlsx",
        "噪声日均值_原始_本年末两日_*.xlsx",
    )
    destinations: list[Path] = []
    destination_dir = run_dir / "原始数据"
    destination_dir.mkdir(parents=True, exist_ok=True)
    for pattern in patterns:
        matched_files = sorted(
            archive.glob(pattern),
            key=lambda item: item.stat().st_mtime,
            reverse=True,
        )
        if not matched_files:
            # 一月上旬可能没有“本年截至末两日前”段。
            if "本年截至末两日前" in pattern:
                continue
            raise WeeklyChartError(f"噪声归档中没有找到：{pattern}")
        destination = destination_dir / matched_files[0].name
        shutil.copy2(matched_files[0], destination)
        destinations.append(destination)
    return destinations, archive


# ── 周表噪声：复用本期或同日旧档，并直接交回通过校验的记录 ──
def _reuse_weekly_noise(
    cutoff: date, run_dir: Path,
) -> tuple[list[dict[str, Any]], list[str]]:
    reviewed_rows = []
    raw_rows = []
    missing = []
    for kind, filename, start, end in build_weekly_noise_report_segments(cutoff):
        def read_segment(path: Path) -> list[dict[str, Any]]:
            rows = parse_noise_query_rows(path, WEEKLY_NOISE_SOURCES[kind])
            validate_noise_coverage(rows, start=start, end=end)
            return rows

        selected = _find_or_reuse_same_day_file(run_dir, filename, read_segment)
        if selected is None:
            # 记录本次确实没有通过校验的段，继续检查另一段。
            missing.append(filename)
            continue
        _, rows = selected
        if kind == "审核":
            reviewed_rows = rows
        else:
            raw_rows = rows
    return merge_noise_records(reviewed_rows, raw_rows), missing


# ── 噪声：在线补缺，离线只接受可用的归档材料 ──
# [周图导航·在线噪声] 优先用本期或同日材料，缺项时进入 run_noise_download()。
def _prepare_weekly_noise(cutoff: date, run_dir: Path) -> _NoiseResult:
    progress("  5/5 下载噪声周表达标率三段日均值数据……")
    noise_records, missing_noise = _reuse_weekly_noise(cutoff, run_dir)
    noise_archive = run_dir / "原始数据"
    if missing_noise:
        # 保持原有补下载及归档命名规则，下载后的表各读取一次。
        noise_paths, noise_archive = _download_with_retry(
            "噪声周表达标率数据",
            lambda: run_noise_download(cutoff, run_dir),
        )
        reviewed_rows = []
        raw_rows = []
        # 按审核、原始分段读取，再用相同规则合并已下载记录。
        for path in noise_paths:
            if "_审核_本年截至末两日前_" in path.name:
                reviewed_rows.extend(parse_noise_query_rows(path, WEEKLY_NOISE_SOURCES["审核"]))
            elif "_原始_本年末两日_" in path.name:
                raw_rows.extend(parse_noise_query_rows(path, WEEKLY_NOISE_SOURCES["原始"]))
        noise_records = merge_noise_records(reviewed_rows, raw_rows)
    return _NoiseResult(records=noise_records, source_archive=noise_archive)


# [周图导航·离线噪声] 查找已有的审核及原始报表，缺项就报错，不下载。
def _load_weekly_noise(cutoff: date, run_dir: Path) -> _NoiseResult:
    progress("  5/5 核对噪声周表达标率三段日均值数据……")
    noise_records, missing_noise = _reuse_weekly_noise(cutoff, run_dir)
    if missing_noise:
        # 文件头正常但内容无效的材料，也在这一次取材时列为缺项。
        raise WeeklyChartError(
            "手动补数目录缺少文件或文件内日期/站点不完整："
            + "、".join(missing_noise)
            + "。请查看“原始数据\\手动补数说明.txt”。"
        )
    return _NoiseResult(records=noise_records, source_archive=run_dir / "原始数据")


# ── [W09] 取材与组装 ──
def build_weekly_sample_payload(report_date: date) -> dict[str, Any]:
    cutoff = get_last_completed_sunday(report_date)
    week_start = cutoff - timedelta(days=6)
    dates = [week_start + timedelta(days=index) for index in range(7)]
    base = {
        city: [7 + index + (position % 4) for index in range(7)]
        for position, city in enumerate(CITY_ORDER)
    }
    city_days = []
    for index, day in enumerate(dates):
        values = {city: float(items[index]) for city, items in base.items()}
        target = values[TARGET_CITY]
        city_days.append(
            {
                "date": day.isoformat(),
                "weekday": day.isoweekday(),
                "values": values,
                "target": target,
                "target_rank": rank_eq(target, values.values()),
            }
        )
    city_means = [
        {"city": city, "mean": fmean(base[city])} for city in CITY_ORDER
    ]
    city_means.append(
        {"city": "全省", "mean": fmean(v for values in base.values() for v in values)}
    )
    city_means.sort(
        key=lambda item: (
            -item["mean"],
            item["city"],
        )
    )
    station_days = []
    for index, day in enumerate(dates):
        station_days.append(
            {
                "date": day.isoformat(),
                "values": {
                    station: float(6 + index + station_index)
                    for station_index, station in enumerate(TARGET_STATIONS)
                },
            }
        )
    current_month_start = cutoff.replace(day=1)
    current_calendar_start = current_month_start - timedelta(
        days=current_month_start.weekday()
    )
    current = {
        day.isoformat(): float(7 + day.day % 6)
        for day in (
            current_calendar_start + timedelta(days=index)
            for index in range((cutoff - current_calendar_start).days + 1)
        )
    }
    prior_cutoff = previous_year_date(cutoff)
    prior_month_days = calendar.monthrange(
        prior_cutoff.year, prior_cutoff.month
    )[1]
    prior = {
        date(prior_cutoff.year, prior_cutoff.month, day).isoformat(): float(
            10 + day % 9
        )
        for day in range(1, prior_month_days + 1)
    }
    noise_types = {
        "昌江区高新区": 6,
        "昌江区西郊街道": 4,
        "昌江区新枫街道": 5,
        "景兴大道": 7,
        "珠山区里村街道": 5,
        "珠山区新厂街道": 5,
        "珠山区新村街道": 4,
    }
    noise_limits = {4: 45.0, 5: 50.0, 6: 55.0, 7: 55.0}
    noise_records = []
    for offset in range((cutoff - date(cutoff.year, 1, 1)).days + 1):
        day = date(cutoff.year, 1, 1) + timedelta(days=offset)
        for site, station_type in noise_types.items():
            limit = noise_limits[station_type]
            noise_records.append(
                {
                    "城市": "景德镇市",
                    "区县": "样例区",
                    "站点": site,
                    "唯一编码": f"sample-{station_type}-{site}",
                    "站点类型": station_type,
                    "时间": day.isoformat(),
                    "Ln(dB)": limit + 1 if (offset + station_type) % 11 == 0 else limit - 1,
                    "source": "离线样例",
                }
            )
    noise_rates, noise_site_checks = calculate_noise_rates(
        noise_records,
        cutoff=cutoff,
    )
    noise_missing_records = [
        {"date": day, "site": site, "handling": "空白且不计入该站点分母"}
        for site, check in noise_site_checks.items()
        for day in check["缺测日期"]
    ]
    if noise_missing_records:
        print(
            "  提示：噪声站点数据存在单站断网缺测，已保留空白并从该站点分母剔除："
            + "、".join(
                f"{item['date']} {item['site']}" for item in noise_missing_records
            )
        )
    return {
        "report_date": report_date.isoformat(),
        "cutoff": cutoff.isoformat(),
        "week_start": week_start.isoformat(),
        "month": cutoff.month,
        "city_days": city_days,
        "city_means": city_means,
        "station_days": station_days,
        "calendar": {
            "prior_pm25": prior,
            "prior_o3": {key: value * 7 for key, value in prior.items()},
            "current_pm25": current,
            "current_o3": {key: value * 8 for key, value in current.items()},
        },
        "noise_rates": noise_rates,
        "noise_records": noise_records,
        "noise_site_checks": noise_site_checks,
        "noise_missing_records": noise_missing_records,
        "county_source": "",
        "county_rows": [
            {
                "county": county,
                "pm25": value,
                "pm25_city_rank": index,
                "pm25_province_rank": 20 + index,
                "pm25_change": -10.0 - index,
                "pm25_change_province_rank": 30 + index,
                "good_rate": 100.0 if index < 3 else 99.5,
                "good_city_rank": 1 if index < 3 else 4,
                "good_province_rank": 1 if index < 3 else 25,
                "good_change": 2.0 + index,
                "good_change_province_rank": 40 + index,
            }
            for index, (county, value) in enumerate(
                (("浮梁县", 15.0), ("乐平市", 17.6), ("昌江区", 21.2), ("珠山区", 21.4)),
                start=1,
            )
        ],
        "sample": True,
    }


# [周图导航·组装] 两路汇合：按日期和五类业务结果取数据，完成日历、排名、周均、距平和噪声统计，并返回字典。
def _assemble_weekly_payload(
    *,
    dates: _WeeklyDates,
    city: _MaterialResult[_CityDaily],
    prior_month: _MaterialResult[Path],
    stations: _MaterialResult[_StationDaily],
    county: _MaterialResult[Path],
    noise: _NoiseResult,
) -> dict[str, Any]:
    cutoff = dates.cutoff
    calendar_reviewed = dates.calendar_reviewed
    calendar_raw = dates.calendar_raw
    prior_cutoff = dates.prior_cutoff

    # 各类材料都已取得，按原顺序解析上年同期，再算城市、四站、噪声和区县。
    prior_month_city_daily_pollutants = parse_city_daily([prior_month.data])
    city_days, city_means = calculate_city_daily_ranks_and_weekly_means(city.data, dates.week_start)
    station_days, station_missing_records = build_station_week_payload(
        stations.data, dates.week_start
    )
    # 四站缺测只提示，表格留空，距平按当日有效站点计算。
    if station_missing_records:
        missing_summary = "、".join(
            f"{item['station']} {item['date']}"
            for item in station_missing_records
        )
        print(
            "  提示：四国控站日均数据存在缺测，表格将保留空白并按有效站点计算："
            + missing_summary
        )
    noise_rates, noise_site_checks = calculate_noise_rates(
        noise.records,
        cutoff=cutoff,
    )
    noise_missing_records = [
        {"date": day, "site": site, "handling": "空白且不计入该站点分母"}
        for site, check in noise_site_checks.items()
        for day in check["缺测日期"]
    ]
    # 只记录统计允许的单站缺测，保留原有分母处理结果。
    if noise_missing_records:
        print(
            "  提示：噪声站点数据存在单站断网缺测，已保留空白并从该站点分母剔除："
            + "、".join(
                f"{item['date']} {item['site']}" for item in noise_missing_records
            )
        )
    county_rows = parse_county_comparison(county.data)

    # 在这里显式对应下游所用的 JSON 字段，材料结果结构不直接序列化。
    return {
        "report_date": dates.report_date.isoformat(),
        "cutoff": cutoff.isoformat(),
        "week_start": dates.week_start.isoformat(),
        "month": cutoff.month,
        "pollutant_source_periods": {
            "reviewed": (
                [calendar_reviewed[0].isoformat(), calendar_reviewed[1].isoformat()]
                if calendar_reviewed is not None
                else None
            ),
            "raw": [calendar_raw[0].isoformat(), calendar_raw[1].isoformat()],
            "previous_month_raw_through_day": PREVIOUS_MONTH_RAW_THROUGH_DAY,
        },
        "city_days": city_days,
        "city_means": city_means,
        "city_daily_local_reuse": city.audit,
        "prior_city_month_cache": prior_month.audit,
        "station_days": station_days,
        "station_missing_records": station_missing_records,
        "station_daily_local_reuse": stations.audit,
        "calendar": {
            "prior_pm25": extract_calendar_pollutant_values(
                prior_month_city_daily_pollutants,
                year=prior_cutoff.year,
                month=prior_cutoff.month,
                pollutant="pm25",
            ),
            "prior_o3": extract_calendar_pollutant_values(
                prior_month_city_daily_pollutants,
                year=prior_cutoff.year,
                month=prior_cutoff.month,
                pollutant="o3",
            ),
            "current_pm25": extract_calendar_pollutant_values(
                city.data,
                year=cutoff.year,
                month=cutoff.month,
                pollutant="pm25",
                include_leading_days=True,
            ),
            "current_o3": extract_calendar_pollutant_values(
                city.data,
                year=cutoff.year,
                month=cutoff.month,
                pollutant="o3",
                include_leading_days=True,
            ),
        },
        "noise_rates": noise_rates,
        "noise_records": noise.records,
        "noise_site_checks": noise_site_checks,
        "noise_missing_records": noise_missing_records,
        "noise_source_archive": str(noise.source_archive),
        "county_source": str(county.data),
        "county_official_cache": county.audit,
        "county_rows": county_rows,
        "sample": False,
    }


# [W09.01] 复用或补齐材料后组装
# ── 在线准备：取得五类材料和来源记录，再计算周图数据 ──
# [周图导航·在线] 计算本期日期 → 准备本年城市、上年同月、四站、区县和噪声。
# ↓ 五类结果统一交给 _assemble_weekly_payload()，返回统计字典。
def prepare_weekly_materials_and_build_payload(
    report_date: date,
    run_dir: Path,
    state: Path,
    show_browser: bool,
) -> dict[str, Any]:
    weekly_dates = _calculate_weekly_material_dates(report_date)
    raw_material_dir = run_dir / "原始数据"
    raw_material_dir.mkdir(parents=True, exist_ok=True)

    city_daily_result, national_stations = _prepare_current_city_daily(
        calendar_raw=weekly_dates.calendar_raw,
        calendar_reviewed=weekly_dates.calendar_reviewed,
        calendar_start=weekly_dates.calendar_start,
        cutoff=weekly_dates.cutoff,
        raw=raw_material_dir,
        show_browser=show_browser,
        state=state,
    )
    prior_month_report_result = _prepare_prior_city_month(
        prior_month_end=weekly_dates.prior_month_end,
        prior_month_start=weekly_dates.prior_month_start,
        raw=raw_material_dir,
        show_browser=show_browser,
        state=state,
    )
    station_pm25_result = _prepare_weekly_station_daily(
        cutoff=weekly_dates.cutoff,
        national_stations=national_stations,
        raw=raw_material_dir,
        show_browser=show_browser,
        state=state,
        week_start=weekly_dates.week_start,
    )
    county_report_result = _prepare_county_comparison(
        cutoff=weekly_dates.cutoff,
        raw=raw_material_dir,
        show_browser=show_browser,
        state=state,
    )
    noise_result = _prepare_weekly_noise(weekly_dates.cutoff, run_dir)
    return _assemble_weekly_payload(
        dates=weekly_dates,
        city=city_daily_result,
        prior_month=prior_month_report_result,
        stations=station_pm25_result,
        county=county_report_result,
        noise=noise_result,
    )


# [W09.02] 读取已有材料后共用组装
# ── 离线生成：顺序读取本期归档与同日可复用材料，再计算周图数据 ──
# [周图导航·离线] 计算同样的日期 → 读取本期归档中五类已有材料。
# 允许按同日规则复用文件；不调用平台，不更新长期台账。
# ↓ 同样调用 _assemble_weekly_payload()，将统计字典返回入口。
def load_weekly_materials_and_build_payload(report_date: date, run_dir: Path) -> dict[str, Any]:
    dates = _calculate_weekly_material_dates(report_date)
    cutoff = dates.cutoff
    (run_dir / "原始数据").mkdir(parents=True, exist_ok=True)

    city = _load_current_city_daily(
        calendar_raw=dates.calendar_raw,
        calendar_reviewed=dates.calendar_reviewed,
        run_dir=run_dir,
        week_start=dates.week_start,
    )
    # 保留旧档中的站点清单作为本期材料来源记录，离线不再读取或传递站点列表。
    _find_or_reuse_same_day_file(run_dir, "national_stations.json")

    progress("  2/5 核对上年同月完整月份城市日均审核数据……")
    prior_name = (
        "city_daily_weekly_prior_full_month_reviewed_"
        f"{dates.prior_month_start}_{dates.prior_month_end}.xls"
    )
    prior_month = _locate_official_report_and_record_source(run_dir, prior_name)

    stations = _load_weekly_station_daily(
        cutoff=cutoff, run_dir=run_dir, week_start=dates.week_start,
    )

    progress(
        f"  4/5 核对“区县浓度及同比变化情况表(PM2.5保留一位小数)”"
        f"（十五五国控＋省控，原始实况，{date(cutoff.year, 1, 1)}至{cutoff}）……"
    )
    county_name = f"区县累计同比_原始_{date(cutoff.year, 1, 1)}_{cutoff}.xls"
    county = _locate_official_report_and_record_source(run_dir, county_name)

    noise = _load_weekly_noise(cutoff, run_dir)
    return _assemble_weekly_payload(
        dates=dates,
        city=city,
        prior_month=prior_month,
        stations=stations,
        county=county,
        noise=noise,
    )


# ── [W10] 材料检查 ──
# [W10.01] 只读检查本期材料
# [周图导航·检查] 逐项核验本次本地材料。选中的城市快照损坏时记录该项失败，不回退 Excel，仍检查其他材料。
def check_weekly_materials(
    report_date: date, run_dir: Path
) -> list[tuple[str, bool, Path]]:
    """Check the local materials required by the offline chart phase.

    Keep this check aligned with the existing cache validators.  It never opens
    a browser or calls a platform; it only validates files already copied into
    this run's ``原始数据`` directory.
    """
    cutoff = get_last_completed_sunday(report_date)
    week_start = cutoff - timedelta(days=6)
    noise_periods = {
        filename: (start, end)
        for _, filename, start, end in build_weekly_noise_report_segments(cutoff)
    }
    raw_dir = run_dir / "原始数据"

    def friendly_label(filename: str) -> str:
        if "current_calendar_reviewed" in filename:
            return "城市日均审核补充"
        if "current_calendar_raw" in filename:
            return "城市日均原始"
        if "prior_full_month_reviewed" in filename:
            return "上年同期审核"
        if filename.startswith("四国控站日均原始_"):
            return "四国控站日均"
        if filename.startswith("区县累计同比_原始_"):
            return "区县累计同比"
        if filename.startswith("噪声日均值_审核_"):
            return "噪声审核段"
        if filename.startswith("噪声日均值_原始_"):
            return "噪声原始段"
        return filename

    def is_valid(path: Path) -> bool:
        if not _has_valid_download_file_format(path):
            return False
        try:
            name = path.name
            if "current_calendar_raw" in name:
                calculate_city_daily_ranks_and_weekly_means(parse_city_daily([path]), week_start)
            elif (
                "current_calendar_reviewed" in name
                or "prior_full_month_reviewed" in name
            ):
                daily = parse_city_daily([path])
                if not daily.get(TARGET_CITY):
                    return False
            elif name.startswith("四国控站日均原始_"):
                validate_station_week_file(path, week_start)
            elif name.startswith("区县累计同比_原始_"):
                parse_county_comparison(path)
            elif name in noise_periods:
                return noise_file_has_coverage(path, *noise_periods[name])
            return True
        except Exception:
            return False

    station_snapshot_path = (
        raw_dir / f"四国控站官方日均台账快照_{week_start}_{cutoff}.json"
    )
    reviewed_period, raw_period = split_reviewed_and_raw_periods(
        cutoff.replace(day=1) - timedelta(days=cutoff.replace(day=1).weekday()),
        cutoff,
    )
    city_snapshot_status: tuple[Path, str | None] | None = None
    try:
        city_snapshot_read_result = _read_local_city_snapshot(
            raw_dir, reviewed_period=reviewed_period, raw_period=raw_period,
            week_start=week_start,
        )
        if city_snapshot_read_result is not None:
            snapshot_path, _, _ = city_snapshot_read_result
            city_snapshot_status = snapshot_path, None
    except _CitySnapshotError as error:
        # 记录所选快照的错误，并继续检查其他材料。城市项不能再试 Excel。
        city_snapshot_status = error.path, str(error)
    material_checks: list[tuple[str, bool, Path]] = []
    for _, filename in build_required_weekly_report_filenames(report_date):
        if "current_calendar_" in filename and city_snapshot_status is not None:
            path, error = city_snapshot_status
            label = friendly_label(filename)
            if error is not None:
                label = f"{label}（{error}）"
            material_checks.append((label, error is None, path))
            continue
        if filename.startswith("四国控站日均原始_"):
            label = friendly_label(filename)
            try:
                station_daily_pm25 = read_station_daily_run_snapshot(
                    station_snapshot_path, start_date=week_start, end_date=cutoff
                )
            except WeeklyChartError as error:
                # 记录坏快照，继续检查区县和噪声材料。
                material_checks.append((f"{label}（{error}）", False, station_snapshot_path))
                continue
            if station_daily_pm25 is not None:
                material_checks.append((label, True, station_snapshot_path))
                continue
        # 快照缺失或该类材料没有快照时，仅核对本期文件。
        path = raw_dir / filename
        material_checks.append((friendly_label(filename), is_valid(path), path))
    return material_checks


# [周图导航·检查报告] 调用 check_weekly_materials()，写出状态清单并返回是否全部通过。
# [周图导航·准备报告] 【第 1 步】 调用 check_weekly_materials() 获取逐项材料状态。
# ├─ 材料齐全 → 在报告中标记完成。
# └─ 缺失或无效 → 在报告中列出未通过项。
# ↓ 两路汇合：写入准备情况报告，返回是否完成。
def check_and_write_weekly_material_status(report_date: date, run_dir: Path) -> bool:
    """Print and archive the boundary between preparation and generation."""
    statuses = check_weekly_materials(report_date, run_dir)
    complete = bool(statuses) and all(valid for _, valid, _ in statuses)
    lines = ["每周七图数据准备情况：", ""]
    lines.extend(
        f"[{'√' if valid else '×'}] {label}"
        for label, valid, _ in statuses
    )
    lines.append("")
    if complete:
        lines.append("数据准备完成。")
    else:
        missing = "、".join(label for label, valid, _ in statuses if not valid)
        lines.append(f"数据准备未完成。缺少或无效：{missing or '未知材料'}。")
        lines.append("本次成功文件已保留，下次只补缺失项。")
    text = "\n".join(lines) + "\n"
    (run_dir / "每周七图数据准备情况.txt").write_text(text, encoding="utf-8")
    progress("\n" + text.rstrip(), flush=True)
    return complete


# ── [W11] 出图与入口 ──
def wps_export_powershell_executable() -> str:
    """定位仅供 WPS 图像导出使用的 PowerShell 7。"""
    discovered = shutil.which("pwsh.exe") or shutil.which("pwsh")
    candidates: list[Path] = []
    if discovered:
        candidates.append(Path(discovered))
    for variable in ("ProgramW6432", "ProgramFiles"):
        root = os.environ.get(variable)
        if root:
            candidates.append(Path(root) / "PowerShell" / "7" / "pwsh.exe")
    candidates.append(
        Path.home()
        / ".cache"
        / "codex-runtimes"
        / "codex-primary-runtime"
        / "dependencies"
        / "native"
        / "powershell"
        / "pwsh.exe"
    )
    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    raise WeeklyChartError("WPS日历图导出需要PowerShell 7，但未找到pwsh.exe。")


# [周图导航·出图] 【第 1 步】 subprocess.run() 启动主更新器并记日志；失败则上抛。
# ↓ 未跳过空气部分时，读取日历图导出参数，再启动 WPS 导出并检查退出码。
# [周图导航·生成图表] 从已写好的 JSON 读取出图参数。
# ↓ 主更新器成功后，按设置决定是否继续用 WPS 导出日历图。
def generate_weekly_outputs(run_dir: Path, payload_path: Path) -> None:
    """Generate XLSX/PNG from the local payload using the mixed renderer."""
    log_path = run_dir / "Excel更新日志.txt"
    completed = subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(UPDATER),
            "-PayloadPath",
            str(payload_path),
        ],
        cwd=PROJECT,
        text=True,
        encoding="utf-8",
        capture_output=True,
        check=False,
    )
    log_path.write_text(
        completed.stdout + "\n" + completed.stderr, encoding="utf-8"
    )
    if completed.returncode != 0:
        raise WeeklyChartError(
            "Excel模板更新或截图失败，请查看“Excel更新日志.txt”。"
        )
    if os.environ.get("JZH_WEEKLY_SKIP_AIR") == "1":
        return

    manifest_path = run_dir / "日历图WPS导出.json"
    if not manifest_path.is_file():
        raise WeeklyChartError("主更新流程没有生成日历图WPS导出参数。")
    try:
        manifest = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
        required = ("workbook_path", "worksheet_name", "address", "output_path")
        missing = [name for name in required if not manifest.get(name)]
        if missing:
            raise ValueError("缺少字段：" + "、".join(missing))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError, ValueError) as error:
        raise WeeklyChartError(f"日历图WPS导出参数无效：{error}") from error

    wps_completed = subprocess.run(
        [
            wps_export_powershell_executable(),
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(WPS_RANGE_EXPORTER),
            "-WorkbookPath",
            str(manifest["workbook_path"]),
            "-WorksheetName",
            str(manifest["worksheet_name"]),
            "-Address",
            str(manifest["address"]),
            "-OutputPath",
            str(manifest["output_path"]),
            "-Scale",
            str(manifest.get("scale", 4.0)),
        ],
        cwd=PROJECT,
        text=True,
        encoding="utf-8",
        capture_output=True,
        check=False,
    )
    with log_path.open("a", encoding="utf-8") as log:
        log.write("\n--- 独立WPS日历图导出 ---\n")
        log.write(wps_completed.stdout)
        log.write("\n")
        log.write(wps_completed.stderr)
    if wps_completed.returncode != 0:
        raise WeeklyChartError(
            "WPS日历图导出失败，请查看“Excel更新日志.txt”。"
        )


# [周图导航·入口] 脚本直接运行时由 __main__ 调用。读菜单请先搜索「周图导航·菜单」。
# ══ 【第 1 步】 parse_args() 解析参数，选择已有归档或创建运行目录 ══
def main(argv: Sequence[str] | None = None) -> int:
    global QUIET_OUTPUT
    options = parse_args(argv)
    QUIET_OUTPUT = options.quiet
    report_date = options.report_date or datetime.now(SHANGHAI).date()
    run_dir = (
        resolve_existing_run_dir(options.existing_run_dir)
        if options.existing_run_dir is not None
        else new_run_directory(options.output_root, report_date)
    )
    write_weekly_manual_input_guide(run_dir, report_date)
    try:
        # ══ 【第 2 步】 需要生成时先核对模板及更新脚本 ══
        if not options.download_only:
            for required in (
                AIR_TEMPLATE,
                NOISE_TEMPLATE,
                MASTER_TEMPLATE,
                UPDATER,
                WPS_RANGE_EXPORTER,
            ):
                if not required.is_file():
                    raise WeeklyChartError(f"缺少模板或更新器：{required}")
        # ══ 【第 3 步】 选择数据入口 ══
        # ├─ 样例 → build_weekly_sample_payload()。
        # ├─ 指定已有归档 → load_weekly_materials_and_build_payload()；不读登录状态。
        # └─ 其他正式模式 → prepare_weekly_materials_and_build_payload()。
        if options.sample:
            payload = build_weekly_sample_payload(report_date)
        elif options.existing_run_dir is not None:
            # 离线只读选中的归档，无需解析平台登录状态路径。
            payload = load_weekly_materials_and_build_payload(report_date, run_dir)
        else:
            # 准备和默认直跑共用在线材料流程，是否出图在后面决定。
            state = options.state.expanduser().resolve()
            payload = prepare_weekly_materials_and_build_payload(report_date, run_dir, state, options.show_browser)
        # ══ 【第 4 步】 三条路汇合：补上模板及输出路径，保存 JSON 台账和复核清单 ══
        payload.update(
            {
                "run_dir": str(run_dir),
                "air_template": str(AIR_TEMPLATE),
                "noise_template": str(NOISE_TEMPLATE),
                "master_template": str(MASTER_TEMPLATE),
                "air_output": str(
                    run_dir / f"空气质量每周图表模板_{report_date}.xlsx"
                ),
                "master_output": str(
                    run_dir / f"周图日历模板_{report_date}.xlsx"
                ),
                "noise_output": str(
                    run_dir / f"噪声每周图表模板_{report_date}.xlsx"
                ),
            }
        )
        payload_path = run_dir / "每周图表数据台账.json"
        payload_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        raw_files = sorted((run_dir / "原始数据").glob("*"))
        checklist = [
            f"汇报日：{report_date}",
            f"最近完整自然周：{payload['week_start']} 至 {payload['cutoff']}",
            "",
            "本次下载文件：",
            *(
                (f"- {path.name}" for path in raw_files if path.is_file())
                if raw_files
                else ("- 离线样例测试：未访问网站、未下载正式原始表。",)
            ),
            "",
            "正式运行时的数据表及用途：",
            "1. 城市日均审核＋原始（日历所需范围至最近完整周日）：先按本月始终原始、每月1—9日上月也原始、10日起上月改用审核选择平台来源层，再应用已确认JSON修正和城市Excel人工有效值；日历、上周排名和周均统一使用最终effective数据。",
            "2. 上年同月城市日均审核（上年完整同月）：去年PM2.5、O3日历图。",
            "3. 站点监测数据查询→日均值→原始（最近完整自然周、景德镇四国控站）：四站浓度及距平表、距平图。",
            "4. 区县浓度及同比变化情况表(PM2.5保留一位小数)→原始（十五五国控＋省控，本年1月1日至最近完整周日）：四县（市、区）累计浓度及优良率表；程序排除不纳入口径的独立经济区。",
            "5. 噪声站点数据报表→日报：本年末两日前审核＋本年末两日原始；优先使用与人工Excel一致的日报接口，备用实时接口在日报导出失败或不完整时启用。单日仅缺1站按断网缺测保留空白并剔除该站点分母，缺2站及以上停止。",
            "",
            "正式下载表统一复制到本目录下的“原始数据”文件夹；噪声原始归档路径同时记录在噪声下载日志和数据台账中。",
            "",
            "本次应生成的每周七图：",
            "1. PM2.5、O3日历图（去年完整同月审核；今年先按日期政策选择raw/reviewed，再应用已确认JSON修正和城市Excel人工有效值）",
            "2. 景德镇四县（市、区）PM2.5累计浓度及优良率表",
            "3. 上周PM2.5浓度及省排名情况",
            "4. PM2.5周均值对比",
            "5. 四国控站PM2.5浓度及距平表",
            "6. PM2.5浓度距平图",
            "7. 中心城区噪声达标率统计表",
        ]
        (run_dir / "下载与图表复核清单.txt").write_text(
            "\n".join(checklist) + "\n", encoding="utf-8"
        )
        # ══ 【第 5 步】 判断是否出图 ══
        # ├─ 仅下载：样例直接通过，正式调用 check_and_write_weekly_material_status()；通过写完成标记并返回 0。
        # └─ 其他：调用 generate_weekly_outputs() 后打开结果目录，返回 0。
        if options.download_only:
            complete = options.sample or check_and_write_weekly_material_status(
                report_date, run_dir
            )
            if not complete:
                raise WeeklyChartError("每周七图数据材料检查未通过。")
            completion_text = (
                "每周七图所需数据已经准备完成；未更新Excel，也未导出图片。\n"
            )
            (run_dir / "数据准备完成.txt").write_text(
                completion_text, encoding="utf-8"
            )
            # 保留旧标记文件，兼容已有脚本或人工检查习惯。
            (run_dir / "仅下载完成.txt").write_text(
                completion_text, encoding="utf-8"
            )
            (run_dir / "数据准备失败.txt").unlink(missing_ok=True)
            (run_dir / "生成失败.txt").unlink(missing_ok=True)
            progress("\n每周七图数据准备完成：")
            progress(str(run_dir))
            return 0
        generate_weekly_outputs(run_dir, payload_path)
        (run_dir / "生成失败.txt").unlink(missing_ok=True)
        progress("\n每周7图生成完成：")
        progress(str(run_dir))
        open_output_directory(run_dir)
        return 0
    # B-09：区分可预期的业务异常（不打冗余堆栈）与未预期编程错误（打印并写入完整 traceback）
    except (WeeklyChartError, DailyChartError, CityDailyLedgerError, TimeoutError) as error:
        error_detail = f"{type(error).__name__}: {error}"
        error_summary = str(error)
    except Exception as error:
        traceback.print_exc()
        error_detail = traceback.format_exc()
        error_summary = str(error)

    # ══ 异常汇合：按运行模式写准备失败或生成失败标记，返回 3 ══
    if options.download_only:
        if not options.sample:
            try:
                check_and_write_weekly_material_status(report_date, run_dir)
            except Exception as status_error:
                print(
                    f"数据材料状态检查失败：{status_error}", file=sys.stderr
                )
        (run_dir / "数据准备失败.txt").write_text(
            f"{error_detail}\n"
            "本次成功文件已保留，下次只补缺失项。\n",
            encoding="utf-8",
        )
        (run_dir / "生成失败.txt").unlink(missing_ok=True)
        print(f"数据准备失败：{error_summary}", file=sys.stderr)
        print("本次成功文件已保留，下次只补缺失项。", file=sys.stderr)
        print(f"诊断目录：{run_dir}", file=sys.stderr)
        return 3
    (run_dir / "生成失败.txt").write_text(
        error_detail, encoding="utf-8"
    )
    print(f"生成失败：{error_summary}", file=sys.stderr)
    print(f"诊断目录：{run_dir}", file=sys.stderr)
    return 3


if __name__ == "__main__":
    raise SystemExit(main())
