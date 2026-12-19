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
# W09 准备五类材料并计算周图指标
# W10 材料检查
# W11 出图与入口

"""按汇报日收集或复用空气和噪声资料，通过原始模板生成每周七图。

先看 main() 选择哪种运行方式。在线准备材料，离线重读归档。仅下载时要检查归档是否齐全，完整出图时才继续算指标并生成图表。
"""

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

# common/excel_io.py 定位报表表头并读取单元格。
from jingdezhen_air.common.excel_io import find_excel_column_index, find_excel_header_row, read_xls_matrix
from statistics import fmean
from typing import Any, Callable, Generic, Iterable, Sequence, TypeVar

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

# portal/access_lock.py 让使用同一平台的任务依次操作网页。
from jingdezhen_air.portal.access_lock import AIR_PLATFORM, platform_locked
# common/file_io.py 防止多个任务同时改写同一文件。
from jingdezhen_air.common.file_io import ledger_write_lock
# storage/city_daily.py 保存城市日值并按日期选取审核值或原始值。
from jingdezhen_air.storage.city_daily import (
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

from jingdezhen_air.workflows.briefing import (
    CITY_NAMES,
    COUNTY_SELECTOR_URL,
    EXPECTED_NATIONAL_STATION_COUNT,
    download_city_daily_data,
    parse_exported_date,
    rank_eq,
    validate_portal_page,
)
from jingdezhen_air.workflows.daily_charts import (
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
# config/policy.py 按汇报日期决定上月采用哪种数据。
from jingdezhen_air.config.policy import (
    PREVIOUS_MONTH_RAW_THROUGH_DAY,
    split_reviewed_and_raw_periods,
)
from noise_briefing.report_rules import parse_noise_level
from noise_briefing.weekly_periods import build_weekly_noise_report_segments
# storage/official_cache.py 查找可复用的官方报表。
from jingdezhen_air.storage.official_cache import OFFICIAL_XLS_SIGNATURE, OfficialReportCacheError, acquire_official_report
# config/paths.py 让多个任务找到同一份台账和缓存。
from jingdezhen_air.config.paths import (
    CITY_DAILY_LEDGER_PATH,
    STATION_DAILY_LEDGER_PATH,
    WEEKLY_LOCAL_CACHE_ROOT,
    WEEKLY_OFFICIAL_CACHE_INDEX_PATH,
    PROJECT_ROOT,
)
# storage/station_daily.py 按站点和日期查找四站日均值。
from jingdezhen_air.storage.station_daily import (
    contiguous_date_ranges,
    export_station_daily_workbook,
    load_station_daily_ledger,
    materialize_station_daily,
    merge_station_daily_source,
    find_missing_station_daily_dates,
    save_station_daily_ledger,
)
from jingdezhen_air.common.output_directory import open_output_directory

PROJECT = PROJECT_ROOT
OUTPUT_ROOT = PROJECT / "每周图表归档"
AIR_TEMPLATE = PROJECT / "templates" / "图表模板" / "空气质量模板-hbk.xlsx"
NOISE_TEMPLATE = PROJECT / "templates" / "图表模板" / "噪声模板-hbk.xlsx"
MASTER_TEMPLATE = PROJECT / "templates" / "图表模板" / "周图日历模板-hbk.xlsx"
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
    """每周七图流程中的可预期业务异常（缺材料、坏文件、缺模板等），由 main() 统一记录诊断并返回退出码 3。"""


_Material = TypeVar("_Material")


# ── 周图日期：统一计算自然周、本年月历和上年同月报表的查询范围 ──
@dataclass(frozen=True)
class _WeeklyDates:
    """周图正式材料的日期口径：汇报日、本周统计区间、本月日历分段、上年同月整月。

    示例：汇报日 2026-08-24 → cutoff=2026-08-23，week_start=2026-08-17。
    """
    # ① 汇报日
    report_date: date                            # 本次周报的汇报日期
    # ② 本周统计区间
    cutoff: date                                 # 最近完整自然周的截止日（周日）
    week_start: date                             # 本周统计起点：截止日往前六天的周一
    # ③ 本月日历的审核/原始切分
    calendar_start: date                         # 截止月 1 日所在周的周一，日历图起始日
    calendar_reviewed: tuple[date, date] | None  # 日历需要的上月审核段；每月 10 日前为 None
    calendar_raw: tuple[date, date]              # 日历原始段起止日期
    # ④ 上年同月完整月份（用于去年日历）
    prior_cutoff: date                           # 截止日在去年的对应日期
    prior_month_start: date                      # 上年同月 1 日
    prior_month_end: date                        # 上年同月最后一天


WEEKLY_NOISE_SOURCES = {
    "审核": "本年审核（截止日前两日以前）",
    "原始": "本年原始（截止日最近两日）",
}


class _CitySnapshotError(WeeklyChartError):
    """本年城市日值台账快照存在但损坏或覆盖不全时抛出；携带 error.path 供检查报告精准提示，禁止回退读 Excel。"""

    def __init__(self, path: Path, reason: Exception) -> None:
        """保存城市快照错误的上下文供材料检查使用。"""
        super().__init__(f"城市日值快照不可用：{path}。{reason}")
        self.path = path


# ── 材料交接：业务输入与来源记录分开，组合时仍保留各自原有字段 ──
_CityDaily = dict[str, dict[date, dict[str, float | None]]]
_StationDaily = dict[str, dict[date, float | None]]
_CountyComparisonRows = list[dict[str, Any]]
_ReportData = TypeVar("_ReportData")


@dataclass(frozen=True)
class _MaterialResult(Generic[_Material]):
    """一份材料的数据与来源审计记录；数据在交接前已读取，不再带待解析路径。

    示例：_MaterialResult(data=daily, audit={"status": "existing_run_effective_snapshot"})
    """
    data: _Material
    audit: dict[str, Any]


@dataclass(frozen=True)
class _ParsedOfficialReport(Generic[_ReportData]):
    """一份已解析的官方报表：读好的数据、最终采用的报表文件路径与数据来源记录。

    示例：_ParsedOfficialReport(parsed_data=rows, source_file_path=path, audit=audit)
    """
    parsed_data: _ReportData      # 阶段一读取并校验后的报表内容，组装直接用
    source_file_path: Path        # 本次归档“原始数据”目录里的最终报表文件
    audit: dict[str, Any]         # 报表来源及缓存使用记录，原样写入数据台账


@dataclass(frozen=True)
class _NoiseResult:
    """本周噪声日均记录及归档来源，供噪声达标率统计使用。

    示例：_NoiseResult(records=noise_rows, source_archive=run_dir / "原始数据")
    """
    records: list[dict[str, Any]]
    source_archive: Path


# [周图导航·材料交接] 在线下载和离线读取都把日期与五类材料交给同一个统计函数。
# ├─ 生产方：prepare_weekly_materials()（在线）或 load_weekly_materials()（离线）
# └─ 消费方：main() 拿到后，在唯一位置传给 _assemble_weekly_payload()
@dataclass(frozen=True)
class WeeklyMaterials:
    """保存本次汇报日期和五类周图材料，供 main() 调用统计函数。

    包含日期口径、本年城市日均、上年同月审核表、四站上周日均、区县累计同比表与噪声结果。
    示例：WeeklyMaterials(dates_data=dates, city_daily_data=city, ..., noise_data=noise)
    """
    # 统计时使用准备材料时确定的日期；上年同月与区县已在阶段一解析完成。
    dates_data: _WeeklyDates
    city_daily_data: _MaterialResult[_CityDaily]
    prior_month_data: _ParsedOfficialReport[_CityDaily]
    station_daily_data: _MaterialResult[_StationDaily]
    county_data: _ParsedOfficialReport[_CountyComparisonRows]
    noise_data: _NoiseResult


# ── [W01] 运行与目录 ──
# 先确定本次任务的目录，后面的报表、检查结果和成图才能对应到同一期。
def progress(message: str = "", *, flush: bool = False) -> None:
    """按静默开关输出进度。"""
    if not QUIET_OUTPUT:
        print(message, flush=flush)


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    """解析运行选项，供入口选择数据来源及输出模式。"""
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
    """展开并核验已有目录，缺少原始数据目录时报错。"""
    resolved = path.expanduser().resolve()
    if resolved.name == "原始数据":
        resolved = resolved.parent
    if not (resolved / "原始数据").is_dir():
        raise WeeklyChartError(
            "所选目录中没有“原始数据”文件夹：" + str(resolved)
        )
    return resolved


# ── [W02] 日期和报表清单 ──
# 从汇报日推算本周日期和对比日期，再按各张报表的查询范围确定应有的文件。
def get_last_completed_sunday(report_date: date) -> date:
    """取汇报日之前已结束的最近一个周日。"""
    days_back = report_date.isoweekday() % 7
    if days_back == 0:
        days_back = 7
    return report_date - timedelta(days=days_back)


def previous_year_date(value: date) -> date:
    """取上年对应日期，闰日映射到二月末。"""
    try:
        return value.replace(year=value.year - 1)
    except ValueError:
        return value.replace(year=value.year - 1, month=2, day=28)


# [周图导航·日期] 正式材料日期的唯一推导处：自然周截止日与周起点、月历审核/原始分段、上年同月整月。
def _calculate_weekly_material_dates(report_date: date) -> _WeeklyDates:
    """推算完整周、日历审核与原始区间及上年同期。"""
    # 自然周：汇报日之前严格早于当天的最近周日，周起点为截止日减六天。
    cutoff = get_last_completed_sunday(report_date)
    week_start = cutoff - timedelta(days=6)
    # 月历及上年：截止月一日所在周的周一至今按原规则切分，上年取上月同日至整月月末。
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


# [周图导航·材料清单] 一份有序清单同时规定每份材料的业务类型、两套标题、文件名和规定起止日；在线/离线/检查/补数共用。
@dataclass(frozen=True)
class _WeeklyRequiredFile:
    """本周规定的一份材料：业务类型、两套展示标题、精确文件名及规定日期范围。

    示例：material_type="last_week_four_stations_daily" 对应四站 2026-08-17 至 2026-08-23 的原始表。
    """
    material_type: str        # 稳定业务类型代号，仅供程序分派
    manual_guide_title: str   # 手动补数说明里的用途长标题
    check_status_title: str   # 材料检查报告里的短标题
    filename: str             # 只有文件名，不带目录
    start_date: date          # 规定材料起日
    end_date: date            # 规定材料止日


# [周图导航·材料清单] 按下表顺序构造本期规定材料（在线两个报表的文件名与起止日也取此清单），噪声段只调用一次共享分段函数。
def _build_required_file_list(dates_data: _WeeklyDates) -> list[_WeeklyRequiredFile]:
    """按共享日期返回本期规定材料清单；调用方不得再用另一套日期或文件名推导。"""
    cutoff = dates_data.cutoff
    required_file_list: list[_WeeklyRequiredFile] = []
    # 可选审核段：只有月历需要上月审核段时才列出对应审核文件。
    if dates_data.calendar_reviewed is not None:
        reviewed_start, reviewed_end = dates_data.calendar_reviewed
        required_file_list.append(_WeeklyRequiredFile(
            material_type="current_city_daily_reviewed",
            manual_guide_title="本年城市日均审核（日历图上月日期）", check_status_title="城市日均审核补充",
            filename=f"city_daily_weekly_current_calendar_reviewed_{reviewed_start}_{reviewed_end}.xls",
            start_date=reviewed_start, end_date=reviewed_end))
    # 固定报表：本年城市原始、上年同月审核、四站上周日均、区县年初至今。
    raw_start, raw_end = dates_data.calendar_raw
    required_file_list.append(_WeeklyRequiredFile(
        material_type="current_city_daily_raw",
        manual_guide_title="本年城市日均原始（日历图及上周城市图）", check_status_title="城市日均原始",
        filename=f"city_daily_weekly_current_calendar_raw_{raw_start}_{raw_end}.xls",
        start_date=raw_start, end_date=raw_end))
    required_file_list.append(_WeeklyRequiredFile(
        material_type="prior_year_same_month_city_reviewed",
        manual_guide_title="上年同月完整月份城市日均审核（日历图）", check_status_title="上年同期审核",
        filename=f"city_daily_weekly_prior_full_month_reviewed_{dates_data.prior_month_start}_"
                 f"{dates_data.prior_month_end}.xls",
        start_date=dates_data.prior_month_start, end_date=dates_data.prior_month_end))
    required_file_list.append(_WeeklyRequiredFile(
        material_type="last_week_four_stations_daily",
        manual_guide_title="景德镇四国控站上周日均原始（站点表及距平图）", check_status_title="四国控站日均",
        filename=f"四国控站日均原始_{dates_data.week_start}_{cutoff}.xls",
        start_date=dates_data.week_start, end_date=cutoff))
    required_file_list.append(_WeeklyRequiredFile(
        material_type="county_cumulative_yoy",
        manual_guide_title="全省区县累计同比原始（区县累计表）", check_status_title="区县累计同比",
        filename=f"区县累计同比_原始_{date(cutoff.year, 1, 1)}_{cutoff}.xls",
        start_date=date(cutoff.year, 1, 1), end_date=cutoff))
    # 噪声段：按共享分段函数返回顺序加入，年初可能只有原始段。
    for segment_kind, filename, start_date, end_date in build_weekly_noise_report_segments(cutoff):
        if segment_kind == "审核":
            material_type = "current_year_noise_reviewed"
            manual_guide_title, check_status_title = "噪声本年审核段", "噪声审核段"
        elif segment_kind == "原始":
            material_type = "last_two_days_noise_raw"
            manual_guide_title, check_status_title = "噪声本年末两日原始段", "噪声原始段"
        else:
            raise WeeklyChartError(f"未知噪声分段类别：{segment_kind}")
        required_file_list.append(_WeeklyRequiredFile(
            material_type=material_type, manual_guide_title=manual_guide_title,
            check_status_title=check_status_title, filename=filename,
            start_date=start_date, end_date=end_date))
    return required_file_list


# [W02.01] 手补说明和自动检查都需要中文用途与规定文件名
def build_required_weekly_report_filenames(report_date: date) -> list[tuple[str, str]]:
    """按汇报日返回每份周图官方报表的中文用途和文件名，供补数说明和材料检查共用。"""
    dates_data = _calculate_weekly_material_dates(report_date)
    return [(file_spec.manual_guide_title, file_spec.filename) for file_spec in _build_required_file_list(dates_data)]


# [周图导航·补数说明] 建立原始数据目录，并按同一份清单写出本期的手动补数指引。
def write_weekly_manual_input_guide(run_dir: Path, report_date: date) -> None:
    """建立原始数据目录并写出本期补数指引。"""
    raw_dir = run_dir / "原始数据"
    raw_dir.mkdir(parents=True, exist_ok=True)
    dates_data = _calculate_weekly_material_dates(report_date)
    required_file_list = _build_required_file_list(dates_data)
    # 指引输出：列出规定材料的编号长标题和精确文件名，并说明检查与离线复用边界。
    lines = [
        "每周七图手动补数说明",
        "=" * 30,
        f"汇报日：{report_date}",
        f"最近完整自然周截止日：{dates_data.cutoff}",
        "",
        "自动下载失败时，把手动导出的文件放入本目录，并改成以下精确文件名：",
        *(
            f"{index}. {file_spec.manual_guide_title}\n   {file_spec.filename}"
            for index, file_spec in enumerate(required_file_list, start=1)
        ),
        "",
        "national_stations.json 不是手动恢复的必需文件。",
        "补齐后从 START_BRIEFING 选择“使用已下载/手动补充数据生成每周七图”。",
        "材料检查只核对本目录。离线生成优先使用本期材料，允许按原规则复用同日文件，不登录网站、不重新下载。",
    ]
    (raw_dir / "手动补数说明.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")


# ── [W03] 本地文件复用 ──
# 查找同日归档时要核对材料对应的日期。复用已有文件仍要检查其内容。
def _has_valid_download_file_format(candidate_path: Path) -> bool:
    """只检查候选文件格式，内容覆盖由业务回调核验。"""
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
    """按文件名先找本次目录，找不到或不合格再从今天其他运行目录复制一份可用的；返回 (文件路径, 读出的数据)，都没有返回 None。"""
    current_run_file_path = run_dir / "原始数据" / filename
    def read_candidate(path: Path) -> tuple[Path, _Material | None] | None:
        # 文件格式不符或内容读不通，才尝试下一个候选。
        """本次文件和历史候选均调用此函数，格式通过后才调用外层传入的读取器。"""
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
    """执行下载回调，首次失败后只重试该项一次。"""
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
    """寻找同日可用文件，无法复用时报错。"""
    material = _find_or_reuse_same_day_file(run_dir, filename, validate)
    if material is not None:
        return material[0]
    raise WeeklyChartError(
        "手动补数目录缺少文件："
        + filename
        + "。请查看“原始数据\\手动补数说明.txt”。"
    )


# ── [W04] 本年城市日值 ──
# 本期快照保存生成这期周图时使用的数据，便于以后重做。长期台账则会随下载不断更新。
# 推荐阅读顺序：在线准备 → 有效值应用 → 离线读取 → 快照选择 → 周值校验与统计。
# ── 快照约定：两份快照的文件名与读取优先级只在这里定义一次 ──
# 写入（来源层、有效值）与读取（离线、检查）都引用这组常量，避免改名时漏改某处。
CITY_DAILY_EFFECTIVE_SNAPSHOT_FILENAME = "本年城市日值有效值台账快照.json"
CITY_DAILY_SOURCE_LAYER_SNAPSHOT_FILENAME = "本年城市日值来源层台账快照.json"
# 读取优先级：有效值优先；两者都缺失才允许调用方回退 Excel。
# 第 3 个字段表示「这份快照是否已应用人工值」，用于与快照内 effective_or_manual_values_applied 严格比对。
CITY_DAILY_SNAPSHOT_SPEC_LIST: tuple[tuple[str, str, bool], ...] = (
    (CITY_DAILY_EFFECTIVE_SNAPSHOT_FILENAME, "weekly_city_daily_effective", True),
    (CITY_DAILY_SOURCE_LAYER_SNAPSHOT_FILENAME, "weekly_city_daily_raw_reviewed_source_layers", False))


def validate_city_daily_range(
    daily: dict[str, dict[date, dict[str, float | None]]], *, start_date: date, end_date: date) -> None:
    """核对城市日值是否覆盖指定时段中的每一天；只核对有没有记录，不核对值是否为空。"""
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
    *, ledger_path: Path, raw_dir: Path, reviewed_period: tuple[date, date] | None,
    raw_period: tuple[date, date],
    downloader: Callable[[str, date, date], tuple[Path, list[dict[str, str]]]]) -> tuple[
    dict[str, dict[date, dict[str, float | None]]], list[dict[str, str]], dict[str, Any]]:
    """按来源与缺段补平台数据、锁内合并台账，并写出「来源层」快照（未应用任何人工修正）。

    返回示例（来源层日值 / 本次下载用到的国控站名单 / 数据来源记录）：
        ({"景德镇市": {date(2026, 8, 23): {"pm25": 6.0, "o3": 50.0, "aqi": 25.0}, ...}, ...},
         [{"code": "1090A", "name": "赣县区卫计委"}, ...],
         {"status": "downloaded_missing_ranges", "ledger_file": ".../city_daily_ledger.json",
          "snapshot_file": ".../原始数据/来源层台账快照.json",
          "missing_ranges": {"reviewed": [], "raw": [["2026-08-20", "2026-08-20"]]},
          "downloaded_files": [".../city_raw_2026-08-20_2026-08-20.xls"],
          "updates": [{"source_kind": "raw", "inserted": 46, "changed": 0, "unchanged": 0}],
          "uses_excel_manual_effective": False, "uses_json_manual_corrections": False})
    台账齐全时不下载，status 为 reused_long_term_ledger；缺段下载后站点名单与首段不一致即报错且不写台账。
    """
    # ── 步骤 1/4：按来源与缺日分段，算出 reviewed / raw 两段各缺哪些日期 ──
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

        # ── 步骤 2/4：只对缺段下载并校验，报表覆盖该段、站点名单首段锁定后续比对 ──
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

    # ── 步骤 3/4：整批校验通过后进锁，锁内重读台账，只补未登记记录，有插入才保存 ──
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

    # ── 步骤 4/4：生成来源层日值并写出「来源层」快照，交回日值、站点名单与数据来源记录 ──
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
    snapshot_path = raw_dir / CITY_DAILY_SOURCE_LAYER_SNAPSHOT_FILENAME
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


# [周图导航·城市有效值] 来源层日值上先应用已确认 JSON 修正，再应用 Excel 人工值；保存最终有效值快照。
def apply_weekly_city_effective_values(
    daily: dict[str, dict[date, dict[str, float | None]]], *, raw_dir: Path, start_date: date,
    target_date: date, reviewed_period: tuple[date, date] | None, raw_period: tuple[date, date],
    excel_manual_import: dict[str, object],
    corrections_path: Path = DAILY_QC_CORRECTIONS_PATH,
    overrides_path: Path = CITY_DAILY_MANUAL_OVERRIDES_PATH) -> dict[str, object]:
    """在同一份日值上依次应用 JSON 质控修正与 Excel 人工值，写出「有效值」快照并返回审计字典。

    返回示例：{"effective_snapshot_file": ".../原始数据/有效值台账快照.json",
               "uses_excel_manual_effective": True, "uses_json_manual_corrections": True,
               "applied_correction_count": 2, "applied_excel_override_count": 3,
               "excel_import_status": "imported"}
    快照路径即 effective_snapshot_file，不再单独另返回一份路径。
    Excel 人工值后应用，同一城市/日期/指标以人工确认为准。
    """
    # ── 步骤 1/2：先应用已确认 JSON 质控修正（严格核对原值，原值不符即报错而不是覆盖）──
    applied_corrections = apply_city_daily_quality_corrections(
        daily, target_date=target_date, corrections_path=corrections_path, start_date=start_date)

    # ── 步骤 2/2：再应用 Excel 人工有效值（后应用，故同一指标以人工确认为准），写有效值快照 ──
    try:
        applied_excel_overrides = apply_excel_manual_overrides(
            daily, overrides_path=overrides_path, target_date=target_date, start_date=start_date)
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
    snapshot_path = raw_dir / CITY_DAILY_EFFECTIVE_SNAPSHOT_FILENAME
    snapshot_path.write_text(
        json.dumps(snapshot, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return {
        "effective_snapshot_file": str(snapshot_path.resolve()),
        "uses_excel_manual_effective": True,
        "uses_json_manual_corrections": True,
        "applied_correction_count": len(applied_corrections),
        "applied_excel_override_count": len(applied_excel_overrides),
        "excel_import_status": excel_manual_import.get("status"),
    }


def reuse_historical_national_stations(raw_dir: Path) -> list[dict[str, str]]:
    """查找可用历史国控站名单并复制到本期目录。"""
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
# [周图导航·城市快照] 离线生成和材料检查共用；只负责「定位 → 读取校验 → 返回数据」。
# ├─ 步骤 1/3：按 CITY_DAILY_SNAPSHOT_SPEC_LIST 顺序判断文件是否存在，只有确实缺失才试下一种。
# ├─ 步骤 2/3：读取并校验 JSON（类型、期间、人工值标记、记录结构、日期范围、指标数值）。
# └─ 步骤 3/3：校验本周排名所需的 PM2.5 是否齐全；两份快照都不存在时返回 None，交由调用方查 Excel。
def _read_local_city_snapshot(
    raw_dir: Path, *, reviewed_period: tuple[date, date] | None, raw_period: tuple[date, date],
    week_start: date) -> tuple[Path, dict[str, dict[date, dict[str, float | None]]], bool] | None:
    """按「有效值 → 来源层」优先级读取本期城市快照，两份都不存在时返回 None。

    返回示例（路径 / 已转回 date 的日值 / 是否已应用人工值）：
        (Path(".../原始数据/有效值台账快照.json"),
         {"景德镇市": {date(2026, 8, 23): {"pm25": 6.0, "o3": 50.0, "aqi": 25.0}, ...}},
         True)
    已选中但内容损坏时抛 _CitySnapshotError（携带 path），调用方不得回退 Excel。
    """
    expected_reviewed = [day.isoformat() for day in reviewed_period] if reviewed_period else None
    expected_raw = [day.isoformat() for day in raw_period]
    start_date = reviewed_period[0] if reviewed_period else raw_period[0]

    # ── 步骤 1/3：按优先级定位；只有路径确实不存在才进入下一种材料 ──
    for filename, data_type, is_effective_snapshot in CITY_DAILY_SNAPSHOT_SPEC_LIST:
        city_snapshot_path = raw_dir / filename
        try:
            city_snapshot_path.lstat()
        except FileNotFoundError:
            continue
        except OSError as error:
            raise _CitySnapshotError(city_snapshot_path, error) from error

        # ── 步骤 2/3：读取并校验结构、口径与数值 ──
        try:
            city_snapshot_dict = json.loads(city_snapshot_path.read_text(encoding="utf-8"))
            # 类型和日期要相符；历史布尔字段与类型矛盾时也必须拒绝（用 is not 而非 ==）。
            if (
                city_snapshot_dict["data_type"] != data_type
                or city_snapshot_dict["reviewed_period"] != expected_reviewed
                or city_snapshot_dict["raw_period"] != expected_raw
                or city_snapshot_dict["effective_or_manual_values_applied"] is not is_effective_snapshot
            ):
                raise WeeklyChartError("快照类型、人工值标记或日期与本期口径不符。")
            city_daily_pollutants = read_city_snapshot_records(
                city_snapshot_dict, start_date=start_date, end_date=raw_period[1])

            # ── 步骤 3/3：日期齐全仍可能缺周排名所需的 PM2.5，交给专门的完整性校验 ──
            validate_city_daily_week_pm25(city_daily_pollutants, week_start)
        except (OSError, ValueError, KeyError, TypeError, WeeklyChartError) as error:
            # 已选快照读坏了就报出具体文件，不能用来源层或 Excel 掩盖。
            raise _CitySnapshotError(city_snapshot_path, error) from error
        return city_snapshot_path, city_daily_pollutants, is_effective_snapshot
    return None


def read_city_snapshot_records(
    city_snapshot_dict: dict[str, Any], *, start_date: date,
    end_date: date) -> dict[str, dict[date, dict[str, float | None]]]:
    """把快照 JSON 的城市记录转成「城市 → 日期 → 指标」字典，越界或非法数值一律报错。

    输入示例：{"records": {"景德镇市": {"2026-08-23": {"pm25": 6.0, "o3": 50.0}}}}
    输出示例：{"景德镇市": {date(2026, 8, 23): {"pm25": 6.0, "o3": 50.0}}}
    """
    snapshot_records_by_city = city_snapshot_dict["records"]
    if not isinstance(snapshot_records_by_city, dict):
        raise WeeklyChartError("快照的 records 必须是城市记录对象。")
    city_daily_pollutants: dict[str, dict[date, dict[str, float | None]]] = {}
    for city, pollutant_records_by_date_text in snapshot_records_by_city.items():
        if not isinstance(pollutant_records_by_date_text, dict):
            raise WeeklyChartError(f"{city} 的日值记录必须是日期对象。")
        city_daily_pollutants[city] = {}
        for day, daily_pollutant_values in pollutant_records_by_date_text.items():
            if not isinstance(daily_pollutant_values, dict):
                raise WeeklyChartError(f"{city} {day} 的指标必须是对象。")
            # 快照声明的区间与实际记录都要核对，避免月末前带入未来日期。
            record_date = date.fromisoformat(day)
            if not start_date <= record_date <= end_date:
                raise WeeklyChartError(f"{city} {day} 超出本期城市日值范围。")
            # 日历允许空值；周排名需要的 PM2.5 由 validate_city_daily_week_pm25() 另行检查。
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
    validate_city_daily_range(city_daily_pollutants, start_date=start_date, end_date=end_date)
    return city_daily_pollutants


# ── 离线城市：读取本期快照或同日可复用的官方表 ──
# [周图导航·离线城市] 先按快照优先级取值；两类快照都缺失才按共享清单找 Excel，并允许同日复用。
def _load_current_city_daily(
    *, dates_data: _WeeklyDates, required_file_by_material_type: dict[str, _WeeklyRequiredFile],
    run_dir: Path) -> _MaterialResult[_CityDaily]:
    """从本期快照或官方 Excel 构建本年城市日值，并记录数据来源。

    返回示例（日值 / 审计）：_MaterialResult(
        data={"景德镇市": {date(2026, 8, 23): {"pm25": 6.0, "o3": 50.0, "aqi": 25.0}, ...}, ...},
        audit={"status": "existing_run_official_files",
               "source_files": [
                   ".../原始数据/city_daily_weekly_current_calendar_reviewed_2026-07-27_2026-07-31.xls",
                   ".../原始数据/city_daily_weekly_current_calendar_raw_2026-08-01_2026-08-23.xls"]})
    """
    def city_daily_candidate_usable_for_target_week(path: Path) -> bool:
        """读取一份本年城市原始 Excel 文件，只检查本周 PM2.5 是否齐全，不在这里算排名。"""
        validate_city_daily_week_pm25(parse_city_daily([path]), dates_data.week_start)
        return True
    raw_dir_path = run_dir / "原始数据"

    # ── 步骤 1/2：快照优先，有效值 → 来源层；两份都不存在才继续查 Excel ──
    snapshot = _read_local_city_snapshot(
        raw_dir_path, reviewed_period=dates_data.calendar_reviewed, raw_period=dates_data.calendar_raw,
        week_start=dates_data.week_start)
    if snapshot is not None:
        snapshot_path, current_daily, effective = snapshot
        city_reuse = {
            "status": "existing_run_effective_snapshot" if effective else "existing_run_local_snapshot",
            "effective_snapshot_file" if effective else "snapshot_file": str(snapshot_path.resolve()),
            "uses_excel_manual_effective": effective,
            "uses_json_manual_corrections": effective,
        }
        return _MaterialResult(data=current_daily, audit=city_reuse)

    # ── 步骤 2/2：无快照才按共享清单取文件名，缺件时沿用同一日复用规则 ──
    current_paths: list[Path] = []
    reviewed_file_spec = required_file_by_material_type.get("current_city_daily_reviewed")
    if reviewed_file_spec is not None:
        progress(f"  1a/5 核对城市日均审核数据（日历上月日期，"
                 f"{reviewed_file_spec.start_date}至{reviewed_file_spec.end_date}）……")
        current_paths.append(require_local_weekly_file(run_dir, reviewed_file_spec.filename))
    raw_file_spec = required_file_by_material_type["current_city_daily_raw"]
    progress(f"  {'1b/5' if reviewed_file_spec is not None else '1/5'} 核对城市日均原始数据"
             f"（{raw_file_spec.start_date}至{raw_file_spec.end_date}）……")
    current_paths.append(
        require_local_weekly_file(run_dir, raw_file_spec.filename, city_daily_candidate_usable_for_target_week))
    return _MaterialResult(data=parse_city_daily(current_paths), audit={
        "status": "existing_run_official_files",
        "source_files": [str(path.resolve()) for path in current_paths]})


# ── 在线城市：补长期台账，应用确认值并保存本期快照 ──
# [周图导航·在线城市] 导入人工值 → 台账补缺 → 应用 JSON 修正与 Excel 人工值 → 导出有效值快照与台账视图。
def _prepare_current_city_daily(
    *, calendar_raw: tuple[date, date], calendar_reviewed: tuple[date, date] | None,
    calendar_start: date, cutoff: date, raw_dir: Path, show_browser: bool,
    login_state_path: Path) -> tuple[_MaterialResult[_CityDaily], list[dict[str, str]]]:
    """补本市日值长期台账并叠加人工修正，返回有效值日值与四站所需的国控站名单。

    返回示例（有效值材料 / 国控站名单）：
        (_MaterialResult(data={"景德镇市": {date(2026, 8, 23): {"pm25": 6.0, ...}}},
                         audit={"status": "reused_long_term_ledger", ...}),
         [{"code": "1090A", "name": "赣县区卫计委"}, ...])
    """
    progress("  1/5 检查本年城市日值raw/reviewed长期台账，仅补缺失日期……")

    # ── 步骤 1/4：导入 Excel 人工确认值（只读工作簿，失败即停，不让后续用旧值继续）──
    try:
        excel_manual_import = import_excel_manual_overrides(
            project_dir=PROJECT, ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH, year=cutoff.year)
    except CityDailyLedgerError as exc:
        raise WeeklyChartError(str(exc)) from exc
    def download_missing_city_range(
        source_kind: str, range_start: date, range_end: date) -> tuple[Path, list[dict[str, str]]]:
        """台账缺段时才调用；平台锁在 download_city_daily_data() 内部，这里不加锁。"""
        return _download_with_retry(
            f"城市日均{source_kind}缺失数据（{range_start}至{range_end}）",
            lambda: download_city_daily_data(
                state_path=login_state_path, output_dir=raw_dir, start_date=range_start,
                end_date=range_end, expected_stations=EXPECTED_NATIONAL_STATION_COUNT,
                show_browser=show_browser, verity_state="1" if source_kind == "reviewed" else "0",
                file_tag=f"weekly_missing_{source_kind}", ns_type="2"))

    # ── 步骤 2/4：按缺段补平台数据并生成来源层日值（同时在原始数据目录写来源层快照）──
    current_daily, national_stations, city_reuse = prepare_city_daily_from_ledger(
        ledger_path=CITY_DAILY_LEDGER_PATH, raw_dir=raw_dir, reviewed_period=calendar_reviewed,
        raw_period=calendar_raw, downloader=download_missing_city_range)

    # ── 步骤 3/4：先应用已确认 JSON 修正，再应用 Excel 人工值，并写有效值快照 ──
    city_reuse.update(apply_weekly_city_effective_values(
        current_daily, raw_dir=raw_dir, start_date=calendar_start, target_date=cutoff,
        reviewed_period=calendar_reviewed, raw_period=calendar_raw,
        excel_manual_import=excel_manual_import,
        corrections_path=DAILY_QC_CORRECTIONS_PATH, overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH))

    # ── 步骤 4/4：导出台账 Excel 视图，必要时回补历史国控站名单 ──
    try:
        city_ledger_excel = export_city_daily_excel_view(
            project_dir=PROJECT, ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH, year=cutoff.year)
    except CityDailyLedgerError as exc:
        raise WeeklyChartError(str(exc)) from exc
    city_reuse["ledger_excel"] = str(city_ledger_excel.resolve())
    if not national_stations:
        national_stations = reuse_historical_national_stations(raw_dir)
    # 全国站点清单只交给在线四站补下载，城市组装只用日值和审计。
    return _MaterialResult(data=current_daily, audit=city_reuse), national_stations


# [周图导航·城市周值] 排名与周均的共同前置条件：本周七天、全部城市都要有 PM2.5 日均值。
def validate_city_daily_week_pm25(
    daily: dict[str, dict[date, dict[str, float | None]]], week_start: date) -> None:
    """核对本周七天、全部城市都有 PM2.5 日均值；缺一个就报出城市与日期。"""
    for index in range(7):
        day = week_start + timedelta(days=index)
        for city in CITY_ORDER:
            if daily.get(city, {}).get(day, {}).get("pm25") is None:
                raise WeeklyChartError(f"{city}缺少{day}的PM2.5日均值。")


def calculate_city_daily_ranks_and_weekly_means(
    daily: dict[str, dict[date, dict[str, float | None]]], week_start: date) -> tuple[
    list[dict[str, Any]], list[dict[str, Any]]]:
    """按日计算城市排名，再按周均 PM2.5 排列城市。

    输入示例：{"景德镇市": {date(2026, 8, 17): {"pm25": 7.0, "o3": 72.0}, ...}, ...}
    输出示例：([{"date": "2026-08-17", "weekday": 1, "values": {"景德镇市": 7.0, ...},
               "target": 7.0, "target_rank": 1}, ...], [{"city": "景德镇市", "mean": 8.43}, ...])
    """
    # 排名前置条件：七天 × 全部城市都有 PM2.5；缺值在入口一次说清，循环内不再重复判断。
    validate_city_daily_week_pm25(daily, week_start)
    dates = [week_start + timedelta(days=index) for index in range(7)]
    weekly_pm25_mean_rows: list[dict[str, Any]] = []
    daily_pm25_rank_rows: list[dict[str, Any]] = []
    for day in dates:
        pm25_by_city = {city: float(daily[city][day]["pm25"]) for city in CITY_ORDER}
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
# 上年同月的日值用来对照今年。核对同期差异时先看上年报表覆盖了哪些天。
def build_prior_city_month_cache_query(start_date: date, end_date: date) -> dict[str, object]:
    """按起止日期标识上年同月审核表的缓存查询。"""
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


# ── 离线上年同月：按清单文件名读取本期或同日复用审核表并解析一次 ──
# [周图导航·离线上年同月] 沿用同日复用规则定位；解析选中文件，日值、路径和来源交组装。
def _load_prior_city_month(
    *, prior_month_file_spec: _WeeklyRequiredFile, run_dir: Path) -> _ParsedOfficialReport[_CityDaily]:
    """离线读取上年同月审核表并解析城市日值，保留最终文件与来源记录。"""
    progress("  2/5 核对上年同月完整月份城市日均审核数据……")
    # 沿用同日复用规则与格式门槛定位文件；选中后解析一次，不追加整月范围校验。
    report_path = require_local_weekly_file(run_dir, prior_month_file_spec.filename)
    return _ParsedOfficialReport(
        parsed_data=parse_city_daily([report_path]), source_file_path=report_path,
        audit={"status": "existing_run_official_file", "source_file": str(report_path.resolve())})


# ── 在线去年日历：从官方缓存取得完整同月审核表，缺失才下载 ──
# [周图导航·上年同月] 在线按清单规格取整月审核表；取到最终文件后解析一次，连同路径和来源交组装。
def _prepare_prior_city_month(
    *, prior_month_file_spec: _WeeklyRequiredFile, raw_dir: Path, show_browser: bool,
    login_state_path: Path) -> _ParsedOfficialReport[_CityDaily]:
    """取得完整上年同月审核表，返回已解析城市日值、最终文件与来源记录。"""
    progress("  2/5 下载上年同月完整月份城市日均审核数据……")
    prior_month_start_date = prior_month_file_spec.start_date
    prior_month_end_date = prior_month_file_spec.end_date
    def validate_prior_city_month(path: Path) -> None:
        """复用缓存前，核对审核表是否覆盖清单要求的整月。"""
        validate_city_daily_range(
            parse_city_daily([path]), start_date=prior_month_start_date, end_date=prior_month_end_date)
    def download_prior_city_month(_destination: Path) -> Path:
        """缓存与历史归档都没有时才下载整月审核表。"""
        downloaded, _ = _download_with_retry(
            "上年同月城市日均审核数据",
            lambda: download_city_daily_data(
                state_path=login_state_path, output_dir=raw_dir, start_date=prior_month_start_date,
                end_date=prior_month_end_date, expected_stations=EXPECTED_NATIONAL_STATION_COUNT,
                show_browser=show_browser, verity_state="1",
                file_tag="weekly_prior_full_month_reviewed_download", ns_type="1"))
        return downloaded
    try:
        report_path, audit = acquire_official_report(
            index_path=WEEKLY_OFFICIAL_CACHE_INDEX_PATH, cache_root=WEEKLY_LOCAL_CACHE_ROOT,
            category="weekly_prior_city_full_month_reviewed",
            query=build_prior_city_month_cache_query(prior_month_start_date, prior_month_end_date),
            destination=raw_dir / prior_month_file_spec.filename,
            validator=validate_prior_city_month, downloader=download_prior_city_month,
            historical_roots=[OUTPUT_ROOT])
    except OfficialReportCacheError as exc:
        raise WeeklyChartError(str(exc)) from exc
    # 缓存校验后对最终文件解析一次：日值、路径和来源一起交组装。
    return _ParsedOfficialReport(
        parsed_data=parse_city_daily([report_path]), source_file_path=report_path, audit=audit)


def extract_calendar_pollutant_values(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    year: int,
    month: int,
    pollutant: str,
    include_leading_days: bool = False,
) -> dict[str, float]:
    """把污染物日值排入对应的月历位置。"""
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
# 四个站各自按日期检查。台账缺少连续几天时，可以一次查询这一整段。
# 推荐阅读顺序：原始 Excel 文件解析 → 长期台账补缺 → 本期快照读取与写入 → 离线读取 → 周统计。
# 四站本期快照的记录类型与文件名模板只在这里定义一次，写入、读取和材料检查共用。
STATION_DAILY_SNAPSHOT_DATA_TYPE = "platform_official_station_pm25_daily_raw"


def build_station_daily_snapshot_filename(start_date: date, end_date: date) -> str:
    """按起止日期生成四国控站本期快照文件名。

    示例：build_station_daily_snapshot_filename(date(2026, 8, 17), date(2026, 8, 23))
        -> "四国控站官方日均台账快照_2026-08-17_2026-08-23.json"
    """
    return f"四国控站官方日均台账快照_{start_date}_{end_date}.json"


@dataclass(frozen=True)
class _StationDownloadResult:
    """一次四站缺段下载的结果：原始 Excel 文件路径与已解析校验的站日数据。

    示例：_StationDownloadResult(
        file_path=raw_dir / "四国控站日均原始_2026-08-17_2026-08-23.xls",
        station_daily_data={"部陶研所": {date(2026, 8, 17): 6.0, ...}, ...})
    """
    file_path: Path
    station_daily_data: dict[str, dict[date, float | None]]


# [周图导航·四站周值] 四站周统计的共同前提：本周七天每天至少一个国控站有 PM2.5 日均值。
def validate_station_week_has_daily_pm25(
    station_daily_rows: dict[str, dict[date, float | None]], week_start: date) -> None:
    """核对本周七天每天至少一个国控站有 PM2.5 日均值；每天四站全为空时报错。"""
    for index in range(7):
        day = week_start + timedelta(days=index)
        if all(station_daily_rows.get(station, {}).get(day) is None for station in TARGET_STATIONS):
            raise WeeklyChartError(f"{day}四个国控站均无有效PM2.5日均值，无法计算距平。")


def parse_station_daily(path: Path) -> dict[str, dict[date, float | None]]:
    """读取站点日报，按站点和日期整理 PM2.5。"""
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
    """读取原始 Excel 文件并核对本周每天至少一个国控站有 PM2.5 日均值。"""
    validate_station_week_has_daily_pm25(parse_station_daily(path), week_start)
    return True


def validate_station_daily_coverage(
    station_daily_rows: dict[str, dict[date, float | None]], *, start_date: date,
    end_date: date) -> dict[str, dict[date, float | None]]:
    """核对已解析站日数据逐站逐日都有记录；允许已登记的空值，缺记录时报错并返回原数据。

    输入与返回示例（固定样本）：{"部陶研所": {date(2026, 8, 17): 6.0, ...}, "老干部活动中心": {...}, ...}
    """
    missing: list[str] = []
    for station in TARGET_STATIONS:
        day = start_date
        while day <= end_date:
            if day not in station_daily_rows.get(station, {}):
                missing.append(f"{station}/{day}")
            day += timedelta(days=1)
    if missing:
        sample = "、".join(missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise WeeklyChartError(f"四站官方日均文件缺少{sample}{suffix}，共{len(missing)}条。")
    return station_daily_rows


def validate_station_daily_range(
    path: Path, *, start_date: date, end_date: date) -> dict[str, dict[date, float | None]]:
    """读取一份四站原始 Excel 文件并核对逐站逐日记录是否存在，返回站日数据。

    返回示例（固定样本）：{"部陶研所": {date(2026, 8, 17): 6.0, ...}, "老干部活动中心": {...}, ...}
    """
    rows = parse_station_daily(path)
    return validate_station_daily_coverage(rows, start_date=start_date, end_date=end_date)


# [周图导航·四站补缺] 历史原始 Excel 文件只填长期台账缺口；缺段下载回调交回原始 Excel 文件与已解析站日数据，入账前只复核覆盖。
def prepare_station_daily_from_ledger(
    *, ledger_path: Path, raw_dir: Path, start_date: date, end_date: date,
    downloader: Callable[[date, date, Path], _StationDownloadResult],
    project_dir: Path | None = None, export_excel: bool = False,
    historical_roots: Iterable[Path] = ()) -> tuple[dict[str, dict[date, float | None]], dict[str, Any]]:
    """从长期台账、历史归档与缺段下载补齐四站日值，写本期快照并返回站日数据与数据来源记录。

    返回示例（下载补齐 2026-08-17 至 2026-08-23）：
        ({"部陶研所": {date(2026, 8, 17): 6.0, ...}, ...},
         {"status": "downloaded_missing_ranges", "ledger_file": ".../station_daily_ledger.json",
          "snapshot_file": ".../原始数据/<本期快照 2026-08-17 至 2026-08-23>",
          "missing_ranges": [["2026-08-17", "2026-08-23"]],
          "downloaded_files": [".../原始数据/四国控站日均原始_2026-08-17_2026-08-23.xls"],
          "historical_imports": [], "updates": [{"inserted": 28, "changed": 0, "unchanged": 0, ...}]})
    台账齐全时不下载，status 为 reused_long_term_ledger。
    """
    # ── 步骤 1/4：找出长期台账缺少的站日 ──
    ledger = load_station_daily_ledger(ledger_path)
    missing = find_missing_station_daily_dates(
        ledger,
        stations=TARGET_STATIONS,
        start_date=start_date,
        end_date=end_date,
    )
    initial_missing = missing  # 后续重新计算缺日，不修改这份初始清单。

    # ── 步骤 2/4：用历史原始 Excel 文件补缺 ──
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

    # ── 步骤 3/4：下载缺段并写入长期台账 ──
    missing_ranges = contiguous_date_ranges(missing)
    updates: list[dict[str, object]] = []
    downloaded_files: list[str] = []
    for range_start, range_end in missing_ranges:
        filename = f"四国控站日均原始_{range_start}_{range_end}.xls"
        destination = raw_dir / filename
        download_result = downloader(range_start, range_end, destination)
        # 入账前保护：对回调交回的站日数据核对请求日期是否覆盖齐全，不再重读文件。
        parsed = validate_station_daily_coverage(
            download_result.station_daily_data, start_date=range_start, end_date=range_end)
        # 平台操作在锁外。合并时重新读，保留等待下载期间其他任务提交的日期。
        with ledger_write_lock(ledger_path):
            ledger = load_station_daily_ledger(ledger_path)
            updates.append(merge_station_daily_source(
                ledger, parsed, source_file=download_result.file_path,
                query_start=range_start, query_end=range_end))
            save_station_daily_ledger(ledger_path, ledger)
        downloaded_files.append(str(download_result.file_path.resolve()))

    # ── 步骤 4/4：生成本期快照 ──
    rows = materialize_station_daily(
        ledger,
        stations=TARGET_STATIONS,
        start_date=start_date,
        end_date=end_date,
    )
    snapshot = {
        "data_type": STATION_DAILY_SNAPSHOT_DATA_TYPE,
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
    snapshot_path = raw_dir / build_station_daily_snapshot_filename(start_date, end_date)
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


# [周图导航·四站快照] 读取本期四站快照；缺失返回 None，损坏直接报错，不回退原始 Excel 文件。
def read_station_daily_run_snapshot(
    path: Path, *, start_date: date, end_date: date) -> dict[str, dict[date, float | None]] | None:
    """读取本期四站快照并核对起止日期与本周每天站点值。

    返回示例（固定样本 2026-08-17 至 2026-08-23）：
        {"部陶研所": {date(2026, 8, 17): 6.0, ...}, "老干部活动中心": {date(2026, 8, 17): 7.0, ...},
         "青少年活动中心": {date(2026, 8, 17): 8.0, ...}, "兽医站": {date(2026, 8, 17): 7.0, ...}}
    本期快照不存在返回 None（由调用方决定是否读原始 Excel 文件）；内容损坏、日期不符或含非法值时抛
    WeeklyChartError 并带文件路径，不回退原始 Excel 文件。
    """
    # ── 步骤 1/4：读取本期快照 JSON ──
    try:
        path.lstat()
    except FileNotFoundError:
        return None
    except OSError as error:
        raise WeeklyChartError(f"无法检查四站快照：{path}。{error}") from error
    try:
        station_snapshot_dict = json.loads(path.read_text(encoding="utf-8"))

        # ── 步骤 2/4：核对数据类型与起止日期 ──
        if (station_snapshot_dict.get("data_type") != STATION_DAILY_SNAPSHOT_DATA_TYPE
                or station_snapshot_dict.get("start_date") != start_date.isoformat()
                or station_snapshot_dict.get("end_date") != end_date.isoformat()):
            raise WeeklyChartError("四国控站官方日均台账快照与本次自然周不匹配。")

        # ── 步骤 3/4：把记录转成日期键的站日数据 ──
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

        # ── 步骤 4/4：核对本周每天至少一个国控站有值 ──
        validate_station_week_has_daily_pm25(station_daily_pm25, start_date)
    except (OSError, ValueError, TypeError, KeyError, AttributeError, OverflowError,
            WeeklyChartError) as error:
        # 坏快照必须指出具体文件，不能让同目录的原始 Excel 文件掩盖错误。
        raise WeeklyChartError(f"四站快照不可用：{path}。{error}") from error
    return station_daily_pm25


# ── 离线四站：读取本期快照或同日可复用的原始 Excel 文件 ──
# [周图导航·离线四站] 按本周必备 Excel 对照表取四站文件名；本期快照优先，缺失才读原始 Excel 文件。
def _load_weekly_station_daily(
    *, station_file_spec: _WeeklyRequiredFile, run_dir: Path) -> _MaterialResult[_StationDaily]:
    """读取本期快照或原始 Excel 文件，返回本周四站日值与数据来源记录。

    返回示例（快照命中）：_MaterialResult(
        data={"部陶研所": {date(2026, 8, 17): 6.0, ...}, ...},
        audit={"status": "existing_run_local_snapshot",
               "snapshot_file": ".../原始数据/<本期快照 2026-08-17 至 2026-08-23>"})
    原始 Excel 文件命中时 audit 为 {"status": "existing_run_official_file", "source_file": "..."}。
    """
    raw_dir_path = run_dir / "原始数据"
    week_start = station_file_spec.start_date
    cutoff = station_file_spec.end_date
    station_name = station_file_spec.filename
    progress(f"  3/5 核对景德镇四国控站上周日均原始数据（{week_start}至{cutoff}）……")
    station_snapshot_path = raw_dir_path / build_station_daily_snapshot_filename(week_start, cutoff)
    station_reuse: dict[str, Any]

    # ── 步骤 1/2：读取本期快照 ──
    station_records = read_station_daily_run_snapshot(
        station_snapshot_path, start_date=week_start, end_date=cutoff)
    if station_records is not None:
        station_reuse = {
            "status": "existing_run_local_snapshot",
            "snapshot_file": str(station_snapshot_path.resolve()),
        }
    else:

        # ── 步骤 2/2：读取同日复用的原始 Excel 文件 ──
        station_path = require_local_weekly_file(
            run_dir, station_name, lambda path: validate_station_week_file(path, week_start))
        station_records = parse_station_daily(station_path)
        station_reuse = {
            "status": "existing_run_official_file",
            "source_file": str(station_path.resolve()),
        }
    return _MaterialResult(data=station_records, audit=station_reuse)


def _download_and_validate_station_range(
    range_start: date, range_end: date, destination: Path, *, login_state_path: Path,
    show_browser: bool, station_codes: list[str], station_names: list[str]) -> _StationDownloadResult:
    """下载一段四国控站原始 Excel 并校验内容；内容不符时删除错误文件并抛错交给重试流程。"""
    downloaded = download_text_report(
        state_path=login_state_path, output_path=destination,
        parent_labels=STATION_PARENT_LABELS, intermediate_labels=STATION_CHILD_LABELS,
        report_labels=STATION_REPORT_LABELS, start_date=range_start, end_date=range_end,
        verity_state="0", show_browser=show_browser, station_codes=station_codes,
        station_names=station_names, ns_type="2", select_daily=True)
    try:
        station_daily_data = validate_station_daily_range(downloaded, start_date=range_start, end_date=range_end)
    # 下载完成也可能是错表，校验失败时让重试流程重新获取报表。
    except Exception as error:
        downloaded.unlink(missing_ok=True)
        raise WeeklyChartError(
            "平台导出的四国控站文件内容与请求不一致，可能仍是默认日期或全省站点，已删除错误文件。"
        ) from error
    return _StationDownloadResult(file_path=downloaded, station_daily_data=station_daily_data)


# ── 在线四站：使用长期台账，只下载缺失的日期 ──
# [周图导航·在线四站] 长期台账和历史归档补齐本周原始 PM2.5；缺段下载回调交回原始 Excel 文件与已解析站日数据。
def _prepare_weekly_station_daily(
    *, cutoff: date, national_stations: list[dict[str, str]], raw_dir: Path,
    show_browser: bool, login_state_path: Path, week_start: date) -> _MaterialResult[_StationDaily]:
    """先查长期台账和历史归档，仍缺的日期再联网下载，凑齐本周四站日值并返回数据与数据来源记录。

    返回示例（下载补齐 2026-08-17 至 2026-08-23）：
        _MaterialResult(data={"部陶研所": {date(2026, 8, 17): 6.0, ...}, ...},
            audit={"status": "downloaded_missing_ranges", "ledger_file": ".../station_daily_ledger.json",
                   "snapshot_file": ".../原始数据/<本期快照 2026-08-17 至 2026-08-23>",
                   "missing_ranges": [["2026-08-17", "2026-08-23"]], ...})
    """
    progress(f"  3/5 下载景德镇四国控站上周日均原始数据（{week_start}至{cutoff}）……")

    # ── 步骤 1/2：定义缺段下载回调 ──
    def download_missing_station_range(
        range_start: date, range_end: date, destination: Path) -> _StationDownloadResult:
        """长期台账发现缺日时才执行，先选好四国控站，再把单段下载交给重试函数。"""
        # 仅当台账请求下载且还没有名单时才需重新选站。
        if not national_stations:
            raise WeeklyChartError("缺少全国国控站清单，无法自动选择景德镇四国控站。")
        station_codes, station_names = select_target_stations(national_stations)
        return _download_with_retry(
            f"景德镇四国控站官方日均原始数据（{range_start}至{range_end}）",
            lambda: _download_and_validate_station_range(
                range_start, range_end, destination, login_state_path=login_state_path,
                show_browser=show_browser, station_codes=station_codes, station_names=station_names))

    # ── 步骤 2/2：调用长期台账补缺函数 ──
    station_records, station_reuse = prepare_station_daily_from_ledger(
        ledger_path=STATION_DAILY_LEDGER_PATH, raw_dir=raw_dir,
        start_date=week_start, end_date=cutoff, downloader=download_missing_station_range,
        project_dir=PROJECT, export_excel=True, historical_roots=[OUTPUT_ROOT])
    return _MaterialResult(data=station_records, audit=station_reuse)


def build_station_week_payload(
    station_daily_rows: dict[str, dict[date, float | None]], week_start: date) -> tuple[
    list[dict[str, Any]], list[dict[str, str]]]:
    """构建七天的站点浓度和距平，区分缺测与缺记录。

    返回示例（固定样本 2026-08-17 当周齐全）：
        ([{"date": "2026-08-17", "values": {"部陶研所": 6.0, "老干部活动中心": 7.0,
           "青少年活动中心": 8.0, "兽医站": 7.0}}, ...], [])
    """
    validate_station_week_has_daily_pm25(station_daily_rows, week_start)
    station_days: list[dict[str, Any]] = []
    missing_records: list[dict[str, str]] = []
    for index in range(7):
        day = week_start + timedelta(days=index)
        values: dict[str, float | None] = {}
        for station in TARGET_STATIONS:
            value = station_daily_rows.get(station, {}).get(day)
            values[station] = value
            if value is None:
                missing_records.append({"station": station, "date": day.isoformat()})
        station_days.append({"date": day.isoformat(), "values": values})
    return station_days, missing_records


# ── [W07] 区县累计 ──
# 区县累计同比用到国控站和省控站。只选城市评价站会漏掉部分区县。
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
    # 按站点代码合并国控和省控名单，同一站不能重复计入查询条件。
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
    """用统计日期和口径构造区县同比表查询条件。"""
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
    """解析全省区县同比表，按纳入范围计算目标区县排名。"""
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
        # 赣江新区不纳入四县区口径。
        if not city or not county or county == "赣江新区":
            continue
        # 平台该表每行固定 29 列、合并表头三行，数据从表头下第二行开始：
        # 第 23～26 列（下标 22～25）是 PM2.5 基础值、对比值、增幅、目标值（目标值不参与本表）；
        # 第 27～29 列（下标 26～28）是优良天数比率基础值、对比值、增幅。列位来自平台固定导出，不从表头猜列。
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
    # 浓度越低、优良率越高名次越前；只在本市四县区之间重算名次。
    city_pm25_values = [float(item["pm25"]) for item in selected_rows]
    city_good_rate_values = [float(item["good_rate"]) for item in selected_rows]
    for item in selected_rows:
        item["pm25_city_rank"] = rank_eq(float(item["pm25"]), city_pm25_values)
        item["good_city_rank"] = rank_eq(float(item["good_rate"]), city_good_rate_values, ascending=False)
    return selected_rows


# ── 离线区县：按清单文件名读取本期或同日复用区县表并解析一次 ──
# [周图导航·离线区县] 沿用同日复用规则定位；解析选中文件，县区行、路径和来源交组装。
def _load_county_comparison(
    *, county_file_spec: _WeeklyRequiredFile, run_dir: Path) -> _ParsedOfficialReport[_CountyComparisonRows]:
    """离线读取区县累计同比表并解析县区行，保留最终文件与来源记录。"""
    progress(f"  4/5 核对“区县浓度及同比变化情况表(PM2.5保留一位小数)”"
             f"（十五五国控＋省控，原始实况，{county_file_spec.start_date}至{county_file_spec.end_date}）……")
    # 沿用同日复用规则与格式门槛定位文件；选中后按原解析函数读取一次。
    report_path = require_local_weekly_file(run_dir, county_file_spec.filename)
    return _ParsedOfficialReport(
        parsed_data=parse_county_comparison(report_path), source_file_path=report_path,
        audit={"status": "existing_run_official_file", "source_file": str(report_path.resolve())})


# ── 在线区县：按区间复用官方累计同比报表，缺失才下载 ──
# [周图导航·区县] 在线按清单规格取年初至截止日区县表；取到最终文件后解析一次，连同路径和来源交组装。
def _prepare_county_comparison(
    *, county_file_spec: _WeeklyRequiredFile, raw_dir: Path, show_browser: bool,
    login_state_path: Path) -> _ParsedOfficialReport[_CountyComparisonRows]:
    """取得年初至截止日的区县累计同比表，返回已解析县区行、最终文件与来源记录。"""
    county_start_date = county_file_spec.start_date
    county_end_date = county_file_spec.end_date
    progress(f"  4/5 下载“区县浓度及同比变化情况表(PM2.5保留一位小数)”"
             f"（十五五国控＋省控，原始实况，{county_start_date}至{county_end_date}）……")
    def download_county_comparison(destination: Path) -> Path:
        """缓存与历史归档都不可用、需要联网时才查县区站点并导出报表。"""
        county_stations = _download_with_retry(
            "全省区县站点清单",
            lambda: load_county_comparison_stations(
                state_path=login_state_path, output_dir=raw_dir, show_browser=show_browser))
        return _download_with_retry(
            "全省区县累计同比报表",
            lambda: download_text_report(
                state_path=login_state_path, output_path=destination,
                parent_labels=COUNTY_PARENT_LABELS, intermediate_labels=COUNTY_CHILD_LABELS,
                report_labels=COUNTY_REPORT_LABELS, start_date=county_start_date,
                end_date=county_end_date, verity_state="0", show_browser=show_browser,
                station_codes=[item["code"] for item in county_stations],
                station_names=[item["name"] for item in county_stations],
                ns_type="2", direct_report_path=COUNTY_COMPARISON_REPORT_PATH))
    try:
        report_path, audit = acquire_official_report(
            index_path=WEEKLY_OFFICIAL_CACHE_INDEX_PATH, cache_root=WEEKLY_LOCAL_CACHE_ROOT,
            category="weekly_county_cumulative_comparison",
            query=build_county_comparison_cache_query(county_start_date, county_end_date),
            destination=raw_dir / county_file_spec.filename, validator=parse_county_comparison,
            downloader=download_county_comparison, historical_roots=[OUTPUT_ROOT])
    except OfficialReportCacheError as exc:
        raise WeeklyChartError(str(exc)) from exc
    # 缓存校验后对最终文件解析一次：县区行、路径和来源一起交组装。
    return _ParsedOfficialReport(
        parsed_data=parse_county_comparison(report_path), source_file_path=report_path, audit=audit)


# ── [W08] 噪声达标率 ──
# 先检查各段报表能否读取，再核对计算全年达标率需要的天数。
# 推荐阅读顺序：解析导出表 → 合并与覆盖校验 → 达标率统计 → 噪声子进程下载 → 复用归档或在线下载。
# 两段噪声（审核/原始）的文件名通配规则只在 NOISE_SEGMENT_FILE_PATTERNS 定义一次，下载复制与归类共用。
def _find_noise_header_column_index(headers: list[str], options: tuple[str, ...]) -> int | None:
    """在噪声表头里按候选列名找到对应列的索引；找不到返回 None。"""
    for option in options:
        normalized_option = normalize_text(option)
        for index, header in enumerate(headers):
            if header == normalized_option:
                return index
    return None


def _serialize_noise_cell(value: Any) -> Any:
    """把噪声单元格里的日期或时间转成 ISO 文本，其他值原样返回。"""
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return value


def _parse_noise_station_type_code(value: Any) -> int | None:
    """把站点功能区文本或数字转成模板编码 4/5/6/7；无法识别返回 None。"""
    station_type_codes = {"1类功能区": 4, "2类功能区": 5, "3类功能区": 6, "4A类功能区": 7}
    try:
        code = int(float(value))
    except (TypeError, ValueError):
        code = station_type_codes.get(normalize_text(value))
    return code if code in {4, 5, 6, 7} else None


def parse_noise_query_rows(path: Path, source: str) -> list[dict[str, Any]]:
    """把两种噪声导出格式映射到模板 A 至 W 列。"""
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
    indexes = {name: _find_noise_header_column_index(headers, options) for name, options in aliases.items()}
    required = ("城市", "区县", "站点", "唯一编码", "站点类型", "时间", "Ln(dB)")
    missing = [name for name in required if indexes[name] is None]
    if missing:
        raise WeeklyChartError(
            f"噪声日均值文件缺少字段：{'、'.join(missing)}（{path.name}）"
        )
    result: list[dict[str, Any]] = []
    for raw in values[header_index + 1 :]:
        record = {
            name: _serialize_noise_cell(raw[index]) if index is not None and index < len(raw) else None
            for name, index in indexes.items()
        }
        site = str(record["站点"] or "").strip()
        if site not in JDZ_NOISE_SITES:
            continue
        day = parse_exported_date(record["时间"])
        if day is None:
            continue
        station_type = _parse_noise_station_type_code(record["站点类型"])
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
    """合并站日记录，重叠时采用原始段。"""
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
    """核对每天的站点覆盖，允许缺一站，超限时报错。"""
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
    """读取一份噪声原始 Excel 文件，检查指定起止日期内站点数据是否齐全。"""
    try:
        rows = parse_noise_query_rows(path, "缓存完整性检查")
        validate_noise_coverage(rows, start=start, end=end)
        return True
    except (OSError, WeeklyChartError):
        return False


# [周图导航·噪声达标率] 全年覆盖校验 → 按固定站点顺序逐站统计 → 区县求均值；缺测站日从该站分母剔除。
def calculate_noise_rates(
    rows: list[dict[str, Any]],
    *,
    cutoff: date,
) -> tuple[dict[str, float], dict[str, dict[str, Any]]]:
    """按站点核算有效样本和达标率，再汇总到区县；站点明细按固定业务顺序输出。

    示例（2026-08-23 截止的固定样本）：
        rates = {"珠山区": 80.85106382978724, "昌江区": 80.42553191489361,
                 "高新区": 99.14893617021276, "昌南新区": 88.51063829787233}
        checks["昌江区西郊街道"] = {"累计日历天数": 235, "记录天数": 235, "缺测天数": 0, "缺测日期": [],
            "计算分母天数": 235, "有效天数": 220, "无效值天数": 15, "不达标天数": 51,
            "按缺测剔除口径达标天数": 184, "达标率": 78.29787234042553}
    """
    sites = {
        "珠山区": ("珠山区新厂街道", "珠山区里村街道", "珠山区新村街道"),
        "昌江区": ("昌江区西郊街道", "昌江区新枫街道"),
        "高新区": ("昌江区高新区",),
        "昌南新区": ("景兴大道",),
    }
    thresholds = {4: 45.0, 5: 50.0, 6: 55.0, 7: 55.0}

    # ── 步骤 1/3：全年覆盖校验，确定各站缺测日期（单日缺 1 站容许并剔除，缺 2 站报错）──
    year_start = date(cutoff.year, 1, 1)
    missing_by_day = validate_noise_coverage(rows, start=year_start, end=cutoff)
    calendar_days = (cutoff - year_start).days + 1
    site_rates: dict[str, float] = {}
    checks: dict[str, dict[str, Any]] = {}

    # ── 步骤 2/3：按区县配置展开固定站点顺序（不用无序集合，键序不随 PYTHONHASHSEED 变化）──
    ordered_noise_sites = tuple(site for group in sites.values() for site in group)
    for site in ordered_noise_sites:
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
            day.isoformat() for day, missing_sites in missing_by_day.items() if site in missing_sites)
        calculation_days = calendar_days - len(missing_dates)
        if calculation_days <= 0:
            raise WeeklyChartError(f"噪声站点没有可计算日期：{site}。")
        compliant_day_count = calculation_days - exceedances
        site_rates[site] = compliant_day_count / calculation_days * 100
        checks[site] = {
            "累计日历天数": calendar_days, "记录天数": valid + invalid, "缺测天数": len(missing_dates),
            "缺测日期": missing_dates, "计算分母天数": calculation_days, "有效天数": valid,
            "无效值天数": invalid, "不达标天数": exceedances,
            "按缺测剔除口径达标天数": compliant_day_count, "达标率": site_rates[site],
        }

    # ── 步骤 3/3：区县达标率取下属站点均值，返回区县达标率与站点核对明细 ──
    district_rates = {
        district: fmean(site_rates[site] for site in members) for district, members in sites.items()
    }
    return district_rates, checks


# [周图导航·噪声分段] 审核段/原始段的文件名通配规则只在此处定义一次，下载复制与归类共用。
NOISE_SEGMENT_FILE_PATTERNS: tuple[tuple[str, str], ...] = (
    ("审核", "噪声日均值_审核_本年截至末两日前_*.xlsx"), ("原始", "噪声日均值_原始_本年末两日_*.xlsx"))


# [周图导航·噪声分段] 下载回收与补下载解析用同一函数区分审核段/原始段，不再各自手写子串判断。
def detect_noise_segment_kind(file_path: Path) -> str | None:
    """按噪声原始 Excel 文件名判断属于审核段还是原始段；都不匹配时返回 None。

    示例：detect_noise_segment_kind(Path("噪声日均值_原始_本年末两日_2026-08-22至2026-08-23.xlsx")) → "原始"
    """
    for segment_kind, pattern in NOISE_SEGMENT_FILE_PATTERNS:
        if file_path.match(pattern):
            return segment_kind
    return None


# [周图导航·噪声子进程] 先确认审核会话可用，再启动下载子进程（失败才写日志），最后按统一分段规则复制两段最新文件。
def run_noise_download(cutoff: date, run_dir: Path) -> tuple[list[Path], Path]:
    """检查审核会话后启动噪声下载子进程，成功时按统一分段规则收集报表路径，失败时写日志再报错。

    返回示例（2026-08-23 截止）：
        ([run_dir / "原始数据" / "噪声日均值_审核_本年截至末两日前_2026-01-01至2026-08-21.xlsx",
          run_dir / "原始数据" / "噪声日均值_原始_本年末两日_2026-08-22至2026-08-23.xlsx"], archive_dir)
    """
    environment = os.environ.copy()
    environment["PYTHONUTF8"] = "1"
    download_arguments = [
        sys.executable, str(NOISE_DOWNLOADER), "--report-date", (cutoff + timedelta(days=1)).isoformat(),
        "--only", "weekly-compliance", "--weekly-cutoff", cutoff.isoformat()]

    # ── 步骤 1/2：确认噪声平台审核会话；失效时在当前窗口按需登录，失败即中止不下载 ──
    # 噪声登录按需进行：凭证可用时复用，需要验证码或账号时在当前窗口完成登录，不跳转其他界面。
    progress("      正在检查噪声平台会话；失效时将在当前窗口按需登录……")
    logged_in = subprocess.run(
        [sys.executable, str(NOISE_MENU), "--ensure-audit-session"], cwd=PROJECT, env=environment, check=False)
    if logged_in.returncode != 0:
        raise WeeklyChartError("噪声平台按需登录未完成，无法继续下载。")
    progress("      噪声平台会话可用，继续下载第5项……")

    # ── 步骤 2/2：启动下载子进程；只有失败才写日志，成功后按统一分段规则从归档复制两段最新文件 ──
    completed = subprocess.run(
        download_arguments, cwd=PROJECT, env=environment, text=True, encoding="utf-8", capture_output=True, check=False)
    if completed.returncode != 0:
        (run_dir / "噪声下载日志.txt").write_text(completed.stdout + "\n" + completed.stderr, encoding="utf-8")
        raise WeeklyChartError("噪声周表达标率数据下载失败，请查看“噪声下载日志.txt”。")
    # 进程退出成功后还要从输出定位归档，缺少目录标记便无法复制报表。
    matched = re.search(r"ARCHIVE=(.+)", completed.stdout)
    if not matched:
        raise WeeklyChartError("噪声下载程序没有返回归档目录。")
    archive = Path(matched.group(1).strip())
    destinations: list[Path] = []
    destination_dir = run_dir / "原始数据"
    destination_dir.mkdir(parents=True, exist_ok=True)
    for segment_kind, pattern in NOISE_SEGMENT_FILE_PATTERNS:
        matched_files = sorted(archive.glob(pattern), key=lambda item: item.stat().st_mtime, reverse=True)
        if not matched_files:
            # 一月上旬可能没有“本年截至末两日前”段；原始段必选，缺了直接报错。
            if segment_kind == "审核":
                continue
            raise WeeklyChartError(f"噪声归档中没有找到：{pattern}")
        destination = destination_dir / matched_files[0].name
        shutil.copy2(matched_files[0], destination)
        destinations.append(destination)
    return destinations, archive


# ── 周表噪声：复用本期或同日旧档，并直接交回通过校验的记录 ──
# [周图导航·复用噪声] 按共享分段表读取本期或同日已有的噪声原始 Excel 文件；缺段登记文件名，交在线补下载或离线报错。
def _reuse_weekly_noise(
    cutoff: date, run_dir: Path,
) -> tuple[list[dict[str, Any]], list[str]]:
    """读取本期或同日已有的噪声原始 Excel 文件（合格就直接复用，缺少或不合格的记入缺失列表），返回合并记录与缺失文件名。

    示例（2026-08-23 截止，两段齐全）：records 为 1645 条
        {"站点": "昌江区新枫街道", "时间": "2026-01-01", "站点类型": 5, "Ln(dB)": 43.0, ...}
        missing_filename_list 为 []；缺段时列出对应的 "噪声日均值_...xlsx" 文件名。
    """
    # ── 步骤 1/3：分开收集审核段与原始段记录，并登记没有可用文件的段名 ──
    reviewed_record_list: list[dict[str, Any]] = []
    raw_record_list: list[dict[str, Any]] = []
    missing_filename_list: list[str] = []

    # ── 步骤 2/3：按共享分段表逐段调用同日复用；回调内校验该段日期覆盖 ──
    for kind, filename, start, end in build_weekly_noise_report_segments(cutoff):
        def read_segment(path: Path) -> list[dict[str, Any]]:
            """读取一份噪声原始 Excel 文件，检查起止日期内站点是否齐全，合格就返回记录列表。"""
            rows = parse_noise_query_rows(path, WEEKLY_NOISE_SOURCES[kind])
            validate_noise_coverage(rows, start=start, end=end)
            return rows
        selected = _find_or_reuse_same_day_file(run_dir, filename, read_segment)
        if selected is None:
            # 记录本次确实没有通过校验的段，继续检查另一段。
            missing_filename_list.append(filename)
            continue
        _, segment_records = selected
        if kind == "审核":
            reviewed_record_list = segment_records
        else:
            raw_record_list = segment_records

    # ── 步骤 3/3：按原始段覆盖审核段的规则合并，返回记录与缺失段名 ──
    return merge_noise_records(reviewed_record_list, raw_record_list), missing_filename_list


# ── 噪声：在线补缺，离线只接受可用的归档材料 ──
# [周图导航·在线噪声] 优先复用本期或同日材料；缺段才启动下载，并按 detect_noise_segment_kind() 归类合并。
def _prepare_weekly_noise(cutoff: date, run_dir: Path) -> _NoiseResult:
    """先试本期或同日材料，缺段时启动噪声下载并按分段识别解析合并。

    示例（2026-08-23 截止）：返回 _NoiseResult(records=[1645 条噪声日均记录], source_archive=run_dir / "原始数据")
    """
    progress("  5/5 下载噪声周表达标率三段日均值数据……")

    # ── 步骤 1/2：先复用本期或同日已校验的噪声段 ──
    noise_records, missing_filename_list = _reuse_weekly_noise(cutoff, run_dir)
    noise_archive = run_dir / "原始数据"

    # ── 步骤 2/2：仍有缺段才进入补下载，按检测到的分段类型解析并合并 ──
    if missing_filename_list:
        # 保持原有补下载及归档命名规则，下载后的表各读取一次。
        noise_paths, noise_archive = _download_with_retry(
            "噪声周表达标率数据", lambda: run_noise_download(cutoff, run_dir))
        reviewed_record_list: list[dict[str, Any]] = []
        raw_record_list: list[dict[str, Any]] = []
        # 按统一分段函数识别每份下载文件，再按原规则合并（原始段覆盖审核段）。
        for noise_path in noise_paths:
            segment_kind = detect_noise_segment_kind(noise_path)
            if segment_kind == "审核":
                reviewed_record_list.extend(parse_noise_query_rows(noise_path, WEEKLY_NOISE_SOURCES["审核"]))
            elif segment_kind == "原始":
                raw_record_list.extend(parse_noise_query_rows(noise_path, WEEKLY_NOISE_SOURCES["原始"]))
            # 两类之外的文件不属于本周噪声材料，沿用原逻辑忽略。
        noise_records = merge_noise_records(reviewed_record_list, raw_record_list)
    return _NoiseResult(records=noise_records, source_archive=noise_archive)


# [周图导航·离线噪声] 复用本期或同日噪声材料；缺段直接报错并列出文件名，不下载。
def _load_weekly_noise(cutoff: date, run_dir: Path) -> _NoiseResult:
    """查找已有噪声表，缺段时报错并列出文件名，不联网。

    示例（2026-08-23 截止，两段齐全）：返回 _NoiseResult(records=[1645 条噪声日均记录], source_archive=run_dir / "原始数据")
    缺段时抛 WeeklyChartError，消息列出缺失的 "噪声日均值_...xlsx" 文件名。
    """
    progress("  5/5 核对噪声周表达标率三段日均值数据……")

    # ── 步骤 1/2：先复用本期或同日已校验的噪声段 ──
    noise_records, missing_filename_list = _reuse_weekly_noise(cutoff, run_dir)

    # ── 步骤 2/2：缺段直接报错列出文件名，齐则交回记录与本期原始数据目录 ──
    if missing_filename_list:
        # 文件头正常但内容无效的材料，也在本次检查时列为缺项。
        raise WeeklyChartError(
            "手动补数目录缺少文件或文件内日期/站点不完整："
            + "、".join(missing_filename_list) + "。请查看“原始数据\\手动补数说明.txt”。")
    return _NoiseResult(records=noise_records, source_archive=run_dir / "原始数据")


# ── [W09] 准备五类材料并计算周图指标 ──
# 从 prepare_weekly_materials() 或 load_weekly_materials() 取得五类材料，再由 _assemble_weekly_payload() 汇总为周图数据。
def build_weekly_sample_payload(report_date: date) -> dict[str, Any]:
    """构造周图示例字典供离线检查模板。"""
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
    # 站点序列与城市样例使用同一周的日期，供模板对齐每日数据。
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


# [周图导航·组装] 仅由 main() 在正式入口唯一位置调用；五类材料均已在阶段一读取，这里只做统计与 JSON 字段映射。
def _assemble_weekly_payload(
    *,
    dates: _WeeklyDates,
    city: _MaterialResult[_CityDaily],
    prior_month: _ParsedOfficialReport[_CityDaily],
    stations: _MaterialResult[_StationDaily],
    county: _ParsedOfficialReport[_CountyComparisonRows],
    noise: _NoiseResult,
) -> dict[str, Any]:
    """按本周日期计算各项指标，把结果和数据来源一起放入返回的字典。

    结果字典中 report_date 是汇报日。核对本周某一天的数值时，要按周起止日期找相应记录。
    """
    cutoff = dates.cutoff
    calendar_reviewed = dates.calendar_reviewed
    calendar_raw = dates.calendar_raw
    prior_cutoff = dates.prior_cutoff

    # ── 步骤 1/2：直接用已读出的五类材料计算指标 ──
    prior_month_city_daily_data = prior_month.parsed_data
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
    # 用合并后的噪声记录核算达标率，缺测详情单独交给复核清单。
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
    county_rows = county.parsed_data

    # ── 步骤 2/2：按下游使用的 JSON 字段名组装返回字典，材料结果结构不直接序列化 ──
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
                prior_month_city_daily_data,
                year=prior_cutoff.year,
                month=prior_cutoff.month,
                pollutant="pm25",
            ),
            "prior_o3": extract_calendar_pollutant_values(
                prior_month_city_daily_data,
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
        "county_source": str(county.source_file_path),
        "county_official_cache": county.audit,
        "county_rows": county_rows,
        "sample": False,
    }


# [W09.01] 取证完成后返回材料，统计由入口统一调用
# ── 在线准备：取得五类材料和来源记录，连同日期交给入口 ──
# [周图导航·在线] 0/5 构造共享材料清单 → 1/5～5/5 在线取证（上年同月与区县在阶段一解析交接），装入 WeeklyMaterials 交回 main()。
def prepare_weekly_materials(
    report_date: date,
    run_dir_path: Path,
    login_state_path: Path,
    show_browser: bool,
) -> WeeklyMaterials:
    """按周日期取得五类材料，连同日期交给入口。

    五类材料分别是本年城市日值、上年同月报表、四站日均、区县累计同比和噪声达标率。返回的 WeeklyMaterials 还保存这次计算使用的日期。
    """
    # ── 0/5 计算本期日期窗口，构造共享材料清单并准备“原始数据”目录 ──
    dates_data = _calculate_weekly_material_dates(report_date)
    raw_dir_path = run_dir_path / "原始数据"
    raw_dir_path.mkdir(parents=True, exist_ok=True)
    required_file_by_material_type = {spec.material_type: spec for spec in _build_required_file_list(dates_data)}

    # ── 1/5 本年城市日均（登录状态由入口传入；同时带出四国控站名单，供第 3 步使用）──
    city_daily_data, national_station_list = _prepare_current_city_daily(
        calendar_raw=dates_data.calendar_raw, calendar_reviewed=dates_data.calendar_reviewed,
        calendar_start=dates_data.calendar_start, cutoff=dates_data.cutoff,
        raw_dir=raw_dir_path, show_browser=show_browser, login_state_path=login_state_path)

    # ── 2/5 上年同月城市日均审核表（文件名与整月区间取自共享清单，阶段一解析交接）──
    prior_month_data = _prepare_prior_city_month(
        prior_month_file_spec=required_file_by_material_type["prior_year_same_month_city_reviewed"],
        raw_dir=raw_dir_path, show_browser=show_browser, login_state_path=login_state_path)

    # ── 3/5 四国控站上周日均 ──
    station_daily_data = _prepare_weekly_station_daily(
        cutoff=dates_data.cutoff, national_stations=national_station_list, raw_dir=raw_dir_path,
        show_browser=show_browser, login_state_path=login_state_path, week_start=dates_data.week_start)

    # ── 4/5 全省区县累计同比表（文件名与统计起止日取自共享清单，阶段一解析交接）──
    county_data = _prepare_county_comparison(
        county_file_spec=required_file_by_material_type["county_cumulative_yoy"],
        raw_dir=raw_dir_path, show_browser=show_browser, login_state_path=login_state_path)

    # ── 5/5 按截止日读取所需噪声段 ──
    noise_data = _prepare_weekly_noise(dates_data.cutoff, run_dir_path)

    # ── 把日期和五类材料放入 WeeklyMaterials，交给 main() 安排统计 ──
    return WeeklyMaterials(
        dates_data=dates_data,
        city_daily_data=city_daily_data,
        prior_month_data=prior_month_data,
        station_daily_data=station_daily_data,
        county_data=county_data,
        noise_data=noise_data,
    )


# [W09.02] 读取已有材料后交给入口统一组装
# ── 离线生成：顺序读取本期归档与同日可复用材料，连同日期交给入口 ──
# [周图导航·离线] 0/5 构造共享材料清单 → 1/5～5/5 读取本地材料（2/5、4/5 读取即解析，不访问平台、不更新台账），装入 WeeklyMaterials 交回 main()。
def load_weekly_materials(report_date: date, run_dir_path: Path) -> WeeklyMaterials:
    """从本期和同日文件取得五类材料，连同日期交给入口。

    report_date 指定汇报日，run_dir_path 指向要重做的那一期归档。读取成功后返回 WeeklyMaterials，后面的计算与在线模式共用。
    """
    # ── 0/5 计算日期窗口并构造本期材料清单，确保“原始数据”目录存在（不访问平台，不更新长期台账）──
    dates_data = _calculate_weekly_material_dates(report_date)
    cutoff = dates_data.cutoff
    required_file_by_material_type = {spec.material_type: spec for spec in _build_required_file_list(dates_data)}
    (run_dir_path / "原始数据").mkdir(parents=True, exist_ok=True)

    # ── 1/5 读取本年城市日均 ──
    city_daily_data = _load_current_city_daily(
        dates_data=dates_data, required_file_by_material_type=required_file_by_material_type,
        run_dir=run_dir_path)
    # 保留旧档中的站点清单作为本期材料来源记录，离线不再读取或传递站点列表。
    _find_or_reuse_same_day_file(run_dir_path, "national_stations.json")

    # ── 2/5 按清单读取并解析上年同月城市日均审核表 ──
    prior_month_file_spec = required_file_by_material_type["prior_year_same_month_city_reviewed"]
    prior_month_data = _load_prior_city_month(prior_month_file_spec=prior_month_file_spec, run_dir=run_dir_path)

    # ── 3/5 读取四国控站上周日均 ──
    station_daily_data = _load_weekly_station_daily(
        station_file_spec=required_file_by_material_type["last_week_four_stations_daily"],
        run_dir=run_dir_path)

    # ── 4/5 按清单读取并解析全省区县累计同比表 ──
    county_file_spec = required_file_by_material_type["county_cumulative_yoy"]
    county_data = _load_county_comparison(county_file_spec=county_file_spec, run_dir=run_dir_path)

    # ── 5/5 按截止日读取所需噪声段 ──
    noise_data = _load_weekly_noise(cutoff, run_dir_path)

    # ── 把日期和五类材料放入 WeeklyMaterials，交给 main() 安排统计 ──
    return WeeklyMaterials(
        dates_data=dates_data,
        city_daily_data=city_daily_data,
        prior_month_data=prior_month_data,
        station_daily_data=station_daily_data,
        county_data=county_data,
        noise_data=noise_data,
    )


# ── [W10] 材料检查 ──
# 仅下载任务会检查材料是否齐全，便于定位后续离线出图还缺哪份文件。
# [W10.01] 只读检查本期材料
# [周图导航·检查] 读取本期磁盘材料并按共享清单逐项核验；检查独立读盘解析，不复用取材交接结果，不向同日目录借文件，坏城市快照不回退 Excel。
def check_weekly_materials(report_date: date, run_dir: Path) -> list[tuple[str, bool, Path]]:
    """只读核验本期「原始数据」目录下的全部必备材料（不联网、不向同日目录借文件）。

    返回示例（每项三元组依次为：展示标题 / 是否合格 / 检查文件路径）：
        [("城市日均原始", True,  Path(".../原始数据/city_daily_...xls")),
         ("区县累计同比", False, Path(".../原始数据/区县累计同比_...xls"))]
    """
    # ── 1/3 日期及清单：统一日期推导一次，得到规定报表清单和本周起日 ──
    dates_data = _calculate_weekly_material_dates(report_date)
    week_start = dates_data.week_start
    cutoff = dates_data.cutoff
    required_file_list = _build_required_file_list(dates_data)
    raw_dir_path = run_dir / "原始数据"

    # ── 2/3 本期城市快照：读取一次，选中坏快照时记录错误并禁止回退 Excel ──
    station_snapshot_path = raw_dir_path / build_station_daily_snapshot_filename(week_start, cutoff)
    city_snapshot_status: tuple[Path, str | None] | None = None
    try:
        city_snapshot_read_result = _read_local_city_snapshot(
            raw_dir_path, reviewed_period=dates_data.calendar_reviewed,
            raw_period=dates_data.calendar_raw, week_start=week_start,
        )
        if city_snapshot_read_result is not None:
            snapshot_path, _, _ = city_snapshot_read_result
            city_snapshot_status = snapshot_path, None
    except _CitySnapshotError as error:
        # 记录所选快照的错误，并继续检查其他材料；城市项不能再试 Excel。
        city_snapshot_status = error.path, str(error)
    material_checks: list[tuple[str, bool, Path]] = []

    # ── 3/3 逐项核验：城市两段共用快照结果，四站坏快照继续下一项，其余只查本期文件 ──
    for file_spec in required_file_list:
        if (file_spec.material_type in {"current_city_daily_reviewed", "current_city_daily_raw"}
                and city_snapshot_status is not None):
            path, error = city_snapshot_status
            label = f"{file_spec.check_status_title}（{error}）" if error is not None else file_spec.check_status_title
            material_checks.append((label, error is None, path))
            continue
        if file_spec.material_type == "last_week_four_stations_daily":
            try:
                station_daily_pm25 = read_station_daily_run_snapshot(
                    station_snapshot_path, start_date=week_start, end_date=cutoff
                )
            except WeeklyChartError as error:
                # 记录坏四站快照，继续检查区县和噪声材料。
                failed_label = f"{file_spec.check_status_title}（{error}）"
                material_checks.append((failed_label, False, station_snapshot_path))
                continue
            if station_daily_pm25 is not None:
                material_checks.append((file_spec.check_status_title, True, station_snapshot_path))
                continue
        # 快照缺失或该类材料没有快照时，只核对本期文件，不向同日目录借用。
        file_path = raw_dir_path / file_spec.filename
        material_checks.append((
            file_spec.check_status_title, _validate_weekly_material_file(file_spec, file_path, week_start), file_path))
    return material_checks


def _validate_weekly_material_file(file_spec: _WeeklyRequiredFile, file_path: Path, week_start: date) -> bool:
    """按材料类型校验本期磁盘上的单份文件是否合格；未知类型或校验出错都算不合格。"""
    if not _has_valid_download_file_format(file_path):
        return False
    try:
        material_type = file_spec.material_type
        if material_type == "current_city_daily_raw":
            calculate_city_daily_ranks_and_weekly_means(parse_city_daily([file_path]), week_start)
        elif material_type in {"current_city_daily_reviewed", "prior_year_same_month_city_reviewed"}:
            daily = parse_city_daily([file_path])
            if not daily.get(TARGET_CITY):
                return False
        elif material_type == "last_week_four_stations_daily":
            validate_station_week_file(file_path, week_start)
        elif material_type == "county_cumulative_yoy":
            parse_county_comparison(file_path)
        elif material_type in {"current_year_noise_reviewed", "last_two_days_noise_raw"}:
            return noise_file_has_coverage(file_path, file_spec.start_date, file_spec.end_date)
        else:
            return False
        return True
    except Exception:
        return False


# [周图导航·检查报告] 调用 check_weekly_materials()，先收全状态再汇总，屏幕打印检查结果并返回是否全部通过（不写文件）。
def check_and_write_weekly_material_status(report_date: date, run_dir: Path) -> bool:
    """在屏幕上打印材料检查结果，非空且全部通过才返回真；检查结果只打印，不写磁盘文件。"""
    # 先收全全部状态再汇总：非空且整体通过才算完成，不用中途结果。
    statuses = check_weekly_materials(report_date, run_dir)
    complete = bool(statuses) and all(valid for _, valid, _ in statuses)
    lines = ["每周七图数据准备情况：", ""]
    lines.extend(f"[{'√' if valid else '×'}] {label}" for label, valid, _ in statuses)
    lines.append("")
    if complete:
        lines.append("数据准备完成。")
    else:
        missing = "、".join(label for label, valid, _ in statuses if not valid)
        lines.append(f"数据准备未完成。缺少或无效：{missing or '未知材料'}。")
        lines.append("本次成功文件已保留，下次只补缺失项。")
    # 只打印屏幕，不再写准备情况文件；空列表按“未知材料”汇总。
    progress("\n" + "\n".join(lines), flush=True)
    return complete


# ── [W11] 出图与入口 ──
# 从 main() 确认运行模式，再追踪结果保存到哪一期目录以及何时调用出图程序。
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


# [周图导航·生成图表] 主更新器读取 JSON，Python 再读取它生成的日历图参数。
def generate_weekly_outputs(run_dir: Path, payload_path: Path) -> None:
    """运行工作簿更新器，按空气图开关决定是否另调 WPS 导出日历图。"""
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
    # 主更新器已成功。跳过空气图时无需读取日历参数，也不再启动 WPS。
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


def check_output_templates_ready() -> None:
    """需要出图时，检查模板与更新器脚本是否齐全。"""
    for required in (AIR_TEMPLATE, NOISE_TEMPLATE, MASTER_TEMPLATE, UPDATER, WPS_RANGE_EXPORTER):
        if not required.is_file():
            raise WeeklyChartError(f"缺少模板或更新器：{required}")


def save_weekly_payload(payload: dict[str, Any], run_dir_path: Path, report_date: date) -> Path:
    """补齐模板与输出路径，写出每周图表数据台账.json 并返回路径。"""
    payload.update({
        "run_dir": str(run_dir_path),
        "air_template": str(AIR_TEMPLATE),
        "noise_template": str(NOISE_TEMPLATE),
        "master_template": str(MASTER_TEMPLATE),
        "air_output": str(run_dir_path / f"空气质量每周图表模板_{report_date}.xlsx"),
        "master_output": str(run_dir_path / f"周图日历模板_{report_date}.xlsx"),
        "noise_output": str(run_dir_path / f"噪声每周图表模板_{report_date}.xlsx"),
    })
    payload_path = run_dir_path / "每周图表数据台账.json"
    payload_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return payload_path


def write_weekly_checklist(payload: dict[str, Any], run_dir_path: Path, report_date: date) -> None:
    """把本次复核清单写入归档目录，文案与既有格式保持一致。"""
    raw_files = sorted((run_dir_path / "原始数据").glob("*"))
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
    (run_dir_path / "下载与图表复核清单.txt").write_text("\n".join(checklist) + "\n", encoding="utf-8")


def mark_download_preparation_complete(run_dir_path: Path) -> None:
    """写入「数据准备完成.txt」，并清除本目录残留的失败标记。"""
    completion_text = "每周七图所需数据已经准备完成；未更新Excel，也未导出图片。\n"
    (run_dir_path / "数据准备完成.txt").write_text(completion_text, encoding="utf-8")
    (run_dir_path / "生成失败.txt").unlink(missing_ok=True)


# [周图导航·入口] 脚本直接运行时由 __main__ 调用；步骤 1～6 依次为参数与目录、仅下载短路径、模板与取材组装、写台账与清单、出图收尾、异常处理。读菜单请先搜索「周图导航·菜单」。
def main(argv: Sequence[str] | None = None) -> int:
    """选择样例、离线或在线输入，按仅下载或出图输出结果并返回退出码。"""
    # ── 步骤 1/6：解析命令行参数 → 确定本次工作目录 run_dir → 写出人工输入指引 ──
    global QUIET_OUTPUT
    options = parse_args(argv)
    QUIET_OUTPUT = options.quiet
    report_date = options.report_date or datetime.now(SHANGHAI).date()
    is_online = options.existing_run_dir is None
    if is_online:
        run_dir = new_run_directory(options.output_root, report_date)
    else:
        run_dir = resolve_existing_run_dir(options.existing_run_dir)
    write_weekly_manual_input_guide(run_dir, report_date)
    # 本次是否已打印过材料检查结果；仅下载失败时只在没打印过的情况下补打一次。
    status_report_printed = False
    try:

        # ── 步骤 2/6：仅下载走独立短路径 → 取材并检查材料 → 写完成标记 → 返回 0 ──
        # 跳过统计组装、台账 JSON 与复核清单；样例模式既不取材也不检查。
        if options.download_only:
            if not options.sample:
                if is_online:
                    login_state_path = options.state.expanduser().resolve()
                    prepare_weekly_materials(report_date, run_dir, login_state_path, options.show_browser)
                else:
                    load_weekly_materials(report_date, run_dir)
                complete = check_and_write_weekly_material_status(report_date, run_dir)
                status_report_printed = True  # 无论是否通过，检查结果都已完整打印
                if not complete:
                    raise WeeklyChartError("每周七图数据材料检查未通过。")
            mark_download_preparation_complete(run_dir)
            progress("\n每周七图数据准备完成：")
            progress(str(run_dir))
            return 0

        # ── 步骤 3/6：出图模式先检查模板 → 取得周图统计字典 payload ──
        check_output_templates_ready()
        if options.sample:
            payload = build_weekly_sample_payload(report_date)
        else:
            if is_online:
                # 在线主路：登录状态取命令行指定的默认位置。
                login_state_path = options.state.expanduser().resolve()
                materials_data = prepare_weekly_materials(report_date, run_dir, login_state_path, options.show_browser)
            else:
                # 离线路径：不接触登录状态，只读指定归档及原有同日复用文件。
                materials_data = load_weekly_materials(report_date, run_dir)
            # 唯一组装点：五类材料在这里算成周图统计。
            payload = _assemble_weekly_payload(
                dates=materials_data.dates_data, city=materials_data.city_daily_data,
                prior_month=materials_data.prior_month_data, stations=materials_data.station_daily_data,
                county=materials_data.county_data, noise=materials_data.noise_data)

        # ── 步骤 4/6：写出「每周图表数据台账.json」与「下载与图表复核清单.txt」──
        payload_path = save_weekly_payload(payload, run_dir, report_date)
        write_weekly_checklist(payload, run_dir, report_date)

        # ── 步骤 5/6：更新 Excel 并导出图片 → 清掉残留失败标记 → 打开结果目录 → 返回 0 ──
        generate_weekly_outputs(run_dir, payload_path)
        (run_dir / "生成失败.txt").unlink(missing_ok=True)  # 成功后顺手清掉上次可能残留的失败标记
        progress("\n每周7图生成完成：")
        progress(str(run_dir))
        open_output_directory(run_dir)
        return 0

    # ── 步骤 6/6：异常处理（预期业务错误不打堆栈；意外错误打印 traceback；统一写「生成失败.txt」并返回 3）──
    except (WeeklyChartError, DailyChartError, CityDailyLedgerError, TimeoutError) as error:
        error_detail = f"{type(error).__name__}: {error}"
        error_summary = str(error)
    except Exception as error:
        traceback.print_exc()
        error_detail = traceback.format_exc()
        error_summary = str(error)
    # 仅下载失败：还没打印过检查结果就补打一次，然后统一写「生成失败.txt」并附加补缺提示。
    if options.download_only:
        if not options.sample and not status_report_printed:
            try:
                check_and_write_weekly_material_status(report_date, run_dir)
            except Exception as status_error:
                print(f"数据材料状态检查失败：{status_error}", file=sys.stderr)
        (run_dir / "生成失败.txt").write_text(
            f"{error_detail}\n本次成功文件已保留，下次只补缺失项。\n", encoding="utf-8")
        print(f"数据准备失败：{error_summary}", file=sys.stderr)
        print("本次成功文件已保留，下次只补缺失项。", file=sys.stderr)
        print(f"诊断目录：{run_dir}", file=sys.stderr)
        return 3
    (run_dir / "生成失败.txt").write_text(error_detail, encoding="utf-8")
    print(f"生成失败：{error_summary}", file=sys.stderr)
    print(f"诊断目录：{run_dir}", file=sys.stderr)
    return 3


__all__ = ["main", "parse_args", "WeeklyMaterials", "WeeklyChartError"]

if __name__ == "__main__":
    raise SystemExit(main())
