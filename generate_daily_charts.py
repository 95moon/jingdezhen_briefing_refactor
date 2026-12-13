# 导读：每日五图主模块，负责数据准备、四站小时质控、生成出图 JSON 并驱动模板更新与截图导出。
"""下载空气质量数据并生成每日 Excel 图表台账。

正式数据范围：
1. 城市日均值台账：本月使用原始（实况）；每月1—9日上月也使用原始，
   每月10日起上月及更早使用审核（实况），合并后计算累计指标；
2. 上年同期剔沙审核报表（新标准）：提供上年同期 PM2.5 和优良率；
3. 站点监测数据查询：景德镇四个十五五国控站，小时值，
   统计日 01:00 至次日 07:00，共 31 小时；
4. 出图前质控：全省十五五国控站统计日 01:00 至次日 00:00 小时值，
   独立复算城市PM2.5日值并与城市日均直下载值交叉核对。

Excel 文件默认由 chart_runtime/update_original_template.mjs 更新模板，也支持通过桌面版 Microsoft Excel 原生更新。
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import subprocess
import sys
import time as time_module
import traceback
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal, ROUND_HALF_EVEN, ROUND_HALF_UP
from pathlib import Path
from statistics import fmean, median
from typing import Any, Iterable, Sequence

import xlrd
from PIL import Image
from playwright.sync_api import Frame, Page, TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright

from platform_access_lock import AIR_PLATFORM, platform_locked
from pollutant_source_policy import (
    PREVIOUS_MONTH_RAW_THROUGH_DAY,
    split_reviewed_and_raw_periods,
)
from city_daily_ledger import (
    apply_excel_manual_overrides,
    CityDailyLedgerError,
    export_excel_view as export_city_daily_ledger_excel,
    import_excel_manual_overrides,
    load_ledger,
    materialize as materialize_city_daily_ledger,
    merge_source as merge_city_daily_source,
    missing_dates as missing_city_daily_dates,
    monthly_review_refresh_required,
    record_completed_monthly_review,
    save_ledger,
)

from generate_briefing import (
    CITY_NAMES,
    DAILY_URL,
    EXPECTED_NATIONAL_STATION_COUNT,
    ROOT_URL,
    SELECTOR_URL,
    BriefingError,
    download_city_daily_data,
    parse_exported_date,
    parse_number,
)
from output_directory import open_output_directory
from daily_official_validators import (
    DailyOfficialValidationError,
    validate_dust_reference_export,
    validate_province_hourly_qc_export,
)
from daily_ledger_only import (
    DailyLedgerOnlyError,
    dust_reference_query,
    load_ledger_only_materials,
)
from data_paths import (
    CITY_DAILY_LEDGER_PATH,
    CITY_DAILY_MANUAL_OVERRIDES_PATH,
    DAILY_LOCAL_CACHE_ROOT,
    DAILY_OFFICIAL_CACHE_INDEX_PATH,
    FOUR_STATION_HOURLY_LEDGER_PATH,
)
from official_report_cache import OfficialReportCacheError, acquire_official_report
from station_hourly_ledger import (
    StationHourlyLedgerError,
    acquire_four_station_hourly_window,
    build_hourly_payload_from_ledger,
    export_station_hourly_manual_workbook,
    import_excel_manual_quality_actions,
    load_hourly_ledger,
)


PROJECT = Path(__file__).resolve().parent
STATE_PATH = PROJECT / "private" / "storage_state.json"
OUTPUT_ROOT = PROJECT / "每日图表归档"
DOWNLOAD_DIRECTORY_NAME = "下载数据"
CHART_RUNTIME = PROJECT / "chart_runtime"
BUILDER = CHART_RUNTIME / "update_original_template.mjs"
NATIVE_EXCEL_UPDATER = CHART_RUNTIME / "update_excel_native.ps1"
TEMPLATE_PATH = PROJECT / "templates" / "空气质量模板-hbk.xlsx"
SAMPLE_PAYLOAD = CHART_RUNTIME / "sample_payload.json"
ERROR_LOG = PROJECT / "private" / "last_daily_chart_error.txt"
DAILY_QC_CORRECTIONS_PATH = PROJECT / "每日图表人工质控修正.json"
DAILY_MANUAL_IMPORT_ROOT = PROJECT / "手工导入" / "每日五图"
SHANGHAI = timezone(timedelta(hours=8))

CITY_SET = set(CITY_NAMES.values())
ALL_AREAS = CITY_SET | {"江西省"}
TARGET_STATIONS = ("部陶研所", "老干部活动中心", "青少年活动中心", "兽医站")
POLLUTANTS = ("PM2.5", "PM10", "SO2", "NO2", "CO", "O3")

# 城市日值异常只作为“出图前拦截”，不自动改写平台数据。统计异常并不等于
# 监测无效；只有核对到站点小时原始记录、平台标记或运维记录后，才能剔除。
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

# 每日城市日值与全省国控站小时值的交叉质控。小时异常只产生复核提示和证据，
# 不阻断出图，不在程序内删除或改写任何城市日值。
STATION_HOURLY_QC_MIN_VALID_HOURS = 20
STATION_HOURLY_QC_DAILY_TOLERANCE = 1.0
STATION_HOURLY_QC_SPIKE_MINIMUM = 150.0
STATION_HOURLY_QC_SPIKE_JUMP = 100.0
STATION_HOURLY_QC_SPIKE_RATIO = 4.0
STATION_HOURLY_QC_EXTREME_VALUE = 1000.0

DUST_PARENT_LABELS = ("剔除沙尘浓度报表", "剔除沙尘报表")
DUST_CHILD_LABELS = ("剔除沙尘浓度报表",)
DUST_REPORT_LABELS = (
    "全省各设区市浓度及同比变化情况(剔除沙尘保留1位小数)",
    "全省各设区市浓度及同比变化情况（剔除沙尘保留1位小数）",
)
PRIOR_DUST_NS_TYPE = "2"
HOURLY_PARENT_LABELS = ("数据查询",)
HOURLY_CHILD_LABELS = ("站点",)
HOURLY_REPORT_LABELS = ("站点监测数据查询",)


class DailyChartError(RuntimeError):
    """可直接展示给非开发使用者的错误。"""


def previous_year_date(value: date) -> date:
    """映射到上年同日；闰年2月29日按上年2月28日处理。"""
    try:
        return value.replace(year=value.year - 1)
    except ValueError:
        return value.replace(year=value.year - 1, month=2, day=28)


def current_year_daily_periods(
    target_date: date,
    *,
    policy_date: date | None = None,
) -> tuple[date | None, date]:
    """计算本年城市日均审核段的截止日和原始段的起始日。

    本月始终使用原始；每月1—9日上月整月也使用原始，每月10日起
    上月及更早使用审核。1月份本年内没有审核段。
    """
    year_start = date(target_date.year, 1, 1)
    decision_date = policy_date or target_date
    target_month_start = target_date.replace(day=1)
    if (
        decision_date.year == target_date.year
        and decision_date.month == target_date.month
        and decision_date.day > PREVIOUS_MONTH_RAW_THROUGH_DAY
    ):
        raw_start = target_month_start
    else:
        raw_start = (target_month_start - timedelta(days=1)).replace(day=1)
    raw_start = max(year_start, raw_start)
    reviewed_end = raw_start - timedelta(days=1)
    return (reviewed_end if reviewed_end >= year_start else None), raw_start


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成景德镇空气质量每日图表 Excel。")
    parser.add_argument(
        "--date",
        type=date.fromisoformat,
        help="统计日，格式 YYYY-MM-DD；默认使用北京时间昨天。",
    )
    parser.add_argument(
        "--report-date",
        type=date.fromisoformat,
        help=(
            "汇报/归档日期，格式 YYYY-MM-DD；默认使用北京时间今天。"
            "只控制正式归档日期，不改变由--date指定的数据统计日。"
        ),
    )
    parser.add_argument(
        "--state",
        type=Path,
        default=STATE_PATH,
        help="登录会话文件。",
    )
    parser.add_argument(
        "--output-root",
        type=Path,
        default=OUTPUT_ROOT,
        help="按日归档的根目录。",
    )
    parser.add_argument(
        "--show-browser",
        action="store_true",
        help="显示平台浏览器，便于首次联调。",
    )
    parser.add_argument(
        "--sample",
        action="store_true",
        help="不访问网站，使用项目内样例数据验证 Excel 模板。",
    )
    parser.add_argument(
        "--ledger-only",
        action="store_true",
        help=(
            "只从城市日值长期台账、Excel人工有效值、四站小时长期数据和"
            "精确同比缓存完全离线重新生成每日五图；缺失材料时直接报错。"
        ),
    )
    parser.add_argument(
        "--manual-screenshot",
        action="store_true",
        help=(
            "使用桌面版 Microsoft Excel 原生更新模板、完整重算并导出5张 PNG；"
            "保留上下标、原生图表尺寸和格式。"
        ),
    )
    parser.add_argument(
        "--download-only",
        action="store_true",
        help="只下载并整理每日五图所需数据，不更新Excel、不导出图片。",
    )
    parser.add_argument(
        "--allow-daily-qc-alerts",
        action="store_true",
        help=(
            "人工复核并确认城市日值异常为真实过程后，允许继续出图；"
            "质控报告仍会保留。"
        ),
    )
    args = parser.parse_args(argv)
    if args.ledger_only and args.sample:
        parser.error("--ledger-only不能与--sample同时使用。")
    if args.ledger_only and args.show_browser:
        parser.error("--ledger-only禁止使用--show-browser。")
    if args.ledger_only and args.download_only:
        parser.error("--ledger-only用于完整离线出图，不能与--download-only同时使用。")
    return args


def normalize_text(value: object) -> str:
    text = str(value or "").strip()
    return (
        text.replace("₂", "2")
        .replace("₃", "3")
        .replace("₅", "5")
        .replace("₁₀", "10")
        .replace("．", ".")
        .replace("（", "(")
        .replace("）", ")")
        .replace("：", ":")
        .replace("\n", "")
        .replace("\r", "")
        .replace(" ", "")
        .upper()
    )


def parse_flagged_number(value: object) -> float | None:
    direct = parse_number(value)
    if direct is not None:
        return direct
    matched = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", str(value or ""))
    if matched is None:
        return None
    number = float(matched.group(0))
    return number if math.isfinite(number) else None


def parse_hourly_heatmap_number(value: object) -> float | None:
    """只接受平台小时报表中的纯数值，任何带标值均按无效处理。

    与 parse_flagged_number 不同：这里不"剥离标记"强取数字，带标值（如 526(H)）
    一律返回 None，避免把非纯监测值伪装成普通数值进入最终图表。
    """
    return parse_number(value)


def read_xls_matrix(path: Path) -> list[list[object]]:
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_index(0)
        return [sheet.row_values(index) for index in range(sheet.nrows)]
    finally:
        workbook.release_resources()


def _filled_parent_headers(row: Sequence[object]) -> list[str]:
    result: list[str] = []
    last = ""
    for item in row:
        current = normalize_text(item)
        if current:
            last = current
        result.append(last)
    return result


def parse_dust_accumulation(path: Path) -> list[dict[str, float | int | str]]:
    """解析剔沙同比报表中的 PM2.5 和优良率基础值/对比值。"""
    matrix = read_xls_matrix(path)
    header_index = None
    subheader_index = None
    for index in range(len(matrix) - 1):
        parent = [normalize_text(value) for value in matrix[index]]
        child = [normalize_text(value) for value in matrix[index + 1]]
        if (
            any("PM2.5" in value for value in parent)
            and any("优良天数" in value for value in parent)
            and "基础值" in child
            and "对比值" in child
        ):
            header_index = index
            subheader_index = index + 1
            break
    if header_index is None or subheader_index is None:
        raise DailyChartError(f"无法识别剔沙报表表头：{path.name}")

    parents = _filled_parent_headers(matrix[header_index])
    children = [normalize_text(value) for value in matrix[subheader_index]]

    def find_column(parent_key: str, child_key: str) -> int:
        matches = [
            index
            for index, (parent, child) in enumerate(zip(parents, children))
            if parent_key in parent and child_key == child
        ]
        if len(matches) != 1:
            raise DailyChartError(
                f"剔沙报表字段“{parent_key}/{child_key}”数量为 {len(matches)}，应为1。"
            )
        return matches[0]

    pm25_current_index = find_column("PM2.5", "基础值")
    pm25_prior_index = find_column("PM2.5", "对比值")
    good_current_index = find_column("优良天数", "基础值")
    good_prior_index = find_column("优良天数", "对比值")

    rows: list[dict[str, float | int | str]] = []
    seen: set[str] = set()
    for row in matrix[subheader_index + 1 :]:
        city = str(row[0]).strip() if row else ""
        if city not in ALL_AREAS:
            continue
        if city in seen:
            raise DailyChartError(f"剔沙报表中“{city}”出现重复。")
        seen.add(city)
        required_values = [
            parse_flagged_number(row[pm25_current_index]),
            parse_flagged_number(row[pm25_prior_index]),
            parse_flagged_number(row[good_current_index]),
            parse_flagged_number(row[good_prior_index]),
        ]
        if any(value is None for value in required_values):
            raise DailyChartError(f"剔沙报表中“{city}”的 PM2.5 或优良率不是有效数值。")
        rows.append(
            {
                "city": city,
                "pm25_current": required_values[0],
                "pm25_prior": required_values[1],
                "good_current": required_values[2],
                "good_prior": required_values[3],
                "pollution_days": 0,
            }
        )
    missing = sorted(ALL_AREAS - seen)
    if missing:
        raise DailyChartError(f"剔沙报表缺少地区：{'、'.join(missing)}。")
    return rows


def _find_header_row(
    matrix: Sequence[Sequence[object]], required: Sequence[str]
) -> tuple[int, list[str]]:
    for index, row in enumerate(matrix[:20]):
        normalized = [normalize_text(value) for value in row]
        if all(any(key in value for value in normalized) for key in required):
            return index, normalized
    raise DailyChartError(f"Excel 表头缺少字段：{'、'.join(required)}。")


def _column_index(headers: Sequence[str], keys: Sequence[str]) -> int:
    matches = [
        index
        for index, header in enumerate(headers)
        if any(key == header or key in header for key in keys)
    ]
    if not matches:
        raise DailyChartError(f"Excel 中找不到字段：{'/'.join(keys)}。")
    return matches[0]


def parse_city_daily(
    paths: Iterable[Path],
) -> dict[str, dict[date, dict[str, float | None]]]:
    """合并城市日均导出；后出现的文件覆盖同一城市同一天。"""
    result: dict[str, dict[date, dict[str, float | None]]] = defaultdict(dict)
    for path in paths:
        matrix = read_xls_matrix(path)
        header_index, headers = _find_header_row(
            matrix, ("日期", "PM2.5", "O3", "AQI")
        )
        city_index = _column_index(headers, ("城市代码", "城市"))
        date_index = _column_index(headers, ("日期",))
        pm25_index = _column_index(headers, ("PM2.5",))
        o3_index = _column_index(headers, ("O3", "O3_8H"))
        aqi_index = _column_index(headers, ("AQI",))

        for row in matrix[header_index + 1 :]:
            if max(city_index, date_index, pm25_index, o3_index, aqi_index) >= len(row):
                continue
            city_token = str(row[city_index]).strip().removesuffix(".0")
            if city_token in CITY_NAMES:
                city = CITY_NAMES[city_token]
            elif city_token in CITY_SET:
                city = city_token
            elif city_token in {"江西省", "全省合计"}:
                city = "江西省"
            else:
                # 某些导出同时有"城市代码"和"城市"两列，尝试全行识别。
                city = next(
                    (str(value).strip() for value in row[:4] if str(value).strip() in CITY_SET),
                    "",
                )
                if not city and any(
                    str(value).strip() in {"江西省", "全省合计"} for value in row[:4]
                ):
                    city = "江西省"
            observation_date = parse_exported_date(row[date_index])
            if not city or observation_date is None:
                continue
            result[city][observation_date] = {
                "pm25": parse_flagged_number(row[pm25_index]),
                "o3": parse_flagged_number(row[o3_index]),
                "aqi": parse_flagged_number(row[aqi_index]),
            }
    return result


def apply_city_daily_quality_corrections(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
    corrections_path: Path = DAILY_QC_CORRECTIONS_PATH,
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
            raise DailyChartError(
                f"人工质控修正找不到对应数据：{city}/{correction_date}/{pollutant}。"
            )
        actual = record[pollutant]
        if actual is None:
            raise DailyChartError(
                f"人工质控修正对应原值为空：{city}/{correction_date}/{pollutant}。"
            )
        if not any(
            math.isclose(float(actual), candidate, abs_tol=1e-9)
            for candidate in accepted_originals
        ):
            if math.isclose(float(actual), corrected, abs_tol=1e-9):
                status = "source_already_corrected"
            else:
                raise DailyChartError(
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
) -> dict[str, object]:
    """用近期稳健基线筛查统计日城市日值的异常抬升。

    同时满足绝对增量、倍数和稳健 Z 分数才报警，避免把正常污染过程仅因
    环比上升就误判为无效。MAD 为 0 时仍要求满足前两项硬阈值。此函数只
    报警，不修改任何原始值。
    """

    history_start = target_date - timedelta(days=CITY_DAILY_QC_HISTORY_DAYS)
    alerts: list[dict[str, object]] = []
    checks: list[dict[str, object]] = []
    for city in CITY_NAMES.values():
        city_daily = daily.get(city, {})
        current = city_daily.get(target_date)
        if current is None:
            continue
        for pollutant, rule in CITY_DAILY_QC_RULES.items():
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
            if len(history) < CITY_DAILY_QC_MIN_HISTORY:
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
            "history_days": CITY_DAILY_QC_HISTORY_DAYS,
            "minimum_history_days": CITY_DAILY_QC_MIN_HISTORY,
            "method": "近期中位数+MAD稳健筛查；绝对增量、倍数、稳健Z分数同时超阈值",
            "automatic_exclusion": False,
            "rules": CITY_DAILY_QC_RULES,
        },
        "alert_count": len(alerts),
        "alerts": alerts,
        "checks": checks,
    }


def write_city_daily_quality_control(
    run_dir: Path,
    report: dict[str, object],
) -> tuple[Path, Path]:
    """同时保存机器可读记录和便于业务人员查看的中文摘要。"""

    json_path = run_dir / "城市日值出图前质控记录.json"
    text_path = run_dir / "城市日值出图前质控结果.txt"
    json_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    alerts = list(report.get("alerts", []))
    status_labels = {
        "passed": "通过",
        "passed_after_correction": "已应用核实修正并通过",
        "blocked": "需人工复核，已拦截出图",
        "allowed_after_review": "发现异常，已由人工复核放行",
        "review_required_but_output_allowed": "发现异常，仅提示复核，不影响出图",
        "not_run_in_ledger_only_offline_mode": "离线重生成，不重复执行全省小时交叉质控",
    }
    lines = [
        "城市日值出图前质控结果",
        f"统计日：{report['target_date']}",
        f"状态：{status_labels.get(str(report.get('status')), str(report.get('status')))}",
        "说明：统计异常不等于监测无效，程序不会自动删除平台原始值。",
    ]
    for item in report.get("applied_corrections", []):
        before = item.get(
            "original_value",
            item.get("value_before_excel_override", item.get("source_value")),
        )
        after = item.get("corrected_value", item.get("confirmed_value"))
        reason = item.get(
            "reason", item.get("note", "年度Excel台账人工有效值")
        )
        lines.extend(
            [
                "",
                (
                    f"已修正：{item['city']} {item['pollutant']} "
                    f"{before} → {after}"
                ),
                f"依据：{reason}",
            ]
        )
    for item in alerts:
        lines.extend(
            [
                "",
                f"{item['city']} {item['pollutant']}：{item['value']}",
                (
                    f"近{item['history_count']}日中位数 {item['history_median']}，"
                    f"增加 {item['increase_from_median']}，"
                    f"为中位数的 {item['ratio_to_median']} 倍，"
                    f"稳健Z分数 {item['robust_z']}。"
                ),
                f"建议：{item['recommended_action']}",
            ]
        )
    text_path.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return json_path, text_path


def apply_pollution_days(
    rows: list[dict[str, float | int | str]],
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    start_date: date,
    end_date: date,
) -> None:
    city_pollution_days: dict[str, int] = {}
    for row in rows:
        city = str(row["city"])
        if city == "江西省":
            continue
        values = [
            record["aqi"]
            for day, record in daily.get(city, {}).items()
            if start_date <= day <= end_date and record["aqi"] is not None
        ]
        pollution_days = sum(float(value) > 100 for value in values)
        row["pollution_days"] = pollution_days
        city_pollution_days[city] = pollution_days
    province = next((row for row in rows if row["city"] == "江西省"), None)
    if province is not None:
        # 原模板“江西省”污染天数为11个设区市污染天数之和，不是省级日历天数。
        province["pollution_days"] = sum(city_pollution_days.values())


def apply_prior_good_rates_from_dust(
    rows: list[dict[str, float | int | str]],
    prior_new_standard_rows: list[dict[str, float | int | str]],
) -> None:
    """把新标准剔沙累计报表的本期优良率写入上年同期列。

    上年同期区间使用 ``NsType=2`` 单独查询。优良率取报表的
    ``good_current``，以同时满足“新标准”和“剔除沙尘”两个口径。
    """
    prior_by_city = {
        str(row["city"]): row for row in prior_new_standard_rows
    }
    expected = ALL_AREAS
    missing = sorted(expected - set(prior_by_city))
    if missing:
        raise DailyChartError(
            f"新标准剔沙累计报表缺少地区：{'、'.join(missing)}。"
        )
    for row in rows:
        city = str(row["city"])
        row["good_prior"] = float(prior_by_city[city]["good_current"])


def _round_one_half_up(value: Decimal) -> float:
    """模拟 Excel ROUND(..., 1) 的五入规则。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def _round_pm25_mean(value: Decimal) -> float:
    """复现原模板 PM2.5 均值的“五成双”修约公式。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_EVEN))


def _percentage_change_one(current: float, prior: float) -> float:
    """使用已显示的一位小数计算同比，并按 Excel 规则保留1位。"""
    current_decimal = Decimal(str(current))
    prior_decimal = Decimal(str(prior))
    if prior_decimal == 0:
        raise DailyChartError("同比对比值不能为0。")
    value = (current_decimal / prior_decimal - Decimal("1")) * Decimal("100")
    return _round_one_half_up(value)


def _difference_one(current: float, prior: float) -> float:
    """计算两项一位小数指标的差值，并按 Excel 规则保留1位。"""
    return _round_one_half_up(Decimal(str(current)) - Decimal(str(prior)))


def build_accumulation_rows_from_daily(
    daily: dict[str, dict[date, dict[str, float | None]]],
    prior_new_standard_rows: list[dict[str, float | int | str]],
    *,
    start_date: date,
    end_date: date,
) -> list[dict[str, float | int | str]]:
    """复现原 Excel 的累计表计算链。

    当前期：
    - PM2.5 为城市日均有效值（>0）的算术平均，按五成双修约至1位；
    - 优良率为 AQI<=100 的天数除以区间日历天数；
    - 污染天数为 AQI>100 的天数。

    上年同期：
    - 使用新标准剔沙审核报表的“基础值”，与本年保持同一评价标准。

    “daily”应已经由台账按审核段和原始段物化；每月1—9日原始段
    从上月1日开始，每月10日起从本月1日开始。
    """
    if end_date < start_date:
        raise DailyChartError("累计统计结束日期不能早于开始日期。")

    prior_by_city = {
        str(row["city"]): row for row in prior_new_standard_rows
    }
    missing_prior = sorted(set(CITY_NAMES.values()) - set(prior_by_city))
    if missing_prior:
        raise DailyChartError(
            f"上年同期新标准剔沙报表缺少地区：{'、'.join(missing_prior)}。"
        )

    day_count = (end_date - start_date).days + 1
    expected_dates = [
        start_date + timedelta(days=offset) for offset in range(day_count)
    ]
    rows: list[dict[str, float | int | str]] = []

    for city in CITY_NAMES.values():
        city_daily = daily.get(city, {})
        missing_dates = [day for day in expected_dates if day not in city_daily]
        if missing_dates:
            sample = "、".join(day.isoformat() for day in missing_dates[:3])
            suffix = "等" if len(missing_dates) > 3 else ""
            raise DailyChartError(
                f"{city}在累计区间缺少城市日均数据：{sample}{suffix}。"
            )

        pm25_values: list[Decimal] = []
        good_days = 0
        pollution_days = 0
        for day in expected_dates:
            record = city_daily[day]
            pm25 = record.get("pm25")
            aqi = record.get("aqi")
            if pm25 is not None and float(pm25) > 0:
                pm25_values.append(Decimal(str(pm25)))
            if aqi is not None and float(aqi) > 0:
                if float(aqi) <= 100:
                    good_days += 1
                else:
                    pollution_days += 1

        if not pm25_values:
            raise DailyChartError(
                f"{city}在 {start_date} 至 {end_date} 没有有效 PM2.5 日均值。"
            )

        pm25_mean = sum(pm25_values, Decimal("0")) / Decimal(len(pm25_values))
        good_rate = Decimal(good_days) * Decimal("100") / Decimal(day_count)
        prior = prior_by_city[city]
        prior_pm25 = parse_flagged_number(prior.get("pm25_current"))
        prior_good = parse_flagged_number(prior.get("good_current"))
        if prior_pm25 is None or prior_good is None:
            raise DailyChartError(
                f"上年同期新标准剔沙报表中“{city}”的数据无效。"
            )

        current_pm25 = _round_pm25_mean(pm25_mean)
        prior_pm25_value = float(prior_pm25)
        current_good = _round_one_half_up(good_rate)
        prior_good_value = float(prior_good)
        rows.append(
            {
                "city": city,
                "pm25_current": current_pm25,
                "pm25_prior": prior_pm25_value,
                "pm25_growth": _percentage_change_one(
                    current_pm25, prior_pm25_value
                ),
                "good_current": current_good,
                "good_prior": prior_good_value,
                "good_change": _difference_one(current_good, prior_good_value),
                "pollution_days": pollution_days,
            }
        )

    # 原模板江西省行不是直接取报表，而是对11个设区市结果求平均；
    # 污染天数则为11市污染天数之和。
    city_count = Decimal(len(rows))
    province = {
        "city": "江西省",
        "pm25_current": _round_one_half_up(
            sum(Decimal(str(row["pm25_current"])) for row in rows) / city_count
        ),
        "pm25_prior": _round_one_half_up(
            sum(Decimal(str(row["pm25_prior"])) for row in rows) / city_count
        ),
        "good_current": _round_one_half_up(
            sum(Decimal(str(row["good_current"])) for row in rows) / city_count
        ),
        "good_prior": _round_one_half_up(
            sum(Decimal(str(row["good_prior"])) for row in rows) / city_count
        ),
        "pollution_days": sum(int(row["pollution_days"]) for row in rows),
    }
    province["pm25_growth"] = _percentage_change_one(
        float(province["pm25_current"]), float(province["pm25_prior"])
    )
    province["good_change"] = _difference_one(
        float(province["good_current"]), float(province["good_prior"])
    )
    rows.append(province)
    return rows


def build_jingdezhen_ganzhou_pm25_difference(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    start_date: date,
    end_date: date,
) -> dict[str, object]:
    """复现模板 Q4：景德镇年累计 PM2.5 总量减赣州累计总量。"""
    totals: dict[str, Decimal] = {}
    for city in ("景德镇市", "赣州市"):
        city_daily = daily.get(city, {})
        values: list[Decimal] = []
        for offset in range((end_date - start_date).days + 1):
            day = start_date + timedelta(days=offset)
            record = city_daily.get(day)
            if record is None:
                raise DailyChartError(
                    f"{city}缺少{day.isoformat()}城市日均数据，无法计算累计差值。"
                )
            pm25 = record.get("pm25")
            if pm25 is not None and float(pm25) > 0:
                values.append(Decimal(str(pm25)))
        if not values:
            raise DailyChartError(f"{city}没有有效PM2.5日均值，无法计算累计差值。")
        totals[city] = sum(values, Decimal("0"))

    def number(value: Decimal) -> int | float:
        integral = value.to_integral_value()
        return int(integral) if value == integral else float(value)

    difference = totals["景德镇市"] - totals["赣州市"]
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "formula": "景德镇市PM2.5年累计总量-赣州市PM2.5年累计总量",
        "jingdezhen_total": number(totals["景德镇市"]),
        "ganzhou_total": number(totals["赣州市"]),
        "difference": number(difference),
    }


def write_jingdezhen_ganzhou_pm25_difference(
    run_dir: Path,
    payload: dict[str, object],
) -> Path | None:
    comparison = payload.get("jingdezhen_ganzhou_pm25_difference")
    if not isinstance(comparison, dict):
        return None
    periods = payload.get("current_year_daily_periods", {})
    if not isinstance(periods, dict):
        periods = {}
    reviewed = (
        f"{periods.get('reviewed_start')}至{periods.get('reviewed_end')}"
        if periods.get("reviewed_start") and periods.get("reviewed_end")
        else "无"
    )
    raw = f"{periods.get('raw_start')}至{periods.get('raw_end')}"
    difference = float(comparison["difference"])
    direction = (
        "景德镇市累计总量高于赣州市"
        if difference > 0
        else "景德镇市累计总量低于赣州市"
        if difference < 0
        else "两市累计总量相同"
    )
    end_date = str(comparison["end_date"])
    daily_rows = payload.get("daily", {}).get("rows", [])
    jingdezhen_daily = next(
        (
            row
            for row in daily_rows
            if isinstance(row, dict) and row.get("city") == "景德镇市"
        ),
        None,
    )
    aqi = jingdezhen_daily.get("aqi") if jingdezhen_daily else None
    path = run_dir / f"景德镇与赣州PM2.5累计差值_{end_date}.txt"
    path.write_text(
        "\n".join(
            [
                "景德镇市与赣州市PM2.5年累计总量差值",
                f"统计区间：{comparison['start_date']}至{end_date}",
                f"审核数据段：{reviewed}",
                f"原始数据段：{raw}",
                f"景德镇市PM2.5累计总量：{comparison['jingdezhen_total']}",
                f"赣州市PM2.5累计总量：{comparison['ganzhou_total']}",
                f"差值（景德镇市-赣州市）：{comparison['difference']}",
                f"含义：{direction}",
                "",
                "补充材料：",
                f"{end_date}景德镇市AQI：{aqi if aqi is not None else '缺失'}",
                "公式来源：原空气质量Excel模板“年累计月累计结果”工作表Q4。",
            ]
        )
        + "\n",
        encoding="utf-8-sig",
    )
    return path


def build_daily_rows(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
) -> list[dict[str, float | str]]:
    rows: list[dict[str, float | str]] = []
    for city in CITY_NAMES.values():
        record = daily.get(city, {}).get(target_date)
        if (
            record is None
            or record["pm25"] is None
            or record["o3"] is None
            or record["aqi"] is None
        ):
            raise DailyChartError(f"{city}缺少 {target_date} 的 PM2.5、O3 或 AQI 日均值。")
        rows.append(
            {
                "city": city,
                "pm25": float(record["pm25"]),
                "o3": float(record["o3"]),
                "aqi": float(record["aqi"]),
            }
        )
    return rows


def parse_hourly_time(value: object) -> datetime | None:
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    if len(parts) < 4:
        return None
    try:
        return datetime(parts[0], parts[1], parts[2], parts[3])
    except ValueError:
        return None


def parse_hourly(
    path: Path,
    *,
    start_date: date,
    end_date: date,
) -> dict[str, object]:
    matrix = read_xls_matrix(path)
    header_index, headers = _find_header_row(
        matrix, ("站点", "时间", "PM2.5", "PM10", "SO2", "NO2", "CO", "O3")
    )
    station_index = _column_index(headers, ("站点",))
    time_index = _column_index(headers, ("时间",))
    pollutant_indexes = {
        "PM2.5": _column_index(headers, ("PM2.5",)),
        "PM10": _column_index(headers, ("PM10",)),
        "SO2": _column_index(headers, ("SO2",)),
        "NO2": _column_index(headers, ("NO2",)),
        "CO": _column_index(headers, ("CO",)),
        "O3": _column_index(headers, ("O3",)),
    }
    expected = [
        datetime.combine(start_date, time(hour=1)) + timedelta(hours=index)
        for index in range(31)
    ]
    if expected[-1] != datetime.combine(end_date, time(hour=7)):
        raise DailyChartError("小时窗口必须为统计日01时至次日07时。")

    values: dict[str, dict[str, dict[datetime, float | None]]] = {
        pollutant: {station: {} for station in TARGET_STATIONS}
        for pollutant in POLLUTANTS
    }
    for row in matrix[header_index + 1 :]:
        if max(station_index, time_index, *pollutant_indexes.values()) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_hourly_time(row[time_index])
        if station not in TARGET_STATIONS or observation_time not in expected:
            continue
        for pollutant, column in pollutant_indexes.items():
            if observation_time in values[pollutant][station]:
                raise DailyChartError(f"{station}/{pollutant}/{observation_time} 出现重复小时值。")
            # 小时热力图沿用模板原有的简单质控：只有纯数值有效。
            # 526(H)、18.6(TSL)、5(PM) 等任何带标值都必须留空，
            # 不能剥掉标记后伪装成普通监测值进入最终 Excel/PNG。
            values[pollutant][station][observation_time] = (
                parse_hourly_heatmap_number(row[column])
            )

    pollutants: dict[str, list[dict[str, object]]] = {}
    for pollutant in POLLUTANTS:
        records = []
        for station in TARGET_STATIONS:
            missing = [item for item in expected if item not in values[pollutant][station]]
            if missing:
                raise DailyChartError(
                    f"{station}/{pollutant} 缺少 {len(missing)} 个小时，"
                    f"首个缺失为 {missing[0]:%Y-%m-%d %H}:00。"
                )
            records.append(
                {
                    "station": station,
                    "values": [values[pollutant][station][item] for item in expected],
                }
            )
        pollutants[pollutant] = records

    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "stations": list(TARGET_STATIONS),
        "hours": [{"time": item.isoformat(), "label": f"{item:%H}时"} for item in expected],
        "pollutants": pollutants,
        "source": "站点监测数据查询／小时值／景德镇四个十五五国控站",
    }


def parse_partial_hourly(
    path: Path,
    *,
    observation_date: date,
    cutoff_hour: int = 17,
    minimum_valid_stations: int = 3,
    minimum_valid_hours: int = 12,
    allow_short_o3_window: bool = False,
    quality_control_path: Path | None = None,
) -> dict[str, object]:
    """计算预测使用的当日临时污染物状态代理值。

    PM2.5是01时至实际最新共同小时的城市小时均值之均值；O3先按小时
    计算城市均值。17时基准要求完整连续8小时滑动均值；上午更新在实际
    可用小时不足8个时使用最长连续窗口，并明确记录窗口长度。它们都不是
    正式日均值，只用于给预测模型补充当天已经形成的信息。
    """
    minimum_cutoff_hour = 1 if allow_short_o3_window else 8
    if not minimum_cutoff_hour <= cutoff_hour <= 23:
        raise DailyChartError(
            f"小时临近值截止时次必须在{minimum_cutoff_hour:02d}—23时之间。"
        )
    if not 1 <= minimum_valid_stations <= len(TARGET_STATIONS):
        raise DailyChartError("小时临近值的最少有效站点数设置无效。")
    if not 1 <= minimum_valid_hours <= cutoff_hour:
        raise DailyChartError("小时临近值的最少有效小时数设置无效。")

    matrix = read_xls_matrix(path)
    header_index, headers = _find_header_row(
        matrix, ("站点", "时间", "PM2.5", "O3")
    )
    station_index = _column_index(headers, ("站点",))
    time_index = _column_index(headers, ("时间",))
    pollutant_indexes = {
        "PM2.5": _column_index(headers, ("PM2.5",)),
        "O3": _column_index(headers, ("O3",)),
    }
    expected = [
        datetime.combine(observation_date, time(hour=hour))
        for hour in range(1, cutoff_hour + 1)
    ]
    expected_set = set(expected)
    station_values: dict[str, dict[datetime, dict[str, float | None]]] = {
        station: {} for station in TARGET_STATIONS
    }
    rejected_flagged_values: list[dict[str, object]] = []
    for row in matrix[header_index + 1 :]:
        if max(station_index, time_index, *pollutant_indexes.values()) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_hourly_time(row[time_index])
        if station not in station_values or observation_time not in expected_set:
            continue
        if observation_time in station_values[station]:
            raise DailyChartError(f"{station}/{observation_time} 出现重复小时记录。")
        parsed_values: dict[str, float | None] = {}
        for pollutant, column in pollutant_indexes.items():
            raw_value = row[column]
            # 预测输入只接受纯数值。任何带括号、字母、星号等标记的值
            # 均按无效处理，禁止截取标记前数字参与城市均值。
            parsed = parse_hourly_heatmap_number(raw_value)
            parsed_values[pollutant] = parsed
            raw_text = str(raw_value or "").strip()
            if parsed is None and raw_text and re.search(r"\d", raw_text):
                rejected_flagged_values.append({
                    "date": observation_time.date().isoformat(),
                    "hour": observation_time.hour,
                    "time": observation_time.isoformat(),
                    "station": station,
                    "pollutant": pollutant,
                    "raw_value": raw_text,
                    "reason": "带字符或标记，预测输入仅接受纯数值",
                })
        station_values[station][observation_time] = parsed_values

    city_hourly: list[dict[str, object]] = []
    for observation_time in expected:
        row: dict[str, object] = {"time": observation_time.isoformat()}
        for pollutant in pollutant_indexes:
            values = [
                float(station_values[station][observation_time][pollutant])
                for station in TARGET_STATIONS
                if observation_time in station_values[station]
                and station_values[station][observation_time][pollutant] is not None
            ]
            row[pollutant] = fmean(values) if len(values) >= minimum_valid_stations else None
            row[f"{pollutant}_valid_stations"] = len(values)
        city_hourly.append(row)

    quality_control = {
        "numeric_policy": "PM2.5和O3只接受纯数值；带括号、字母、星号等标记值按无效剔除",
        "minimum_valid_stations_per_pollutant_hour": minimum_valid_stations,
        "minimum_valid_hours": minimum_valid_hours,
        "rejected_flagged_count": len(rejected_flagged_values),
        "rejected_flagged_values": rejected_flagged_values,
        "invalid_city_hours": [
            {
                "time": row["time"],
                "PM2.5_valid_stations": row["PM2.5_valid_stations"],
                "O3_valid_stations": row["O3_valid_stations"],
            }
            for row in city_hourly
            if row["PM2.5"] is None or row["O3"] is None
        ],
    }
    if quality_control_path is not None:
        quality_control_path.parent.mkdir(parents=True, exist_ok=True)
        quality_control_path.write_text(
            json.dumps(quality_control, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )

    complete = [
        row for row in city_hourly
        if row["PM2.5"] is not None and row["O3"] is not None
    ]
    if not complete:
        raise DailyChartError("当日小时报表没有形成PM2.5和O3共同有效的城市小时值。")
    latest_time = datetime.fromisoformat(str(complete[-1]["time"]))
    if latest_time.hour < cutoff_hour - 1:
        raise DailyChartError(
            f"平台小时数据只更新到{latest_time.hour:02d}时，尚不足以进行{cutoff_hour:02d}时预测。"
        )

    usable = [
        row for row in city_hourly
        if datetime.fromisoformat(str(row["time"])) <= latest_time
    ]
    pm25_values = [float(row["PM2.5"]) for row in usable if row["PM2.5"] is not None]
    if len(pm25_values) < minimum_valid_hours:
        context = "上午临时状态" if allow_short_o3_window else "17时临近值"
        raise DailyChartError(
            f"当日PM2.5有效城市小时值只有{len(pm25_values)}个，"
            f"少于{context}要求的{minimum_valid_hours}个。"
        )

    o3_by_time = {
        datetime.fromisoformat(str(row["time"])): float(row["O3"])
        for row in usable if row["O3"] is not None
    }
    o3_window_hours = 8
    if allow_short_o3_window:
        # 上午可能尚未形成8个完整小时。此时只使用从01时起已经实际形成的
        # 最长连续窗口，并把真实窗口长度写入审计，绝不伪装成正式8小时值。
        o3_window_hours = min(8, latest_time.hour)
    o3_windows: list[dict[str, object]] = []
    for end_time in sorted(o3_by_time):
        window_times = [
            end_time - timedelta(hours=offset)
            for offset in range(o3_window_hours - 1, -1, -1)
        ]
        if any(item not in o3_by_time for item in window_times):
            continue
        value = fmean(o3_by_time[item] for item in window_times)
        o3_windows.append({
            "start": window_times[0].isoformat(),
            "end": end_time.isoformat(),
            "hours": o3_window_hours,
            "value": value,
        })
    if not o3_windows:
        raise DailyChartError(
            f"当日O3没有形成连续{o3_window_hours}小时城市均值，不能计算临时状态代理值。"
        )
    maximum_o3_window = max(o3_windows, key=lambda item: float(item["value"]))

    return {
        "observation_date": observation_date.isoformat(),
        "requested_cutoff_hour": cutoff_hour,
        "actual_latest_hour": latest_time.hour,
        "minimum_valid_stations": minimum_valid_stations,
        "pm25_partial_mean": round(fmean(pm25_values), 3),
        "pm25_valid_hours": len(pm25_values),
        "o3_partial_max_8h": round(float(maximum_o3_window["value"]), 3),
        "o3_proxy_window_hours": o3_window_hours,
        "o3_proxy_is_full_8h": o3_window_hours == 8,
        "o3_max_8h_window": maximum_o3_window,
        "city_hourly": usable,
        "quality_control": quality_control,
        "source": "站点监测数据查询／原始小时值／景德镇四个十五五国控站",
        "status": (
            "临时代理值，不是正式日均值，不写入历史训练数据"
            if o3_window_hours == 8 else
            f"上午临时代理值；O3使用连续{o3_window_hours}小时窗口，"
            "不是正式8小时值或日均值，不写入历史训练数据"
        ),
    }


def _visible_locator(scope: Page | Frame, text: str):
    locator = scope.get_by_text(re.compile(rf"^\s*{re.escape(text)}\s*$"))
    for index in range(locator.count()):
        candidate = locator.nth(index)
        try:
            if candidate.is_visible():
                return candidate
        except Exception:
            continue
    return None


def _click_first_text(page: Page, labels: Sequence[str]) -> str:
    deadline = datetime.now().timestamp() + 20
    while datetime.now().timestamp() < deadline:
        fallback = None
        fallback_label = ""
        for label in labels:
            for scope in [page, *page.frames]:
                locator = scope.get_by_text(re.compile(rf"^\s*{re.escape(label)}\s*$"))
                if fallback is None and locator.count():
                    fallback = locator.first
                    fallback_label = label
                candidate = _visible_locator(scope, label)
                if candidate is not None:
                    try:
                        candidate.click(timeout=4_000)
                    except Exception:
                        candidate.click(force=True)
                    page.wait_for_timeout(1_200)
                    return label
        if fallback is not None:
            # 旧式 iframe 页有时会把可见标签报告为不可见；force 点击精确文本仍可触发选项卡。
            try:
                fallback.click(timeout=4_000)
            except Exception:
                fallback.click(force=True)
            page.wait_for_timeout(1_200)
            return fallback_label
        page.wait_for_timeout(300)
    raise DailyChartError(f"平台页面找不到菜单：{' / '.join(labels)}。")


def _report_scopes(page: Page) -> list[Page | Frame]:
    return [page, *[frame for frame in page.frames if frame != page.main_frame]]


def _find_report_scope(
    page: Page,
    preferred_url_fragment: str | None = None,
    require_compare_dates: bool = False,
    timeout_seconds: float = 20,
) -> Page | Frame:
    deadline = datetime.now().timestamp() + timeout_seconds
    while datetime.now().timestamp() < deadline:
        scopes = _report_scopes(page)
        if preferred_url_fragment:
            scopes.sort(
                key=lambda scope: preferred_url_fragment not in str(scope.url)
            )
        for scope in scopes:
            start_field = scope.locator("#sdtDate")
            end_field = scope.locator("#edtDate")
            compare_ready = (
                not require_compare_dates
                or (
                    scope.locator("#sdtCompareDate").count()
                    and scope.locator("#edtCompareDate").count()
                    and scope.locator("#sdtCompareDate").first.is_visible()
                    and scope.locator("#edtCompareDate").first.is_visible()
                )
            )
            if (
                scope.locator("#btnExportExcel, #btnExport").count()
                and start_field.count()
                and end_field.count()
                and start_field.first.is_visible()
                and end_field.first.is_visible()
                and compare_ready
                and (
                    not preferred_url_fragment
                    or preferred_url_fragment in str(scope.url)
                )
            ):
                return scope
        page.wait_for_timeout(500)
    raise DailyChartError("报表页面没有出现日期和“导出Excel”控件。")


def _click_comparison_report_tab(
    page: Page, labels: Sequence[str]
) -> Page | Frame:
    """Click the exact county comparison tab and verify its four date fields.

    The county report frame initially opens on a monthly concentration tab.  The
    platform may keep hidden duplicate tab labels in the DOM, so merely finding
    matching text is insufficient: every visible exact match is tried until the
    comparison report with current-period and comparison-period date ranges is
    actually active.
    """
    deadline = datetime.now().timestamp() + 25
    candidates: list[tuple[Any, str | None]] = []
    while datetime.now().timestamp() < deadline and not candidates:
        for label in labels:
            pattern = re.compile(rf"^\s*{re.escape(label)}\s*$")
            for scope in _report_scopes(page):
                # 当前县区报表用 span.tab-item[key] 控制一组懒加载 iframe。
                # 先限定真实页签元素，避免名称相近的正文或隐藏副本被当作页签。
                locator = scope.locator("span.tab-item[key]").filter(
                    has_text=pattern
                )
                if not locator.count():
                    # 兼容仍使用普通文字链接的旧报表页。
                    locator = scope.get_by_text(pattern)
                for index in range(locator.count()):
                    candidate = locator.nth(index)
                    try:
                        if candidate.is_visible():
                            candidates.append(
                                (candidate, candidate.get_attribute("key"))
                            )
                    except Exception:
                        continue
        if not candidates:
            page.wait_for_timeout(300)

    if candidates:
        last_error: DailyChartError | None = None
        for candidate, report_key in candidates:
            if report_key:
                # 标签文字会先于页签插件和默认子报表完成初始化。此时直接
                # click() 虽不报错，却不会触发目标 iframe 导航。等待任一
                # 已激活子报表同时出现查询/导出控件，作为页签宿主可交互的
                # 明确信号；不依赖固定 sleep，也不靠重复点击碰运气。
                host_ready = False
                while datetime.now().timestamp() < deadline:
                    for current_scope in _report_scopes(page):
                        try:
                            if (
                                current_scope.locator("#btnSearch").count()
                                and current_scope.locator(
                                    "#btnExportExcel, #btnExport"
                                ).count()
                            ):
                                host_ready = True
                                break
                        except Exception:
                            continue
                    if host_ready:
                        break
                    page.wait_for_timeout(250)
                if not host_ready:
                    raise DailyChartError(
                        "县区报表页签已经显示，但默认子报表尚未完成初始化。"
                    )

            candidate.scroll_into_view_if_needed()
            try:
                candidate.click(timeout=4_000)
            except Exception:
                candidate.click(force=True)

            # 点击会把对应的懒加载 iframe 从 about:blank 导航到
            # /Page/<key>。只点击一次并等待这个明确的目标 iframe 就绪；
            # 旧逻辑每4秒重复点击，平台响应较慢时会不断重置 iframe。
            preferred_fragment = (
                f"/Page/{report_key}" if report_key else None
            )
            remaining = max(1.0, deadline - datetime.now().timestamp())
            try:
                return _find_report_scope(
                    page,
                    preferred_url_fragment=preferred_fragment,
                    require_compare_dates=True,
                    timeout_seconds=remaining,
                )
            except DailyChartError as error:
                last_error = error
                # 已经进入目标路由却仍没有完整表单，继续点击其他相似
                # 元素没有意义，也会掩盖真正的子页加载/服务端错误。
                if preferred_fragment and any(
                    preferred_fragment in str(scope.url)
                    for scope in _report_scopes(page)
                ):
                    raise DailyChartError(
                        "区县同比报表子页已加载，但没有同时出现本期日期、"
                        "同期日期、查询和导出控件。"
                    ) from error
        raise DailyChartError(
            "已找到区县同比报表标签，但点击后没有进入对应的报表子页。"
        ) from last_error
    raise DailyChartError(f"平台页面找不到菜单：{' / '.join(labels)}。")


def _select_hourly_tab(page: Page) -> None:
    """精确切换到小时值 iframe，避免误用仍留在页面中的五分钟值 iframe。"""
    deadline = datetime.now().timestamp() + 20
    while datetime.now().timestamp() < deadline:
        for scope in _report_scopes(page):
            tab = scope.locator('[key="tabHourQuery"]')
            if tab.count() and tab.first.is_visible():
                tab.first.click()
                hourly_deadline = datetime.now().timestamp() + 20
                while datetime.now().timestamp() < hourly_deadline:
                    if any(
                        "/Page/StationSearchHourQuery" in frame.url
                        for frame in page.frames
                    ):
                        return
                    page.wait_for_timeout(300)
                raise DailyChartError("已点击“小时值”，但小时值报表没有加载。")
        page.wait_for_timeout(300)
    raise DailyChartError("平台页面找不到“小时值”选项卡。")


def _select_daily_tab(page: Page) -> None:
    """Switch the station query page to the daily-value report."""
    deadline = datetime.now().timestamp() + 20
    while datetime.now().timestamp() < deadline:
        for scope in _report_scopes(page):
            tab = scope.locator('[key="tabDayQuery"]')
            if not tab.count():
                tab = scope.get_by_text(re.compile(r"^\s*日均值\s*$"))
            if tab.count() and tab.first.is_visible():
                tab.first.click()
                daily_deadline = datetime.now().timestamp() + 20
                while datetime.now().timestamp() < daily_deadline:
                    if any(
                        "/Page/StationSearchDayQuery" in frame.url
                        for frame in page.frames
                    ):
                        return
                    page.wait_for_timeout(300)
                raise DailyChartError(
                    "已点击“日均值”，但站点日均值报表没有加载。"
                )
        page.wait_for_timeout(300)
    raise DailyChartError("平台页面找不到“日均值”选项卡。")


def _set_hidden(scope: Page | Frame, name: str, value: str) -> None:
    locator = scope.locator(f'input[name="{name}"]')
    if locator.count():
        locator.first.evaluate(
            """(element, newValue) => {
                element.value = newValue;
                element.dispatchEvent(new Event('change', {bubbles: true}));
            }""",
            value,
        )


def _fill_if_present(scope: Page | Frame, selector: str, value: str) -> None:
    locator = scope.locator(selector)
    if locator.count():
        locator.first.fill(value)


def _wait_for_report_idle(page: Page, scope: Page | Frame) -> None:
    page.wait_for_timeout(500)
    # 大范围查询在该内网平台上人工操作也常需约1分钟。查询和导出分别
    # 计时，给查询阶段4分钟，避免把仍在正常计算误判为失败。
    deadline = time_module.monotonic() + 240
    while time_module.monotonic() < deadline:
        busy = False
        for current_scope in (scope, page):
            try:
                if current_scope.locator(".blockUI:visible, .blockMsg:visible").count():
                    busy = True
                    break
                processing = current_scope.get_by_text(re.compile(r"正在处理请求"))
                if any(
                    processing.nth(index).is_visible()
                    for index in range(processing.count())
                ):
                    busy = True
                    break
            except Exception:
                continue
        if not busy:
            page.wait_for_timeout(300)
            return
        page.wait_for_timeout(300)
    raise DailyChartError("平台查询超过4分钟仍未完成。")


def _set_station_fields(
    scope: Page | Frame, station_codes: Sequence[str], station_names: Sequence[str]
) -> None:
    code_value = ",".join(station_codes)
    name_value = ",".join(station_names)
    for selector, value in [
        ("#StationCode", code_value),
        ("#StationCode_Text", name_value),
    ]:
        locator = scope.locator(selector)
        if not locator.count():
            raise DailyChartError(f"平台报表缺少站点字段 {selector}。")
        locator.first.evaluate(
            """(element, newValue) => {
                element.value = newValue;
                element.dispatchEvent(new Event('change', {bubbles: true}));
            }""",
            value,
        )


def _query_and_export(
    *,
    page: Page,
    scope: Page | Frame,
    output_path: Path,
    start_date: date,
    end_date: date,
    verity_state: str,
    station_codes: Sequence[str] | None = None,
    station_names: Sequence[str] | None = None,
    ns_type: str | None = None,
    hourly_window: bool = False,
    hourly_start_hour: int = 1,
    hourly_end_hour: int = 7,
) -> Path:
    if hourly_window and not (
        0 <= hourly_start_hour <= 23 and 0 <= hourly_end_hour <= 23
    ):
        raise DailyChartError("小时报表起止时次必须在00—23时之间。")
    start_value = (
        f"{start_date.isoformat()} {hourly_start_hour:02d}:00"
        if hourly_window else start_date.isoformat()
    )
    end_value = (
        f"{end_date.isoformat()} {hourly_end_hour:02d}:00"
        if hourly_window else end_date.isoformat()
    )
    # 这个旧平台的日期控件不仅读取输入框 value，还依赖 change/blur 事件
    # 更新内部查询参数。只调用 fill() 时，界面看似已改日期，点击查询却偶尔
    # 又按默认日期执行。显式触发事件，保证手工输入与自动输入走同一条路径。
    date_values = [("#sdtDate", start_value), ("#edtDate", end_value)]
    compare_start = (
        f"{start_date.year - 1:04d}-{start_date.month:02d}-{start_date.day:02d}"
    )
    compare_end = (
        f"{end_date.year - 1:04d}-{end_date.month:02d}-{end_date.day:02d}"
    )
    compare_fields = (
        scope.locator("#sdtCompareDate").count(),
        scope.locator("#edtCompareDate").count(),
    )
    if any(compare_fields) and not all(compare_fields):
        raise DailyChartError("同比报表的同期起止日期控件不完整。")
    if all(compare_fields):
        date_values.extend(
            [
                ("#sdtCompareDate", compare_start),
                ("#edtCompareDate", compare_end),
            ]
        )

    for selector, value in date_values:
        field = scope.locator(selector)
        field.fill(value)
        field.dispatch_event("input")
        field.dispatch_event("change")
        field.evaluate("element => element.blur()")
    _set_hidden(scope, "VerityState", verity_state)
    if ns_type is not None:
        _set_hidden(scope, "NsType", ns_type)
    if station_codes is not None and station_names is not None:
        _set_station_fields(scope, station_codes, station_names)

    # 日均值 iframe 的旧脚本会在控件已经可见后继续做一次异步初始化，
    # 偶尔把刚写入的日期和站点恢复成默认值。稍等后再核验，避免导出
    # “文件名正确、内容却是今天全省站点”的错误文件。
    page.wait_for_timeout(800)

    # 先在提交查询前核验表单。部分平台页面在查询完成后会把顶部日期框和
    # 站点框恢复为默认值，但下方结果表实际仍是刚刚提交的查询结果；若在
    # 查询后检查这些输入框，会把正确结果误判成失败。下载内容随后还会由
    # 调用方按实际日期、站点和完整天数再次校验。
    if not scope.locator("#sdtDate").input_value().startswith(start_value):
        raise DailyChartError("平台未接受起始日期，已停止下载。")
    if not scope.locator("#edtDate").input_value().startswith(end_value):
        raise DailyChartError("平台未接受截止日期，已停止下载。")
    if all(compare_fields):
        if not scope.locator("#sdtCompareDate").input_value().startswith(
            compare_start
        ):
            raise DailyChartError("平台未接受同期起始日期，已停止下载。")
        if not scope.locator("#edtCompareDate").input_value().startswith(
            compare_end
        ):
            raise DailyChartError("平台未接受同期截止日期，已停止下载。")
    verity_field = scope.locator('input[name="VerityState"]')
    if verity_field.count() and verity_field.first.input_value() != verity_state:
        raise DailyChartError("平台数据源不是预期的审核/原始状态。")
    if station_codes is not None:
        actual_codes = [
            value
            for value in scope.locator("#StationCode").input_value().split(",")
            if value
        ]
        if actual_codes != list(station_codes):
            raise DailyChartError("平台站点编码与预期站点清单不一致。")

    search = scope.locator("#btnSearch")
    if not search.count():
        search = scope.get_by_text(re.compile(r"^\s*查询\s*$"))
    if not search.count():
        raise DailyChartError("报表页面没有“查询”按钮。")
    try:
        search.first.click(timeout=5_000)
    except Exception:
        search.first.click(force=True)
    _wait_for_report_idle(page, scope)

    export_button = scope.locator("#btnExportExcel, #btnExport")
    if not export_button.count():
        raise DailyChartError("报表页面没有“导出 Excel”按钮。")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # 平台存在两种导出实现：浏览器 download 事件，以及延迟调用
    # window.open(导出地址)。区县累计表生成文件可能再耗时约1分钟，不能
    # 只在点击瞬间读取 window.open，也不能只等待 download 事件。这里点击
    # 一次后同时监听两条路径，最长独立等待5分钟。
    downloads: list[Any] = []
    opened_pages: list[Any] = []
    page.on("download", lambda item: downloads.append(item))
    page.context.on("page", lambda item: opened_pages.append(item))
    scope.evaluate(
        """() => {
            window.__codexExportUrl = null;
            window.__codexOriginalOpen = window.open;
            window.open = (url) => {
                window.__codexExportUrl = new URL(url, document.baseURI).href;
                return { focus() {}, close() {} };
            };
        }"""
    )
    export_url: str | None = None
    try:
        try:
            export_button.first.click(timeout=5_000)
        except Exception:
            export_button.first.click(force=True)
        deadline = time_module.monotonic() + 300
        while time_module.monotonic() < deadline:
            try:
                export_url = scope.evaluate("() => window.__codexExportUrl")
            except Exception:
                export_url = None
            if export_url or downloads:
                break
            for opened in opened_pages:
                try:
                    candidate = str(opened.url)
                except Exception:
                    continue
                if candidate and candidate != "about:blank":
                    export_url = candidate
                    break
            if export_url:
                break
            page.wait_for_timeout(250)
    finally:
        try:
            scope.evaluate(
                """() => {
                    if (window.__codexOriginalOpen) {
                        window.open = window.__codexOriginalOpen;
                    }
                    delete window.__codexOriginalOpen;
                }"""
            )
        except Exception:
            pass

    if export_url:
        response = page.context.request.get(
            export_url,
            headers={"Referer": str(scope.url)},
            timeout=300_000,
        )
        if not response.ok:
            raise DailyChartError(
                f"平台导出接口返回HTTP {response.status}，未能下载 Excel。"
            )
        output_path.write_bytes(response.body())
    elif downloads:
        download = downloads[0]
        download.save_as(str(output_path))
    else:
        raise DailyChartError(
            "点击导出后等待5分钟仍未收到文件；可手动导出并使用每周七图的手动补数功能。"
        )

    body = output_path.read_bytes()
    if not body.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        output_path.unlink(missing_ok=True)
        raise DailyChartError("平台返回的文件不是有效的 Excel .xls 文件。")
    return output_path


def _open_authenticated_context(state_path: Path, show_browser: bool):
    playwright = sync_playwright().start()
    browser = playwright.chromium.launch(headless=not show_browser)
    context = browser.new_context(
        storage_state=str(state_path), locale="zh-CN", timezone_id="Asia/Shanghai"
    )
    return playwright, browser, context


@platform_locked(AIR_PLATFORM)
def download_text_report(
    *,
    state_path: Path,
    output_path: Path,
    parent_labels: Sequence[str],
    report_labels: Sequence[str],
    intermediate_labels: Sequence[str] | None = None,
    start_date: date,
    end_date: date,
    verity_state: str,
    show_browser: bool,
    station_codes: Sequence[str] | None = None,
    station_names: Sequence[str] | None = None,
    ns_type: str | None = None,
    select_hourly: bool = False,
    select_daily: bool = False,
    hourly_window: bool = False,
    hourly_start_hour: int = 1,
    hourly_end_hour: int = 7,
    direct_report_path: str | None = None,
) -> Path:
    if select_hourly and select_daily:
        raise DailyChartError("小时值和日均值不能同时选择。")
    if not state_path.is_file():
        raise DailyChartError("尚未找到登录会话，请先在主菜单选择功能6。")
    playwright, browser, context = _open_authenticated_context(state_path, show_browser)
    page = context.new_page()
    try:
        def open_report_from_navigation() -> Page | Frame:
            response = page.goto(
                ROOT_URL, wait_until="domcontentloaded", timeout=45_000
            )
            page.wait_for_timeout(1_500)
            if response is None or "/Home/LogOn" in page.url:
                raise DailyChartError("登录会话已失效，请先在主菜单选择功能6重新登录。")
            if not response.ok or "/Home/Page500" in page.url:
                raise DailyChartError(
                    f"平台首页当前不可用（HTTP {response.status}）。"
                )
            _click_first_text(page, parent_labels)
            if intermediate_labels:
                _click_first_text(page, intermediate_labels)
            if any("同比" in label for label in report_labels):
                return _click_comparison_report_tab(page, report_labels)
            _click_first_text(page, report_labels)
            if select_hourly:
                _select_hourly_tab(page)
            elif select_daily:
                _select_daily_tab(page)
            return _find_report_scope(
                page,
                preferred_url_fragment=(
                    "/Page/StationSearchHourQuery"
                    if select_hourly
                    else (
                        "/Page/StationSearchDayQuery"
                        if select_daily
                        else None
                    )
                ),
            )

        if direct_report_path:
            direct_url = f"{ROOT_URL.rstrip('/')}/{direct_report_path.lstrip('/')}"
            report_response = page.goto(
                direct_url, wait_until="domcontentloaded", timeout=45_000
            )
            if report_response is None or "/Home/LogOn" in page.url:
                raise DailyChartError("登录会话已失效，请先在主菜单选择功能6重新登录。")
            if report_response.status >= 500 or "/Home/Page500" in page.url:
                # 小时报表直达页偶发502；同一会话从首页菜单进入通常可正常加载。
                scope = open_report_from_navigation()
            elif not report_response.ok:
                raise DailyChartError(
                    "平台打开报表直达页失败"
                    f"（HTTP {report_response.status}）：{direct_report_path}。"
                )
            else:
                scope = _find_report_scope(
                    page,
                    preferred_url_fragment=f"/{direct_report_path.lstrip('/')}",
                    require_compare_dates=any(
                        "同比" in label for label in report_labels
                    ),
                    timeout_seconds=25,
                )
        else:
            scope = open_report_from_navigation()
        return _query_and_export(
            page=page,
            scope=scope,
            output_path=output_path,
            start_date=start_date,
            end_date=end_date,
            verity_state=verity_state,
            station_codes=station_codes,
            station_names=station_names,
            ns_type=ns_type,
            hourly_window=hourly_window,
            hourly_start_hour=hourly_start_hour,
            hourly_end_hour=hourly_end_hour,
        )
    except Exception:
        try:
            page.screenshot(path=str(output_path.with_suffix(".页面诊断.png")), full_page=True)
            output_path.with_suffix(".页面诊断.html").write_text(
                page.content(), encoding="utf-8"
            )
        except Exception:
            pass
        raise
    finally:
        context.close()
        browser.close()
        playwright.stop()


def select_target_stations(
    national_stations: Sequence[dict[str, str]]
) -> tuple[list[str], list[str]]:
    by_name: dict[str, str] = {}
    for item in national_stations:
        name = str(item["name"]).strip()
        if name in TARGET_STATIONS:
            if name in by_name:
                raise DailyChartError(f"全国国控清单中“{name}”重复。")
            by_name[name] = str(item["code"]).strip()
    missing = [name for name in TARGET_STATIONS if name not in by_name]
    if missing:
        raise DailyChartError(f"全国国控清单缺少景德镇站点：{'、'.join(missing)}。")
    names = list(TARGET_STATIONS)
    return [by_name[name] for name in names], names


def select_all_national_stations(
    national_stations: Sequence[dict[str, str]],
) -> tuple[list[str], list[str]]:
    """返回全省国控站清单，并阻止重复代码或重复站名进入小时质控。"""

    codes = [str(item["code"]).strip() for item in national_stations]
    names = [str(item["name"]).strip() for item in national_stations]
    if len(codes) != EXPECTED_NATIONAL_STATION_COUNT:
        raise DailyChartError(
            f"国控站数量为{len(codes)}，应为{EXPECTED_NATIONAL_STATION_COUNT}，"
            "无法开展全省站点小时交叉质控。"
        )
    if len(set(codes)) != len(codes):
        raise DailyChartError("全国国控站清单存在重复代码，已停止小时交叉质控。")
    if len(set(names)) != len(names):
        raise DailyChartError("全国国控站清单存在重复站名，已停止小时交叉质控。")
    return codes, names


def _station_hourly_qc_spike(
    value: float,
    *,
    peer_values: Sequence[float],
    neighbor_values: Sequence[float],
) -> tuple[bool, list[str], float | None, float | None]:
    """识别需复核的孤立数值尖峰，不把结果直接当作无效数据。"""

    peer_median = float(median(peer_values)) if len(peer_values) >= 2 else None
    neighbor_median = (
        float(median(neighbor_values)) if len(neighbor_values) >= 2 else None
    )

    def exceeds(reference: float | None) -> bool:
        return bool(
            reference is not None
            and value >= STATION_HOURLY_QC_SPIKE_MINIMUM
            and value - reference >= STATION_HOURLY_QC_SPIKE_JUMP
            and value >= max(
                STATION_HOURLY_QC_SPIKE_MINIMUM,
                reference * STATION_HOURLY_QC_SPIKE_RATIO,
            )
        )

    spatial = exceeds(peer_median)
    temporal = exceeds(neighbor_median)
    reasons: list[str] = []
    if value >= STATION_HOURLY_QC_EXTREME_VALUE:
        reasons.append("超过极端量级阈值")
    if spatial:
        reasons.append("显著高于同城其他站")
    if temporal:
        reasons.append("显著高于本站相邻小时")
    # 普通尖峰同时要求空间和时间两方面均异常；超过1000的极端值单独报警。
    triggered = value >= STATION_HOURLY_QC_EXTREME_VALUE or (spatial and temporal)
    return triggered, reasons, peer_median, neighbor_median


def assess_city_daily_with_station_hours(
    daily: dict[str, dict[date, dict[str, float | None]]],
    hourly_path: Path,
    *,
    target_date: date,
    expected_station_names: Sequence[str],
) -> dict[str, object]:
    """用全省国控站自然日01时至次日00时PM2.5交叉核对城市日值。

    平台小时时标表示前1小时的截止时刻；因此自然日使用当日01时
    至次日00时共24个时标。先计算各站有效小时均值，再取同城站均值。纯数字尖峰
    同时做空间和时间比对，但只列为复核项；程序绝不自动剔除或改写城市日值。
    """

    expected_names = list(expected_station_names)
    if len(set(expected_names)) != len(expected_names):
        raise DailyChartError("小时质控的预期站点清单存在重复站名。")
    expected_set = set(expected_names)
    window_start = datetime.combine(target_date, time(hour=1))
    window_end = datetime.combine(target_date + timedelta(days=1), time(hour=0))
    expected_hours = [window_start + timedelta(hours=offset) for offset in range(24)]
    expected_hour_set = set(expected_hours)

    matrix = read_xls_matrix(hourly_path)
    header_index, headers = _find_header_row(
        matrix, ("城市", "站点", "时间", "PM2.5")
    )
    city_index = _column_index(headers, ("城市",))
    station_index = _column_index(headers, ("站点",))
    time_index = _column_index(headers, ("时间",))
    pm25_index = _column_index(headers, ("PM2.5",))

    station_values: dict[str, dict[datetime, float | None]] = {
        station: {} for station in expected_names
    }
    station_cities: dict[str, set[str]] = {
        station: set() for station in expected_names
    }
    rejected_flagged: list[dict[str, object]] = []
    structural_alerts: list[dict[str, object]] = []
    unexpected_stations: set[str] = set()

    for row in matrix[header_index + 1 :]:
        if max(city_index, station_index, time_index, pm25_index) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_hourly_time(row[time_index])
        if observation_time not in expected_hour_set:
            continue
        if station not in expected_set:
            if station:
                unexpected_stations.add(station)
            continue
        city = str(row[city_index]).strip()
        if city in CITY_SET:
            station_cities[station].add(city)
        if observation_time in station_values[station]:
            structural_alerts.append(
                {
                    "city": city or "未识别",
                    "type": "duplicate_hour",
                    "message": f"{station} {observation_time:%Y-%m-%d %H}:00出现重复记录。",
                }
            )
            continue
        raw_value = row[pm25_index]
        value = parse_hourly_heatmap_number(raw_value)
        station_values[station][observation_time] = value
        if value is None and str(raw_value or "").strip():
            rejected_flagged.append(
                {
                    "city": city,
                    "station": station,
                    "time": observation_time.isoformat(),
                    "raw_value": str(raw_value),
                    "reason": "平台带标值或非纯数值，不进入复算",
                }
            )

    if unexpected_stations:
        structural_alerts.append(
            {
                "city": "全省",
                "type": "unexpected_station",
                "message": "小时报表出现未选择站点：" + "、".join(sorted(unexpected_stations)),
            }
        )

    station_city: dict[str, str] = {}
    for station in expected_names:
        cities = station_cities[station]
        if len(cities) == 1:
            station_city[station] = next(iter(cities))
        elif not cities:
            structural_alerts.append(
                {
                    "city": "未识别",
                    "type": "missing_station",
                    "message": f"小时报表未找到国控站“{station}”。",
                }
            )
        else:
            structural_alerts.append(
                {
                    "city": "、".join(sorted(cities)),
                    "type": "station_city_conflict",
                    "message": f"国控站“{station}”在小时报表中对应多个城市。",
                }
            )

    city_stations: dict[str, list[str]] = defaultdict(list)
    for station, city in station_city.items():
        city_stations[city].append(station)

    suspicious_hours: list[dict[str, object]] = []
    suspicious_keys: set[tuple[str, datetime]] = set()
    for station, city in station_city.items():
        for observation_time, raw_value in station_values[station].items():
            if raw_value is None:
                continue
            peer_values = [
                float(peer_value)
                for peer in city_stations[city]
                if peer != station
                for peer_value in [station_values[peer].get(observation_time)]
                if peer_value is not None
            ]
            neighbor_values = [
                float(neighbor_value)
                for offset in (-2, -1, 1, 2)
                for neighbor_value in [
                    station_values[station].get(
                        observation_time + timedelta(hours=offset)
                    )
                ]
                if neighbor_value is not None
            ]
            triggered, reasons, peer_median, neighbor_median = _station_hourly_qc_spike(
                float(raw_value),
                peer_values=peer_values,
                neighbor_values=neighbor_values,
            )
            if not triggered:
                continue
            suspicious_keys.add((station, observation_time))
            suspicious_hours.append(
                {
                    "city": city,
                    "station": station,
                    "time": observation_time.isoformat(),
                    "value": float(raw_value),
                    "same_city_peer_median": peer_median,
                    "station_neighbor_median": neighbor_median,
                    "reasons": reasons,
                    "decision": "仅标记并提示复核，不影响出图，未自动剔除",
                }
            )

    station_summaries: list[dict[str, object]] = []
    raw_station_means: dict[str, float] = {}
    screened_station_means: dict[str, float] = {}
    for station in expected_names:
        city = station_city.get(station)
        rows = station_values[station]
        missing_hours = [item for item in expected_hours if item not in rows]
        raw_values = [float(value) for value in rows.values() if value is not None]
        screened_values = [
            float(value)
            for observation_time, value in rows.items()
            if value is not None and (station, observation_time) not in suspicious_keys
        ]
        if len(raw_values) >= STATION_HOURLY_QC_MIN_VALID_HOURS:
            raw_station_means[station] = fmean(raw_values)
        if len(screened_values) >= STATION_HOURLY_QC_MIN_VALID_HOURS:
            screened_station_means[station] = fmean(screened_values)
        if missing_hours:
            structural_alerts.append(
                {
                    "city": city or "未识别",
                    "type": "missing_hours",
                    "message": (
                        f"{station}缺少{len(missing_hours)}条小时记录，"
                        f"首个缺失为{missing_hours[0]:%H}:00。"
                    ),
                }
            )
        if len(raw_values) < STATION_HOURLY_QC_MIN_VALID_HOURS:
            structural_alerts.append(
                {
                    "city": city or "未识别",
                    "type": "insufficient_valid_hours",
                    "message": (
                        f"{station}只有{len(raw_values)}个有效PM2.5小时值，"
                        f"少于{STATION_HOURLY_QC_MIN_VALID_HOURS}个。"
                    ),
                }
            )
        station_summaries.append(
            {
                "city": city,
                "station": station,
                "row_count": len(rows),
                "valid_hour_count": len(raw_values),
                "screened_valid_hour_count": len(screened_values),
                "raw_station_mean": round(raw_station_means[station], 4)
                if station in raw_station_means
                else None,
                "screened_station_mean_for_diagnosis_only": round(
                    screened_station_means[station], 4
                )
                if station in screened_station_means
                else None,
            }
        )

    alerts = list(structural_alerts)
    city_checks: list[dict[str, object]] = []
    for city in CITY_NAMES.values():
        stations = city_stations.get(city, [])
        raw_means = [raw_station_means[item] for item in stations if item in raw_station_means]
        screened_means = [
            screened_station_means[item]
            for item in stations
            if item in screened_station_means
        ]
        raw_city_mean = fmean(raw_means) if raw_means else None
        screened_city_mean = fmean(screened_means) if screened_means else None
        direct_value = daily.get(city, {}).get(target_date, {}).get("pm25")
        direct_number = float(direct_value) if direct_value is not None else None
        raw_difference = (
            raw_city_mean - direct_number
            if raw_city_mean is not None and direct_number is not None
            else None
        )
        city_suspicious = [item for item in suspicious_hours if item["city"] == city]
        city_structural = [item for item in structural_alerts if item["city"] == city]
        if direct_number is None:
            alerts.append(
                {
                    "city": city,
                    "type": "missing_direct_daily",
                    "message": f"平台城市日值缺少{city} {target_date} PM2.5。",
                }
            )
        elif raw_city_mean is None:
            alerts.append(
                {
                    "city": city,
                    "type": "cannot_recompute",
                    "message": f"{city}有效站点不足，无法从小时值复算城市日值。",
                }
            )
        elif abs(raw_difference) > STATION_HOURLY_QC_DAILY_TOLERANCE:
            alerts.append(
                {
                    "city": city,
                    "type": "daily_mismatch",
                    "message": (
                        f"{city}平台PM2.5日值{direct_number:g}，"
                        f"站点小时值复算{raw_city_mean:.2f}，"
                        f"差值{raw_difference:+.2f}超过容差。"
                    ),
                }
            )
        if city_suspicious:
            alerts.append(
                {
                    "city": city,
                    "type": "suspicious_numeric_hours",
                    "message": f"{city}发现{len(city_suspicious)}条孤立异常高小时数值。",
                }
            )
        has_city_alert = bool(
            city_structural
            or city_suspicious
            or direct_number is None
            or raw_city_mean is None
            or (
                raw_difference is not None
                and abs(raw_difference) > STATION_HOURLY_QC_DAILY_TOLERANCE
            )
        )
        city_checks.append(
            {
                "city": city,
                "station_count": len(stations),
                "valid_station_mean_count": len(raw_means),
                "direct_city_daily_pm25": direct_number,
                "recomputed_from_all_numeric_hours": round(raw_city_mean, 4)
                if raw_city_mean is not None
                else None,
                "difference_recomputed_minus_direct": round(raw_difference, 4)
                if raw_difference is not None
                else None,
                "diagnostic_mean_after_suspect_exclusion": round(screened_city_mean, 4)
                if screened_city_mean is not None
                else None,
                "suspicious_numeric_hour_count": len(city_suspicious),
                "credibility": "需复核" if has_city_alert else "可信",
            }
        )

    # 全省/未识别类结构问题也只记录为复核证据，不阻断出图。
    report = {
        "status": "review_required_but_output_allowed" if alerts else "passed",
        "blocks_output": False,
        "target_date": target_date.isoformat(),
        "source_file": str(hourly_path.resolve()),
        "policy": {
            "scope": "全省十五五国控站统计日01时至次日00时PM2.5",
            "window_start": window_start.isoformat(),
            "window_end": window_end.isoformat(),
            "hour_label_semantics": "整点时标为前1小时的截止时刻",
            "station_daily_method": "每站有效小时算术平均",
            "city_daily_method": "各有效站日均值的算术平均",
            "minimum_valid_hours_per_station": STATION_HOURLY_QC_MIN_VALID_HOURS,
            "daily_comparison_tolerance": STATION_HOURLY_QC_DAILY_TOLERANCE,
            "numeric_spike_method": "同城同小时空间中位数＋本站相邻小时中位数",
            "automatic_exclusion": False,
            "reviewed_value_priority": True,
        },
        "alert_count": len(alerts),
        "alerts": alerts,
        "suspicious_numeric_hour_count": len(suspicious_hours),
        "suspicious_numeric_hours": suspicious_hours,
        "rejected_flagged_count": len(rejected_flagged),
        "rejected_flagged_values": rejected_flagged,
        "city_checks": city_checks,
        "station_summaries": station_summaries,
    }
    return report


def target_daily_is_complete(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
) -> bool:
    return all(
        all(
            daily.get(city, {}).get(target_date, {}).get(pollutant) is not None
            for pollutant in ("pm25", "o3", "aqi")
        )
        for city in CITY_NAMES.values()
    )


def replace_target_daily_with_reviewed(
    daily: dict[str, dict[date, dict[str, float | None]]],
    reviewed_target: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
) -> None:
    if not target_daily_is_complete(reviewed_target, target_date=target_date):
        raise DailyChartError("同日审核城市日值不完整，不能替换原始日值。")
    for city in CITY_NAMES.values():
        daily.setdefault(city, {})[target_date] = dict(reviewed_target[city][target_date])


def write_station_hourly_daily_quality_control(
    run_dir: Path,
    report: dict[str, object],
) -> tuple[Path, Path]:
    """保存站点小时值交叉质控的明细和中文摘要。"""

    json_path = run_dir / "城市日值与站点小时值交叉质控记录.json"
    text_path = run_dir / "城市日值与站点小时值交叉质控结果.txt"
    json_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    status_labels = {
        "passed": "通过",
        "blocked": "需人工复核，已拦截出图",
        "resolved_by_reviewed": "原始值异常，但已改用完整审核值",
        "allowed_after_review": "发现异常，已由人工复核放行",
        "review_required_but_output_allowed": "发现异常，仅提示复核，不影响出图",
    }
    lines = [
        "城市日值与国控站小时值交叉质控结果",
        f"统计日：{report['target_date']}",
        f"状态：{status_labels.get(str(report.get('status')), str(report.get('status')))}",
        "原则：异常小时只标记、不自动删除；质控仅供复核，不影响出图。",
        f"异常数值小时：{report.get('suspicious_numeric_hour_count', 0)}条",
        f"平台带标/非纯数值：{report.get('rejected_flagged_count', 0)}条",
    ]
    lines.append("当日出图值：来自“所有地市日数据更新”台账中的原始（实况）值。")
    for check in report.get("city_checks", []):
        lines.append(
            f"{check['city']}：直下载{check['direct_city_daily_pm25']}，"
            f"小时复算{check['recomputed_from_all_numeric_hours']}，"
            f"诊断性剔除后{check['diagnostic_mean_after_suspect_exclusion']}，"
            f"判定{check['credibility']}。"
        )
    for item in report.get("suspicious_numeric_hours", []):
        lines.append(
            f"需复核：{item['city']} {item['station']} {item['time']} "
            f"PM2.5={item['value']:g}；{'、'.join(item['reasons'])}。"
        )
    for item in report.get("alerts", []):
        lines.append(f"质控提示：{item['message']}")
    text_path.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return json_path, text_path


def new_run_directory(output_root: Path, output_date: date) -> Path:
    day_dir = output_root.expanduser().resolve() / output_date.isoformat()
    stamp = datetime.now(SHANGHAI).strftime("%Y%m%d_%H%M%S")
    run_dir = day_dir / stamp
    suffix = 1
    while run_dir.exists():
        suffix += 1
        run_dir = day_dir / f"{stamp}_{suffix}"
    run_dir.mkdir(parents=True, exist_ok=False)
    return run_dir


def daily_download_directory(run_dir: Path) -> Path:
    """返回统一下载目录，并兼容单次旧归档的“原始下载”命名。"""
    destination = run_dir / DOWNLOAD_DIRECTORY_NAME
    legacy = run_dir / "原始下载"
    if legacy.is_dir() and not destination.exists():
        legacy.rename(destination)
    destination.mkdir(parents=True, exist_ok=True)
    return destination


def node_executable() -> str:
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
    if bundled.is_file():
        return str(bundled)
    found = shutil.which("node")
    if found:
        return found
    raise DailyChartError("没有找到 Node.js 运行环境，无法生成 Excel 图表。")


def run_builder(
    payload_path: Path,
    output_dir: Path,
    *,
    output_date: date | None = None,
    manual_screenshot: bool = False,
) -> None:
    if not BUILDER.is_file():
        raise DailyChartError(f"缺少 Excel 生成器：{BUILDER}")
    if not TEMPLATE_PATH.is_file():
        raise DailyChartError(f"缺少原始 Excel 出图模板：{TEMPLATE_PATH}")
    environment = os.environ.copy()
    environment["TEMPLATE_MODE"] = "update"
    environment["TEMPLATE_XLSX"] = str(TEMPLATE_PATH.resolve())
    environment["TEMPLATE_PAYLOAD"] = str(payload_path.resolve())
    environment["TEMPLATE_OUTPUT_DIR"] = str(output_dir.resolve())
    if output_date is not None:
        environment["TEMPLATE_OUTPUT_DATE"] = output_date.isoformat()
    if manual_screenshot:
        environment["TEMPLATE_SKIP_RENDER"] = "1"
    environment["NODE_PATH"] = str((CHART_RUNTIME / "node_modules").resolve())
    completed = subprocess.run(
        [node_executable(), str(BUILDER)],
        cwd=PROJECT,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    (output_dir / "原模板更新日志.txt").write_text(
        completed.stdout + completed.stderr, encoding="utf-8"
    )
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()
        raise DailyChartError(f"原始 Excel 模板更新失败：{detail[-600:]}")


def run_native_excel_update(
    payload_path: Path, output_dir: Path, *, output_date: date
) -> tuple[Path, str]:
    """用桌面版 Microsoft Excel 更新原模板、重算并原生导出5张图片。"""
    if not NATIVE_EXCEL_UPDATER.is_file():
        raise DailyChartError(f"缺少 Excel 原生更新器：{NATIVE_EXCEL_UPDATER}")
    if not TEMPLATE_PATH.is_file():
        raise DailyChartError(f"缺少原始 Excel 出图模板：{TEMPLATE_PATH}")

    output_path = output_dir / f"空气质量模板更新_{output_date}.xlsx"
    shutil.copy2(TEMPLATE_PATH, output_path)

    environment = os.environ.copy()
    environment.update(
        {
            "SHEET_CITY_DAILY": "所有地市日数据更新",
            "SHEET_HOURLY_SOURCE": "国控点小时数据更新",
            "SHEET_TRANSFER": "年累计月累计结果 (中转)",
            "SHEET_ACCUMULATION": "年累计月累计结果",
            "SHEET_HOURLY_RESULT": "国控站点逐小时结果",
            "SHEET_PM25": "PM2.5全省排名",
            "SHEET_O3": "O3全省排名",
            "TARGET_CITY": "景德镇市",
            "PROVINCE_NAME": "江西省",
            "PM25_TITLE_SUFFIX": "全省PM2.5排名",
            "O3_TITLE_SUFFIX": "全省O3排名",
            "IMG_YEAR": str((output_dir / f"年累计_{output_date}.png").resolve()),
            "IMG_MONTH": str((output_dir / f"月累计_{output_date}.png").resolve()),
            "IMG_HOURLY": str((output_dir / f"小时热力图_{output_date}.png").resolve()),
            "IMG_PM25": str(
                (output_dir / f"PM2.5全省排名_{output_date}.png").resolve()
            ),
            "IMG_O3": str((output_dir / f"O3全省排名_{output_date}.png").resolve()),
        }
    )
    completed = subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(NATIVE_EXCEL_UPDATER.resolve()),
            "-WorkbookPath",
            str(output_path.resolve()),
            "-PayloadPath",
            str(payload_path.resolve()),
        ],
        cwd=PROJECT,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    (output_dir / "Excel原生更新日志.txt").write_text(
        completed.stdout + completed.stderr, encoding="utf-8"
    )
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()
        raise DailyChartError(f"Excel 原生更新失败：{detail[-1200:]}")

    required = [
        output_path,
        output_dir / f"年累计_{output_date}.png",
        output_dir / f"月累计_{output_date}.png",
        output_dir / f"小时热力图_{output_date}.png",
        output_dir / f"PM2.5全省排名_{output_date}.png",
        output_dir / f"O3全省排名_{output_date}.png",
    ]
    missing = [path.name for path in required if not path.is_file()]
    if missing:
        raise DailyChartError(f"Excel 原生输出缺少文件：{'、'.join(missing)}")
    return output_path, "Microsoft Excel"


def _set_xml_cell(row: ET.Element, column: str, value: object) -> None:
    """写入单元格值但保留原单元格样式。"""
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    cell = next((item for item in row.findall(f"{{{ns}}}c") if item.get("r") == f"{column}{row.get('r')}"), None)
    if cell is None:
        cell = ET.SubElement(row, f"{{{ns}}}c", {"r": f"{column}{row.get('r')}"})
    for child in list(cell):
        cell.remove(child)
    if isinstance(value, str):
        cell.set("t", "inlineStr")
        inline = ET.SubElement(cell, f"{{{ns}}}is")
        text = ET.SubElement(inline, f"{{{ns}}}t")
        text.text = value
    else:
        cell.attrib.pop("t", None)
        value_node = ET.SubElement(cell, f"{{{ns}}}v")
        value_node.text = str(value)


def _direct_template_output(payload_path: Path, output_dir: Path) -> Path:
    """复制原始模板，只修改第一张表的结果单元格，保留其余 OOXML 对象。"""
    payload = json.loads(payload_path.read_text(encoding="utf-8"))
    output_name = f"空气质量模板更新_{payload['daily']['date']}.xlsx"
    output_path = output_dir / output_name
    shutil.copy2(TEMPLATE_PATH, output_path)
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns)

    def period_title(section: dict[str, object]) -> str:
        def cn(value: str) -> str:
            current = date.fromisoformat(value)
            return f"{current.year}年{current.month}月{current.day}日"
        return f"{cn(str(section['start_date']))}~{cn(str(section['end_date']))}"

    def write_section(root: ET.Element, section: dict[str, object], start_row: int, highlight_row: int) -> None:
        base_cities = [row for row in section["rows"] if row["city"] != "江西省"]
        for item in base_cities:
            item["pm25_growth"] = round((float(item["pm25_current"]) - float(item["pm25_prior"])) / float(item["pm25_prior"]) * 100, 1)
            item["good_change"] = round(float(item["good_current"]) - float(item["good_prior"]), 1)
        cities = sorted(
            base_cities,
            key=lambda row: (float(row["pm25_current"]), row["city"] != "景德镇市"),
        )
        def rank(rows: list[dict[str, object]], field: str, value: object, descending: bool = False) -> int:
            numeric = [float(item[field]) for item in rows]
            current = float(value)
            return 1 + sum((item > current if descending else item < current) for item in numeric)
        province = next(row for row in section["rows"] if row["city"] == "江西省")
        province["pm25_growth"] = round((float(province["pm25_current"]) - float(province["pm25_prior"])) / float(province["pm25_prior"]) * 100, 1)
        province["good_change"] = round(float(province["good_current"]) - float(province["good_prior"]), 1)
        rows = {int(item.get("r")): item for item in root.findall(f".//{{{ns}}}sheetData/{{{ns}}}row")}
        first_row = start_row + 3
        last_city_row = first_row + 10
        for row_index in range(first_row, last_city_row + 1):
            row = rows[row_index]
            source = cities[row_index - first_row]
            values = {
                "D": source["city"], "E": float(source["pm25_current"]), "F": rank(cities, "pm25_current", source["pm25_current"]),
                "G": float(source["pm25_prior"]), "H": float(source["pm25_growth"]), "I": rank(cities, "pm25_growth", source["pm25_growth"]),
                "J": float(source["good_current"]), "K": rank(cities, "good_current", source["good_current"], True), "L": float(source["good_prior"]),
                "M": float(source["good_change"]), "N": rank(cities, "good_change", source["good_change"], True), "O": int(source["pollution_days"]),
            }
            for column, value in values.items():
                _set_xml_cell(row, column, value)
            # 模板中的黄色景德镇行是固定样式；把这组样式随景德镇数据移动。
            if source["city"] == "景德镇市" or row_index == highlight_row:
                template_rows = rows[highlight_row] if source["city"] == "景德镇市" else rows[first_row]
                for column in "DEFGHIJKLMNO":
                    template_cell = next(c for c in template_rows.findall(f"{{{ns}}}c") if c.get("r") == f"{column}{template_rows.get('r')}")
                    target_cell = next(c for c in row.findall(f"{{{ns}}}c") if c.get("r") == f"{column}{row.get('r')}")
                    if "s" in template_cell.attrib:
                        target_cell.set("s", template_cell.get("s"))
        province_row = last_city_row + 1
        row = rows[province_row]
        values = {
            "D": province["city"], "E": float(province["pm25_current"]), "F": "", "G": float(province["pm25_prior"]),
            "H": float(province["pm25_growth"]), "I": "", "J": float(province["good_current"]), "K": "",
            "L": float(province["good_prior"]), "M": float(province["good_change"]), "N": "", "O": int(province["pollution_days"]),
        }
        for column, value in values.items():
            _set_xml_cell(row, column, value)
        _set_xml_cell(rows[start_row], "D", period_title(section))
        current_year = int(section["current_year"])
        prior_year = int(section["prior_year"])
        for column, label in {"E": f"{current_year}年累计", "G": f"{prior_year}年同期", "J": f"{current_year}年累计", "L": f"{prior_year}年同期"}.items():
            _set_xml_cell(rows[start_row + 2], column, label)
        note = (
            f"备注：{current_year}年当前值按本月原始、每月1—9日上月也原始、"
            f"10日起上月及更早审核的口径合并计算；{prior_year}年同期采用剔沙审核报表。"
        )
        _set_xml_cell(rows[province_row + 1], "D", note)

    with zipfile.ZipFile(output_path, "r") as source:
        members = {name: source.read(name) for name in source.namelist()}
    root = ET.fromstring(members["xl/worksheets/sheet1.xml"])
    write_section(root, payload["year"], 37, 41)
    write_section(root, payload["month"], 101, 105)
    members["xl/worksheets/sheet1.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    def sheet_rows(sheet_root: ET.Element) -> dict[int, ET.Element]:
        return {int(item.get("r")): item for item in sheet_root.findall(f".//{{{ns}}}sheetData/{{{ns}}}row")}

    def excel_serial(value: str) -> float:
        return float((date.fromisoformat(value) - date(1899, 12, 30)).days)

    def patch_hourly() -> None:
        hourly_root = ET.fromstring(members["xl/worksheets/sheet3.xml"])
        rows = sheet_rows(hourly_root)
        hourly = payload["hourly"]
        _set_xml_cell(rows[3], "D", excel_serial(str(hourly["start_date"])))
        _set_xml_cell(rows[3], "AB", excel_serial(str(hourly["end_date"])))
        for index, hour in enumerate(hourly["hours"], start=4):
            _set_xml_cell(rows[4], chr(64 + index) if index <= 26 else "A" + chr(64 + index - 26), hour["label"])
        columns = [chr(64 + i) if i <= 26 else "A" + chr(64 + i - 26) for i in range(4, 35)]
        first_rows = {"PM2.5": 5, "PM10": 10, "SO2": 15, "NO2": 20, "CO": 25, "O3": 30}
        for pollutant, first_row in first_rows.items():
            for offset, record in enumerate(hourly["pollutants"][pollutant]):
                row = rows[first_row + offset]
                _set_xml_cell(row, "C", record["station"])
                for column, value in zip(columns, record["values"]):
                    _set_xml_cell(row, column, "" if value is None else float(value))
        members["xl/worksheets/sheet3.xml"] = ET.tostring(hourly_root, encoding="utf-8", xml_declaration=True)

    def patch_ranking(sheet_file: str, pollutant: str, first_row: int, title_cell: str, helper_row: int) -> None:
        ranking_root = ET.fromstring(members[sheet_file])
        rows = sheet_rows(ranking_root)
        key = "pm25" if pollutant == "PM2.5" else "o3"
        ranked = sorted(
            [(row, index) for index, row in enumerate(payload["daily"]["rows"])],
            key=lambda item: (
                float(item[0][key]),
                0 if item[0]["city"] == "景德镇市" else 1,
                item[1],
            ),
        )
        values = [float(item[0][key]) for item in ranked]
        for offset, (item, _) in enumerate(ranked):
            rank = 1 + sum(value < float(item[key]) for value in values)
            row = rows[first_row + offset]
            _set_xml_cell(row, "A", rank); _set_xml_cell(row, "B", item["city"]); _set_xml_cell(row, "C", float(item[key]))
            classes = [0.0] * 6
            thresholds = [35, 75, 115, 150, 250] if pollutant == "PM2.5" else [100, 160, 215, 265, 800]
            class_index = next((i for i, threshold in enumerate(thresholds) if float(item[key]) <= threshold), 5)
            classes[class_index] = float(item[key])
            for column, value in zip("EFGHIJKLM", [rank, item["city"], float(item[key]), *classes]):
                _set_xml_cell(row, column, value)
        _set_xml_cell(rows[int(title_cell[1:])], title_cell[0], f"{payload['daily']['date'].replace('-', '年', 1).replace('-', '月', 1)}日")
        helper = rows[helper_row]
        for column, (item, _) in zip([chr(81 + i) for i in range(11)], ranked):
            _set_xml_cell(helper, column, 1 + sum(value < float(item[key]) for value in values))
        helper_values = rows[helper_row + 1]
        for column, (item, _) in zip([chr(81 + i) for i in range(11)], ranked):
            _set_xml_cell(helper_values, column, float(item[key]))
        if pollutant == "PM2.5":
            for offset, item in enumerate(payload["daily"]["rows"], start=19):
                row = rows[offset]
                _set_xml_cell(row, "B", item["city"]); _set_xml_cell(row, "C", float(item["pm25"])); _set_xml_cell(row, "D", 1 + sum(value < float(item["pm25"]) for value in values))
        members[sheet_file] = ET.tostring(ranking_root, encoding="utf-8", xml_declaration=True)

    patch_hourly()
    patch_ranking("xl/worksheets/sheet8.xml", "PM2.5", 3, "B16", 24)
    patch_ranking("xl/worksheets/sheet12.xml", "O3", 5, "B18", 28)
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as target:
        for name, content in members.items():
            target.writestr(name, content)
    (output_dir / "原模板直接复制写入日志.txt").write_text(
        "已直接复制原始 hbk 模板，仅修改第一张表的年/月累计数据、排序和景德镇行样式。\n",
        encoding="utf-8",
    )
    return output_path


def _crop_ranking_content(source: Image.Image) -> Image.Image:
    """按实际图表内容收紧排名截图，同时保留少量白色安全边距。"""
    border = 5
    if source.width <= border * 2 or source.height <= border * 2:
        raise DailyChartError("排名截图尺寸异常，无法识别图表范围。")

    # Excel 导出的最外圈带有一像素边框，先忽略边框再寻找非白内容。
    rgb_source = source.convert("RGB")
    inner = rgb_source.crop(
        (border, border, source.width - border, source.height - border)
    ).convert("L")
    mask = inner.point(lambda value: 255 if value < 250 else 0)
    content_box = mask.getbbox()
    if content_box is None:
        raise DailyChartError("排名截图为空，无法识别图表范围。")

    # 只留防止抗锯齿边缘被切掉的窄安全边距；排名图应贴住实际内容，
    # 不能把 Excel 导出画布的大块白边带进最终 PNG。
    horizontal_padding = 12
    vertical_padding = 10
    desired_left = border + content_box[0] - horizontal_padding
    desired_top = border + content_box[1] - vertical_padding
    desired_right = border + content_box[2] + horizontal_padding
    desired_bottom = border + content_box[3] + vertical_padding

    # 当 Excel 图表内容靠近导出画布底边时，补足白边而不是继续压缩图片，
    # 确保城市名、排名和污染物数值下方始终保留完整空间。
    result = Image.new(
        "RGB",
        (desired_right - desired_left, desired_bottom - desired_top),
        "white",
    )
    source_left = max(border, desired_left)
    source_top = max(border, desired_top)
    source_right = min(source.width - border, desired_right)
    source_bottom = min(source.height - border, desired_bottom)
    result.paste(
        rgb_source.crop((source_left, source_top, source_right, source_bottom)),
        (source_left - desired_left, source_top - desired_top),
    )
    return result


def crop_ranking_pngs(output_dir: Path, output_date: date) -> None:
    """收紧正式 Excel 导出的两张排名图，不改变图表纵横比例。"""
    suffix = output_date.isoformat()
    for filename in (
        f"PM2.5全省排名_{suffix}.png",
        f"O3全省排名_{suffix}.png",
    ):
        path = output_dir / filename
        if not path.is_file():
            raise DailyChartError(f"缺少待裁剪截图：{filename}")
        with Image.open(path) as source:
            _crop_ranking_content(source).save(path)


def crop_rendered_pngs(output_dir: Path, output_date: date) -> None:
    """裁掉 Excel 表头，并收紧两张排名图的外围空白。"""
    suffix = output_date.isoformat()
    crop_specs = {
        f"年累计_{suffix}.png": (56, 34, 0, None),
        f"月累计_{suffix}.png": (56, 34, 0, None),
        f"小时热力图_{suffix}.png": (46, 25, 0, None),
    }
    for filename, (left, top, right, target_ratio) in crop_specs.items():
        path = output_dir / filename
        if not path.is_file():
            raise DailyChartError(f"缺少待裁剪截图：{filename}")
        with Image.open(path) as source:
            if source.width <= left + right or source.height <= top:
                raise DailyChartError(f"截图尺寸异常，无法裁剪：{filename}")
            cropped = source.crop((left, top, source.width - right, source.height))
            if target_ratio is not None:
                target_height = max(1, round(cropped.width / target_ratio))
                cropped = cropped.resize(
                    (cropped.width, target_height), Image.Resampling.LANCZOS
                )
            cropped.save(path)

    crop_ranking_pngs(output_dir, output_date)


def payload_from_sample(run_dir: Path) -> tuple[dict[str, object], date]:
    payload = json.loads(SAMPLE_PAYLOAD.read_text(encoding="utf-8"))
    target_date = date.fromisoformat(payload["daily"]["date"])
    payload["generated_at"] = datetime.now(SHANGHAI).isoformat()
    (run_dir / "样例说明.txt").write_text(
        "这是离线样例，仅用于核对 Excel 公式、版式和图表，不代表当日正式平台数据。\n",
        encoding="utf-8",
    )
    return payload, target_date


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
) -> dict[str, object]:
    """Build one payload from already prepared data for both online and offline modes."""
    year_start = date(target_date.year, 1, 1)
    month_start = date(target_date.year, target_date.month, 1)
    applied_daily_corrections = apply_city_daily_quality_corrections(
        daily, target_date=target_date
    )
    try:
        applied_excel_overrides = apply_excel_manual_overrides(
            daily,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH,
            target_date=target_date,
        )
    except CityDailyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc
    daily_quality_control = assess_city_daily_quality(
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
    write_station_hourly_daily_quality_control(
        run_dir, station_hourly_quality_control
    )
    write_city_daily_quality_control(run_dir, daily_quality_control)

    prior_year_rows = parse_dust_accumulation(prior_year_dust_path)
    prior_month_rows = parse_dust_accumulation(prior_month_dust_path)
    year_rows = build_accumulation_rows_from_daily(
        daily,
        prior_year_rows,
        start_date=year_start,
        end_date=target_date,
    )
    month_rows = build_accumulation_rows_from_daily(
        daily,
        prior_month_rows,
        start_date=month_start,
        end_date=target_date,
    )
    pm25_difference = build_jingdezhen_ganzhou_pm25_difference(
        daily,
        start_date=year_start,
        end_date=target_date,
    )
    payload_source_files = dict(source_files)
    payload_source_files.update(
        {
            "quality_corrections": (
                str(DAILY_QC_CORRECTIONS_PATH.resolve())
                if applied_daily_corrections
                else None
            ),
            "excel_ledger_manual_overrides": (
                str(CITY_DAILY_MANUAL_OVERRIDES_PATH.resolve())
                if applied_excel_overrides
                else None
            ),
            "prior_year_dust": str(prior_year_dust_path.resolve()),
            "prior_month_dust": str(prior_month_dust_path.resolve()),
        }
    )
    return {
        "generated_at": datetime.now(SHANGHAI).isoformat(),
        "data_mode": data_mode,
        "source_files": payload_source_files,
        "current_year_daily_periods": {
            "reviewed_start": reviewed_start.isoformat() if reviewed_start else None,
            "reviewed_end": reviewed_end.isoformat() if reviewed_end else None,
            "raw_start": raw_start.isoformat(),
            "raw_end": target_date.isoformat(),
            "previous_month_kept_raw": (
                decision_date.day <= PREVIOUS_MONTH_RAW_THROUGH_DAY
            ),
            "previous_month_raw_through_day": PREVIOUS_MONTH_RAW_THROUGH_DAY,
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
            "rows": build_daily_rows(daily, target_date=target_date),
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


def build_live_payload(
    *,
    target_date: date,
    run_dir: Path,
    state_path: Path,
    show_browser: bool,
    allow_daily_qc_alerts: bool = False,
    policy_date: date | None = None,
) -> dict[str, object]:
    # 每日归档按材料用途分类：平台下载件统一进入“下载数据”，
    # 工作簿、图片、计算台账和日志仍保留在本次归档外层。
    raw_dir = daily_download_directory(run_dir)

    try:
        excel_manual_import = import_excel_manual_overrides(
            project_dir=PROJECT,
            ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH,
            year=target_date.year,
        )
    except CityDailyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc

    year_start = date(target_date.year, 1, 1)
    month_start = date(target_date.year, target_date.month, 1)
    decision_date = policy_date or (target_date + timedelta(days=1))
    reviewed_end, raw_start = current_year_daily_periods(
        target_date, policy_date=decision_date
    )
    prior_year_start = date(target_date.year - 1, 1, 1)
    prior_target_date = previous_year_date(target_date)
    prior_month_start = previous_year_date(month_start)

    local_data_reuse: dict[str, object] = {}
    dust_report_path = "/Page/CityPollutantAnChangeNSD_Copy_2"
    try:
        print("  1/6 获取上年同期剔沙审核报表（本地优先，新标准）……")
        prior_year_dust_path, local_data_reuse["prior_year_dust"] = (
            acquire_official_report(
                index_path=DAILY_OFFICIAL_CACHE_INDEX_PATH,
                cache_root=DAILY_LOCAL_CACHE_ROOT,
                category="dust_reference",
                query=dust_reference_query(
                    report_type="prior_year_dust",
                    start_date=prior_year_start,
                    end_date=prior_target_date,
                ),
                destination=raw_dir
                / f"剔沙审核_新标准_年同期_{prior_year_start}_{prior_target_date}.xls",
                validator=lambda path: validate_dust_reference_export(
                    path,
                    start_date=prior_year_start,
                    end_date=prior_target_date,
                    structure_parser=parse_dust_accumulation,
                ),
                downloader=lambda destination: download_text_report(
                    state_path=state_path,
                    output_path=destination,
                    parent_labels=DUST_PARENT_LABELS,
                    intermediate_labels=DUST_CHILD_LABELS,
                    report_labels=DUST_REPORT_LABELS,
                    start_date=prior_year_start,
                    end_date=prior_target_date,
                    verity_state="1",
                    show_browser=show_browser,
                    ns_type=PRIOR_DUST_NS_TYPE,
                    direct_report_path=dust_report_path,
                ),
                manual_directory=DAILY_MANUAL_IMPORT_ROOT / "同比参考报表",
                historical_roots=[OUTPUT_ROOT],
            )
        )
        print("  2/6 获取上年同月剔沙审核报表（本地优先，新标准）……")
        prior_month_dust_path, local_data_reuse["prior_month_dust"] = (
            acquire_official_report(
                index_path=DAILY_OFFICIAL_CACHE_INDEX_PATH,
                cache_root=DAILY_LOCAL_CACHE_ROOT,
                category="dust_reference",
                query=dust_reference_query(
                    report_type="prior_month_dust",
                    start_date=prior_month_start,
                    end_date=prior_target_date,
                ),
                destination=raw_dir
                / f"剔沙审核_新标准_月同期_{prior_month_start}_{prior_target_date}.xls",
                validator=lambda path: validate_dust_reference_export(
                    path,
                    start_date=prior_month_start,
                    end_date=prior_target_date,
                    structure_parser=parse_dust_accumulation,
                ),
                downloader=lambda destination: download_text_report(
                    state_path=state_path,
                    output_path=destination,
                    parent_labels=DUST_PARENT_LABELS,
                    intermediate_labels=DUST_CHILD_LABELS,
                    report_labels=DUST_REPORT_LABELS,
                    start_date=prior_month_start,
                    end_date=prior_target_date,
                    verity_state="1",
                    show_browser=show_browser,
                    ns_type=PRIOR_DUST_NS_TYPE,
                    direct_report_path=dust_report_path,
                ),
                manual_directory=DAILY_MANUAL_IMPORT_ROOT / "同比参考报表",
                historical_roots=[OUTPUT_ROOT],
            )
        )
    except (OfficialReportCacheError, DailyOfficialValidationError) as exc:
        raise DailyChartError(str(exc)) from exc

    # “所有地市日数据更新”改为持久台账：日常只下载统计日一天的原始值。
    # 每月10日起，如上月审核值尚未入账，再仅下载上月整月审核值替换来源层；
    # 人工修正仍在物化后应用，不会被平台后续修订覆盖。
    ledger = load_ledger(CITY_DAILY_LEDGER_PATH)
    ledger_updates: list[dict[str, object]] = []
    print(f"  3/6 下载{target_date}城市日均原始数据并写入台账……")
    raw_path, national_stations = download_city_daily_data(
        state_path=state_path,
        output_dir=raw_dir,
        start_date=target_date,
        end_date=target_date,
        expected_stations=EXPECTED_NATIONAL_STATION_COUNT,
        show_browser=show_browser,
        verity_state="0",
        file_tag="raw_daily_update",
        ns_type="2",
    )
    target_raw_daily = parse_city_daily([raw_path])
    if not target_daily_is_complete(target_raw_daily, target_date=target_date):
        raise DailyChartError(f"{target_date}城市日均原始数据不完整，未写入台账。")
    ledger_updates.append(
        merge_city_daily_source(
            ledger,
            target_raw_daily,
            source_kind="raw",
            source_file=raw_path,
        )
    )

    reviewed_path: Path | None = None
    previous_month_end = month_start - timedelta(days=1)
    previous_month_start = previous_month_end.replace(day=1)
    monthly_review_record = ledger.get("monthly_review_records", {}).get(
        previous_month_start.strftime("%Y-%m")
    )
    # 只有明确登记“审核完成”才切换到审核来源；数据齐全本身不能证明审核已完成。
    if (
        previous_month_start.year == target_date.year
        and monthly_review_refresh_required(
            ledger,
            month_start=previous_month_start,
            as_of_date=decision_date,
        )
    ):
        print(
            f"  4/6 次月10日审核切换：下载{previous_month_start}至"
            f"{previous_month_end}审核数据并更新台账……"
        )
        reviewed_path, reviewed_stations = download_city_daily_data(
            state_path=state_path,
            output_dir=raw_dir,
            start_date=previous_month_start,
            end_date=previous_month_end,
            expected_stations=EXPECTED_NATIONAL_STATION_COUNT,
            show_browser=show_browser,
            verity_state="1",
            file_tag="reviewed_monthly_update",
            ns_type="2",
        )
        if reviewed_stations != national_stations:
            raise DailyChartError("月度审核更新与当日原始数据的国控站清单不一致。")
        ledger_updates.append(
            merge_city_daily_source(
                ledger,
                parse_city_daily([reviewed_path]),
                source_kind="reviewed",
                source_file=reviewed_path,
            )
        )
        incomplete_month = missing_city_daily_dates(
            ledger,
            cities=CITY_SET,
            start_date=previous_month_start,
            end_date=previous_month_end,
            source_kind="reviewed",
        )
        if incomplete_month:
            raise DailyChartError(
                f"{previous_month_start:%Y年%m月}审核文件未完整覆盖全部城市和日期，"
                "本次未登记为审核完成。"
            )
        monthly_review_record = record_completed_monthly_review(
            ledger,
            month_start=previous_month_start,
            month_end=previous_month_end,
            source_file=reviewed_path,
            city_count=len(CITY_SET),
        )

    save_ledger(CITY_DAILY_LEDGER_PATH, ledger)
    try:
        city_daily_ledger_excel = export_city_daily_ledger_excel(
            project_dir=PROJECT,
            ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH,
            year=target_date.year,
        )
    except CityDailyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc
    # 出图前检查审核段与原始段是否有日期缺口；发现缺数就停止，避免生成不完整累计值。
    missing_reviewed = (
        missing_city_daily_dates(
            ledger,
            cities=CITY_SET,
            start_date=year_start,
            end_date=reviewed_end,
            source_kind="reviewed",
        )
        if reviewed_end is not None
        else []
    )
    missing_raw = missing_city_daily_dates(
        ledger,
        cities=CITY_SET,
        start_date=raw_start,
        end_date=target_date,
        source_kind="raw",
    )
    if missing_reviewed or missing_raw:
        first_missing = (missing_reviewed or missing_raw)[0]
        source_label = "审核" if missing_reviewed else "原始"
        raise DailyChartError(
            f"“所有地市日数据更新”台账缺少{first_missing}及附近的{source_label}数据。"
            "为避免自动重复下载历史数据，程序已停止；请先用已有历史下载件补齐台账。"
        )
    try:
        daily = materialize_city_daily_ledger(
            ledger,
            cities=CITY_SET,
            start_date=year_start,
            end_date=target_date,
            raw_start=raw_start,
        )
    except CityDailyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc
    ledger_audit = {
        "ledger_file": str(CITY_DAILY_LEDGER_PATH.resolve()),
        "ledger_excel": str(city_daily_ledger_excel.resolve()),
        "target_date": target_date.isoformat(),
        "policy_date": decision_date.isoformat(),
        "daily_download_period": [target_date.isoformat(), target_date.isoformat()],
        "reviewed_switch_day": 10,
        "effective_reviewed_end": reviewed_end.isoformat() if reviewed_end else None,
        "effective_raw_start": raw_start.isoformat(),
        "updates": ledger_updates,
        "monthly_review_record": monthly_review_record,
    }
    ledger_audit_path = run_dir / "所有地市日数据更新台账记录.json"
    ledger_audit_path.write_text(
        json.dumps(ledger_audit, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    if reviewed_path is None:
        print("  4/6 台账历史段完整，本次不下载历史城市日值。")

    all_station_codes, all_station_names = select_all_national_stations(
        national_stations
    )
    hourly_report_path = "/Page/StationSearchHourQuery"
    station_qc_end_date = target_date + timedelta(days=1)
    print("  5/6 获取全省国控站01时至次日00时数据用于当日验核（本地优先）……")
    try:
        station_qc_hourly_path, local_data_reuse["province_hourly_pm25_qc"] = (
            acquire_official_report(
                index_path=DAILY_OFFICIAL_CACHE_INDEX_PATH,
                cache_root=DAILY_LOCAL_CACHE_ROOT,
                category="province_hourly_pm25_qc",
                query={
                    "date": target_date.isoformat(),
                    "start_date": target_date.isoformat(),
                    "end_date": station_qc_end_date.isoformat(),
                    "start_hour": 1,
                    "end_hour": 0,
                    "station_codes": sorted(all_station_codes),
                    "station_names": sorted(all_station_names),
                    "verity_state": "0",
                    "ns_type": "1",
                    "report_path": hourly_report_path,
                },
                destination=raw_dir
                / (
                    f"全省国控站小时质控_{target_date}_01至"
                    f"{station_qc_end_date}_00.xls"
                ),
                validator=lambda path: validate_province_hourly_qc_export(
                    path,
                    target_date=target_date,
                    expected_station_names=all_station_names,
                ),
                downloader=lambda destination: download_text_report(
                    state_path=state_path,
                    output_path=destination,
                    parent_labels=HOURLY_PARENT_LABELS,
                    intermediate_labels=HOURLY_CHILD_LABELS,
                    report_labels=HOURLY_REPORT_LABELS,
                    start_date=target_date,
                    end_date=station_qc_end_date,
                    verity_state="0",
                    show_browser=show_browser,
                    station_codes=all_station_codes,
                    station_names=all_station_names,
                    ns_type="1",
                    select_hourly=True,
                    hourly_window=True,
                    hourly_start_hour=1,
                    hourly_end_hour=0,
                    direct_report_path=hourly_report_path,
                ),
                manual_directory=DAILY_MANUAL_IMPORT_ROOT / "全省小时质控",
                historical_roots=[OUTPUT_ROOT],
            )
        )
    except (OfficialReportCacheError, DailyOfficialValidationError) as exc:
        raise DailyChartError(str(exc)) from exc

    station_codes, station_names = select_target_stations(national_stations)
    print("  6/6 获取景德镇四国控站31小时数据（连续小时台账优先）……")
    hourly_end = target_date + timedelta(days=1)
    try:
        hourly_path, hourly, local_data_reuse["four_station_hourly"] = (
            acquire_four_station_hourly_window(
                ledger_path=FOUR_STATION_HOURLY_LEDGER_PATH,
                cache_root=DAILY_LOCAL_CACHE_ROOT,
                archive_roots=[OUTPUT_ROOT],
                manual_directory=DAILY_MANUAL_IMPORT_ROOT / "四国控站小时",
                destination=raw_dir
                / f"四国控站小时值_{target_date}_01至{hourly_end}_07.xls",
                stations=station_names,
                start_date=target_date,
                end_date=hourly_end,
                downloader=lambda destination: download_text_report(
                    state_path=state_path,
                    output_path=destination,
                    parent_labels=HOURLY_PARENT_LABELS,
                    intermediate_labels=HOURLY_CHILD_LABELS,
                    report_labels=HOURLY_REPORT_LABELS,
                    start_date=target_date,
                    end_date=hourly_end,
                    verity_state="0",
                    show_browser=show_browser,
                    station_codes=station_codes,
                    station_names=station_names,
                    ns_type="1",
                    select_hourly=True,
                    hourly_window=True,
                    direct_report_path=hourly_report_path,
                ),
            )
        )
    except StationHourlyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc

    try:
        hourly_manual_import = import_excel_manual_quality_actions(
            project_dir=PROJECT,
            ledger_path=FOUR_STATION_HOURLY_LEDGER_PATH,
            year=target_date.year,
        )
        hourly_manual_workbook = export_station_hourly_manual_workbook(
            project_dir=PROJECT,
            ledger_path=FOUR_STATION_HOURLY_LEDGER_PATH,
            year=target_date.year,
        )
        hourly = build_hourly_payload_from_ledger(
            load_hourly_ledger(FOUR_STATION_HOURLY_LEDGER_PATH),
            stations=station_names,
            start_date=target_date,
            end_date=hourly_end,
        )
        local_data_reuse["four_station_hourly"]["manual_excel"] = {
            **hourly_manual_import,
            "workbook": str(hourly_manual_workbook.resolve()),
        }
    except StationHourlyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc

    station_hourly_quality_control = assess_city_daily_with_station_hours(
        daily,
        station_qc_hourly_path,
        target_date=target_date,
        expected_station_names=all_station_names,
    )
    station_hourly_quality_control["reviewed_target_available"] = False
    station_hourly_quality_control["reviewed_target_probe_error"] = None
    station_hourly_quality_control["reviewed_target_file"] = None
    station_hourly_quality_control["output_daily_source"] = "台账／原始（实况）"

    return build_payload_from_prepared_daily_data(
        target_date=target_date,
        run_dir=run_dir,
        decision_date=decision_date,
        reviewed_end=reviewed_end,
        raw_start=raw_start,
        daily=daily,
        hourly=hourly,
        prior_year_dust_path=prior_year_dust_path,
        prior_month_dust_path=prior_month_dust_path,
        station_hourly_quality_control=station_hourly_quality_control,
        excel_manual_import=excel_manual_import,
        source_files={
            "reviewed": str(reviewed_path.resolve())
            if reviewed_path is not None
            else None,
            "raw": str(raw_path.resolve()),
            "hourly": str(hourly_path.resolve()),
            "station_hourly_manual_workbook": str(
                hourly_manual_workbook.resolve()
            ),
            "station_hourly_quality_control": str(
                station_qc_hourly_path.resolve()
            ),
            "city_daily_ledger": str(CITY_DAILY_LEDGER_PATH.resolve()),
            "city_daily_ledger_excel": str(city_daily_ledger_excel.resolve()),
            "city_daily_ledger_audit": str(ledger_audit_path.resolve()),
        },
        local_data_reuse=local_data_reuse,
        data_mode="online_local_first",
        reviewed_start=year_start if reviewed_path is not None else None,
        allow_daily_qc_alerts=allow_daily_qc_alerts,
    )


def build_ledger_only_payload(
    *,
    target_date: date,
    run_dir: Path,
    policy_date: date | None = None,
    allow_daily_qc_alerts: bool = False,
) -> dict[str, object]:
    """Build the daily payload strictly from long-term local data and caches."""
    daily_download_directory(run_dir)
    year_start = date(target_date.year, 1, 1)
    month_start = date(target_date.year, target_date.month, 1)
    decision_date = policy_date or (target_date + timedelta(days=1))
    reviewed_end, raw_start = current_year_daily_periods(
        target_date, policy_date=decision_date
    )
    prior_year_start = date(target_date.year - 1, 1, 1)
    prior_target_date = previous_year_date(target_date)
    prior_month_start = previous_year_date(month_start)
    try:
        materials = load_ledger_only_materials(
            target_date=target_date,
            year_start=year_start,
            raw_start=raw_start,
            prior_year_start=prior_year_start,
            prior_month_start=prior_month_start,
            prior_target_date=prior_target_date,
            project_dir=PROJECT,
            city_ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH,
            report_cache_index_path=DAILY_OFFICIAL_CACHE_INDEX_PATH,
            hourly_ledger_path=FOUR_STATION_HOURLY_LEDGER_PATH,
            cities=CITY_SET,
            stations=TARGET_STATIONS,
            dust_structure_parser=parse_dust_accumulation,
        )
    except DailyLedgerOnlyError as exc:
        raise DailyChartError(str(exc)) from exc

    offline_audit_path = run_dir / "本地台账离线材料检查.json"
    offline_audit = {
        "data_mode": "ledger_only_offline",
        "target_date": target_date.isoformat(),
        "network_allowed": False,
        "city_daily_ledger": str(CITY_DAILY_LEDGER_PATH.resolve()),
        "city_daily_ledger_excel": str(materials["city_ledger_workbook"]),
        "four_station_hourly_ledger": str(
            FOUR_STATION_HOURLY_LEDGER_PATH.resolve()
        ),
        "four_station_hourly_manual_workbook": str(
            materials["station_hourly_manual_workbook"]
        ),
        "exact_cache_reads": materials["offline_audit"],
    }
    offline_audit_path.write_text(
        json.dumps(offline_audit, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    station_hourly_quality_control = {
        "target_date": target_date.isoformat(),
        "status": "not_run_in_ledger_only_offline_mode",
        "blocks_output": False,
        "manual_override": False,
        "suspicious_numeric_hour_count": 0,
        "rejected_flagged_count": 0,
        "alerts": [],
        "city_checks": [],
        "policy": {
            "automatic_exclusion": False,
            "method": "离线重生成不重复执行全省小时交叉质控；沿用长期台账有效值。",
        },
        "output_daily_source": "城市日值长期台账effective data＋Excel人工有效值",
    }
    return build_payload_from_prepared_daily_data(
        target_date=target_date,
        run_dir=run_dir,
        decision_date=decision_date,
        reviewed_end=reviewed_end,
        raw_start=raw_start,
        daily=materials["daily"],
        hourly=materials["hourly"],
        prior_year_dust_path=materials["prior_year_dust_path"],
        prior_month_dust_path=materials["prior_month_dust_path"],
        station_hourly_quality_control=station_hourly_quality_control,
        excel_manual_import=materials["excel_manual_import"],
        source_files={
            "reviewed": None,
            "raw": None,
            "hourly": str(FOUR_STATION_HOURLY_LEDGER_PATH.resolve()),
            "station_hourly_manual_workbook": str(
                materials["station_hourly_manual_workbook"]
            ),
            "station_hourly_quality_control": None,
            "city_daily_ledger": str(CITY_DAILY_LEDGER_PATH.resolve()),
            "city_daily_ledger_excel": str(materials["city_ledger_workbook"]),
            "city_daily_ledger_audit": str(offline_audit_path.resolve()),
        },
        local_data_reuse=materials["offline_audit"],
        data_mode="ledger_only_offline",
        reviewed_start=year_start if reviewed_end is not None else None,
        allow_daily_qc_alerts=allow_daily_qc_alerts,
    )


def write_manifest(run_dir: Path, payload: dict[str, object], sample: bool) -> None:
    data_mode = str(payload.get("data_mode") or ("sample" if sample else "online_local_first"))
    manifest = {
        "mode": (
            "sample"
            if sample
            else "ledger_only_offline"
            if data_mode == "ledger_only_offline"
            else "formal"
        ),
        "data_mode": data_mode,
        "network_access": (
            "forbidden" if data_mode == "ledger_only_offline" else "normal"
        ),
        "created_at": datetime.now(SHANGHAI).isoformat(),
        "rules": {
            "year_and_month_accumulation": (
                "本年/本月当前值：所有地市日数据更新台账；本月使用原始，每月1—9日"
                "上月整月也使用原始，10日起上月及更早使用审核；计算PM2.5、优良率"
                "和污染天数；上年同期值：新标准剔沙审核报表"
            ),
            "daily_city": (
                "城市日值长期台账effective data＋年度Excel人工有效值；完全离线"
                if data_mode == "ledger_only_offline"
                else "所有地市日数据更新台账；每日只下载统计日一天的原始值；"
                "每日排名使用统计日原始（实况）"
            ),
            "daily_city_quality_control": (
                "出图前使用近14日中位数和MAD筛查城市PM2.5、O3、AQI异常抬升；"
                "同时超过绝对增量、倍数和稳健Z阈值时提示复核，不阻断出图且不自动删值"
            ),
            "hourly": (
                "站点监测数据查询→小时值；部陶研所、老干部活动中心、"
                "青少年活动中心、兽医站；统计日01时至次日07时"
            ),
            "pm25_difference": (
                "原模板Q4；景德镇市本年PM2.5逐日累计总量减赣州市本年逐日累计总量；"
                "另存TXT"
            ),
            "rank": "Excel RANK.EQ；污染物升序，优良率及其同比增幅降序",
        },
        "payload_file": "出图数据.json",
        "download_directory": DOWNLOAD_DIRECTORY_NAME,
        "data_date": payload["daily"]["date"],
        "actual_periods": payload.get("current_year_daily_periods", {}),
        "source_files": payload.get("source_files", {}),
        "renderer": "尚未执行Excel/WPS更新",
    }
    (run_dir / "数据口径与文件清单.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def run(args: argparse.Namespace) -> Path:
    publication_date = args.report_date or datetime.now(SHANGHAI).date()
    target_date = args.date or (publication_date - timedelta(days=1))
    output_date = target_date if args.sample else publication_date
    run_dir = new_run_directory(args.output_root, output_date)
    if args.sample:
        payload, sample_date = payload_from_sample(run_dir)
        if args.date is None and sample_date != target_date:
            # 样例归档到样例数据自身日期，避免把样例误认成今天的正式数据。
            shutil.rmtree(run_dir)
            target_date = sample_date
            output_date = sample_date
            run_dir = new_run_directory(args.output_root, output_date)
            payload, _ = payload_from_sample(run_dir)
    elif args.ledger_only:
        payload = build_ledger_only_payload(
            target_date=target_date,
            run_dir=run_dir,
            allow_daily_qc_alerts=args.allow_daily_qc_alerts,
            policy_date=publication_date,
        )
    else:
        payload = build_live_payload(
            target_date=target_date,
            run_dir=run_dir,
            state_path=args.state.expanduser().resolve(),
            show_browser=args.show_browser,
            allow_daily_qc_alerts=args.allow_daily_qc_alerts,
            policy_date=publication_date,
        )
    payload_path = run_dir / "出图数据.json"
    payload_path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    write_jingdezhen_ganzhou_pm25_difference(run_dir, payload)
    write_manifest(run_dir, payload, args.sample)
    if args.download_only:
        (run_dir / "仅下载完成.txt").write_text(
            "每日五图所需数据已下载并完成口径整理；未更新Excel，也未导出图片。\n",
            encoding="utf-8",
        )
        return run_dir
    if args.manual_screenshot:
        _workbook, renderer = run_native_excel_update(
            payload_path, run_dir, output_date=output_date
        )
        crop_ranking_pngs(run_dir, output_date)
        manifest_path = run_dir / "数据口径与文件清单.json"
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        manifest["renderer"] = renderer
        manifest_path.write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    else:
        run_builder(payload_path, run_dir, output_date=output_date)
        crop_rendered_pngs(run_dir, output_date)
    return run_dir


def main(argv: Sequence[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    args = parse_args(argv)
    try:
        output_dir = run(args)
    except (
        BriefingError,
        DailyChartError,
        PlaywrightTimeoutError,
        OSError,
        xlrd.XLRDError,
    ) as exc:
        ERROR_LOG.parent.mkdir(parents=True, exist_ok=True)
        ERROR_LOG.write_text(traceback.format_exc(), encoding="utf-8")
        print(f"\n每日出图失败：{exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        ERROR_LOG.parent.mkdir(parents=True, exist_ok=True)
        ERROR_LOG.write_text(traceback.format_exc(), encoding="utf-8")
        print(f"\n每日出图失败：{type(exc).__name__}: {exc}", file=sys.stderr)
        return 1
    ERROR_LOG.unlink(missing_ok=True)
    print(f"\nExcel 出图模板更新完成：{output_dir}")
    if not args.download_only:
        open_output_directory(output_dir)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
