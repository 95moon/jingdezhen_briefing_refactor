# 导读：空气质量简报主模块，负责下载省平台城市/区县数据、计算年累计与排名并生成昨日回顾与短报。
"""下载城市与区县数据并生成景德镇空气质量简报的回顾和排名。

同时为 generate_daily_charts.py 等模块提供 CITY_NAMES、parse_number、download_city_daily_data 等公共能力。
"""

from __future__ import annotations

import argparse
import csv
import json
import sys
import traceback
import types
from collections import defaultdict
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_EVEN, ROUND_HALF_UP
from functools import partial
from pathlib import Path
from typing import Iterable

from jingdezhen_air.common.excel_io import read_xls_matrix

import xlrd
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

from jingdezhen_air.portal.access_lock import AIR_PLATFORM, platform_locked
import jingdezhen_air.portal.downloads as _portal_downloads
from jingdezhen_air.portal.downloads import (
    COUNTY_SELECTOR_URL,
    COUNTY_URL,
    DAILY_URL,
    EXPECTED_COUNTY_NATIONAL_STATION_COUNT,
    EXPECTED_COUNTY_PROVINCIAL_STATION_COUNT,
    ROOT_URL,
    SELECTOR_URL,
    TARGET_CITY_CODE,
    download_city_daily_data,
    download_county_daily_data,
    validate_county_export_url,
    validate_export_url,
    validate_portal_page,
)
from jingdezhen_air.portal.parsers import (
    CITY_NAMES,
    COUNTY_TIE_ORDER,
    TARGET_COUNTIES,
    BriefingError,
    CountySummary,
    Observation,
    parse_exported_date,
    parse_number,
    read_baseline_records,
    read_county_summaries,
)
from jingdezhen_air.config.policy import split_reviewed_and_raw_periods
from jingdezhen_air.storage.county_daily import update_county_ledger
from jingdezhen_air.storage.city_daily import (
    apply_manual_corrections,
    apply_excel_manual_overrides,
    import_excel_manual_overrides,
    sync_city_daily_ledger,
    CityDailyLedgerError,
    export_excel_view as export_city_daily_ledger_excel,
    materialize_city_daily as materialize_city_daily_ledger,
    find_missing_city_daily_dates as missing_city_daily_dates,
)
from jingdezhen_air.config.paths import (
    CITY_DAILY_LEDGER_PATH,
    CITY_DAILY_MANUAL_OVERRIDES_PATH,
    COUNTY_DAILY_LEDGER_PATH,
    PROJECT_ROOT,
)

_PORTAL_DOWNLOAD_NAMES = frozenset({
    "validate_portal_page",
    "validate_export_url",
    "download_city_daily_data",
    "validate_county_export_url",
    "download_county_daily_data",
})


class _PortalPatchBridge(types.ModuleType):
    """临时兼容旧测试 patch 路径，后续测试切换后可移除：同步搬迁函数到 portal.downloads。"""

    def __setattr__(self, name: str, value: object) -> None:
        """仅在改写搬迁的公开函数时同步 portal.downloads，其余属性照常写入本模块。"""
        if name in _PORTAL_DOWNLOAD_NAMES:
            setattr(_portal_downloads, name, value)
        super().__setattr__(name, value)


sys.modules[__name__].__class__ = _PortalPatchBridge

PROJECT_DIR = PROJECT_ROOT
DEFAULT_STATE_PATH = PROJECT_DIR / "private" / "storage_state.json"
ERROR_LOG = PROJECT_DIR / "private" / "last_briefing_error.txt"
DEFAULT_OUTPUT_ROOT = PROJECT_DIR / "briefing_outputs"
DOWNLOAD_DIRECTORY_NAME = "下载数据"
DAILY_QC_CORRECTIONS_PATH = PROJECT_DIR / "每日图表人工质控修正.json"
EXPECTED_NATIONAL_STATION_COUNT = 49
SHANGHAI_TIME = timezone(timedelta(hours=8))


@dataclass
class CitySummary:
    """单个设区市的简报统计结果：当日与年累计指标、有效天数、优良天数和三项全省排名。

    示例：CitySummary(city_code="360200", city="景德镇市", row_count=239, first_date="2026-01-01",
    last_date="2026-08-27", pm25_valid_days=239, aqi_valid_days=239, good_days=238, target_pm25=28.0,
    target_aqi=64.0, annual_pm25_mean=24.6, good_rate=99.6, target_pm25_rank=2, annual_pm25_rank=2,
    good_rate_rank=1)。
    """
    city_code: str
    city: str
    row_count: int
    first_date: str
    last_date: str
    pm25_valid_days: int
    aqi_valid_days: int
    good_days: int
    target_pm25: float
    target_aqi: float
    annual_pm25_mean: float
    good_rate: float
    target_pm25_rank: int = 0
    annual_pm25_rank: int = 0
    good_rate_rank: int = 0


# ── 参数与共用数值口径 ──
def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """解析日报日期、平台会话和输出选项。"""
    parser = argparse.ArgumentParser(
        description="下载城市与区县数据，计算景德镇昨日和年度指标，并生成完整简报文字。"
    )
    parser.add_argument(
        "--date",
        type=date.fromisoformat,
        help="统计截止日，格式 YYYY-MM-DD；默认使用北京时间昨天。",
    )
    parser.add_argument(
        "--state",
        type=Path,
        default=DEFAULT_STATE_PATH,
        help="登录会话文件路径。",
    )
    parser.add_argument(
        "--output-root",
        type=Path,
        default=DEFAULT_OUTPUT_ROOT,
        help="输出根目录。",
    )
    parser.add_argument(
        "--expected-stations",
        type=int,
        default=EXPECTED_NATIONAL_STATION_COUNT,
        help="预期的十五五国控站数量；数量变化时停止，防止静默混入错误站点。",
    )
    parser.add_argument(
        "--show-browser",
        action="store_true",
        help="调试时显示浏览器窗口。",
    )
    parser.add_argument(
        "--baseline-xlsx",
        type=Path,
        help="已人工复核的工作总表；其历史值优先，平台只补总表截止日之后的新数据。",
    )
    parser.add_argument(
        "--download-only",
        action="store_true",
        help="只下载简报所需的城市和区县数据，不生成计算结果与文字。",
    )
    return parser.parse_args(argv)


def rank_eq(value: float, peers: Iterable[float], *, ascending: bool = True) -> int:
    """实现 Excel RANK.EQ；并列值排名相同，后续名次留空档。"""
    if ascending:
        return 1 + sum(peer < value for peer in peers)
    return 1 + sum(peer > value for peer in peers)


def round_pm25_mean(values: list[float]) -> float:
    """按原 Excel 模板的“五成双”规则把 PM2.5 均值修约到一位。"""
    if not values:
        raise ValueError("PM2.5 有效值不能为空。")
    decimals = [Decimal(str(value)) for value in values]
    pm25_mean = sum(decimals, Decimal("0")) / Decimal(len(decimals))
    return float(pm25_mean.quantize(Decimal("0.1"), rounding=ROUND_HALF_EVEN))


def round_excel_one(value: Decimal) -> float:
    """复现 Excel ROUND(value, 1)，用于优良率等普通一位小数。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def aqi_category(aqi: float) -> str:
    """把 AQI 映射到空气质量等级。"""
    if aqi <= 50:
        return "优"
    if aqi <= 100:
        return "良"
    if aqi <= 150:
        return "轻度污染"
    if aqi <= 200:
        return "中度污染"
    if aqi <= 300:
        return "重度污染"
    return "严重污染"


# ── 城市来源、台账转换和审核基线 ──
def read_city_records(
    workbook_path: Path,
    *,
    start_date: date,
    end_date: date,
) -> dict[str, list[Observation]]:
    """按城市和日期读取报表观测记录。"""
    records: dict[str, list[Observation]] = defaultdict(list)
    for row in read_xls_matrix(workbook_path)[2:]:
        code = str(row[1]).strip() if len(row) > 1 else ""
        if code not in CITY_NAMES:
            continue
        observation_date = parse_exported_date(row[3])
        if observation_date is None or not start_date <= observation_date <= end_date:
            continue
        records[code].append(
            Observation(
                observation_date=observation_date,
                pm25=parse_number(row[8]),
                aqi=parse_number(row[10]),
            )
        )
    return records


def read_briefing_city_daily(
    workbook_path: Path, *, start_date: date, end_date: date,
) -> dict[str, dict[date, dict[str, float | None]]]:
    """校验同一报表的重复城市日值。未读取的 O₃ 由台账合并时保留。"""
    daily: dict[str, dict[date, dict[str, float | None]]] = {}
    for code, observations in read_city_records(
        workbook_path, start_date=start_date, end_date=end_date,
    ).items():
        city = CITY_NAMES[code]
        city_rows = daily.setdefault(city, {})
        for item in observations:
            values = {"pm25": item.pm25, "aqi": item.aqi}
            previous = city_rows.get(item.observation_date)
            if previous is not None and values != previous:
                raise BriefingError(f"{workbook_path}包含冲突的城市日值：{city}/{item.observation_date}。")
            city_rows[item.observation_date] = values
    return daily


def ledger_daily_to_city_records(
    daily: dict[str, dict[date, dict[str, float | None]]],
) -> dict[str, list[Observation]]:
    """把城市日值转换为简报统计使用的观测对象。"""
    result: dict[str, list[Observation]] = {}
    for code, city in CITY_NAMES.items():
        result[code] = [
            Observation(day, values.get("pm25"), values.get("aqi"))
            for day, values in sorted(daily.get(city, {}).items())
        ]
    return result


def merge_reviewed_baseline(
    portal: dict[str, list[Observation]],
    baseline: dict[str, list[Observation]],
    *,
    replace_through: date | None = None,
) -> tuple[dict[str, list[Observation]], date | None]:
    """审核段可采用人工维护总表，原始段始终保留平台新值。"""
    all_baseline_dates = [item.observation_date for rows in baseline.values() for item in rows]
    if not all_baseline_dates:
        return portal, None
    cutoff = max(all_baseline_dates)
    if replace_through is not None:
        cutoff = min(cutoff, replace_through)
    merged: dict[str, list[Observation]] = {}
    used = False
    for code in CITY_NAMES:
        by_day = {item.observation_date: item for item in portal.get(code, [])}
        for item in baseline.get(code, []):
            if item.observation_date <= cutoff:
                by_day[item.observation_date] = item
                used = True
        merged[code] = [by_day[key] for key in sorted(by_day)]
    return merged, (cutoff if used else None)


def current_year_source_periods(
    end_date: date,
    *,
    policy_date: date | None = None,
) -> tuple[tuple[date, date] | None, tuple[date, date]]:
    """返回简报累计值的审核段和原始段。

    本月始终使用原始；每月1—9日上月整月也使用原始，每月10日起
    上月及更早使用审核。
    """
    return split_reviewed_and_raw_periods(
        date(end_date.year, 1, 1), end_date, policy_date=policy_date,
    )


# ── 城市统计 ──
def calculate_summaries(
    records: dict[str, list[Observation]],
    *,
    start_date: date,
    end_date: date,
) -> list[CitySummary]:
    """核对城市和日期覆盖，算出各市指标后再做省内排名。"""
    if set(records) != set(CITY_NAMES):
        missing = [CITY_NAMES[code] for code in CITY_NAMES if code not in records]
        raise BriefingError(f"导出数据缺少设区市：{','.join(missing)}。")
    expected_days = (end_date - start_date).days + 1
    summaries: list[CitySummary] = []
    for code, name in CITY_NAMES.items():
        city_records = records[code]
        date_counts: dict[date, int] = defaultdict(int)
        for observation in city_records:
            date_counts[observation.observation_date] += 1
        duplicate_dates = [day for day, count in date_counts.items() if count != 1]
        if duplicate_dates:
            raise BriefingError(f"{name}存在重复日期，已停止计算。")
        if len(date_counts) != expected_days:
            raise BriefingError(
                f"{name}应有 {expected_days} 个日期，实际只有 {len(date_counts)} 个；"
                "可能尚未完成当日汇总。"
            )
        pm25_values = [
            item.pm25
            for item in city_records
            if item.pm25 is not None and item.pm25 > 0
        ]
        aqi_values = [
            item.aqi
            for item in city_records
            if item.aqi is not None and item.aqi > 0
        ]
        target_rows = [item for item in city_records if item.observation_date == end_date]
        if len(target_rows) != 1:
            raise BriefingError(f"{name}缺少截止日 {end_date} 的唯一日均值。")
        target = target_rows[0]
        if (
            target.pm25 is None
            or target.aqi is None
            or target.pm25 <= 0
            or target.aqi <= 0
        ):
            raise BriefingError(f"{name}在 {end_date} 的 PM2.5 或 AQI 尚未形成有效值。")
        # 截止日已有正值，使用同一筛选条件的两个年度列表必定非空。
        good_days = sum(aqi <= 100 for aqi in aqi_values)
        summaries.append(
            CitySummary(
                city_code=code,
                city=name,
                row_count=len(city_records),
                first_date=min(item.observation_date for item in city_records).isoformat(),
                last_date=max(item.observation_date for item in city_records).isoformat(),
                pm25_valid_days=len(pm25_values),
                aqi_valid_days=len(aqi_values),
                good_days=good_days,
                target_pm25=target.pm25,
                target_aqi=target.aqi,
                annual_pm25_mean=round_pm25_mean(pm25_values),
                good_rate=round_excel_one(
                    Decimal(good_days) * Decimal("100") / Decimal(expected_days)
                ),
            )
        )
    # 全省排名依赖所有城市的汇总值，须等逐市计算结束后再填入。
    daily_peers = [item.target_pm25 for item in summaries]
    annual_peers = [item.annual_pm25_mean for item in summaries]
    good_rate_peers = [item.good_rate for item in summaries]
    for item in summaries:
        item.target_pm25_rank = rank_eq(item.target_pm25, daily_peers, ascending=True)
        item.annual_pm25_rank = rank_eq(item.annual_pm25_mean, annual_peers, ascending=True)
        item.good_rate_rank = rank_eq(item.good_rate, good_rate_peers, ascending=False)
    return summaries


# ── 浓度文字、城市回顾、区县段和完整成稿 ──
def format_concentration(value: float) -> str:
    """按数值是否含小数格式化浓度。"""
    return str(int(value)) if value.is_integer() else f"{value:g}"


def format_city_recap_sentence(target: CitySummary) -> str:
    """将浓度、排名和空气等级组织成回顾句。"""
    pm25_text = format_concentration(target.target_pm25)
    return (
        f"昨天全市空气质量为{aqi_category(target.target_aqi)}。"
        f"PM2.5日均值{pm25_text}微克/立方米，全省排名第{target.target_pm25_rank}，"
        f"年均值{target.annual_pm25_mean:.1f}微克/立方米，"
        f"全省排名第{target.annual_pm25_rank}；"
        f"年优良天数比例{target.good_rate:.1f}%，全省排名第{target.good_rate_rank}。"
    )


def make_county_section(counties: list[CountySummary]) -> str:
    """把区县统计排列为简报段落。"""
    lines = ["二、昨日PM2.5县（市、区）排名"]
    lines.extend(
        f"{item.rank}、{item.county}：{format_concentration(item.pm25)}微克/立方米"
        for item in counties
    )
    return "\n".join(lines)


def build_recap_and_county_text(sentence: str, counties: list[CountySummary]) -> str:
    """合并城市回顾与区县文字。"""
    return f"一、空气质量回顾\n{sentence}\n\n{make_county_section(counties)}"


def write_results(
    *,
    output_dir: Path,
    start_date: date,
    end_date: date,
    stations: list[dict[str, str]],
    summaries: list[CitySummary],
    county_stations: list[dict[str, str]],
    counties: list[CountySummary],
    sentence: str,
    full_text: str,
    baseline_path: Path | None = None,
    baseline_cutoff: date | None = None,
    reviewed_period: tuple[date, date] | None = None,
    raw_period: tuple[date, date] | None = None,
) -> None:
    """写出计算明细、简报文本和两类统计表。"""
    target_city_summary = next(item for item in summaries if item.city_code == TARGET_CITY_CODE)
    payload = {
        "period": {"start": start_date.isoformat(), "end": end_date.isoformat()},
        "filters": {
            "station_category": "十五五（155）",
            "station_type": "国控（1）",
            "station_count": len(stations),
            "data_source": (
                "本月原始（实况）（0）；每月1—9日上月也原始，"
                "10日起上月及更早审核（实况）（1）"
            ),
            "reviewed_period": (
                [reviewed_period[0].isoformat(), reviewed_period[1].isoformat()]
                if reviewed_period else None
            ),
            "raw_period": (
                [raw_period[0].isoformat(), raw_period[1].isoformat()]
                if raw_period else None
            ),
            "standard": "新标准（2）",
            "cities_in_ranking": 11,
            "province_total_excluded": True,
        },
        "method": {
            "annual_pm25": (
                "本月使用平台原始（实况）；每月1—9日上月也使用原始，"
                "10日起上月及更早使用审核；合并后计算本年有效日算术平均"
            ),
            "good_rate": "AQI>0且AQI<=100的天数/统计区间自然天数",
            "rounding": "PM2.5均值按原模板五成双修约至1位；优良率按Excel ROUND保留1位",
            "ranking": "基于修约后1位小数执行Excel RANK.EQ；PM2.5升序，优良率降序",
        },
        "reviewed_baseline": {
            "path": str(baseline_path) if baseline_path else None,
            "cutoff": baseline_cutoff.isoformat() if baseline_cutoff else None,
            "used": baseline_cutoff is not None,
        },
        "target": asdict(target_city_summary),
        "sentence": sentence,
        "cities": [asdict(item) for item in summaries],
        "county_section": {
            "date": end_date.isoformat(),
            "page": "区县环境空气质量浓度表（任意时间）",
            "station_category": "十五五（155）",
            "station_types_included": ["国控（1）", "省控（2）"],
            "station_type_excluded": "乡镇（3）",
            "station_count": len(county_stations),
            "data_source": "原始（实况）（0）",
            "ranking": "PM2.5升序；相同值按昌江区、珠山区、浮梁县、乐平市顺序稳定列示",
            "counties": [asdict(item) for item in counties],
        },
        "full_text": full_text,
    }
    (output_dir / "calculation_details.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    (output_dir / "briefing_sentence.txt").write_text(sentence + "\n", encoding="utf-8")
    (output_dir / "briefing_full_text.txt").write_text(full_text + "\n", encoding="utf-8")
    # 文字和计算依据已写入。另按城市与区县分别导出可逐行复核的统计表。
    with (output_dir / "city_summary.csv").open(
        "w", encoding="utf-8-sig", newline=""
    ) as handle:
        writer = csv.DictWriter(handle, fieldnames=list(asdict(summaries[0]).keys()))
        writer.writeheader()
        writer.writerows(asdict(item) for item in summaries)
    with (output_dir / "county_summary.csv").open(
        "w", encoding="utf-8-sig", newline=""
    ) as handle:
        writer = csv.DictWriter(handle, fieldnames=list(asdict(counties[0]).keys()))
        writer.writeheader()
        writer.writerows(asdict(item) for item in counties)


# ── 业务流程与入口 ──
def run(args: argparse.Namespace) -> tuple[str, Path]:
    """同步日值并核验来源，计算城市与区县指标后保存。"""
    end_date = args.date or (datetime.now(SHANGHAI_TIME).date() - timedelta(days=1))
    start_date = date(end_date.year, 1, 1)
    if end_date < start_date:
        raise BriefingError("截止日期无效。")
    output_dir = args.output_root.expanduser().resolve() / end_date.isoformat()
    download_dir = output_dir / DOWNLOAD_DIRECTORY_NAME
    login_state_path = args.state.expanduser().resolve()
    policy_date = end_date + timedelta(days=1)
    reviewed_period, raw_period = current_year_source_periods(end_date, policy_date=policy_date)

    # ── 1/4 同步城市日值长期台账，核对审核段与原始段齐全 ──
    try:
        # 年度工作簿是人工值输入。任何重建工作簿之前先保存用户的编辑。
        import_excel_manual_overrides(
            project_dir=PROJECT_DIR, ledger_path=CITY_DAILY_LEDGER_PATH, corrections_path=DAILY_QC_CORRECTIONS_PATH,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH, year=end_date.year)
        city_sync = sync_city_daily_ledger(
            CITY_DAILY_LEDGER_PATH, target_date=end_date, policy_date=policy_date, cities=CITY_NAMES.values(),
            raw_pollutants=("pm25", "aqi"),
            download=partial(download_city_daily_data, state_path=login_state_path, output_dir=download_dir,
                             expected_stations=args.expected_stations, show_browser=args.show_browser),
            read_daily=read_briefing_city_daily)
        ledger = city_sync.ledger
        missing_reviewed = missing_city_daily_dates(
            ledger, cities=CITY_NAMES.values(), start_date=reviewed_period[0], end_date=reviewed_period[1],
            source_kind="reviewed") if reviewed_period else []
        missing_raw = missing_city_daily_dates(
            ledger, cities=CITY_NAMES.values(), start_date=raw_period[0], end_date=raw_period[1],
            source_kind="raw")
        # 必须先确认审核段和原始段都齐全，否则不进入简报统计。
        if missing_reviewed or missing_raw:
            missing_day = (missing_reviewed or missing_raw)[0]
            raise BriefingError(f"所有地市日数据更新台账缺少{missing_day}，已停止计算。")
        ledger_daily = materialize_city_daily_ledger(
            ledger, cities=CITY_NAMES.values(), start_date=start_date, end_date=end_date, raw_start=raw_period[0])
        applied_corrections = apply_manual_corrections(
            ledger_daily, corrections_path=DAILY_QC_CORRECTIONS_PATH, target_date=end_date)
        # 简报审计保留旧状态字段，详细状态继续用于图表质控。
        for item in applied_corrections:
            item["status"] = "applied"
            item.pop("corrections_file")
    except CityDailyLedgerError as exc:
        raise BriefingError(str(exc)) from exc
    stations = city_sync.stations

    # ── 2/4 套用复核基线与 Excel 人工值，写出城市日值来源记录 ──
    baseline_path = args.baseline_xlsx
    baseline_cutoff = None
    if baseline_path is not None and not args.download_only:
        baseline_path = baseline_path.expanduser().resolve()
        if not baseline_path.is_file():
            raise BriefingError(f"配置的历史基线工作簿不存在：{baseline_path}")
        baseline = read_baseline_records(baseline_path, start_date=start_date, end_date=end_date)
        records, baseline_cutoff = merge_reviewed_baseline(
            ledger_daily_to_city_records(ledger_daily), baseline,
            replace_through=(reviewed_period[1] if reviewed_period else start_date - timedelta(days=1)))
        # 审核基线仍只替换旧审核段的 PM2.5/AQI，Excel 确认值最后应用。
        for code, rows in records.items():
            for item in rows:
                city_day = ledger_daily[CITY_NAMES[code]][item.observation_date]
                city_day["pm25"] = item.pm25
                city_day["aqi"] = item.aqi
    try:
        applied_excel_overrides = apply_excel_manual_overrides(
            ledger_daily, overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH, target_date=end_date)
    except CityDailyLedgerError as exc:
        raise BriefingError(str(exc)) from exc
    records = ledger_daily_to_city_records(ledger_daily)
    (output_dir / "所有地市日数据更新台账记录.json").write_text(json.dumps({
        "ledger_file": str(CITY_DAILY_LEDGER_PATH.resolve()), "date": end_date.isoformat(),
        "daily_download_period": [end_date.isoformat(), end_date.isoformat()], "updates": city_sync.updates,
        "monthly_review_record": city_sync.monthly_review_record, "manual_corrections": applied_corrections,
        "excel_manual_overrides": applied_excel_overrides}, ensure_ascii=False, indent=2), encoding="utf-8")

    # ── 3/4 下载区县数据，更新区县台账并写出记录 ──
    county_path, county_stations = download_county_daily_data(
        state_path=login_state_path, output_dir=download_dir, target_date=end_date,
        show_browser=args.show_browser)
    counties = read_county_summaries(county_path)
    county_ledger_update = update_county_ledger(
        COUNTY_DAILY_LEDGER_PATH, observation_date=end_date, values={item.county: item.pm25 for item in counties},
        source_file=county_path)
    try:
        city_daily_ledger_excel = export_city_daily_ledger_excel(
            project_dir=PROJECT_DIR, ledger_path=CITY_DAILY_LEDGER_PATH, corrections_path=DAILY_QC_CORRECTIONS_PATH,
            year=end_date.year)
    except CityDailyLedgerError as exc:
        raise BriefingError(str(exc)) from exc
    county_ledger_update["combined_ledger_excel"] = str(city_daily_ledger_excel.resolve())
    (output_dir / "县区日值更新台账记录.json").write_text(
        json.dumps(county_ledger_update, ensure_ascii=False, indent=2), encoding="utf-8")

    # ── 4/4 汇总统计并写出结果，仅下载模式提前返回 ──
    if args.download_only:
        downloaded = sorted(
            path.name for path in download_dir.iterdir()
            if path.is_file() and path.suffix.lower() in {".xls", ".xlsx", ".json"})
        (output_dir / "下载清单.json").write_text(json.dumps({
            "type": "空气质量简报数据", "cutoff": end_date.isoformat(), "directory": DOWNLOAD_DIRECTORY_NAME,
            "files": downloaded}, ensure_ascii=False, indent=2), encoding="utf-8")
        return "简报数据下载完成（未生成计算结果和文字）。", output_dir
    summaries = calculate_summaries(records, start_date=start_date, end_date=end_date)
    target = next(item for item in summaries if item.city_code == TARGET_CITY_CODE)
    sentence = format_city_recap_sentence(target)
    full_text = build_recap_and_county_text(sentence, counties)
    write_results(
        output_dir=output_dir, start_date=start_date, end_date=end_date, stations=stations, summaries=summaries,
        county_stations=county_stations, counties=counties, sentence=sentence, full_text=full_text,
        baseline_path=baseline_path, baseline_cutoff=baseline_cutoff,
        reviewed_period=reviewed_period, raw_period=raw_period)
    return full_text, output_dir


def _record_failure(error_log: Path, message: str) -> int:
    """供 main() 调用：写入错误堆栈到错误日志文件、把失败信息打印到 stderr 并返回退出码 1。

    示例：_record_failure(ERROR_LOG, "生成失败：尚未找到登录会话。") 会创建 private 目录，
    把当前异常堆栈写入 private/last_briefing_error.txt，向 stderr 打印“生成失败：尚未找到登录会话。”后返回 1。
    """
    error_log.parent.mkdir(parents=True, exist_ok=True)
    error_log.write_text(traceback.format_exc(), encoding="utf-8")
    print(f"\n{message}", file=sys.stderr)
    return 1


def main(argv: list[str] | None = None) -> int:
    """运行简报任务，失败时记录诊断并返回退出码。"""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    args = parse_args(argv)
    try:
        full_text, output_dir = run(args)
    except (BriefingError, PlaywrightTimeoutError, OSError, xlrd.XLRDError) as exc:
        return _record_failure(ERROR_LOG, f"生成失败：{exc}")
    except Exception as exc:  # 记录网站结构变化等未预见错误，便于非开发者反馈
        return _record_failure(ERROR_LOG, f"生成失败：{type(exc).__name__}: {exc}")
    ERROR_LOG.unlink(missing_ok=True)
    print("\n生成成功：\n")
    print(full_text)
    print(f"\n结果文件夹：{output_dir}")
    return 0


__all__ = ["main", "run", "parse_args"]

if __name__ == "__main__":
    raise SystemExit(main())
