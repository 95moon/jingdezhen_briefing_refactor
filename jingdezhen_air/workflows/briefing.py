# 导读：从平台下载城市和区县数据，按指定截止日计算年度指标并生成简报。
"""生成景德镇空气质量简报，也为其他模块提供城市数据读取和下载函数。

第一次读这个文件，先看末尾的 main()。它先调用 parse_args() 读取启动选项，再把选项交给 run()。
想知道简报是怎样生成的，就沿着 run() 里的 1/4 到 4/4 往下读。遇到想细看的函数，再回到对应分区。

功能区目录（1/3 到 3/3 标记函数在文件里的位置）：
- 1/3 启动选项：parse_args()，指定日期、登录文件、输出目录和运行模式
- 2/3 数据准备和结果保存：从平台下载城市、区县报表，更新台账，按需合并人工复核总表，保存简报
- 3/3 程序入口和主流程：run()、_record_failure()、main()
"""

from __future__ import annotations

# ── 标准库与第三方库 ──
import argparse
import csv
import json
import sys
import traceback
import types
from collections import defaultdict
from dataclasses import asdict
from datetime import date, datetime, timedelta, timezone
from functools import partial
from pathlib import Path

import xlrd
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

# ── 生成简报需要用到哪些模块？ ──
# 1. 基础路径配置（config/paths.py）与表格底层读取（common/excel_io.py）
from jingdezhen_air.common.excel_io import read_xls_matrix  # 读取 .xls 单元格矩阵
from jingdezhen_air.config.paths import (
    CITY_DAILY_LEDGER_PATH,             # 城市日均长期台账路径
    CITY_DAILY_MANUAL_OVERRIDES_PATH,   # 城市人工确认值路径
    COUNTY_DAILY_LEDGER_PATH,           # 区县日均长期台账路径
    PROJECT_ROOT,
)

# 2. 网页下载（portal/downloads.py；同时保留常量与校验函数供旧入口兼容转发）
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
    download_city_daily_data,           # 下载城市日均报表
    download_county_daily_data,         # 下载区县日均报表
    validate_county_export_url,
    validate_export_url,
    validate_portal_page,
)

# 3. 报表解析（portal/parsers.py）
from jingdezhen_air.portal.parsers import (
    CITY_NAMES,                         # 城市代码与中文名对照表
    BriefingError,                      # 简报业务异常
    CountySummary,                      # 区县统计数据结构
    Observation,                        # 单日观测数据结构
    parse_exported_date,                # 解析报表导出日期
    parse_number,                       # 解析数值单元格
    read_baseline_records,              # 读取人工复核工作总表
    read_county_summaries,              # 读取区县日均汇总表
)

# 4. 长期台账读写（storage/city_daily.py、storage/county_daily.py）
from jingdezhen_air.storage.county_daily import update_county_ledger  # 更新区县长期台账
from jingdezhen_air.storage.city_daily import (
    CityDailyLedgerError,
    apply_excel_manual_overrides,       # 应用年度 Excel 人工确认值
    apply_manual_corrections,           # 应用每日图表人工质控修正
    export_excel_view as export_city_daily_ledger_excel,    # 导出年度查看用 Excel
    find_missing_city_daily_dates as missing_city_daily_dates,  # 查找台账缺失日期
    import_excel_manual_overrides,      # 导入用户在年度表中填写的确认值
    materialize_city_daily as materialize_city_daily_ledger,    # 按分界日组装有效日值
    sync_city_daily_ledger,             # 下载城市日值并更新长期台账
)

# 5. 指标计算与文案拼装（analytics/briefing_metrics.py）
from jingdezhen_air.analytics.briefing_metrics import (
    CitySummary,
    aqi_category,
    build_recap_and_county_text,        # 拼装城市回顾与区县段全文
    calculate_summaries,                # 计算各市年度指标与省内排名
    current_year_source_periods,        # 拆分审核段与原始段日期区间
    format_city_recap_sentence,         # 生成景德镇城市回顾句子
    format_concentration,
    make_county_section,
    rank_eq,
    round_excel_one,
    round_pm25_mean,
)

_PORTAL_DOWNLOAD_NAMES = frozenset({
    "validate_portal_page",
    "validate_export_url",
    "download_city_daily_data",
    "validate_county_export_url",
    "download_county_daily_data",
})


class _PortalPatchBridge(types.ModuleType):
    """让旧测试仍可从本模块替换已迁到 portal.downloads 的下载函数。"""

    def __setattr__(self, name: str, value: object) -> None:
        """测试替换下载函数时，同时更新 portal.downloads 中实际调用的函数。"""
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


# ── 1/3 启动简报时，可以指定哪些选项？ ──
# 每次运行都要确定统计到哪一天、用哪个文件登录、把结果保存在哪里，以及是否生成简报文字。
# main() 调用这里的 parse_args() 读取启动命令，把返回的选项命名为 args，再交给 run()。
#
# 以日期为例，省略 --date 时，args.date 是 None。到了 run() 开头，程序才选用北京时间昨天。
# 想看某个选项的实际作用，可以在 run() 里找对应的名字，例如 --download-only 对应 args.download_only。
def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """把启动命令中的选项整理成 run() 可以读取的 args。

    argv 用于传入一组待解析的命令行文字；省略时读取用户实际输入的命令。
    例如 --date 2026-12-18 会把 args.date 变成 date(2026, 12, 18)，
    --download-only 会把 args.download_only 设为 True。
    """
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


# ── 2/3 城市和区县的数据从哪里来？算完以后存在哪里？ ──
# 城市要算年初至今的平均值和排名，区县只排截止日当天的名次，所以两份报表要分开下载。
# 本区的函数由 run() 在不同步骤调用。想看某一步的细节，可以从下面对应的函数读起。
#
# 第 2 步看 _prepare_city_data()。它把新下载的城市日值和台账里的历史记录合在一起，
# 再按人工复核结果修正本次统计要用的数值。本区前四个函数负责读表、整理记录和合并复核总表。
# 第 3 步看 _prepare_county_data()。它下载当天的区县报表，更新区县台账，再导出年度查看表。
# 第 4 步看 write_results()。完整模式把算好的指标和简报交给它保存。仅下载模式在 run() 里写完清单就结束。
def read_city_records(
    workbook_path: Path,
    *,
    start_date: date,
    end_date: date,
) -> dict[str, list[Observation]]:
    """读取平台导出工作簿中各城市在指定日期范围内的 PM2.5 和 AQI。

    返回按城市代码分组的观测记录，例如
    {"360200": [Observation(date(2026, 12, 18), 18.0, 42)]}。
    """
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
    """把平台工作簿整理成城市日值台账可读取的格式。

    同一城市同一天出现多行时，数值必须一致，否则报错停止。
    本函数只读 PM2.5 和 AQI，台账中原有的 O₃ 数值会在合并时保留。
    返回示例：{"景德镇市": {date(2026, 12, 18): {"pm25": 18.0, "aqi": 42}}}。
    """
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
    """把按城市名称和日期保存的台账日值改成统计函数使用的观测记录。

    每个城市的记录按日期从早到晚排列；缺少的污染物值保留为 None。
    例如景德镇市 2026-12-18 的 PM2.5 为 18.0、AQI 为 42，
    会成为 Observation(date(2026, 12, 18), 18.0, 42)。
    """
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
    """把人工复核总表中的历史观测合并到平台记录中。

    同一城市同一天有两份记录时，截止日当天及以前优先用总表。总表缺少的日期沿用传入的记录。
    截止日默认取总表中的最晚日期。run() 还会用 replace_through 限制可替换的日期范围。
    例如总表到 12 月 5 日，审核期到 11 月 30 日，则最多替换到 11 月 30 日（含当天）。
    返回合并后的记录和这个日期上限。若没有采用任何总表记录，第二项为 None。
    """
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
    """把本次简报结果写入 output_dir。

    briefing_sentence.txt 保存城市回顾，briefing_full_text.txt 保存含区县排名的完整简报。
    city_summary.csv 和 county_summary.csv 分别列出城市和区县结果，calculation_details.json 供核对计算依据。
    JSON 同时记录统计日期、站点条件、数据来源、排名规则和人工总表使用情况。
    """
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
    # 简报和计算明细写完后，再分别导出城市、区县统计表供逐行核对。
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


def _prepare_city_data(
    *,
    start_date: date,
    end_date: date,
    policy_date: date,
    reviewed_period: tuple[date, date] | None,
    raw_period: tuple[date, date],
    login_state_path: Path,
    output_dir: Path,
    download_dir: Path,
    expected_stations: int,
    show_browser: bool,
    baseline_xlsx: Path | None,
    download_only: bool,
) -> tuple[dict[str, list[Observation]], list[dict[str, str]], Path | None, date | None]:
    """供 run() 调用：下载城市报表，更新长期台账，再整理出年初至截止日各城市的 PM2.5 和 AQI。

    例如截止日为 2026-12-18，每次都下载 12 月 18 日的原始数据。若 11 月的审核数据到期且尚未更新，
    还会下载 11 月整月的审核报表。其他日期沿用台账记录，检查时发现缺日就报错停止。

    返回的 records 按城市代码保存每日记录，stations 是本次下载使用的国控站清单。
    baseline_path 记录传入的复核总表路径，baseline_cutoff 是允许采用总表记录的日期上限。
    只有完整模式会读取指定的总表。如果没有采用总表记录，baseline_cutoff 为 None。
    """
    # ── 1/4 保存年度 Excel 中的人工确认值，再下载并核对城市报表 ──
    try:
        # 后续会重新生成年度工作簿，先单独保存用户在表里填写的确认值，避免丢失。
        import_excel_manual_overrides(
            project_dir=PROJECT_DIR, ledger_path=CITY_DAILY_LEDGER_PATH, corrections_path=DAILY_QC_CORRECTIONS_PATH,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH, year=end_date.year)
        # 这里把下载和读表两个函数交给 sync_city_daily_ledger()。它先调用 download 下载截止日原始报表，
        # 再调用 read_daily 读取 PM2.5 和 AQI。上月需要更新时，再按同样顺序处理审核报表。
        # 报表通过检查后，程序才把新记录合并到长期台账。
        city_sync = sync_city_daily_ledger(
            CITY_DAILY_LEDGER_PATH, target_date=end_date, policy_date=policy_date, cities=CITY_NAMES.values(),
            raw_pollutants=("pm25", "aqi"),
            download=partial(download_city_daily_data, state_path=login_state_path, output_dir=download_dir,
                             expected_stations=expected_stations, show_browser=show_browser),
            read_daily=read_briefing_city_daily)
        # ── 2/4 检查年初至截止日的记录，按日期选出审核值或原始值 ──
        ledger = city_sync.ledger
        missing_reviewed = missing_city_daily_dates(
            ledger, cities=CITY_NAMES.values(), start_date=reviewed_period[0], end_date=reviewed_period[1],
            source_kind="reviewed") if reviewed_period else []
        missing_raw = missing_city_daily_dates(
            ledger, cities=CITY_NAMES.values(), start_date=raw_period[0], end_date=raw_period[1],
            source_kind="raw")
        # 审核数据和原始数据都齐全后，才允许继续计算简报。
        if missing_reviewed or missing_raw:
            missing_day = (missing_reviewed or missing_raw)[0]
            raise BriefingError(f"所有地市日数据更新台账缺少{missing_day}，已停止计算。")
        ledger_daily = materialize_city_daily_ledger(
            ledger, cities=CITY_NAMES.values(), start_date=start_date, end_date=end_date, raw_start=raw_period[0])
        # ── 3/4 先按每日图表人工质控修正.json 修正本次统计用的日值 ──
        applied_corrections = apply_manual_corrections(
            ledger_daily, corrections_path=DAILY_QC_CORRECTIONS_PATH, target_date=end_date)
        # 简报记录继续使用旧的状态字段，详细处理状态留给图表质量检查。
        for item in applied_corrections:
            item["status"] = "applied"
            item.pop("corrections_file")
    except CityDailyLedgerError as exc:
        raise BriefingError(str(exc)) from exc
    stations = city_sync.stations

    # ── 4/4 按需合并人工复核总表，最后采用年度 Excel 确认值并保存更新记录 ──
    # --baseline-xlsx 指定的是另一份人工复核工作总表。仅下载模式跳过这份表。
    baseline_path = baseline_xlsx
    baseline_cutoff = None
    if baseline_path is not None and not download_only:
        baseline_path = baseline_path.expanduser().resolve()
        if not baseline_path.is_file():
            raise BriefingError(f"配置的历史基线工作簿不存在：{baseline_path}")
        baseline = read_baseline_records(baseline_path, start_date=start_date, end_date=end_date)
        records, baseline_cutoff = merge_reviewed_baseline(
            ledger_daily_to_city_records(ledger_daily), baseline,
            replace_through=(reviewed_period[1] if reviewed_period else start_date - timedelta(days=1)))
        # 人工复核总表只替换较早审核日期的 PM2.5 和 AQI，Excel 确认值最后覆盖。
        for code, rows in records.items():
            for item in rows:
                city_day = ledger_daily[CITY_NAMES[code]][item.observation_date]
                city_day["pm25"] = item.pm25
                city_day["aqi"] = item.aqi
    # 同一城市、日期和指标有多次修改时，以第 1 步保存的年度 Excel 确认值为准。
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
    return records, stations, baseline_path, baseline_cutoff


def _prepare_county_data(
    *,
    end_date: date,
    login_state_path: Path,
    output_dir: Path,
    download_dir: Path,
    show_browser: bool,
) -> tuple[list[CountySummary], list[dict[str, str]]]:
    """供 run() 调用：下载截止日当天的区县报表，更新区县台账后导出年度查看表。

    返回四区县的浓度和排名 counties，以及下载时选用的国控、省控站点清单 county_stations。
    例如 CountySummary(county="昌江区", pm25=26.0, rank=1) 表示昌江区当天的 PM2.5 浓度排第 1。
    """
    # ── 1/3 下载当天的报表，读出四区县的 PM2.5 浓度和排名 ──
    county_path, county_stations = download_county_daily_data(
        state_path=login_state_path, output_dir=download_dir, target_date=end_date,
        show_browser=show_browser)
    counties = read_county_summaries(county_path)
    # ── 2/3 按截止日期保存各区县的浓度，同时记录数据来自哪份报表 ──
    county_ledger_update = update_county_ledger(
        COUNTY_DAILY_LEDGER_PATH, observation_date=end_date, values={item.county: item.pm25 for item in counties},
        source_file=county_path)
    # ── 3/3 城市和区县台账都更新后，再生成共用的年度查看表 ──
    # 把查看表的路径记入县区日值更新台账记录.json，方便从本次结果找到年度表。
    try:
        city_daily_ledger_excel = export_city_daily_ledger_excel(
            project_dir=PROJECT_DIR, ledger_path=CITY_DAILY_LEDGER_PATH, corrections_path=DAILY_QC_CORRECTIONS_PATH,
            year=end_date.year)
    except CityDailyLedgerError as exc:
        raise BriefingError(str(exc)) from exc
    county_ledger_update["combined_ledger_excel"] = str(city_daily_ledger_excel.resolve())
    (output_dir / "县区日值更新台账记录.json").write_text(
        json.dumps(county_ledger_update, ensure_ascii=False, indent=2), encoding="utf-8")
    return counties, county_stations


# ── 3/3 从启动程序到生成简报，中间做了什么？ ──
# 从本区末尾的 main() 开始读。它把启动选项交给 run()，再把返回的文字和目录显示给用户。
# run() 的前 3 步负责确定日期、下载数据和更新台账。到第 4 步，两种运行模式才决定输出什么。
# 仅下载模式返回完成提示，完整模式返回简报全文。run() 报错时，main() 调用 _record_failure() 保存详情。
def run(args: argparse.Namespace) -> tuple[str, Path]:
    """按 args 准备城市和区县数据，返回要显示的文字和结果目录。

    未指定 args.date 时以北京时间昨天为截止日，统计范围从该年 1 月 1 日开始。
    完整模式返回简报全文。仅下载模式写完下载清单.json 后，返回“简报数据下载完成（未生成计算结果和文字）。”。
    例如截止日为 2026-12-18 时，第二项是输出根目录下 2026-12-18 文件夹的绝对路径。
    """
    # ── 1/4 确定统计到哪一天、文件存在哪里、哪些日期用审核值 ──
    end_date = args.date or (datetime.now(SHANGHAI_TIME).date() - timedelta(days=1))
    start_date = date(end_date.year, 1, 1)
    if end_date < start_date:
        raise BriefingError("截止日期无效。")
    output_dir = args.output_root.expanduser().resolve() / end_date.isoformat()
    download_dir = output_dir / DOWNLOAD_DIRECTORY_NAME
    login_state_path = args.state.expanduser().resolve()
    # 以截止日的次日作为汇报日。即使以后补做这份简报，也按当时的汇报日期判断上月是否该用审核值。
    policy_date = end_date + timedelta(days=1)
    reviewed_period, raw_period = current_year_source_periods(end_date, policy_date=policy_date)

    # ── 2/4 下载城市报表，更新长期台账，整理年初至截止日的城市记录 ──
    # 每次下载截止日当天的原始数据。上月审核数据到期且尚未更新时，再下载上月整月的审核数据。
    # 其余日期从台账读取。核对日期、应用人工修正后，返回的 records 供第 4 步计算年度指标和排名。
    records, stations, baseline_path, baseline_cutoff = _prepare_city_data(
        start_date=start_date, end_date=end_date, policy_date=policy_date,
        reviewed_period=reviewed_period, raw_period=raw_period, login_state_path=login_state_path,
        output_dir=output_dir, download_dir=download_dir, expected_stations=args.expected_stations,
        show_browser=args.show_browser, baseline_xlsx=args.baseline_xlsx, download_only=args.download_only)

    # ── 3/4 下载截止日当天的区县报表，更新区县台账，再导出年度查看表 ──
    # counties 里已经有四区县当天的 PM2.5 浓度和排名，生成简报时直接用这些结果。
    counties, county_stations = _prepare_county_data(
        end_date=end_date, login_state_path=login_state_path, output_dir=output_dir,
        download_dir=download_dir, show_browser=args.show_browser)

    # ── 4/4 仅下载模式写完清单就结束，完整模式继续生成简报 ──
    if args.download_only:
        downloaded = sorted(
            path.name for path in download_dir.iterdir()
            if path.is_file() and path.suffix.lower() in {".xls", ".xlsx", ".json"})
        (output_dir / "下载清单.json").write_text(json.dumps({
            "type": "空气质量简报数据", "cutoff": end_date.isoformat(), "directory": DOWNLOAD_DIRECTORY_NAME,
            "files": downloaded}, ensure_ascii=False, indent=2), encoding="utf-8")
        return "简报数据下载完成（未生成计算结果和文字）。", output_dir
    # 用第 2 步的城市记录计算全省排名，取出景德镇的结果写成回顾，再接上第 3 步的区县排名。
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
    """供 main() 调用：把错误详情写入 error_log，向用户显示简短提示并返回退出码 1。

    traceback.format_exc() 提供完整错误经过，写入 error_log；message 打印到错误输出。
    """
    error_log.parent.mkdir(parents=True, exist_ok=True)
    error_log.write_text(traceback.format_exc(), encoding="utf-8")
    print(f"\n{message}", file=sys.stderr)
    return 1


def main(argv: list[str] | None = None) -> int:
    """运行命令行简报任务，并用退出码报告成功或失败。

    先由 parse_args() 解析 argv，再把选项交给 run()。
    run() 成功时显示返回的文字和结果目录并返回 0。run() 抛出异常时记录错误详情并返回 1。
    """
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    args = parse_args(argv)
    try:
        full_text, output_dir = run(args)
    except (BriefingError, PlaywrightTimeoutError, OSError, xlrd.XLRDError) as exc:
        return _record_failure(ERROR_LOG, f"生成失败：{exc}")
    except Exception as exc:  # 保存意外错误详情，方便排查网页变化等问题
        return _record_failure(ERROR_LOG, f"生成失败：{type(exc).__name__}: {exc}")
    ERROR_LOG.unlink(missing_ok=True)
    print("\n生成成功：\n")
    print(full_text)
    print(f"\n结果文件夹：{output_dir}")
    return 0


__all__ = ["main", "run", "parse_args"]

if __name__ == "__main__":
    raise SystemExit(main())
