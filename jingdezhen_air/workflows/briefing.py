# 导读：空气质量简报主模块，负责下载省平台城市/区县数据、计算年累计与排名并生成昨日回顾与短报。
"""下载城市与区县数据并生成景德镇空气质量简报的回顾和排名。

同时为 generate_daily_charts.py 等模块提供 CITY_NAMES、parse_number、download_city_daily_data 等公共能力。
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import re
import sys
import traceback
from collections import defaultdict
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_EVEN, ROUND_HALF_UP
from functools import partial
from pathlib import Path
from typing import Iterable

from jingdezhen_air.common.excel_io import read_xls_matrix
from urllib.parse import parse_qs, unquote, urljoin, urlparse

import xlrd
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright

from jingdezhen_air.portal.access_lock import AIR_PLATFORM, platform_locked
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


ROOT_URL = "http://111.75.227.199:18081/"
DAILY_URL = urljoin(ROOT_URL, "Page/AirCityDaily")
COUNTY_URL = urljoin(ROOT_URL, "Page/DistrictAreaAnyTimeRange")
SELECTOR_URL = urljoin(
    ROOT_URL,
    "Page/StationSelector?id=StationCode&text=StationCode_Text&multiple=true&showType=SlideDown",
)
COUNTY_SELECTOR_URL = urljoin(
    ROOT_URL,
    "Page/NewDistrictStationSelector?id=StationCode&text=StationCode_Text&multiple=true&showType=SlideDown",
)
PROJECT_DIR = PROJECT_ROOT
DEFAULT_STATE_PATH = PROJECT_DIR / "private" / "storage_state.json"
ERROR_LOG = PROJECT_DIR / "private" / "last_briefing_error.txt"
DEFAULT_OUTPUT_ROOT = PROJECT_DIR / "briefing_outputs"
DOWNLOAD_DIRECTORY_NAME = "下载数据"
DAILY_QC_CORRECTIONS_PATH = PROJECT_DIR / "每日图表人工质控修正.json"
EXPECTED_NATIONAL_STATION_COUNT = 49
EXPECTED_COUNTY_NATIONAL_STATION_COUNT = 4
EXPECTED_COUNTY_PROVINCIAL_STATION_COUNT = 4
SHANGHAI_TIME = timezone(timedelta(hours=8))


CITY_NAMES = {
    "360100": "南昌市",
    "360200": "景德镇市",
    "360300": "萍乡市",
    "360400": "九江市",
    "360500": "新余市",
    "360600": "鹰潭市",
    "360700": "赣州市",
    "360800": "吉安市",
    "360900": "宜春市",
    "361000": "抚州市",
    "361100": "上饶市",
}
TARGET_CITY_CODE = "360200"
TARGET_COUNTIES = ("昌江区", "珠山区", "浮梁县", "乐平市")
COUNTY_TIE_ORDER = {name: index for index, name in enumerate(TARGET_COUNTIES)}


class BriefingError(RuntimeError):
    """可直接展示给使用者的采集或计算错误。"""


@dataclass(frozen=True)
class Observation:
    """单日城市观测值：只保存一个统计日的 PM2.5 与 AQI，缺失记为 None。

    示例：Observation(date(2026, 8, 27), 28.0, 64.0) 表示 2026-08-27 的 PM2.5 为 28.0、AQI 为 64；
    AQI 缺失时为 Observation(date(2026, 1, 2), 9.3, None)。
    """
    observation_date: date
    pm25: float | None
    aqi: float | None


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


@dataclass(frozen=True)
class CountySummary:
    """单个区县的 PM2.5 排名记录：排名、区县名和 PM2.5 浓度（微克/立方米）。

    示例：CountySummary(rank=1, county="昌江区", pm25=8.0)、CountySummary(rank=4, county="乐平市", pm25=12.0)。
    """
    rank: int
    county: str
    pm25: float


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


def parse_number(value: object) -> float | None:
    """解析有限数值，区分缺失与真实零值。"""
    if isinstance(value, (int, float)) and math.isfinite(float(value)):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return number if math.isfinite(number) else None


def parse_exported_date(value: object) -> date | None:
    """从导出字段提取日期。"""
    parts = re.findall(r"\d+", str(value))
    if len(parts) < 3:
        return None
    try:
        return date(int(parts[0]), int(parts[1]), int(parts[2]))
    except ValueError:
        return None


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


# ── 城市平台入口和导出校验 ──
def validate_portal_page(page, response, page_name: str, expected_selector: str) -> None:
    """检查报表页面标识，避免误读登录页。"""
    # 被平台重定向回登录页或 HTTP 状态异常时，提示走主菜单“登录数据平台”
    if response is None or not response.ok or "/Home/LogOn" in page.url:
        raise BriefingError(
            "登录会话已失效。请先在主菜单进入“登录数据平台”重新登录。"
        )
    # 平台有时返回 HTTP 200 但页面实际是 Page500，需主动拦截并提示重登或排查服务端
    if "/Home/Page500" in page.url:
        raise BriefingError(
            f"平台打开“{page_name}”时返回了服务器错误页（Page500）。"
            "请先在主菜单进入“登录数据平台”重新登录；如重新登录后仍如此，则是平台当前服务器异常。"
        )
    if page.locator(expected_selector).count() != 1:
        raise BriefingError(
            f"“{page_name}”已打开，但页面结构与程序记录不一致（缺少 {expected_selector}）。"
        )


def validate_export_url(
    export_url: str,
    *,
    start_date: date,
    end_date: date,
    national_codes: list[str],
    verity_state: str,
    ns_type: str = "2",
) -> None:
    """核对城市导出地址中的日期和查询条件。"""
    parsed = urlparse(export_url)
    query = parse_qs(parsed.query)
    expected = {
        "sdtDate": start_date.isoformat(),
        "edtDate": end_date.isoformat(),
        "VerityState": verity_state,
        "NsType": ns_type,
    }
    for key, value in expected.items():
        if query.get(key, [None])[0] != value:
            raise BriefingError(f"导出参数 {key} 未通过校验，已停止下载。")

    encoded_codes = query.get("StationCode", [""])[0]
    actual_codes = unquote(encoded_codes).split(",") if encoded_codes else []
    if actual_codes != national_codes:
        raise BriefingError("导出参数中的站点编码与国控站清单不一致，已停止下载。")


# [周图导航·城市下载] 在线补城市日值或获取上年同期时，从周图的下载回调进入这里。
# 按调用方给定的日期及审核状态请求平台，返回导出的工作簿路径和国控站清单。
@platform_locked(AIR_PLATFORM)
def download_city_daily_data(
    *,
    state_path: Path,
    output_dir: Path,
    start_date: date,
    end_date: date,
    expected_stations: int,
    show_browser: bool,
    verity_state: str,
    file_tag: str,
    ns_type: str = "2",
) -> tuple[Path, list[dict[str, str]]]:
    """持有平台锁查询日值，保存报表并返回选站信息。"""
    if verity_state not in {"0", "1"}:
        raise BriefingError("城市日均数据源只能选择原始（实况）或审核（实况）。")
    if ns_type not in {"1", "2"}:
        raise BriefingError("城市日均评价标准只能选择旧标准（1）或新标准（2）。")
    if not state_path.is_file():
        raise BriefingError("尚未找到登录会话。请先打开 START_BRIEFING.bat，在主菜单进入“登录数据平台”完成登录。")
    output_dir.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not show_browser)
        air_browser_context = browser.new_context(
            storage_state=str(state_path), locale="zh-CN", timezone_id="Asia/Shanghai"
        )
        try:
            selector = air_browser_context.new_page()
            response = selector.goto(SELECTOR_URL, wait_until="networkidle", timeout=45_000)
            validate_portal_page(
                selector, response, "\u57ce\u5e02\u7ad9\u70b9\u9009\u62e9\u5668", "input[name=StationCategory]"
            )

            category_input = selector.locator("input[name=StationCategory]")
            if category_input.input_value() != "155":
                selector.locator('#StationCategory a[value="155"]').click()
                selector.wait_for_timeout(800)
            if category_input.input_value() != "155":
                raise BriefingError("未能锁定“十五五”站点类别，已停止计算。")

            selector.locator('#StationTypeId a[value="1"]').click()
            selector.wait_for_timeout(1_200)
            if selector.locator("input[name=StationTypeId]").input_value() != "1":
                raise BriefingError("未能锁定“国控”站点类型，已停止计算。")

            stations = selector.locator("input[name=Station]").evaluate_all(
                "els => els.map(e => ({code:e.value,name:e.getAttribute('txt')}))"
            )
            normalized_stations = [
                {"code": str(item["code"]), "name": str(item["name"])} for item in stations
            ]
            codes = [item["code"] for item in normalized_stations]
            if len(codes) != expected_stations:
                raise BriefingError(
                    f"国控站数量由预期的 {expected_stations} 变为 {len(codes)}。"
                    "为防止选错站点，本次已停止；请把窗口截图发给 Codex核对。"
                )
            if len(set(codes)) != len(codes) or any(
                re.fullmatch(r"\d{4}A", code) is None for code in codes
            ):
                raise BriefingError("国控站编码存在重复或格式异常，已停止计算。")
            selector.close()

            station_log = {
                "station_category": "155",
                "station_category_name": "十五五",
                "station_type": "1",
                "station_type_name": "国控",
                "count": len(normalized_stations),
                "stations": normalized_stations,
            }
            (output_dir / "national_stations.json").write_text(
                json.dumps(station_log, ensure_ascii=False, indent=2), encoding="utf-8"
            )

            page = air_browser_context.new_page()
            response = page.goto(DAILY_URL, wait_until="networkidle", timeout=45_000)
            validate_portal_page(page, response, "\u57ce\u5e02\u65e5\u5747\u503c\u73b0\u72b6\u8868", "#btnSearch")

            station_codes = ",".join(codes)
            station_names = ",".join(item["name"] for item in normalized_stations)
            page.locator("#StationCode").evaluate("(e, value) => e.value = value", station_codes)
            page.locator("#StationCode_Text").evaluate(
                "(e, value) => e.value = value", station_names
            )
            page.locator("#sdtDate").fill(start_date.isoformat())
            page.locator("#edtDate").fill(end_date.isoformat())
            page.locator("input[name=VerityState]").evaluate(
                "(e, value) => e.value = value", verity_state
            )
            page.locator("input[name=NsType]").evaluate(
                "(e, value) => e.value = value", ns_type
            )

            # 网站会在“查询”时把当前表单同步到表格组件的导出设置中。
            # 必须等待这个同源组件请求成功，否则导出仍会沿用页面默认日期。
            with page.expect_response(
                lambda item: (
                    item.request.method == "POST" and "/Page/Component/" in item.url
                ),
                timeout=120_000,
            ) as pending_query:
                page.locator("#btnSearch").click()
            query_response = pending_query.value
            if not query_response.ok:
                raise BriefingError(f"平台查询失败：HTTP {query_response.status}。")
            if page.locator("#sdtDate").input_value() != start_date.isoformat():
                raise BriefingError("查询起始日期未被平台接受，已停止下载。")
            if page.locator("#edtDate").input_value() != end_date.isoformat():
                raise BriefingError("查询截止日期未被平台接受，已停止下载。")

            page.evaluate(
                "window.__briefingExportUrl = null; "
                "window.open = u => { window.__briefingExportUrl = u; };"
            )
            page.locator("#btnExportExcel").click()
            export_url = page.evaluate("window.__briefingExportUrl")
            if not export_url:
                raise BriefingError("平台没有生成 Excel 导出地址。")
            export_url = urljoin(ROOT_URL, export_url)
            validate_export_url(
                export_url,
                start_date=start_date,
                end_date=end_date,
                national_codes=codes,
                verity_state=verity_state,
                ns_type=ns_type,
            )

            download = air_browser_context.request.get(export_url, timeout=120_000)
            if not download.ok:
                raise BriefingError(f"平台导出失败：HTTP {download.status}。")
            body = download.body()
            if not body.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
                raise BriefingError("平台返回的文件不是有效的 Excel .xls 文件。")
            raw_path = output_dir / f"city_daily_{file_tag}_{start_date}_{end_date}.xls"
            raw_path.write_bytes(body)
            return raw_path, normalized_stations
        finally:
            air_browser_context.close()
            browser.close()


# ── 区县报表地址校验及下载 ──
def validate_county_export_url(
    export_url: str,
    *,
    target_date: date,
    station_codes: list[str],
) -> None:
    """核验区县导出请求与目标日期。"""
    parsed = urlparse(export_url)
    query = parse_qs(parsed.query)
    expected = {
        "sdtDate": target_date.isoformat(),
        "edtDate": target_date.isoformat(),
        "VerityState": "0",
    }
    for key, value in expected.items():
        if query.get(key, [None])[0] != value:
            raise BriefingError(f"县区导出参数 {key} 未通过校验，已停止下载。")

    encoded_codes = query.get("StationCode", [""])[0]
    actual_codes = unquote(encoded_codes).split(",") if encoded_codes else []
    if actual_codes != station_codes:
        raise BriefingError("县区导出参数中的站点编码与国控＋省控清单不一致，已停止下载。")


@platform_locked(AIR_PLATFORM)
def download_county_daily_data(
    *,
    state_path: Path,
    output_dir: Path,
    target_date: date,
    show_browser: bool,
) -> tuple[Path, list[dict[str, str]]]:
    """下载景德镇四区县日均浓度；站点范围为十五五国控＋省控。"""
    if not state_path.is_file():
        raise BriefingError("尚未找到登录会话。请先打开 START_BRIEFING.bat，在主菜单进入“登录数据平台”完成登录。")

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not show_browser)
        context = browser.new_context(
            storage_state=str(state_path), locale="zh-CN", timezone_id="Asia/Shanghai"
        )
        try:
            selector = context.new_page()
            response = selector.goto(
                COUNTY_SELECTOR_URL, wait_until="networkidle", timeout=45_000
            )
            validate_portal_page(
                selector, response, "\u533a\u53bf\u7ad9\u70b9\u9009\u62e9\u5668", "input[name=StationCategory]"
            )

            category_input = selector.locator("input[name=StationCategory]")
            if category_input.input_value() != "155":
                selector.locator('#StationCategory a[value="155"]').click()
                selector.wait_for_timeout(800)
            if category_input.input_value() != "155":
                raise BriefingError("县区站点未能锁定“十五五”，已停止计算。")

            station_groups: dict[str, list[dict[str, str]]] = {}
            for station_type, label, expected_count in (
                ("1", "国控", EXPECTED_COUNTY_NATIONAL_STATION_COUNT),
                ("2", "省控", EXPECTED_COUNTY_PROVINCIAL_STATION_COUNT),
            ):
                previous_station_codes = selector.locator(
                    "input[name=Station]"
                ).evaluate_all("els => els.map(e => e.value).join(',')")
                type_button = selector.locator(
                    f'#StationTypeId a[value="{station_type}"]'
                )
                type_button.click()
                try:
                    selector.wait_for_function(
                        """
                        ({stationType, previousStationCodes}) => {
                            const input = document.querySelector(
                                'input[name="StationTypeId"]'
                            );
                            const button = document.querySelector(
                                `#StationTypeId a[value="${stationType}"]`
                            );
                            const stationCodes = Array.from(
                                document.querySelectorAll('input[name="Station"]')
                            ).map(item => item.value).join(',');
                            return input?.value === stationType
                                && button?.classList.contains('active')
                                && stationCodes !== previousStationCodes;
                        }
                        """,
                        arg={
                            "stationType": station_type,
                            "previousStationCodes": previous_station_codes,
                        },
                        timeout=10_000,
                    )
                except PlaywrightTimeoutError as exc:
                    raise BriefingError(
                        f"县区站点选择器未能完成“{label}”列表刷新，已停止计算。"
                    ) from exc

                # 平台切换“国控/省控”时会异步重建地区树和站点列表。
                # 必须在每次切换类型后重新确认景德镇市，不能只看已经先行
                # 改值的隐藏字段，否则可能把尚未刷新的“全部”8站误当国控站。
                city_anchor = selector.locator('a[title="景德镇市"]')
                if city_anchor.count() != 1:
                    raise BriefingError(
                        f"切换到“{label}”后未找到唯一的“景德镇市”。"
                    )
                city_check = city_anchor.locator("..").locator("[treenode_check]")
                if "checkbox_true" not in (city_check.get_attribute("class") or ""):
                    # 地区树可能位于隐藏面板；DOM click仍会调用平台原生勾选处理器。
                    city_check.evaluate("element => element.click()")

                try:
                    selector.wait_for_function(
                        """
                        ({stationType, expectedCount}) => {
                            const input = document.querySelector(
                                'input[name="StationTypeId"]'
                            );
                            const button = document.querySelector(
                                `#StationTypeId a[value="${stationType}"]`
                            );
                            return input?.value === stationType
                                && button?.classList.contains('active')
                                && document.querySelectorAll(
                                    'input[name="Station"]'
                                ).length === expectedCount;
                        }
                        """,
                        arg={
                            "stationType": station_type,
                            "expectedCount": expected_count,
                        },
                        timeout=15_000,
                    )
                except PlaywrightTimeoutError as exc:
                    actual_count = selector.locator("input[name=Station]").count()
                    raise BriefingError(
                        f"县区站点选择器已选择“{label}”，但景德镇站点列表"
                        f"未刷新为 {expected_count} 个（当前 {actual_count} 个）。"
                    ) from exc

                if "checkbox_true" not in (city_check.get_attribute("class") or ""):
                    raise BriefingError(
                        f"县区站点选择器在“{label}”范围内未能锁定“景德镇市”。"
                    )
                raw_stations = selector.locator("input[name=Station]").evaluate_all(
                    "els => els.map(e => ({code:e.value,name:e.getAttribute('txt')}))"
                )
                normalized = [
                    {"code": str(item["code"]), "name": str(item["name"])}
                    for item in raw_stations
                ]
                if len(normalized) != expected_count:
                    raise BriefingError(
                        f"景德镇十五五{label}站数量由预期的 {expected_count} 变为 "
                        f"{len(normalized)}。为防止选错站点，本次已停止。"
                    )
                station_groups[label] = normalized

            stations = station_groups["国控"] + station_groups["省控"]
            codes = [item["code"] for item in stations]
            if len(set(codes)) != len(codes) or any(
                re.fullmatch(r"\d{4}A_360200", code) is None for code in codes
            ):
                raise BriefingError("县区国控＋省控站编码存在重复或格式异常，已停止计算。")
            selector.close()

            station_log = {
                "station_category": "155",
                "station_category_name": "十五五",
                "city": "景德镇市",
                "city_code": TARGET_CITY_CODE,
                "included_station_types": ["国控", "省控"],
                "excluded_station_types": ["乡镇"],
                "national_count": len(station_groups["国控"]),
                "provincial_count": len(station_groups["省控"]),
                "count": len(stations),
                "stations": station_groups,
            }
            (output_dir / "county_stations.json").write_text(
                json.dumps(station_log, ensure_ascii=False, indent=2), encoding="utf-8"
            )

            page = context.new_page()
            response = page.goto(COUNTY_URL, wait_until="networkidle", timeout=45_000)
            validate_portal_page(
                page, response, "\u533a\u53bf\u73af\u5883\u7a7a\u6c14\u6d53\u5ea6\u8868", "#btnSearch"
            )

            page.locator("#StationCode").evaluate(
                "(e, value) => e.value = value", ",".join(codes)
            )
            page.locator("#StationCode_Text").evaluate(
                "(e, value) => e.value = value",
                ",".join(item["name"] for item in stations),
            )
            page.locator("#sdtDate").fill(target_date.isoformat())
            page.locator("#edtDate").fill(target_date.isoformat())
            page.locator("input[name=VerityState]").evaluate("e => e.value = '0'")

            with page.expect_response(
                lambda item: (
                    item.request.method == "POST" and "/Page/Component/" in item.url
                ),
                timeout=120_000,
            ) as pending_query:
                page.locator("#btnSearch").click()
            query_response = pending_query.value
            if not query_response.ok:
                raise BriefingError(f"县区平台查询失败：HTTP {query_response.status}。")
            if page.locator("#sdtDate").input_value() != target_date.isoformat() or page.locator(
                "#edtDate"
            ).input_value() != target_date.isoformat():
                raise BriefingError("县区查询日期未被平台接受，已停止下载。")

            page.evaluate(
                "window.__countyExportUrl = null; "
                "window.open = u => { window.__countyExportUrl = u; };"
            )
            page.locator("#btnExportExcel").click()
            export_url = page.evaluate("window.__countyExportUrl")
            if not export_url:
                raise BriefingError("县区平台没有生成 Excel 导出地址。")
            export_url = urljoin(ROOT_URL, export_url)
            validate_county_export_url(
                export_url, target_date=target_date, station_codes=codes
            )

            download = context.request.get(export_url, timeout=120_000)
            if not download.ok:
                raise BriefingError(f"县区平台导出失败：HTTP {download.status}。")
            body = download.body()
            if not body.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
                raise BriefingError("县区平台返回的文件不是有效的 Excel .xls 文件。")
            raw_path = output_dir / f"county_daily_{target_date}.xls"
            raw_path.write_bytes(body)
            return raw_path, stations
        finally:
            context.close()
            browser.close()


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


def read_baseline_records(
    workbook_path: Path,
    *,
    start_date: date,
    end_date: date,
) -> dict[str, list[Observation]]:
    """读取“数据源各地市”工作表；按固定城市代码与列位置读取，绕开旧文件乱码表头。"""
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        if "数据源各地市" not in workbook.sheetnames:
            raise BriefingError("历史基线工作簿中没有“数据源各地市”工作表。")
        sheet = workbook["数据源各地市"]
        records: dict[str, list[Observation]] = defaultdict(list)
        for row in sheet.iter_rows(min_row=2, values_only=True):
            code = str(row[1]).strip().removesuffix(".0") if len(row) > 1 else ""
            if code not in CITY_NAMES:
                continue
            value = row[3] if len(row) > 3 else None
            if isinstance(value, datetime):
                observation_date = value.date()
            elif isinstance(value, date):
                observation_date = value
            elif isinstance(value, (int, float)):
                observation_date = from_excel(value, workbook.epoch).date()
            else:
                observation_date = parse_exported_date(value)
            if observation_date is None or not start_date <= observation_date <= end_date:
                continue
            records[code].append(
                Observation(
                    observation_date=observation_date,
                    pm25=parse_number(row[8] if len(row) > 8 else None),
                    aqi=parse_number(row[10] if len(row) > 10 else None),
                )
            )
    finally:
        workbook.close()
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


# ── 区县汇总读取与城市统计 ──
def read_county_summaries(workbook_path: Path) -> list[CountySummary]:
    """从日报提取目标区县的统计项。"""
    values: dict[str, float] = {}
    for row in read_xls_matrix(workbook_path)[2:]:
        city = str(row[0]).strip() if len(row) > 0 else ""
        county = str(row[1]).strip() if len(row) > 1 else ""
        if city != "景德镇市" or county not in TARGET_COUNTIES:
            continue
        if county in values:
            raise BriefingError(f"县区导出数据中“{county}”出现重复行。")
        pm25 = parse_number(row[6] if len(row) > 6 else None)
        if pm25 is None:
            raise BriefingError(f"县区导出数据中“{county}”的 PM2.5 不是有效数值。")
        values[county] = pm25

    missing = [name for name in TARGET_COUNTIES if name not in values]
    if missing:
        raise BriefingError(f"县区导出数据缺少：{','.join(missing)}。")
    ordered = sorted(values.items(), key=lambda item: (item[1], COUNTY_TIE_ORDER[item[0]]))
    return [
        CountySummary(
            rank=1 + sum(other < pm25 for other in values.values()),
            county=county,
            pm25=pm25,
        )
        for county, pm25 in ordered
    ]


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
