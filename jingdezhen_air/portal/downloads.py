# 导读：空气平台页面校验、城市区县下载与报表查询导出入口。
"""平台网页校验与空气类报表下载：核对登录页面与导出地址，操作浏览器查询并保存 Excel 文件。

只依赖标准库、Playwright 与 jingdezhen_air.portal 下层模块，供门户客户端及各业务主流程共同调用。
"""

from __future__ import annotations

import json
import re
import time as time_module
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any, Sequence
from urllib.parse import parse_qs, unquote, urljoin, urlparse

from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import Frame, Locator, Page, TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright

from jingdezhen_air.portal.access_lock import AIR_PLATFORM, platform_locked
from jingdezhen_air.portal.parsers import BriefingError, DailyChartError


# ── 1/6 平台地址、站点数量与日期换算 ──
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
EXPECTED_COUNTY_NATIONAL_STATION_COUNT = 4
EXPECTED_COUNTY_PROVINCIAL_STATION_COUNT = 4
TARGET_CITY_CODE = "360200"


def previous_year_date(value: date) -> date:
    """映射到上年同日；闰年2月29日按上年2月28日处理。"""
    try:
        return value.replace(year=value.year - 1)
    except ValueError:
        return value.replace(year=value.year - 1, month=2, day=28)


# ── 2/6 城市报表下载与地址核对 ──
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


# ── 3/6 区县报表下载与地址核对 ──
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


# ── 4/6 页面文字与报表范围定位 ──
def _visible_locator(scope: Page | Frame, text: str):
    """在指定页面范围定位可见文字控件。"""
    locator = scope.get_by_text(re.compile(rf"^\s*{re.escape(text)}\s*$"))
    for index in range(locator.count()):
        candidate = locator.nth(index)
        try:
            if candidate.is_visible():
                return candidate
        except Exception:
            continue
    return None


# 旧平台控件受遮罩或可见性判定影响时，保留一次强制点击。
def _click_with_force_fallback(locator: Locator, *, timeout: int) -> None:
    """常规点击失败时按异常类型尝试强制点击。"""
    try:
        locator.click(timeout=timeout)
    except PlaywrightError:
        # 只有浏览器操作失败才走回退，编程错误直接暴露。
        locator.click(force=True, timeout=timeout)


def _click_first_text(page: Page, labels: Sequence[str]) -> str:
    """在期限内尝试候选文字，无法定位时报错。"""
    deadline = time_module.monotonic() + 20
    while time_module.monotonic() < deadline:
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
                    _click_with_force_fallback(candidate, timeout=4_000)
                    page.wait_for_timeout(1_200)
                    return label
        if fallback is not None:
            # 旧式 iframe 页有时会把可见标签报告为不可见；force 点击精确文本仍可触发选项卡。
            _click_with_force_fallback(fallback, timeout=4_000)
            page.wait_for_timeout(1_200)
            return fallback_label
        page.wait_for_timeout(300)
    raise DailyChartError(f"平台页面找不到菜单：{' / '.join(labels)}。")


def _report_scopes(page: Page) -> list[Page | Frame]:
    """列出可能承载报表的页面范围。"""
    return [page, *[frame for frame in page.frames if frame != page.main_frame]]


def _find_report_scope(
    page: Page,
    preferred_url_fragment: str | None = None,
    require_compare_dates: bool = False,
    timeout_seconds: float = 20,
) -> Page | Frame:
    """轮询页面范围，找到目标控件所在区域。"""
    deadline = time_module.monotonic() + timeout_seconds
    while time_module.monotonic() < deadline:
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
    """定位并激活同比报表页签，超时报告失败。"""
    deadline = time_module.monotonic() + 25
    candidates: list[tuple[Any, str | None]] = []
    while time_module.monotonic() < deadline and not candidates:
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
                while time_module.monotonic() < deadline:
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
            _click_with_force_fallback(candidate, timeout=4_000)
            # 点击会把对应的懒加载 iframe 从 about:blank 导航到
            # /Page/<key>。只点击一次并等待这个明确的目标 iframe 就绪；
            # 旧逻辑每4秒重复点击，平台响应较慢时会不断重置 iframe。
            preferred_fragment = (
                f"/Page/{report_key}" if report_key else None
            )
            remaining = max(1.0, deadline - time_module.monotonic())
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
    deadline = time_module.monotonic() + 20
    while time_module.monotonic() < deadline:
        for scope in _report_scopes(page):
            tab = scope.locator('[key="tabHourQuery"]')
            if tab.count() and tab.first.is_visible():
                tab.first.click()
                hourly_deadline = time_module.monotonic() + 20
                while time_module.monotonic() < hourly_deadline:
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
    """切换至日值统计页签。"""
    deadline = time_module.monotonic() + 20
    while time_module.monotonic() < deadline:
        for scope in _report_scopes(page):
            tab = scope.locator('[key="tabDayQuery"]')
            if not tab.count():
                tab = scope.get_by_text(re.compile(r"^\s*日均值\s*$"))
            if tab.count() and tab.first.is_visible():
                tab.first.click()
                daily_deadline = time_module.monotonic() + 20
                while time_module.monotonic() < daily_deadline:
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


# ── 5/6 查询表单填写、提交与导出保存 ──
def _set_hidden(scope: Page | Frame, name: str, value: str) -> None:
    """向匹配的隐藏字段写入查询值。"""
    locator = scope.locator(f'input[name="{name}"]')
    if locator.count():
        locator.first.evaluate(
            """(element, newValue) => {
                element.value = newValue;
                element.dispatchEvent(new Event('change', {bubbles: true}));
            }""",
            value,
        )


def _wait_for_report_idle(page: Page, scope: Page | Frame) -> None:
    """等待查询界面结束忙碌状态，超时中止。"""
    page.wait_for_timeout(500)
    # 大范围查询在该内网平台上人工操作也常需约1分钟。查询和导出分别
    # 计时，给查询阶段4分钟，避免把仍在正常计算误判为失败。
    deadline = time_module.monotonic() + 240
    last_probe_error: PlaywrightError | None = None
    probe_failed = False
    while time_module.monotonic() < deadline:
        busy = False
        probe_failed = False
        for current_scope in (scope,) if scope is page else (scope, page):
            try:
                mask_visible = current_scope.locator(".blockUI:visible, .blockMsg:visible").count() > 0
                processing = current_scope.get_by_text(re.compile(r"正在处理请求"))
                busy = mask_visible or any(
                    processing.nth(index).is_visible() for index in range(processing.count())
                )
            except PlaywrightError as exc:
                # 父页面没有遮罩也不能证明重新导航中的报表框架已空闲。
                last_probe_error = exc
                probe_failed = True
                continue
            if busy:
                break
        if not probe_failed and not busy:
            page.wait_for_timeout(300)
            return
        page.wait_for_timeout(300)
    if probe_failed:
        raise DailyChartError("平台查询超过4分钟，无法检查查询状态。") from last_probe_error
    raise DailyChartError("平台查询超过4分钟仍未完成。")


def _set_station_fields(
    scope: Page | Frame, station_codes: Sequence[str], station_names: Sequence[str]
) -> None:
    """将选中站点写入报表查询字段。"""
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


@dataclass(frozen=True)
class _ReportQueryValues:
    """报表查询表单写入并用于提交前回读的条件值，仅本模块内部使用。

    小时窗口：_ReportQueryValues("2026-08-27 01:00", "2026-08-28 07:00", None, None)。
    日均同比：_ReportQueryValues("2026-08-27", "2026-08-27", "2025-08-27", "2025-08-27")。
    """
    start_value: str
    end_value: str
    compare_start: str | None
    compare_end: str | None


def _fill_query_fields(
    page: Page, scope: Page | Frame, *, start_date: date, end_date: date, verity_state: str,
    station_codes: Sequence[str] | None = None, station_names: Sequence[str] | None = None,
    ns_type: str | None = None, hourly_window: bool = False, hourly_start_hour: int = 1,
    hourly_end_hour: int = 7) -> _ReportQueryValues:
    """核对小时时次并写入日期框、审核状态、数据源与站点字段，返回写入值。

    四站小时样例：start_date=date(2026, 8, 27), end_date=date(2026, 8, 28), hourly_window=True,
    hourly_start_hour=1, hourly_end_hour=7 → 四框写 2026-08-27 01:00 与 2026-08-28 07:00。
    """
    if hourly_window and not (0 <= hourly_start_hour <= 23 and 0 <= hourly_end_hour <= 23):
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
    date_field_values = [("#sdtDate", start_value), ("#edtDate", end_value)]
    compare_fields = (scope.locator("#sdtCompareDate").count(), scope.locator("#edtCompareDate").count())
    # 同比参数必须成组提供，缺一项就停止，避免沿用页面残留条件。
    if any(compare_fields) and not all(compare_fields):
        raise DailyChartError("同比报表的同期起止日期控件不完整。")
    compare_start: str | None = None
    compare_end: str | None = None
    if all(compare_fields):
        compare_start = previous_year_date(start_date).isoformat()
        compare_end = previous_year_date(end_date).isoformat()
        date_field_values.extend([("#sdtCompareDate", compare_start), ("#edtCompareDate", compare_end)])
    for selector, value in date_field_values:
        date_field = scope.locator(selector)
        date_field.fill(value)
        date_field.dispatch_event("input")
        date_field.dispatch_event("change")
        date_field.evaluate("element => element.blur()")
    _set_hidden(scope, "VerityState", verity_state)
    if ns_type is not None:
        _set_hidden(scope, "NsType", ns_type)
    if station_codes is not None and station_names is not None:
        _set_station_fields(scope, station_codes, station_names)
    # 日均值 iframe 的旧脚本会在控件已经可见后继续做一次异步初始化，
    # 偶尔把刚写入的日期和站点恢复成默认值。稍等后再核验，避免导出
    # “文件名正确、内容却是今天全省站点”的错误文件。
    page.wait_for_timeout(800)
    return _ReportQueryValues(
        start_value=start_value, end_value=end_value, compare_start=compare_start, compare_end=compare_end)


def _verify_query_fields(
    scope: Page | Frame, query_values: _ReportQueryValues, *, verity_state: str,
    station_codes: Sequence[str] | None) -> None:
    """提交查询前回读 5 类控件，核对平台没有把条件恢复成默认值。

    样例：query_values.start_value="2026-08-27 01:00" 而 #sdtDate 为 "2026-08-26 07:00" 时
    抛 DailyChartError("平台未接受起始日期，已停止下载。")。
    """
    # 先在提交查询前核验表单。部分平台页面在查询完成后会把顶部日期框和
    # 站点框恢复为默认值，但下方结果表实际仍是刚刚提交的查询结果；若在
    # 查询后检查这些输入框，会把正确结果误判成失败。下载内容随后还会由
    # 调用方按实际日期、站点和完整天数再次校验。
    if not scope.locator("#sdtDate").input_value().startswith(query_values.start_value):
        raise DailyChartError("平台未接受起始日期，已停止下载。")
    if not scope.locator("#edtDate").input_value().startswith(query_values.end_value):
        raise DailyChartError("平台未接受截止日期，已停止下载。")
    if query_values.compare_start is not None and query_values.compare_end is not None:
        if not scope.locator("#sdtCompareDate").input_value().startswith(query_values.compare_start):
            raise DailyChartError("平台未接受同期起始日期，已停止下载。")
        if not scope.locator("#edtCompareDate").input_value().startswith(query_values.compare_end):
            raise DailyChartError("平台未接受同期截止日期，已停止下载。")
    verity_state_field = scope.locator('input[name="VerityState"]')
    if verity_state_field.count() and verity_state_field.first.input_value() != verity_state:
        raise DailyChartError("平台数据源不是预期的审核/原始状态。")
    if station_codes is not None:
        entered_station_codes = [
            value for value in scope.locator("#StationCode").input_value().split(",") if value
        ]
        if entered_station_codes != list(station_codes):
            raise DailyChartError("平台站点编码与预期站点清单不一致。")


def _submit_report_query(page: Page, scope: Page | Frame) -> None:
    """点击“查询”按钮并等待报表查询空闲。

    样例：#btnSearch 不存在而页面有文本“查询”时改点文本按钮；两者都没有时
    抛 DailyChartError("报表页面没有“查询”按钮。")。
    """
    search_button = scope.locator("#btnSearch")
    if not search_button.count():
        search_button = scope.get_by_text(re.compile(r"^\s*查询\s*$"))
    if not search_button.count():
        raise DailyChartError("报表页面没有“查询”按钮。")
    _click_with_force_fallback(search_button.first, timeout=5_000)
    _wait_for_report_idle(page, scope)


def _save_exported_report(page: Page, scope: Page | Frame, output_path: Path) -> None:
    """点击“导出 Excel”，监听下载事件与 window.open 导出地址并保存文件。

    样例：output_path=run_dir / "下载数据" / "四国控站小时值_2026-08-27_01至2026-08-28_07.xls"；
    平台导出接口 HTTP 500 时抛 DailyChartError("平台导出接口返回HTTP 500，未能下载 Excel。")。
    """
    export_button = scope.locator("#btnExportExcel, #btnExport")
    if not export_button.count():
        raise DailyChartError("报表页面没有“导出 Excel”按钮。")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    # 平台存在两种导出实现：浏览器 download 事件，以及延迟调用
    # window.open(导出地址)。区县累计表生成文件可能再耗时约1分钟，不能
    # 只在点击瞬间读取 window.open，也不能只等待 download 事件。这里点击
    # 一次后同时监听两条路径，最长独立等待5分钟。
    captured_downloads: list[Any] = []
    opened_pages: list[Any] = []
    on_download = captured_downloads.append
    on_popup = opened_pages.append
    page.on("download", on_download)
    page.context.on("page", on_popup)
    export_url: str | None = None
    try:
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
        _click_with_force_fallback(export_button.first, timeout=5_000)
        deadline = time_module.monotonic() + 300
        while time_module.monotonic() < deadline:
            try:
                export_url = scope.evaluate("() => window.__codexExportUrl")
            except Exception:
                export_url = None
            if export_url or captured_downloads:
                break
            for opened_page in opened_pages:
                try:
                    opened_url = str(opened_page.url)
                except Exception:
                    continue
                if opened_url and opened_url != "about:blank":
                    export_url = opened_url
                    break
            if export_url:
                break
            page.wait_for_timeout(250)
    finally:
        # 同一页面可能接着下载下一份材料，及时移除本次监听。
        page.remove_listener("download", on_download)
        page.context.remove_listener("page", on_popup)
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
        response = page.context.request.get(export_url, headers={"Referer": str(scope.url)}, timeout=300_000)
        if not response.ok:
            raise DailyChartError(f"平台导出接口返回HTTP {response.status}，未能下载 Excel。")
        output_path.write_bytes(response.body())
    elif captured_downloads:
        download = captured_downloads[0]
        download.save_as(str(output_path))
    else:
        raise DailyChartError("点击导出后等待5分钟仍未收到文件；可手动导出并使用每周七图的手动补数功能。")


def _validate_exported_file(output_path: Path) -> Path:
    """核对导出文件具有 Excel 二进制文件头，不合法则删除文件并报错。

    样例：文件头为 D0CF11E0A1B11AE1 时返回原路径；为 HTML 字节时删除文件并
    抛 DailyChartError("平台返回的文件不是有效的 Excel .xls 文件。")。
    """
    file_bytes = output_path.read_bytes()
    if not file_bytes.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        output_path.unlink(missing_ok=True)
        raise DailyChartError("平台返回的文件不是有效的 Excel .xls 文件。")
    return output_path


# [周图导航·空气报表操作] 公共下载入口调用本函数；在已打开的报表页面设定查询条件并触发导出。
def _query_and_export(
    *, page: Page, scope: Page | Frame, output_path: Path, start_date: date, end_date: date,
    verity_state: str, station_codes: Sequence[str] | None = None, station_names: Sequence[str] | None = None,
    ns_type: str | None = None, hourly_window: bool = False, hourly_start_hour: int = 1,
    hourly_end_hour: int = 7) -> Path:
    """核对日期和同比参数，提交查询并保存导出文件。"""
    # ── 1/5 写入日期、状态、数据源与站点字段 ──
    query_values = _fill_query_fields(
        page, scope, start_date=start_date, end_date=end_date, verity_state=verity_state,
        station_codes=station_codes, station_names=station_names, ns_type=ns_type,
        hourly_window=hourly_window, hourly_start_hour=hourly_start_hour, hourly_end_hour=hourly_end_hour)

    # ── 2/5 回读核对平台没有恢复默认值 ──
    _verify_query_fields(scope, query_values, verity_state=verity_state, station_codes=station_codes)

    # ── 3/5 点击查询并等待平台空闲 ──
    _submit_report_query(page, scope)

    # ── 4/5 点击导出并保存文件 ──
    _save_exported_report(page, scope, output_path)

    # ── 5/5 校验文件头并返回导出路径 ──
    return _validate_exported_file(output_path)


# ── 6/6 浏览器会话、报表打开与公共下载入口 ──
def _open_authenticated_context(state_path: Path, show_browser: bool):
    """启动浏览器并加载已有会话。"""
    playwright = sync_playwright().start()
    browser = playwright.chromium.launch(headless=not show_browser)
    context = browser.new_context(
        storage_state=str(state_path), locale="zh-CN", timezone_id="Asia/Shanghai"
    )
    return playwright, browser, context


def _open_report_from_navigation(
    page: Page, *, parent_labels: Sequence[str], intermediate_labels: Sequence[str] | None,
    report_labels: Sequence[str], select_hourly: bool, select_daily: bool) -> Page | Frame:
    """从平台首页逐级点击菜单进入指定报表并定位报表区域。

    四站小时样例：parent_labels=("数据查询",), intermediate_labels=("站点",),
    report_labels=("站点监测数据查询",), select_hourly=True → 点“小时值”后定位报表框架。
    """
    home_response = page.goto(ROOT_URL, wait_until="domcontentloaded", timeout=45_000)
    page.wait_for_timeout(1_500)
    if home_response is None or "/Home/LogOn" in page.url:
        raise DailyChartError("登录会话已失效，请先在主菜单进入“登录数据平台”重新登录。")
    if not home_response.ok or "/Home/Page500" in page.url:
        raise DailyChartError(f"平台首页当前不可用（HTTP {home_response.status}）。")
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
    preferred_url_fragment = (
        "/Page/StationSearchHourQuery" if select_hourly
        else ("/Page/StationSearchDayQuery" if select_daily else None)
    )
    return _find_report_scope(page, preferred_url_fragment=preferred_url_fragment)


def _open_report_page(
    page: Page, *, direct_report_path: str | None, parent_labels: Sequence[str],
    intermediate_labels: Sequence[str] | None, report_labels: Sequence[str],
    select_hourly: bool, select_daily: bool) -> Page | Frame:
    """有直达路径先打开直达报表页，HTTP 5xx 或 Page500 时回退菜单导航。

    样例：direct_report_path="/Page/StationSearchHourQuery" 返回 502 时改走菜单导航；
    返回 403 时抛 DailyChartError("平台打开报表直达页失败（HTTP 403）：/Page/StationSearchHourQuery。")。
    """
    if not direct_report_path:
        return _open_report_from_navigation(
            page, parent_labels=parent_labels, intermediate_labels=intermediate_labels,
            report_labels=report_labels, select_hourly=select_hourly, select_daily=select_daily)
    direct_url = f"{ROOT_URL.rstrip('/')}/{direct_report_path.lstrip('/')}"
    direct_response = page.goto(direct_url, wait_until="domcontentloaded", timeout=45_000)
    if direct_response is None or "/Home/LogOn" in page.url:
        raise DailyChartError("登录会话已失效，请先在主菜单进入“登录数据平台”重新登录。")
    if direct_response.status >= 500 or "/Home/Page500" in page.url:
        # 小时报表直达页偶发502；同一会话从首页菜单进入通常可正常加载。
        return _open_report_from_navigation(
            page, parent_labels=parent_labels, intermediate_labels=intermediate_labels,
            report_labels=report_labels, select_hourly=select_hourly, select_daily=select_daily)
    if not direct_response.ok:
        raise DailyChartError(
            "平台打开报表直达页失败" f"（HTTP {direct_response.status}）：{direct_report_path}。")
    return _find_report_scope(
        page, preferred_url_fragment=f"/{direct_report_path.lstrip('/')}",
        require_compare_dates=any("同比" in label for label in report_labels), timeout_seconds=25)


def _save_failure_diagnostics(page: Page, output_path: Path) -> None:
    """失败时在导出文件旁保存整页截图与页面 HTML，自身写盘异常全部忽略。

    样例：output_path=run_dir / "下载数据" / "全省国控站小时质控_2026-08-27_01至2026-08-28_00.xls"
    失败时写出同目录的 .页面诊断.png 与 .页面诊断.html。
    """
    try:
        page.screenshot(path=str(output_path.with_suffix(".页面诊断.png")), full_page=True)
        output_path.with_suffix(".页面诊断.html").write_text(page.content(), encoding="utf-8")
    except Exception:
        pass


# [周图导航·空气报表下载] 每日图和周图共享的下载入口；周图用它下载四站日均和区县累计表。
# 调用方给定报表菜单、查询范围及输出路径；下载后回到周图校验或入库。
@platform_locked(AIR_PLATFORM)
def download_text_report(
    *, state_path: Path, output_path: Path, parent_labels: Sequence[str], report_labels: Sequence[str],
    intermediate_labels: Sequence[str] | None = None, start_date: date, end_date: date,
    verity_state: str, show_browser: bool, station_codes: Sequence[str] | None = None,
    station_names: Sequence[str] | None = None, ns_type: str | None = None, select_hourly: bool = False,
    select_daily: bool = False, hourly_window: bool = False, hourly_start_hour: int = 1,
    hourly_end_hour: int = 7, direct_report_path: str | None = None) -> Path:
    """在平台锁内定位指定报表，提交条件并下载。"""
    # ── 1/3 核对参数与登录会话 ──
    if select_hourly and select_daily:
        raise DailyChartError("小时值和日均值不能同时选择。")
    if not state_path.is_file():
        raise DailyChartError("尚未找到登录会话，请先在主菜单进入“登录数据平台”。")

    # ── 2/3 启动浏览器并新建页面 ──
    playwright, browser, context = _open_authenticated_context(state_path, show_browser)
    page = context.new_page()

    # ── 3/3 打开报表页并导出文件，失败保存页面诊断，结束释放浏览器 ──
    try:
        scope = _open_report_page(
            page, direct_report_path=direct_report_path, parent_labels=parent_labels,
            intermediate_labels=intermediate_labels, report_labels=report_labels,
            select_hourly=select_hourly, select_daily=select_daily)
        return _query_and_export(
            page=page, scope=scope, output_path=output_path, start_date=start_date, end_date=end_date,
            verity_state=verity_state, station_codes=station_codes, station_names=station_names,
            ns_type=ns_type, hourly_window=hourly_window, hourly_start_hour=hourly_start_hour,
            hourly_end_hour=hourly_end_hour)
    except Exception:
        _save_failure_diagnostics(page, output_path)
        raise
    finally:
        context.close()
        browser.close()
        playwright.stop()
