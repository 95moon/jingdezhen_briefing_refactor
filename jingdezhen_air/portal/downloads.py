# 导读：空气平台页面校验、城市区县下载与报表查询导出入口。
"""平台网页校验与空气类报表下载：操作浏览器登录会话，查询并导出 Excel/文本报表。

只依赖标准库、Playwright 与 jingdezhen_air.portal 下层模块，供门户客户端（PortalClient）
及周图、日图、简报等业务流程共同调用。

功能区目录（与下方 # ── 1/6 ～ 6/6 ── 一一对应）：
- 1/6 平台配置区：网址、固定站点数等参数配置（含上年同日换算 previous_year_date()）
- 2/6 城市日报下载区：download_city_daily_data()（城市逐日 AQI/污染物报表）
- 3/6 区县日报下载区：download_county_daily_data()（四区县逐日浓度报表）
- 4/6 网页定位助手区：内部使用，负责找按钮、找 iframe 和切换日报/小时报页签
- 5/6 表单与导出助手区：内部使用，负责填查询条件、点查询、保存并核对导出文件
- 6/6 通用报表下载区：download_text_report()（按菜单下载四站日均、区县累计同比、小时值等）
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


# ── 1/6 平台配置区（网址、固定站点数及上年同日换算） ──
ROOT_URL = "http://111.75.227.199:18081/"
DAILY_URL = urljoin(ROOT_URL, "Page/AirCityDaily")  # 相对路径用 urljoin 拼到带斜杠的根地址后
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
    # 直接换年份就是上年同日，只有闰年 2 月 29 日会因上年没有该日抛 ValueError。
    try:
        return value.replace(year=value.year - 1)
    except ValueError:  # 闰年 2 月 29 日在上年不存在，改按上年 2 月 28 日
        return value.replace(year=value.year - 1, month=2, day=28)


# ── 2/6 城市日报下载区（城市逐日 AQI/污染物报表） ──
def validate_portal_page(page, response, page_name: str, expected_selector: str) -> None:
    """检查报表页面标识，避免误读登录页。"""
    # 被平台重定向回登录页或 HTTP 状态异常时，提示走主菜单“登录数据平台”
    if response is None or not response.ok or "/Home/LogOn" in page.url:  # 没响应、HTTP 异常或被踢回登录页
        raise BriefingError(
            "登录会话已失效。请先在主菜单进入“登录数据平台”重新登录。"
        )
    # 平台有时返回 HTTP 200 但页面实际是 Page500，需主动拦截并提示重登或排查服务端
    if "/Home/Page500" in page.url:  # 状态可能是 200，但页面其实是服务器错误页
        raise BriefingError(
            f"平台打开“{page_name}”时返回了服务器错误页（Page500）。"
            "请先在主菜单进入“登录数据平台”重新登录；如重新登录后仍如此，则是平台当前服务器异常。"
        )
    if page.locator(expected_selector).count() != 1:  # 关键控件必须恰好存在一个，防止页面改版后误操作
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
    # ── 1/2 拆出查询串，核对日期、数据源与评价标准参数 ──
    parsed = urlparse(export_url)  # 只拆地址与查询串，不发网络请求
    query = parse_qs(parsed.query)  # 同名参数会解析成列表，下面取第一个值
    expected = {
        "sdtDate": start_date.isoformat(),
        "edtDate": end_date.isoformat(),
        "VerityState": verity_state,
        "NsType": ns_type,
    }
    for key, value in expected.items():
        if query.get(key, [None])[0] != value:  # 平台可能沿用默认条件，参数不一致立即停止
            raise BriefingError(f"导出参数 {key} 未通过校验，已停止下载。")

    # ── 2/2 核对站点编码清单与国控站清单完全一致 ──
    encoded_codes = query.get("StationCode", [""])[0]
    actual_codes = unquote(encoded_codes).split(",") if encoded_codes else []  # 先 URL 解码再按逗号拆
    if actual_codes != national_codes:  # 站点顺序和内容都要与国家站清单一致
        raise BriefingError("导出参数中的站点编码与国控站清单不一致，已停止下载。")


# 公共入口：供 PortalClient、周图、日图、简报调用，按给定日期和审核状态下载城市空气日均报表。
# 返回导出的工作簿路径和国控站清单。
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
    # ── 1/5 校验参数与登录会话，准备输出目录 ──
    if verity_state not in {"0", "1"}:  # 数据源只允许原始（0）或审核（1）
        raise BriefingError("城市日均数据源只能选择原始（实况）或审核（实况）。")
    if ns_type not in {"1", "2"}:  # 新标准（2）或旧标准（1）之外的值直接拒绝
        raise BriefingError("城市日均评价标准只能选择旧标准（1）或新标准（2）。")
    if not state_path.is_file():  # 没有登录会话文件，浏览器打不开平台
        raise BriefingError("尚未找到登录会话。请先打开 START_BRIEFING.bat，在主菜单进入“登录数据平台”完成登录。")
    output_dir.mkdir(parents=True, exist_ok=True)  # 导出目录不存在就先建好

    # ── 2/5 启动浏览器，打开城市站点选择器，确认“十五五”“国控”并记录站点清单 ──
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not show_browser)  # show_browser=True 时弹出窗口便于排查
        air_browser_context = browser.new_context(
            storage_state=str(state_path), locale="zh-CN", timezone_id="Asia/Shanghai"  # 复用已保存登录会话，固定中文和上海时区
        )
        try:
            selector = air_browser_context.new_page()  # 先单独开一页选站点，选完即关
            response = selector.goto(SELECTOR_URL, wait_until="networkidle", timeout=45_000)  # 等网络空闲后再找控件
            validate_portal_page(
                selector, response, "\u57ce\u5e02\u7ad9\u70b9\u9009\u62e9\u5668", "input[name=StationCategory]"
            )
            category_input = selector.locator("input[name=StationCategory]")
            if category_input.input_value() != "155":  # 页面默认类别可能不是十五五，先点对应选项
                selector.locator('#StationCategory a[value="155"]').click()
                selector.wait_for_timeout(800)  # 给页面脚本留出更新时间
            if category_input.input_value() != "155":  # 点选后仍不是十五五，说明页面结构变了，停止
                raise BriefingError("未能锁定“十五五”站点类别，已停止计算。")
            selector.locator('#StationTypeId a[value="1"]').click()
            selector.wait_for_timeout(1_200)  # 等“国控”站点列表异步刷新
            if selector.locator("input[name=StationTypeId]").input_value() != "1":  # 必须确认选中了国控
                raise BriefingError("未能锁定“国控”站点类型，已停止计算。")
            # 每个站点 input 的 value 是编码，txt 属性是站名。
            stations = selector.locator("input[name=Station]").evaluate_all(
                "els => els.map(e => ({code:e.value,name:e.getAttribute('txt')}))"
            )
            normalized_stations = [
                {"code": str(item["code"]), "name": str(item["name"])} for item in stations
            ]
            codes = [item["code"] for item in normalized_stations]
            if len(codes) != expected_stations:  # 站点数变了说明筛选条件或平台数据有变化，必须停下
                raise BriefingError(
                    f"国控站数量由预期的 {expected_stations} 变为 {len(codes)}。"
                    "为防止选错站点，本次已停止；请把窗口截图发给 Codex核对。"
                )
            # 编码必须不重复且形如 1090A（4 位数字加 A）。
            if len(set(codes)) != len(codes) or any(
                re.fullmatch(r"\d{4}A", code) is None for code in codes
            ):
                raise BriefingError("国控站编码存在重复或格式异常，已停止计算。")
            selector.close()  # 选站完毕关闭标签页，避免占用浏览器资源
            station_log = {
                "station_category": "155",
                "station_category_name": "十五五",
                "station_type": "1",
                "station_type_name": "国控",
                "count": len(normalized_stations),
                "stations": normalized_stations,
            }
            # 把本次选中的站点信息写到输出目录，方便事后核对。
            (output_dir / "national_stations.json").write_text(
                json.dumps(station_log, ensure_ascii=False, indent=2), encoding="utf-8"
            )

            # ── 3/5 打开城市日均表，填入站点、日期和查询条件并提交查询 ──
            page = air_browser_context.new_page()
            response = page.goto(DAILY_URL, wait_until="networkidle", timeout=45_000)
            validate_portal_page(page, response, "\u57ce\u5e02\u65e5\u5747\u503c\u73b0\u72b6\u8868", "#btnSearch")
            station_codes = ",".join(codes)  # 平台站点编码输入框用英文逗号分隔
            station_names = ",".join(item["name"] for item in normalized_stations)
            # 站点框是平台自定义控件，直接给编码字段和显示名字段赋值。
            page.locator("#StationCode").evaluate("(e, value) => e.value = value", station_codes)
            page.locator("#StationCode_Text").evaluate(
                "(e, value) => e.value = value", station_names
            )
            page.locator("#sdtDate").fill(start_date.isoformat())  # 起始日期按 YYYY-MM-DD 写入
            page.locator("#edtDate").fill(end_date.isoformat())  # 截止日期按 YYYY-MM-DD 写入
            # 数据源和评价标准是隐藏单选项，直接改 value 让表单读取。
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
                page.locator("#btnSearch").click()  # 点查询后 expect_response 会收到组件请求
            query_response = pending_query.value
            if not query_response.ok:  # 查询请求 HTTP 失败，后面导出会没有数据
                raise BriefingError(f"平台查询失败：HTTP {query_response.status}。")
            if page.locator("#sdtDate").input_value() != start_date.isoformat():  # 回读确认平台接受了起始日期
                raise BriefingError("查询起始日期未被平台接受，已停止下载。")
            if page.locator("#edtDate").input_value() != end_date.isoformat():  # 回读确认平台接受了截止日期
                raise BriefingError("查询截止日期未被平台接受，已停止下载。")
            # 改写 window.open，把平台拼好的导出地址先存到全局变量，点击导出后再读回。
            page.evaluate(
                "window.__briefingExportUrl = null; "
                "window.open = u => { window.__briefingExportUrl = u; };"
            )
            page.locator("#btnExportExcel").click()
            export_url = page.evaluate("window.__briefingExportUrl")
            if not export_url:  # 点了导出却没有生成地址，说明平台前端没有响应
                raise BriefingError("平台没有生成 Excel 导出地址。")
            export_url = urljoin(ROOT_URL, export_url)  # 平台常返回相对地址，用 urljoin 补全到站点根
            # 导出前核对地址里的日期、站点、数据源和评价标准，防止平台沿用默认值。
            validate_export_url(
                export_url,
                start_date=start_date,
                end_date=end_date,
                national_codes=codes,
                verity_state=verity_state,
                ns_type=ns_type,
            )

            # ── 4/5 下载导出文件，校验 .xls 文件头后写入磁盘 ──
            download = air_browser_context.request.get(export_url, timeout=120_000)  # 复用浏览器登录 Cookie 直接 GET 导出地址
            if not download.ok:  # 导出接口 HTTP 非 2xx
                raise BriefingError(f"平台导出失败：HTTP {download.status}。")
            body = download.body()
            if not body.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):  # .xls 复合文档文件头魔数，防止拿到 HTML 错误页
                raise BriefingError("平台返回的文件不是有效的 Excel .xls 文件。")
            raw_path = output_dir / f"city_daily_{file_tag}_{start_date}_{end_date}.xls"  # 文件名带标签与日期区间，便于追溯
            raw_path.write_bytes(body)  # 二进制原样写入，不做解码
            return raw_path, normalized_stations
        finally:
            # ── 5/5 无论成功失败都关闭浏览器上下文与浏览器 ──
            air_browser_context.close()  # 先关上下文再关浏览器
            browser.close()


# ── 3/6 区县日报下载区（四区县逐日浓度报表） ──
def validate_county_export_url(
    export_url: str,
    *,
    target_date: date,
    station_codes: list[str],
) -> None:
    """核验区县导出请求与目标日期。"""
    # ── 1/2 拆出查询串，核对目标日期与数据源参数 ──
    parsed = urlparse(export_url)  # 只拆地址与查询串，不发网络请求
    query = parse_qs(parsed.query)  # 同名参数解析成列表，取第一个值
    expected = {
        "sdtDate": target_date.isoformat(),
        "edtDate": target_date.isoformat(),
        "VerityState": "0",
    }
    for key, value in expected.items():
        if query.get(key, [None])[0] != value:  # 查询日期或数据源被改动就立即停止
            raise BriefingError(f"县区导出参数 {key} 未通过校验，已停止下载。")

    # ── 2/2 核对站点编码清单与国控＋省控清单一致 ──
    encoded_codes = query.get("StationCode", [""])[0]
    actual_codes = unquote(encoded_codes).split(",") if encoded_codes else []  # 先 URL 解码再按逗号拆
    if actual_codes != station_codes:  # 顺序和内容都要完全一致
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
    # ── 1/7 校验登录会话文件存在 ──
    if not state_path.is_file():  # 没有登录会话文件就无法打开平台
        raise BriefingError("尚未找到登录会话。请先打开 START_BRIEFING.bat，在主菜单进入“登录数据平台”完成登录。")

    # ── 2/7 启动浏览器，打开区县站点选择器，并切到“十五五”站点类别 ──
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not show_browser)  # show_browser=True 时弹出窗口便于排查
        context = browser.new_context(
            storage_state=str(state_path), locale="zh-CN", timezone_id="Asia/Shanghai"  # 复用登录会话，固定中文和上海时区
        )
        try:
            selector = context.new_page()  # 选站操作单独用一页，完成即关
            response = selector.goto(
                COUNTY_SELECTOR_URL, wait_until="networkidle", timeout=45_000
            )
            validate_portal_page(
                selector, response, "\u533a\u53bf\u7ad9\u70b9\u9009\u62e9\u5668", "input[name=StationCategory]"
            )
            category_input = selector.locator("input[name=StationCategory]")
            if category_input.input_value() != "155":  # 默认可能不是十五五，先点对应选项
                selector.locator('#StationCategory a[value="155"]').click()
                selector.wait_for_timeout(800)  # 等类别切换生效
            if category_input.input_value() != "155":  # 点选后仍不是十五五，说明页面结构变了，停止
                raise BriefingError("县区站点未能锁定“十五五”，已停止计算。")

            # ── 3/7 依次切“国控”“省控”，等列表刷新并勾选景德镇市 ──
            station_groups: dict[str, list[dict[str, str]]] = {}  # 按“国控”“省控”分别保存站点
            for station_type, label, expected_count in (
                ("1", "国控", EXPECTED_COUNTY_NATIONAL_STATION_COUNT),
                ("2", "省控", EXPECTED_COUNTY_PROVINCIAL_STATION_COUNT),
            ):
                # 先记下切换前的站点编码串，后面用它判断列表是否真的刷新。
                previous_station_codes = selector.locator(
                    "input[name=Station]"
                ).evaluate_all("els => els.map(e => e.value).join(',')")
                type_button = selector.locator(
                    f'#StationTypeId a[value="{station_type}"]'
                )
                type_button.click()
                # 平台异步刷新站点列表，要等按钮激活且站点串变化才算切换完成。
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
                except PlaywrightTimeoutError as exc:  # 等到超时说明列表没有刷新
                    raise BriefingError(
                        f"县区站点选择器未能完成“{label}”列表刷新，已停止计算。"
                    ) from exc
                # 平台切换“国控/省控”时会异步重建地区树和站点列表。
                # 必须在每次切换类型后重新确认景德镇市，不能只看已经先行
                # 改值的隐藏字段，否则可能把尚未刷新的“全部”8站误当国控站。
                # 每切一次类型都要重新找景德镇市节点，不能只看隐藏字段。
                city_anchor = selector.locator('a[title="景德镇市"]')
                if city_anchor.count() != 1:  # 景德镇市节点必须唯一，找不到或重复都无法确认
                    raise BriefingError(
                        f"切换到“{label}”后未找到唯一的“景德镇市”。"
                    )
                city_check = city_anchor.locator("..").locator("[treenode_check]")
                if "checkbox_true" not in (city_check.get_attribute("class") or ""):  # 当前未勾选时再点一次
                    # 地区树可能位于隐藏面板；DOM click仍会调用平台原生勾选处理器。
                    city_check.evaluate("element => element.click()")  # 用 DOM click 触发平台原生勾选逻辑
                # 勾选后等站点列表恰好变成预期个数（国控 4 个、省控 4 个）。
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
                except PlaywrightTimeoutError as exc:  # 超时后记下当前实际数量便于报错
                    actual_count = selector.locator("input[name=Station]").count()
                    raise BriefingError(
                        f"县区站点选择器已选择“{label}”，但景德镇站点列表"
                        f"未刷新为 {expected_count} 个（当前 {actual_count} 个）。"
                    ) from exc
                if "checkbox_true" not in (city_check.get_attribute("class") or ""):  # 勾选后仍未变成已选状态
                    raise BriefingError(
                        f"县区站点选择器在“{label}”范围内未能锁定“景德镇市”。"
                    )
                # 读取当前列表每个站点 input 的编码和站名。
                raw_stations = selector.locator("input[name=Station]").evaluate_all(
                    "els => els.map(e => ({code:e.value,name:e.getAttribute('txt')}))"
                )
                normalized = [
                    {"code": str(item["code"]), "name": str(item["name"])}
                    for item in raw_stations
                ]
                if len(normalized) != expected_count:  # 数量与预期不符立即停止，防止混入错误站点
                    raise BriefingError(
                        f"景德镇十五五{label}站数量由预期的 {expected_count} 变为 "
                        f"{len(normalized)}。为防止选错站点，本次已停止。"
                    )
                station_groups[label] = normalized

            # ── 4/7 合并两类站点，校验数量与编码后写出 county_stations.json ──
            stations = station_groups["国控"] + station_groups["省控"]  # 先国控后省控，保持平台顺序
            codes = [item["code"] for item in stations]
            # 编码必须不重复且形如 1090A_360200（国控/省控站都带景德镇市后缀）。
            if len(set(codes)) != len(codes) or any(
                re.fullmatch(r"\d{4}A_360200", code) is None for code in codes
            ):
                raise BriefingError("县区国控＋省控站编码存在重复或格式异常，已停止计算。")
            selector.close()  # 选站完成即可关闭选择器页面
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
            # 写出本次区县站点清单，供后续核对与追溯。
            (output_dir / "county_stations.json").write_text(
                json.dumps(station_log, ensure_ascii=False, indent=2), encoding="utf-8"
            )

            # ── 5/7 打开区县环境浓度表，填入站点、日期并提交查询 ──
            page = context.new_page()
            response = page.goto(COUNTY_URL, wait_until="networkidle", timeout=45_000)
            validate_portal_page(
                page, response, "\u533a\u53bf\u73af\u5883\u7a7a\u6c14\u6d53\u5ea6\u8868", "#btnSearch"
            )
            # 站点框直接写入逗号分隔的编码与站名，平台在查询时读取。
            page.locator("#StationCode").evaluate(
                "(e, value) => e.value = value", ",".join(codes)
            )
            page.locator("#StationCode_Text").evaluate(
                "(e, value) => e.value = value",
                ",".join(item["name"] for item in stations),
            )
            page.locator("#sdtDate").fill(target_date.isoformat())  # 起始日期就是目标日
            page.locator("#edtDate").fill(target_date.isoformat())  # 截止日期同为目标日，即查单日
            page.locator("input[name=VerityState]").evaluate("e => e.value = '0'")  # 区县表固定用原始（实况）数据
            # 点查询时等组件 POST 响应，确认查询请求真的发到平台。
            with page.expect_response(
                lambda item: (
                    item.request.method == "POST" and "/Page/Component/" in item.url
                ),
                timeout=120_000,
            ) as pending_query:
                page.locator("#btnSearch").click()
            query_response = pending_query.value
            if not query_response.ok:  # 查询请求 HTTP 失败，导出会拿不到数据
                raise BriefingError(f"县区平台查询失败：HTTP {query_response.status}。")
            # 回读起止日期，确认平台接受目标日期。
            if page.locator("#sdtDate").input_value() != target_date.isoformat() or page.locator(
                "#edtDate"
            ).input_value() != target_date.isoformat():
                raise BriefingError("县区查询日期未被平台接受，已停止下载。")
            # 改写 window.open，把导出地址存进页面全局变量，点击导出后再读回。
            page.evaluate(
                "window.__countyExportUrl = null; "
                "window.open = u => { window.__countyExportUrl = u; };"
            )
            page.locator("#btnExportExcel").click()
            export_url = page.evaluate("window.__countyExportUrl")
            if not export_url:  # 点了导出却没有生成地址
                raise BriefingError("县区平台没有生成 Excel 导出地址。")
            export_url = urljoin(ROOT_URL, export_url)  # 平台常返回相对地址，用 urljoin 补全到站点根
            # 导出前核对地址里的目标日期和站点编码。
            validate_county_export_url(
                export_url, target_date=target_date, station_codes=codes
            )

            # ── 6/7 下载导出文件，校验 .xls 文件头后写入磁盘 ──
            download = context.request.get(export_url, timeout=120_000)  # 复用浏览器登录态直接 GET 导出地址
            if not download.ok:  # 下载请求 HTTP 非 2xx
                raise BriefingError(f"县区平台导出失败：HTTP {download.status}。")
            body = download.body()
            if not body.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):  # .xls 复合文档文件头魔数
                raise BriefingError("县区平台返回的文件不是有效的 Excel .xls 文件。")
            raw_path = output_dir / f"county_daily_{target_date}.xls"
            raw_path.write_bytes(body)  # 二进制原样写入，不做解码
            return raw_path, stations
        finally:
            # ── 7/7 无论成功失败都关闭浏览器上下文与浏览器 ──
            context.close()  # 先关上下文再关浏览器
            browser.close()


# ── 4/6 网页定位助手区（找按钮、找 iframe 与切页签） ──
def _visible_locator(scope: Page | Frame, text: str):
    """在指定页面范围定位可见文字控件。"""
    locator = scope.get_by_text(re.compile(rf"^\s*{re.escape(text)}\s*$"))  # 用 ^ 与 $ 整行精确匹配，避免命中更长文本
    for index in range(locator.count()):  # 同文本可能有多个节点，逐个看谁可见
        candidate = locator.nth(index)
        try:
            if candidate.is_visible():  # 只返回真正可见的那个
                return candidate
        except Exception:  # 页面刷新间隙元素被卸载时跳过，继续看下一个
            continue
    return None


# 旧平台控件受遮罩或可见性判定影响时，保留一次强制点击。
def _click_with_force_fallback(locator: Locator, *, timeout: int) -> None:
    """常规点击失败时按异常类型尝试强制点击。"""
    try:
        locator.click(timeout=timeout)  # 先按常规可见性检查点击
    except PlaywrightError:  # 遮罩或可见性判定挡住时改走强制点击
        # 只有浏览器操作失败才走回退，编程错误直接暴露。
        locator.click(force=True, timeout=timeout)  # force=True 跳过遮罩与可见性检查


def _click_first_text(page: Page, labels: Sequence[str]) -> str:
    """在期限内尝试候选文字，无法定位时报错。"""
    # ── 1/2 在 20 秒期限里轮询页面和所有 iframe 的候选文字 ──
    deadline = time_module.monotonic() + 20  # monotonic 计时不受系统时钟调整影响
    while time_module.monotonic() < deadline:
        fallback = None  # 记下第一个存在于 DOM 的备用元素，供可见判定失败时使用
        fallback_label = ""
        for label in labels:
            for scope in [page, *page.frames]:  # 主页面和所有 iframe 都找
                locator = scope.get_by_text(re.compile(rf"^\s*{re.escape(label)}\s*$"))  # 整段文字精确等于菜单名才算
                if fallback is None and locator.count():  # 只记录本轮第一个出现的备用元素
                    fallback = locator.first
                    fallback_label = label
                candidate = _visible_locator(scope, label)
                if candidate is not None:  # 找到可见元素就点击并立刻返回该文字
                    _click_with_force_fallback(candidate, timeout=4_000)
                    page.wait_for_timeout(1_200)  # 点完等菜单与页面响应
                    return label
        if fallback is not None:  # 没找到可见元素时，用备用元素强制点击一次
            # 旧式 iframe 页有时会把可见标签报告为不可见；force 点击精确文本仍可触发选项卡。
            _click_with_force_fallback(fallback, timeout=4_000)
            page.wait_for_timeout(1_200)  # 点完等页面响应
            return fallback_label
        page.wait_for_timeout(300)  # 暂时没找到，等 300 毫秒再扫一轮

    # ── 2/2 超过 20 秒仍找不到可见菜单时报告缺失 ──
    raise DailyChartError(f"平台页面找不到菜单：{' / '.join(labels)}。")


def _report_scopes(page: Page) -> list[Page | Frame]:
    """列出可能承载报表的页面范围。"""
    return [page, *[frame for frame in page.frames if frame != page.main_frame]]  # 主页面加全部子 iframe，排除主框架本身


def _find_report_scope(
    page: Page,
    preferred_url_fragment: str | None = None,
    require_compare_dates: bool = False,
    timeout_seconds: float = 20,
) -> Page | Frame:
    """轮询页面范围，找到目标控件所在区域。"""
    # ── 1/3 计算截止时间，并准备每轮扫描的页面范围 ──
    deadline = time_module.monotonic() + timeout_seconds  # 限时轮询，超时就报错
    while time_module.monotonic() < deadline:
        scopes = _report_scopes(page)
        if preferred_url_fragment:  # 已知目标框架关键词时，把匹配的范围排到最前
            scopes.sort(
                key=lambda scope: preferred_url_fragment not in str(scope.url)
            )
        for scope in scopes:

        # ── 2/3 逐范围检查导出按钮、起止日期和同比日期控件是否齐全可见 ──
            start_field = scope.locator("#sdtDate")
            end_field = scope.locator("#edtDate")
            # 普通报表不要求同期日期框；同比报表要求两个同期框都已出现并可见。
            compare_ready = (
                not require_compare_dates
                or (
                    scope.locator("#sdtCompareDate").count()
                    and scope.locator("#edtCompareDate").count()
                    and scope.locator("#sdtCompareDate").first.is_visible()
                    and scope.locator("#edtCompareDate").first.is_visible()
                )
            )
            # 导出按钮、起止日期、可见性、同比条件和 URL 关键词全部满足才选中。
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
        page.wait_for_timeout(500)  # 报表还没加载完，半秒后再扫一遍

    # ── 3/3 超过期限仍找不到合格报表范围时报错 ──
    raise DailyChartError("报表页面没有出现日期和“导出Excel”控件。")


def _click_comparison_report_tab(
    page: Page, labels: Sequence[str]
) -> Page | Frame:
    """定位并激活同比报表页签，超时报告失败。"""
    # ── 1/4 在 25 秒内轮询各页面范围，收集可见的同比页签候选 ──
    deadline = time_module.monotonic() + 25  # 找页签、点击和等待子页共用这段期限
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
                if not locator.count():  # 新式页签不存在时退回按普通文字查旧页
                    # 兼容仍使用普通文字链接的旧报表页。
                    locator = scope.get_by_text(pattern)
                for index in range(locator.count()):  # 同名候选可能有多个，逐个确认可见
                    candidate = locator.nth(index)
                    try:
                        if candidate.is_visible():  # 只收集当前可见的候选
                            candidates.append(
                                (candidate, candidate.get_attribute("key"))
                            )
                    except Exception:  # 扫描间隙元素被移除或重建时跳过
                        continue
        if not candidates:  # 这一轮还没出现可见页签，稍后重扫
            page.wait_for_timeout(300)  # 等页面异步渲染页签
    if candidates:  # 找到候选后才进入点击流程
        last_error: DailyChartError | None = None
        for candidate, report_key in candidates:
            if report_key:
                # 标签文字会先于页签插件和默认子报表完成初始化。此时直接
                # click() 虽不报错，却不会触发目标 iframe 导航。等待任一
                # 已激活子报表同时出现查询/导出控件，作为页签宿主可交互的
                # 明确信号；不依赖固定 sleep，也不靠重复点击碰运气。
                host_ready = False
                while time_module.monotonic() < deadline:
                    # 任一子页面已经出现查询和导出按钮，就说明页签宿主可交互。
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
                        except Exception:  # 子框架导航中读 DOM 可能抛错，跳过该范围
                            continue
                    if host_ready:
                        break
                    page.wait_for_timeout(250)
                if not host_ready:  # 等到期限仍没有可交互子报表，报初始化失败
                    raise DailyChartError(
                        "县区报表页签已经显示，但默认子报表尚未完成初始化。"
                    )
            candidate.scroll_into_view_if_needed()  # 页签可能在滚动区外，先滚到可见位置
            _click_with_force_fallback(candidate, timeout=4_000)
            # 点击会把对应的懒加载 iframe 从 about:blank 导航到
            # /Page/<key>。只点击一次并等待这个明确的目标 iframe 就绪；
            # 旧逻辑每4秒重复点击，平台响应较慢时会不断重置 iframe。
            preferred_fragment = (
                f"/Page/{report_key}" if report_key else None
            )
            remaining = max(1.0, deadline - time_module.monotonic())  # 把剩余时间交给等待报表框架，至少留 1 秒
            try:
                return _find_report_scope(
                    page,
                    preferred_url_fragment=preferred_fragment,
                    require_compare_dates=True,
                    timeout_seconds=remaining,
                )
            except DailyChartError as error:  # 本轮没等到完整表单，记录错误后试下一个候选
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
        # 所有候选都点过仍未进入报表子页，抛出最后一条错误。
        raise DailyChartError(
            "已找到区县同比报表标签，但点击后没有进入对应的报表子页。"
        ) from last_error
    # 期限内完全没有可见页签，按菜单缺失报错。
    raise DailyChartError(f"平台页面找不到菜单：{' / '.join(labels)}。")


def _select_hourly_tab(page: Page) -> None:
    """精确切换到小时值 iframe，避免误用仍留在页面中的五分钟值 iframe。"""
    deadline = time_module.monotonic() + 20  # 20 秒内找不到并加载完就算失败
    while time_module.monotonic() < deadline:
        for scope in _report_scopes(page):
            tab = scope.locator('[key="tabHourQuery"]')  # 按 key 精确找小时值页签，避免点到五分钟值
            if tab.count() and tab.first.is_visible():  # 页签存在且可见才点击
                tab.first.click()
                hourly_deadline = time_module.monotonic() + 20  # 点击后再给 20 秒等子框架导航
                while time_module.monotonic() < hourly_deadline:
                    # 子框架 URL 出现小时值路径才算真正加载完成。
                    if any(
                        "/Page/StationSearchHourQuery" in frame.url
                        for frame in page.frames
                    ):
                        return
                    page.wait_for_timeout(300)
                raise DailyChartError("已点击“小时值”，但小时值报表没有加载。")
        page.wait_for_timeout(300)  # 还没找到可见页签，稍后重试
    raise DailyChartError("平台页面找不到“小时值”选项卡。")


def _select_daily_tab(page: Page) -> None:
    """切换至日值统计页签。"""
    # ── 1/2 在 20 秒内找到并点击“日均值”页签，等报表加载 ──
    deadline = time_module.monotonic() + 20  # 20 秒内找不到并加载完就算失败
    while time_module.monotonic() < deadline:
        for scope in _report_scopes(page):
            tab = scope.locator('[key="tabDayQuery"]')  # 新页面用 key=tabDayQuery 标记日均值页签
            if not tab.count():  # 没有 key 时退回按“日均值”文字查旧页
                tab = scope.get_by_text(re.compile(r"^\s*日均值\s*$"))
            if tab.count() and tab.first.is_visible():  # 页签存在且可见才点击
                tab.first.click()
                daily_deadline = time_module.monotonic() + 20  # 点击后再给 20 秒等子框架导航
                while time_module.monotonic() < daily_deadline:
                    # 子框架 URL 出现日均值路径才算真正加载完成。
                    if any(
                        "/Page/StationSearchDayQuery" in frame.url
                        for frame in page.frames
                    ):
                        return
                    page.wait_for_timeout(300)
                raise DailyChartError(
                    "已点击“日均值”，但站点日均值报表没有加载。"
                )
        page.wait_for_timeout(300)  # 还没找到可见页签，稍后重试

    # ── 2/2 超过期限仍找不到页签时报告菜单缺失 ──
    raise DailyChartError("平台页面找不到“日均值”选项卡。")


# ── 5/6 表单与导出助手区（填条件、点查询、保存与校验） ──
def _set_hidden(scope: Page | Frame, name: str, value: str) -> None:
    """向匹配的隐藏字段写入查询值。"""
    locator = scope.locator(f'input[name="{name}"]')  # 按 name 找隐藏 input
    if locator.count():  # 页面没有该字段时静默跳过，后续由回读校验发现
        # 直接改 value 并派发 change 事件，让绑定该字段的页面脚本收到更新。
        locator.first.evaluate(
            """(element, newValue) => {
                element.value = newValue;
                element.dispatchEvent(new Event('change', {bubbles: true}));
            }""",
            value,
        )


def _wait_for_report_idle(page: Page, scope: Page | Frame) -> None:
    """等待查询界面结束忙碌状态，超时中止。"""
    # ── 1/3 先等半秒让遮罩显示，并设置 4 分钟总期限 ──
    page.wait_for_timeout(500)  # 给刚提交的遮罩和忙碌提示一点渲染时间
    # 大范围查询在该内网平台上人工操作也常需约1分钟。查询和导出分别
    # 计时，给查询阶段4分钟，避免把仍在正常计算误判为失败。
    deadline = time_module.monotonic() + 240  # 查询阶段最长等 4 分钟
    last_probe_error: PlaywrightError | None = None
    probe_failed = False

    # ── 2/3 轮询父子页面，有遮罩或“正在处理请求”文字就继续等 ──
    while time_module.monotonic() < deadline:
        busy = False
        probe_failed = False
        for current_scope in (scope,) if scope is page else (scope, page):  # 子框架和父页面任一在忙都算忙
            try:
                mask_visible = current_scope.locator(".blockUI:visible, .blockMsg:visible").count() > 0  # 遮罩或加载提示可见
                processing = current_scope.get_by_text(re.compile(r"正在处理请求"))  # 再检查“正在处理请求”文字
                busy = mask_visible or any(
                    processing.nth(index).is_visible() for index in range(processing.count())
                )
            except PlaywrightError as exc:  # 框架导航中读 DOM 会抛错，记下错误等下一轮
                # 父页面没有遮罩也不能证明重新导航中的报表框架已空闲。
                last_probe_error = exc
                probe_failed = True
                continue
            if busy:  # 任一范围还在忙，本轮不用再看其他范围
                break
        if not probe_failed and not busy:  # 本轮所有范围都成功检查且都不忙
            page.wait_for_timeout(300)  # 连续空闲 300 毫秒才确认查询完成
            return
        page.wait_for_timeout(300)
    if probe_failed:  # 超时且中途探测抛过错，提示无法检查状态
        raise DailyChartError("平台查询超过4分钟，无法检查查询状态。") from last_probe_error
    raise DailyChartError("平台查询超过4分钟仍未完成。")


def _set_station_fields(
    scope: Page | Frame, station_codes: Sequence[str], station_names: Sequence[str]
) -> None:
    """将选中站点写入报表查询字段。"""
    # ── 1/2 把站点编码和站名拼成逗号分隔文本 ──
    code_value = ",".join(station_codes)  # 平台站点编码字段用英文逗号分隔
    name_value = ",".join(station_names)  # 站名字段同样逗号分隔

    # ── 2/2 逐字段校验并写入值，同时派发 change 事件 ──
    for selector, value in [
        ("#StationCode", code_value),
        ("#StationCode_Text", name_value),
    ]:
        locator = scope.locator(selector)
        if not locator.count():  # 缺站点字段说明页面改版，立即停止
            raise DailyChartError(f"平台报表缺少站点字段 {selector}。")
        # 写值并派发 change 事件，让页面脚本同步内部选中状态。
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
    # ── 1/4 校验小时时次并拼出起止日期文本 ──
    if hourly_window and not (0 <= hourly_start_hour <= 23 and 0 <= hourly_end_hour <= 23):  # 小时报表起止时次必须在 00～23 之间
        raise DailyChartError("小时报表起止时次必须在00—23时之间。")
    # 小时窗口要拼上 HH:00，普通日均报表只写日期。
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

    # ── 2/4 检查同比日期控件必须成对出现，并算出上年同期日期 ──
    compare_fields = (scope.locator("#sdtCompareDate").count(), scope.locator("#edtCompareDate").count())  # 看两个同期日期框各自是否存在
    # 同比参数必须成组提供，缺一项就停止，避免沿用页面残留条件。
    if any(compare_fields) and not all(compare_fields):  # 只出现一个同期框说明页面残缺，不能猜
        raise DailyChartError("同比报表的同期起止日期控件不完整。")
    compare_start: str | None = None
    compare_end: str | None = None
    if all(compare_fields):  # 两个同期日期框都存在才填写，缺一个也不动页面残留值
        compare_start = previous_year_date(start_date).isoformat()  # 上年同日，2 月 29 日会落到上年 2 月 28 日
        compare_end = previous_year_date(end_date).isoformat()  # 截止日同样映射到上年
        date_field_values.extend([("#sdtCompareDate", compare_start), ("#edtCompareDate", compare_end)])

    # ── 3/4 逐框写日期并触发输入事件，再写隐藏字段和站点字段 ──
    for selector, value in date_field_values:
        date_field = scope.locator(selector)
        date_field.fill(value)  # 先填入日期文本
        date_field.dispatch_event("input")  # 通知控件文本已经变化
        date_field.dispatch_event("change")  # 触发平台脚本更新查询参数
        date_field.evaluate("element => element.blur()")  # 失焦时旧控件还会再同步一次值
    _set_hidden(scope, "VerityState", verity_state)  # 数据源（原始/审核）写到隐藏字段
    if ns_type is not None:  # 只有城市日均报表才需要新旧评价标准
        _set_hidden(scope, "NsType", ns_type)
    if station_codes is not None and station_names is not None:  # 站点编码和名称必须成对提供
        _set_station_fields(scope, station_codes, station_names)

    # ── 4/4 稍等页面异步初始化，再返回本次写入的条件值 ──
    # 日均值 iframe 的旧脚本会在控件已经可见后继续做一次异步初始化，
    # 偶尔把刚写入的日期和站点恢复成默认值。稍等后再核验，避免导出
    # “文件名正确、内容却是今天全省站点”的错误文件。
    page.wait_for_timeout(800)  # 等旧脚本初始化稳定，避免刚写的日期和站点被恢复成默认值
    return _ReportQueryValues(
        start_value=start_value, end_value=end_value, compare_start=compare_start, compare_end=compare_end)


def _verify_query_fields(
    scope: Page | Frame, query_values: _ReportQueryValues, *, verity_state: str,
    station_codes: Sequence[str] | None) -> None:
    """提交查询前回读 5 类控件，核对平台没有把条件恢复成默认值。

    样例：query_values.start_value="2026-08-27 01:00" 而 #sdtDate 为 "2026-08-26 07:00" 时
    抛 DailyChartError("平台未接受起始日期，已停止下载。")。
    """
    # ── 1/3 回读起止日期和同期日期，确认平台没有恢复默认值 ──
    # 先在提交查询前核验表单。部分平台页面在查询完成后会把顶部日期框和
    # 站点框恢复为默认值，但下方结果表实际仍是刚刚提交的查询结果；若在
    # 查询后检查这些输入框，会把正确结果误判成失败。下载内容随后还会由
    # 调用方按实际日期、站点和完整天数再次校验。
    if not scope.locator("#sdtDate").input_value().startswith(query_values.start_value):  # 用前缀比较，平台可能在日期后补时间或空格
        raise DailyChartError("平台未接受起始日期，已停止下载。")
    if not scope.locator("#edtDate").input_value().startswith(query_values.end_value):
        raise DailyChartError("平台未接受截止日期，已停止下载。")
    if query_values.compare_start is not None and query_values.compare_end is not None:  # 只有带同期条件的报表才核对
        if not scope.locator("#sdtCompareDate").input_value().startswith(query_values.compare_start):
            raise DailyChartError("平台未接受同期起始日期，已停止下载。")
        if not scope.locator("#edtCompareDate").input_value().startswith(query_values.compare_end):
            raise DailyChartError("平台未接受同期截止日期，已停止下载。")

    # ── 2/3 核对数据源隐藏字段与预期一致 ──
    verity_state_field = scope.locator('input[name="VerityState"]')
    if verity_state_field.count() and verity_state_field.first.input_value() != verity_state:  # 页面没有该字段时不强求，有则必须一致
        raise DailyChartError("平台数据源不是预期的审核/原始状态。")

    # ── 3/3 核对站点编码清单没被页面恢复或改动 ──
    if station_codes is not None:  # 只有传了站点清单的报表才核对
        # 过滤空片段，避免尾部逗号影响比较。
        entered_station_codes = [
            value for value in scope.locator("#StationCode").input_value().split(",") if value
        ]
        if entered_station_codes != list(station_codes):  # 顺序和内容都要与预期清单一致
            raise DailyChartError("平台站点编码与预期站点清单不一致。")


def _submit_report_query(page: Page, scope: Page | Frame) -> None:
    """点击“查询”按钮并等待报表查询空闲。

    样例：#btnSearch 不存在而页面有文本“查询”时改点文本按钮；两者都没有时
    抛 DailyChartError("报表页面没有“查询”按钮。")。
    """
    search_button = scope.locator("#btnSearch")  # 新页面“查询”按钮有固定 id
    if not search_button.count():  # 没有 id 时退回按“查询”文字找旧页面按钮
        search_button = scope.get_by_text(re.compile(r"^\s*查询\s*$"))
    if not search_button.count():  # 两种方式都找不到，页面结构异常
        raise DailyChartError("报表页面没有“查询”按钮。")
    _click_with_force_fallback(search_button.first, timeout=5_000)  # 点查询，被遮罩挡住时自动强制点击
    _wait_for_report_idle(page, scope)  # 等平台查询完成并释放遮罩


def _save_exported_report(page: Page, scope: Page | Frame, output_path: Path) -> None:
    """点击“导出 Excel”，监听下载事件与 window.open 导出地址并保存文件。

    样例：output_path 为本次导出要保存的 .xls 目标路径；
    平台导出接口 HTTP 500 时抛 DailyChartError("平台导出接口返回HTTP 500，未能下载 Excel。")。
    """
    # ── 1/5 找到“导出 Excel”按钮并准备输出目录 ──
    export_button = scope.locator("#btnExportExcel, #btnExport")  # 新旧页面按钮 id 二选一
    if not export_button.count():  # 找不到导出按钮说明页面不对或已改版
        raise DailyChartError("报表页面没有“导出 Excel”按钮。")
    output_path.parent.mkdir(parents=True, exist_ok=True)  # 确保输出目录存在
    # 平台存在两种导出实现：浏览器 download 事件，以及延迟调用
    # window.open(导出地址)。区县累计表生成文件可能再耗时约1分钟，不能
    # 只在点击瞬间读取 window.open，也不能只等待 download 事件。这里点击
    # 一次后同时监听两条路径，最长独立等待5分钟。

    # ── 2/5 挂上下载和新页面事件监听，并临时接管 window.open 记录导出地址 ──
    captured_downloads: list[Any] = []  # 收集浏览器 download 事件
    opened_pages: list[Any] = []  # 收集 window.open 弹出的新页面
    on_download = captured_downloads.append
    on_popup = opened_pages.append
    page.on("download", on_download)  # 浏览器直接下载文件时触发
    page.context.on("page", on_popup)  # 页面里 window.open 产生新标签页时触发
    export_url: str | None = None
    try:
        # 把 window.open 换成记录地址的替身，同时保留原函数供之后恢复。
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

    # ── 3/5 点击导出并轮询地址、下载事件或弹出页面，最长等 5 分钟 ──
        _click_with_force_fallback(export_button.first, timeout=5_000)  # 点击“导出 Excel”按钮
        deadline = time_module.monotonic() + 300  # 导出最长等 5 分钟
        while time_module.monotonic() < deadline:
            try:
                export_url = scope.evaluate("() => window.__codexExportUrl")
            except Exception:  # 页面或框架导航时取不到全局变量，当作还没有地址
                export_url = None
            if export_url or captured_downloads:  # 任一导出路径已有结果就停止轮询
                break
            for opened_page in opened_pages:
                try:
                    opened_url = str(opened_page.url)
                except Exception:  # 新页面还没初始化完时读 url 可能抛错
                    continue
                if opened_url and opened_url != "about:blank":  # 排除还没跳转的空白页
                    export_url = opened_url
                    break
            if export_url:  # 已经从弹出页面拿到导出地址
                break
            page.wait_for_timeout(250)  # 都还没结果，稍等再查
    finally:
        # ── 4/5 移除本次事件监听并恢复原来的 window.open ──
        # 同一页面可能接着下载下一份材料，及时移除本次监听。
        page.remove_listener("download", on_download)  # 同一页面后面还会下载别的材料，用完即移除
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
        except Exception:  # 页面可能已跳转，恢复失败不影响下载结果
            pass

    # ── 5/5 按导出地址、下载事件或超时三种结果保存文件或报错 ──
    if export_url:  # 优先走 HTTP 导出地址直接下载
        response = page.context.request.get(export_url, headers={"Referer": str(scope.url)}, timeout=300_000)  # 带 Referer 直接 GET，复用浏览器 Cookie，超时 5 分钟
        if not response.ok:  # 导出接口 HTTP 失败
            raise DailyChartError(f"平台导出接口返回HTTP {response.status}，未能下载 Excel。")
        output_path.write_bytes(response.body())  # 响应体原样写盘
    elif captured_downloads:  # 没有导出地址时使用浏览器下载事件里的临时文件
        download = captured_downloads[0]
        download.save_as(str(output_path))  # 把浏览器临时下载文件另存到目标路径
    else:
        raise DailyChartError("点击导出后等待5分钟仍未收到文件；可手动导出并使用每周七图的手动补数功能。")


def _validate_exported_file(output_path: Path) -> Path:
    """核对导出文件具有 Excel 二进制文件头，不合法则删除文件并报错。

    样例：文件头为 D0CF11E0A1B11AE1 时返回原路径；为 HTML 字节时删除文件并
    抛 DailyChartError("平台返回的文件不是有效的 Excel .xls 文件。")。
    """
    file_bytes = output_path.read_bytes()  # 整文件读入后检查开头 8 字节
    if not file_bytes.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):  # .xls 复合文档文件头，匹配失败说明不是真 Excel
        output_path.unlink(missing_ok=True)  # 先删掉坏文件，避免被后续流程误当有效数据
        raise DailyChartError("平台返回的文件不是有效的 Excel .xls 文件。")
    return output_path


# 供 download_text_report() 调用：在已打开的报表页面设定查询条件并触发导出。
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
    _verify_query_fields(scope, query_values, verity_state=verity_state, station_codes=station_codes)  # 提交前最后确认条件没有被页面恢复

    # ── 3/5 点击查询并等待平台空闲 ──
    _submit_report_query(page, scope)  # 点查询并等遮罩消失

    # ── 4/5 点击导出并保存文件 ──
    _save_exported_report(page, scope, output_path)  # 点导出并保存文件

    # ── 5/5 校验文件头并返回导出路径 ──
    return _validate_exported_file(output_path)  # 文件头合法才返回路径


# ── 6/6 通用报表下载区（四站日均、区县累计同比、小时值等） ──
def _open_authenticated_context(state_path: Path, show_browser: bool):
    """启动浏览器并加载已有会话。"""
    playwright = sync_playwright().start()  # 手动 start，浏览器资源交给调用方在 finally 里逐个释放
    browser = playwright.chromium.launch(headless=not show_browser)  # show_browser=True 时弹出窗口便于排查
    # 载入已登录会话，并把语言和时区固定为国内环境。
    context = browser.new_context(
        storage_state=str(state_path), locale="zh-CN", timezone_id="Asia/Shanghai"  # 复用保存的登录状态
    )
    return playwright, browser, context


def _open_report_from_navigation(
    page: Page, *, parent_labels: Sequence[str], intermediate_labels: Sequence[str] | None,
    report_labels: Sequence[str], select_hourly: bool, select_daily: bool) -> Page | Frame:
    """从平台首页逐级点击菜单进入指定报表并定位报表区域。

    四站小时样例：parent_labels=("数据查询",), intermediate_labels=("站点",),
    report_labels=("站点监测数据查询",), select_hourly=True → 点“小时值”后定位报表框架。
    """
    # ── 1/3 打开平台首页，检查会话是否失效、服务器是否出错 ──
    home_response = page.goto(ROOT_URL, wait_until="domcontentloaded", timeout=45_000)  # 首页只要 DOM 就绪，不等图片等资源
    page.wait_for_timeout(1_500)  # 给首页菜单脚本一点时间渲染
    if home_response is None or "/Home/LogOn" in page.url:  # 被重定向回登录页说明会话失效
        raise DailyChartError("登录会话已失效，请先在主菜单进入“登录数据平台”重新登录。")
    if not home_response.ok or "/Home/Page500" in page.url:  # HTTP 非 2xx 或落在 500 错误页
        raise DailyChartError(f"平台首页当前不可用（HTTP {home_response.status}）。")

    # ── 2/3 按一级、二级菜单逐级点开，进入目标报表 ──
    _click_first_text(page, parent_labels)  # 点一级菜单
    if intermediate_labels:  # 有的报表只有一级菜单，中间层可以为空
        _click_first_text(page, intermediate_labels)

    # ── 3/3 同比报表走专门页签，普通报表按需切小时/日均页签并定位框架 ──
    if any("同比" in label for label in report_labels):  # 同比报表页签懒加载，需单独等待
        return _click_comparison_report_tab(page, report_labels)
    _click_first_text(page, report_labels)
    if select_hourly:  # 小时值与日均值互斥，调用方已校验
        _select_hourly_tab(page)
    elif select_daily:  # 日均值报表切到日均值页签
        _select_daily_tab(page)
    # 小时值、日均值报表的 iframe 地址固定带路径关键词，用来优先锁定正确框架。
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
    # ── 1/3 没有直达路径时直接走菜单导航 ──
    if not direct_report_path:  # 未配置直达地址就只能从首页一步步点进去
        return _open_report_from_navigation(
            page, parent_labels=parent_labels, intermediate_labels=intermediate_labels,
            report_labels=report_labels, select_hourly=select_hourly, select_daily=select_daily)

    # ── 2/3 尝试打开直达路径，先排除登录失效与服务器 5xx ──
    direct_url = f"{ROOT_URL.rstrip('/')}/{direct_report_path.lstrip('/')}"  # 两侧各去掉多余斜杠再拼成完整地址
    direct_response = page.goto(direct_url, wait_until="domcontentloaded", timeout=45_000)  # 直达页等 DOM 就绪
    if direct_response is None or "/Home/LogOn" in page.url:  # 被重定向回登录页说明会话失效
        raise DailyChartError("登录会话已失效，请先在主菜单进入“登录数据平台”重新登录。")
    if direct_response.status >= 500 or "/Home/Page500" in page.url:  # 5xx 或错误页时退一步走菜单
        # 小时报表直达页偶发502；同一会话从首页菜单进入通常可正常加载。
        return _open_report_from_navigation(
            page, parent_labels=parent_labels, intermediate_labels=intermediate_labels,
            report_labels=report_labels, select_hourly=select_hourly, select_daily=select_daily)

    # ── 3/3 其余 HTTP 错误直接报错，正常则定位报表框架 ──
    if not direct_response.ok:  # 403/404 等重走菜单意义不大，直接报错
        raise DailyChartError(
            "平台打开报表直达页失败" f"（HTTP {direct_response.status}）：{direct_report_path}。")
    # 直达页框架地址包含该路径，优先找它；同比报表还要求同期日期框可见。
    return _find_report_scope(
        page, preferred_url_fragment=f"/{direct_report_path.lstrip('/')}",
        require_compare_dates=any("同比" in label for label in report_labels), timeout_seconds=25)


def _save_failure_diagnostics(page: Page, output_path: Path) -> None:
    """失败时在导出文件旁保存整页截图与页面 HTML，自身写盘异常全部忽略。

    样例：output_path 为导出 .xls 的目标路径，失败时在它同目录写出同主干的 .页面诊断.png 与 .页面诊断.html。
    """
    try:
        page.screenshot(path=str(output_path.with_suffix(".页面诊断.png")), full_page=True)  # 全页截图，扩展名换成 .页面诊断.png
        output_path.with_suffix(".页面诊断.html").write_text(page.content(), encoding="utf-8")  # 页面 HTML 写到同目录
    except Exception:  # 诊断只是辅助，任何失败都不能覆盖原始异常
        pass


# 公共入口：按菜单导航下载四站日均、区县累计同比、小时值等各类空气报表；供日图、周图等流程共用。
# 调用方给定报表菜单、查询范围及输出路径；下载后回到调用方校验或入库。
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
    if select_hourly and select_daily:  # 小时值与日均值互斥，不能同时选择
        raise DailyChartError("小时值和日均值不能同时选择。")
    if not state_path.is_file():  # 没有登录会话文件无法打开平台
        raise DailyChartError("尚未找到登录会话，请先在主菜单进入“登录数据平台”。")

    # ── 2/3 启动浏览器并新建页面 ──
    playwright, browser, context = _open_authenticated_context(state_path, show_browser)  # 拿到三个句柄，稍后逐个释放
    page = context.new_page()  # 新建标签页用于查询和导出

    # ── 3/3 打开报表页并导出文件，失败保存页面诊断，结束释放浏览器 ──
    try:
        scope = _open_report_page(
            page, direct_report_path=direct_report_path, parent_labels=parent_labels,
            intermediate_labels=intermediate_labels, report_labels=report_labels,
            select_hourly=select_hourly, select_daily=select_daily)
        # 填表、查询、导出并校验文件头后返回路径。
        return _query_and_export(
            page=page, scope=scope, output_path=output_path, start_date=start_date, end_date=end_date,
            verity_state=verity_state, station_codes=station_codes, station_names=station_names,
            ns_type=ns_type, hourly_window=hourly_window, hourly_start_hour=hourly_start_hour,
            hourly_end_hour=hourly_end_hour)
    except Exception:  # 失败时保存页面诊断，再把原始异常抛出
        _save_failure_diagnostics(page, output_path)  # 诊断自身报错会被忽略，不影响原异常
        raise
    finally:  # 成功或失败都释放浏览器资源
        context.close()  # 关上下文会一并关掉标签页
        browser.close()
        playwright.stop()  # 结束 Playwright 驱动进程
