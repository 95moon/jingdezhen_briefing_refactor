# 导读：省噪声平台数据下载器，按固定日龄规则抓取站点日报、考核余量及备用查询数据。
"""下载噪声日报 Excel 和三张图片所需的省平台数据。

固定业务口径：
* 站点日报：景德镇 7 个点、最近两个数据日原始、更早审核；
* 功能区年报：全省城市、当年、审核。
* 日报周表和考核余量共用同一份“更早审核＋最近两日原始”数据；
* 考核余量上年后续段：景德镇 7 个点、上年同日之后至12月31日、审核。

首次运行请先从 START_BRIEFING.bat 的主菜单功能6完成平台登录；此程序只复用
保存的会话，不读取或保存账号密码。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import xlrd
from openpyxl import Workbook, load_workbook
from playwright.sync_api import BrowserContext, Page, TimeoutError, sync_playwright


PROJECT = Path(__file__).resolve().parent
PROJECT_ROOT = PROJECT.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from jingdezhen_air.portal.access_lock import (  # noqa: E402
    PROVINCIAL_NOISE_PLATFORM,
    platform_access,
)
from noise_briefing.report_rules import find_station_daily_header, parse_noise_level, previous_noise_assessment_range
from noise_briefing.weekly_periods import build_weekly_noise_report_segments  # noqa: E402

STATE_FILE = PROJECT / "private" / "noise_storage_state.json"
DOWNLOAD_ROOT = PROJECT.parent / "噪声每日图表归档"
LOGIN_URL = "http://111.75.227.199:8185/#/user/login"
HOME_URL = "http://111.75.227.199:8185/#/noise/home/HomeTianMap"

JDZ_SITES = (
    "昌江区西郊街道",
    "珠山区新厂街道",
    "昌江区新枫街道",
    "昌江区高新区",
    "景兴大道",
    "珠山区里村街道",
    "珠山区新村街道",
)

STATION_TYPE_RULES = {
    4: ("1类功能区", 55.0, 45.0),
    5: ("2类功能区", 60.0, 50.0),
    6: ("3类功能区", 65.0, 55.0),
    7: ("4a类功能区", 70.0, 55.0),
}


class DownloadError(RuntimeError):
    pass


# ── 参数、归档、会话和诊断 ──
def parse_args() -> argparse.Namespace:
    """解析报表类型、日期和输出选项。"""
    parser = argparse.ArgumentParser(description="下载景德镇噪声日报所需省平台数据")
    parser.add_argument(
        "--report-date",
        type=date.fromisoformat,
        default=date.today(),
        help="运行/汇报日期，例如 2026-07-25；日报会下载它的前一天",
    )
    parser.add_argument(
        "--only",
        choices=(
            "station",
            "functional",
            "assessment",
            "assessment-current",
            "assessment-previous",
            "weekly-compliance",
            "all",
        ),
        default="all",
        help="只下载周表、功能区年报、考核余量，或下载全部",
    )
    parser.add_argument(
        "--weekly-cutoff",
        type=date.fromisoformat,
        help=(
            "每周中心城区噪声达标率统计截止日 YYYY-MM-DD。"
            "未指定时使用汇报日前一天。"
        ),
    )
    parser.add_argument("--headed", action="store_true", help="显示下载过程浏览器")
    parser.add_argument(
        "--output-dir",
        type=Path,
        help="本次数据目录；生成图表时将继续使用同一目录。",
    )
    return parser.parse_args()


def make_archive(report_date: date, output_dir: Path | None = None) -> Path:
    """选取指定目录或创建新归档。"""
    noise_archive_dir = (
        output_dir.resolve()
        if output_dir
        else DOWNLOAD_ROOT
        / report_date.isoformat()
        / datetime.now().strftime("%Y%m%d_%H%M%S")
    )
    noise_archive_dir.mkdir(parents=True, exist_ok=output_dir is not None)
    return noise_archive_dir


def require_session() -> None:
    """检查会话文件，缺失时提示先登录。"""
    if not STATE_FILE.is_file():
        raise DownloadError("未找到登录会话；调用方应先执行按需登录。")


def visible_top_menu_item(page: Page, name: str):
    """兼容平台样式/ARIA未完整加载时仍可见的顶栏LI。"""
    role_candidates = page.get_by_role("menuitem", name=re.compile(re.escape(name)))
    target = next((item for item in role_candidates.all() if item.is_visible()), None)
    if target is not None:
        return target
    li_candidates = page.locator("li", has_text=name).all()
    return next(
        (
            item
            for item in li_candidates
            if item.is_visible()
            and item.inner_text().strip().splitlines()[0].strip() == name
        ),
        None,
    )


def open_authenticated_noise_page(context: BrowserContext, archive: Path | None = None) -> Page:
    """用已有状态打开平台并核对页面。"""
    page = context.new_page()
    for attempt in range(2):
        page.goto(HOME_URL, wait_until="domcontentloaded", timeout=45_000)
        page.wait_for_timeout(2_500)
        if "/user/login" in page.url or page.get_by_placeholder("请输入账号").count():
            raise DownloadError(
                "本机登录会话已失效；调用方应执行按需登录后重试。"
            )
        try:
            page.wait_for_timeout(1_000)
            if visible_top_menu_item(page, "数据报表") is None:
                raise TimeoutError("顶栏数据报表菜单尚未可见")
            return page
        except TimeoutError:
            if "/user/login" in page.url or page.get_by_placeholder("请输入账号").count():
                raise DownloadError(
                    "本机登录会话已失效；调用方应执行按需登录后重试。"
                )
            if attempt == 0:
                print("省噪声平台首页尚未加载菜单，正在刷新重试……", flush=True)
                continue
    if archive is not None:
        save_diagnostics(page, archive, "home_menu")
    raise DownloadError(
        "省噪声平台首页连续两次未加载出功能菜单，请稍后重试。"
        "页面截图、URL和控件清单已保存。"
    )


def save_diagnostics(page: Page, archive: Path, label: str) -> None:
    """失败时只保存页面结构和截图，不保存请求头、Cookie 或登录字段。"""
    try:
        page.screenshot(path=str(archive / f"{label}_diagnostic.png"), full_page=True)
    except Exception:
        pass
    try:
        (archive / f"{label}_url.txt").write_text(page.url, encoding="utf-8")
        controls = page.locator("input, button, [role=tab], [role=menuitem]").evaluate_all(
            """els => els.map(e => ({
                tag: e.tagName, text: (e.innerText || '').trim(), placeholder: e.placeholder || '',
                type: e.type || '', value: e.type === 'password' ? '' : (e.value || '')
            }))"""
        )
        (archive / f"{label}_controls.json").write_text(
            json.dumps(controls, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except Exception:
        pass


# ── 菜单、查询日期、站点范围与导出操作 ──
def open_menu_item(
    page: Page,
    parent_name: str,
    item_name: str,
    archive: Path,
) -> None:
    """打开顶栏 hover 子菜单中的指定页面。"""
    try:
        visible_parent = visible_top_menu_item(page, parent_name)
        if visible_parent is None:
            raise DownloadError(f"顶栏没有可见的“{parent_name}”。")
        visible_parent.hover(timeout=15_000)
        page.wait_for_timeout(500)
        # 同一菜单项内部同时存在 LI 和文字 DIV；必须点击外层 LI。
        # 该系统的子菜单 LI 没有稳定的 ARIA role。
        candidates = page.locator("li", has_text=item_name).all()
        menu_item_locator = next(
            (
                item
                for item in candidates
                if item.is_visible() and item.inner_text().strip() == item_name
            ),
            None,
        )
        if menu_item_locator is None:
            raise DownloadError(f"菜单中没有可见的“{item_name}”。")
        previous_url = page.url
        menu_item_locator.click(timeout=15_000)
        try:
            page.wait_for_function(
                "url => window.location.href !== url",
                arg=previous_url,
                timeout=8_000,
            )
        except TimeoutError:
            # 如果本来就在同一报表页，URL不会变化；由后续页签定位确认。
            pass
        page.wait_for_timeout(800)
    except Exception as error:
        save_diagnostics(page, archive, f"open_{item_name}")
        raise DownloadError(
            f"无法进入“{item_name}”：{error}。诊断文件已保存。"
        ) from error


def open_report(page: Page, report_name: str, archive: Path) -> None:
    """进入“数据报表”下的指定报表。"""
    open_menu_item(page, "数据报表", report_name, archive)


def open_query(page: Page, query_name: str, archive: Path) -> None:
    """进入“数据查询”下的指定查询页面。"""
    open_menu_item(page, "数据查询", query_name, archive)


def click_exact(page: Page, text: str, archive: Path, label: str) -> None:
    """按完整文字点击可见控件。"""
    try:
        candidates = page.get_by_text(text, exact=True).all()
        target = next((item for item in candidates if item.is_visible()), None)
        if target is None:
            raise DownloadError(f"页面中没有可见的“{text}”。")
        target.click(timeout=12_000)
    except Exception as error:
        save_diagnostics(page, archive, label)
        raise DownloadError(f"页面中未找到可点击的“{text}”。") from error


def click_tab(page: Page, text: str, archive: Path, label: str) -> None:
    """点击可见报表页签，避免同名隐藏面板干扰。"""
    try:
        tab = page.get_by_role("tab", name=text, exact=True)
        tab.click(timeout=12_000)
        page.wait_for_timeout(400)
    except Exception as error:
        save_diagnostics(page, archive, label)
        raise DownloadError(f"页面中未找到“{text}”页签。") from error


def select_radio(page: Page, group_id: str, value: str, archive: Path, label: str) -> None:
    """选择指定 Ant Design 单选按钮。"""
    try:
        radio = page.locator(f"#{group_id}:visible input[type=radio][value='{value}']")
        if radio.count() != 1:
            raise DownloadError(f"单选控件 {group_id} 数量异常。")
        if not radio.is_checked():
            radio.locator("xpath=ancestor::label[1]").click(timeout=8_000)
        page.wait_for_timeout(300)
    except Exception as error:
        save_diagnostics(page, archive, label)
        if isinstance(error, DownloadError):
            raise
        raise DownloadError("无法选择报表筛选条件。") from error


def set_visible_date_inputs(page: Page, start: date, end: date, archive: Path, label: str) -> None:
    """通过真实日历交互设置日期范围，并核对组件最终值。"""

    def click_day(target: date) -> None:
        """外层设置起止日期时复用页面定位日历并选择目标日。"""
        calendar = page.locator(".ant-calendar-picker-container:visible")
        calendar.wait_for(state="visible", timeout=8_000)
        title = f"{target.year}年{target.month}月{target.day}日"

        for _ in range(240):
            cell = calendar.locator(
                f'td[title="{title}"]:not(.ant-calendar-disabled-cell) .ant-calendar-date'
            )
            if cell.count():
                cell.first.click(timeout=8_000)
                page.wait_for_timeout(150)
                return

            left = calendar.locator(".ant-calendar-range-left")
            right = calendar.locator(".ant-calendar-range-right")

            def month_index(panel) -> int:
                """翻页时将面板年月换算为可比较的序号。"""
                year_text = panel.locator(".ant-calendar-year-select").inner_text()
                month_text = panel.locator(".ant-calendar-month-select").inner_text()
                shown_year = int(re.search(r"\d{4}", year_text).group())
                shown_month = int(re.search(r"\d{1,2}", month_text).group())
                return shown_year * 12 + shown_month

            left_index = month_index(left)
            right_index = month_index(right)
            target_index = target.year * 12 + target.month
            # 目标月份不在可见面板时按方向翻页，再重新查找日期单元格。
            if target_index < left_index:
                button = left.locator(".ant-calendar-prev-month-btn")
            elif target_index > right_index:
                button = right.locator(".ant-calendar-next-month-btn")
            elif target_index - left_index <= right_index - target_index:
                button = left.locator(".ant-calendar-next-month-btn")
            else:
                button = right.locator(".ant-calendar-prev-month-btn")
            button.click(timeout=8_000)
            page.wait_for_timeout(100)
        raise DownloadError(f"日历中无法定位日期 {target.isoformat()}。")

    try:
        picker = page.locator("#search_timePoint:visible")
        inputs = picker.locator("input")
        if inputs.count() != 2:
            raise DownloadError("没有识别到日期范围控件。")

        picker.click(timeout=8_000)
        click_day(start)
        click_day(end)
        page.wait_for_timeout(400)

        actual = inputs.evaluate_all("els => els.map(e => e.value)")
        expected = [start.isoformat(), end.isoformat()]
        # 两个日期控件都要回读，防止页面自动调整区间后仍按原条件导出。
        if actual != expected:
            raise DownloadError(f"日期设置未生效：页面为 {actual}，预期为 {expected}。")
    except Exception as error:
        save_diagnostics(page, archive, label)
        if isinstance(error, DownloadError):
            raise
        raise DownloadError(f"无法设置日报日期范围：{error}") from error


def set_year(page: Page, year: int, archive: Path) -> None:
    """设置功能区年报的年份选择器。"""
    try:
        input_box = page.locator("#search_timePoint:visible input")
        if input_box.count() != 1:
            raise DownloadError("年份输入框数量异常。")
        if input_box.input_value() == str(year):
            return
        input_box.click(timeout=8_000)
        year_option = page.locator(".ant-calendar-year-panel-year:visible", has_text=str(year))
        exact = [item for item in year_option.all() if item.inner_text().strip() == str(year)]
        if not exact:
            raise DownloadError(f"年份面板中没有 {year} 年。")
        exact[0].click(timeout=8_000)
        page.wait_for_timeout(400)
    except Exception as error:
        save_diagnostics(page, archive, "functional_year")
        if isinstance(error, DownloadError):
            raise
        raise DownloadError(f"无法设置功能区年报年份为 {year}。") from error


def choose_jdz_seven_sites(page: Page, archive: Path) -> None:
    """选择景德镇全部 7 个功能区点；名称取自用户提供的日报截图。"""
    try:
        selector = page.locator("#search_codes:visible")
        if selector.count() != 1:
            raise DownloadError("站点选择器数量异常。")
        selector.click(timeout=8_000)

        # 站点树在打开后异步加载。点击城市级复选框即可一次选中该市
        # 全部7个功能区点，比逐站点点击更稳定，也不会误选全省。
        city = selector.locator('span.name[title="景德镇市"]')
        city.wait_for(state="visible", timeout=15_000)
        city_row = city.locator("xpath=ancestor::div[contains(@class,'province-name')]")
        page.wait_for_timeout(1_000)
        selected = ""
        for _ in range(3):
            selected = city_row.locator(".station-total").inner_text(timeout=5_000)
            if "7/7" in selected.replace(" ", ""):
                break
            city.locator("xpath=ancestor::label[1]").locator("span.icon").click(timeout=8_000)
            # 站点树会异步把城市级勾选展开为7个具体站点。
            page.wait_for_timeout(800)

        selected = city_row.locator(".station-total").inner_text(timeout=5_000)
        if "7/7" not in selected.replace(" ", ""):
            raise DownloadError(f"景德镇站点未全部选中，页面显示：{selected}")

        confirm = selector.locator(".station-btn.confirm")
        confirm.click(timeout=8_000)
        page.wait_for_timeout(500)
        selected_names = selector.locator("input.stationtext").input_value()
        missing = [site for site in JDZ_SITES if site not in selected_names]
        if missing:
            raise DownloadError(f"站点筛选未写入完整，缺少：{', '.join(missing)}")
    except Exception as error:
        save_diagnostics(page, archive, "choose_jdz_sites")
        if isinstance(error, DownloadError):
            raise
        raise DownloadError("无法选中景德镇全部7个功能区点。") from error


def choose_all_province_cities(page: Page, archive: Path) -> None:
    """在功能区年报的城市树中选择江西省全部11个设区市。"""
    try:
        selector = page.locator("#search_codes:visible")
        if selector.count() != 1:
            raise DownloadError("区域选择器数量异常。")
        selector.click(timeout=8_000)
        province = selector.locator('span.name[title="江西省"]')
        province.wait_for(state="visible", timeout=15_000)
        if selector.locator("input[type=checkbox]:checked").count() != 12:
            province.locator("xpath=ancestor::label[1]").locator("span.icon").click(timeout=8_000)
            page.wait_for_timeout(400)

        checked = selector.locator("input[type=checkbox]:checked").count()
        total = selector.locator("input[type=checkbox]").count()
        # 1个省级根节点 + 11个设区市。
        if checked != 12 or total < 12:
            raise DownloadError(f"全省城市未全部选中，当前为 {checked}/{total}。")

        selector.locator(".station-btn.confirm").click(timeout=8_000)
        page.wait_for_timeout(500)
    except Exception as error:
        save_diagnostics(page, archive, "select_province_scope")
        if isinstance(error, DownloadError):
            raise
        raise DownloadError("无法选中江西省全部11个设区市。") from error


def export_excel(page: Page, archive: Path, filename: str) -> Path:
    """等导出可用再捕获下载并保存 Excel。"""
    try:
        def visible_button(text: str):
            """导出期间在外层页面按文字筛选可见按钮。"""
            candidates = page.get_by_text(text, exact=True).all()
            return next((item for item in candidates if item.is_visible()), None)

        if visible_button("导出Excel") is None:
            raise DownloadError("页面中没有可见的“导出Excel”按钮。")

        def wait_until_export_enabled(seconds: int) -> bool:
            """导出前轮询按钮，在期限内返回能否执行。"""
            for elapsed in range(seconds):
                # Vue may replace the button node after every query response.
                # Reacquire the visible locator instead of holding a stale one.
                target_button = visible_button("导出Excel")
                if target_button is not None:
                    try:
                        if target_button.is_enabled():
                            return True
                    except Exception:
                        pass
                # Ant Design 在查询尚未返回时会继续显示上一次的空表占位。
                # 必须等加载动画消失后，才能把“暂无数据/0条”当成最终结果。
                loading = page.locator(".ant-spin-spinning:visible").count() > 0
                if not loading:
                    page_text = page.locator("body").inner_text(timeout=10_000)
                    compact_text = "".join(page_text.split())
                    if "暂无数据" in compact_text or "总共0条" in compact_text:
                        raise DownloadError(
                            "查询完成但结果为0条，平台尚未发布该日期数据；"
                            "请稍后再运行。"
                        )
                if elapsed and elapsed % 30 == 0:
                    print(f"  平台仍在汇总数据，已等待 {elapsed} 秒……", flush=True)
                page.wait_for_timeout(1_000)
            return False

        # 全省功能区年报偶尔会在表格已经出现后继续汇总，期间导出按钮仍为
        # 禁用状态。不要立刻点击并误判为下载失败；最长等待3分钟。若服务端
        # 首次查询卡住，则重新提交一次查询，再等待3分钟。
        if not wait_until_export_enabled(180):
            print("  首次汇总超过3分钟，正在重新提交查询……", flush=True)
            query_button = visible_button("查询")
            if query_button is None:
                raise DownloadError("导出按钮长期不可用，且未找到查询按钮。")
            query_button.click(timeout=20_000)
            if not wait_until_export_enabled(180):
                raise DownloadError("平台两次查询后导出按钮仍不可用。")

        target_button = visible_button("导出Excel")
        if target_button is None:
            raise DownloadError("查询完成后导出按钮从页面消失。")
        with page.expect_download(timeout=180_000) as download_info:
            target_button.click(timeout=20_000)
        download = download_info.value
        export_path = archive / filename
        download.save_as(str(export_path))
        if not export_path.is_file() or export_path.stat().st_size < 1_000:
            raise DownloadError("平台返回的 Excel 文件为空或不完整。")
        return export_path
    except Exception as error:
        save_diagnostics(page, archive, "export")
        if isinstance(error, DownloadError):
            raise
        raise DownloadError(
            f"导出 Excel 失败（{type(error).__name__}: {error}），"
            "已保存诊断截图与控件清单。"
        ) from error


# ── 官方表读取、站日覆盖与备用表归一 ──
def read_export_matrix(path: Path) -> list[tuple[Any, ...]]:
    """按文件头选择 XLS 或 XLSX 读取方式，返回单元格矩阵。"""
    with path.open("rb") as stream:
        signature = stream.read(8)
    if signature == bytes.fromhex("D0CF11E0A1B11AE1"):
        workbook = xlrd.open_workbook(path, on_demand=True)
        try:
            sheet = workbook.sheet_by_index(0)
            return [tuple(sheet.row_values(index)) for index in range(sheet.nrows)]
        finally:
            workbook.release_resources()
    if signature.startswith(b"PK"):
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            return list(workbook.worksheets[0].iter_rows(values_only=True))
        finally:
            workbook.close()
    raise DownloadError(f"平台导出文件不是有效的 Excel：{path.name}")


def find_missing_station_days(
    path: Path,
    *,
    start: date,
    end: date,
) -> dict[date, list[str]]:
    """按日列出站点日报缺少的点位。"""

    values = read_export_matrix(path)
    header = find_station_daily_header(values)
    if header is None:
        raise DownloadError(f"站点日报缺少站点、时间或夜间达标状态字段：{path.name}")
    header_index, headers = header
    site_index = headers.index("站点")
    time_index = headers.index("数据时间")

    observed: set[tuple[date, str]] = set()
    for row in values[header_index + 1 :]:
        if max(site_index, time_index) >= len(row):
            continue
        site = str(row[site_index] or "").strip()
        if site not in JDZ_SITES:
            continue
        value = row[time_index]
        if isinstance(value, datetime):
            day = value.date()
        elif isinstance(value, date):
            day = value
        else:
            matched = re.search(
                r"(\d{4})[-/]?(\d{1,2})[-/]?(\d{1,2})", str(value or "")
            )
            if matched is None:
                continue
            try:
                day = date(*(int(part) for part in matched.groups()))
            except ValueError:
                continue
        if start <= day <= end:
            observed.add((day, site))

    missing: dict[date, list[str]] = {}
    for offset in range((end - start).days + 1):
        day = start + timedelta(days=offset)
        sites = [site for site in JDZ_SITES if (day, site) not in observed]
        if sites:
            missing[day] = sites
    return missing


def validate_station_range_coverage(
    path: Path,
    *,
    start: date,
    end: date,
    allow_single_missing_per_day: bool = False,
) -> dict[date, list[str]]:
    """校验站日覆盖，仅在选项允许时接受单日缺一站。"""
    missing = find_missing_station_days(path, start=start, end=end)
    if not missing:
        return {}
    # 按每个缺测日分别判断，只有调用方明确放宽且每天仅缺一站才允许继续。
    if allow_single_missing_per_day and all(len(sites) == 1 for sites in missing.values()):
        return missing
    details = "；".join(
        f"{day.isoformat()}缺少{'、'.join(sites)}"
        for day, sites in list(missing.items())[:5]
    )
    raise DownloadError(f"站点日报导出数据不完整：{details}")


def normalize_noise_query_export(source: Path, target: Path) -> Path:
    """把备用查询表转换为站点日报格式。"""
    values = read_export_matrix(source)
    if not values:
        raise DownloadError(f"备用接口导出为空：{source.name}")

    header_index: int | None = None
    headers: list[str] = []
    for index, row in enumerate(values[:20]):
        candidate = [str(value or "").strip() for value in row]
        if "站点" in candidate and "时间" in candidate and "站点类型" in candidate:
            header_index = index
            headers = candidate
            break
    if header_index is None:
        raise DownloadError(f"备用接口导出缺少站点、时间或站点类型字段：{source.name}")

    aliases = {
        "城市": ("城市",),
        "区县": ("区县", "区域"),
        "站点": ("站点", "站点名称"),
        "站点类型": ("站点类型",),
        "唯一编码": ("唯一编码",),
        "数据时间": ("时间", "数据时间", "日期"),
        "Ld(dB)": ("Ld(dB)", "Ld"),
        "Ln(dB)": ("Ln(dB)", "Ln"),
    }

    def column(options: tuple[str, ...]) -> int | None:
        """建立列映射时按候选名查询外层表头。"""
        return next((headers.index(value) for value in options if value in headers), None)

    columns = {name: column(options) for name, options in aliases.items()}
    missing = [name for name, index in columns.items() if index is None]
    if missing:
        raise DownloadError(f"备用接口导出缺少字段：{'、'.join(missing)}")

    output_headers = (
        "城市",
        "区县",
        "站点",
        "站点类型",
        "唯一编码",
        "数据时间",
        "Ld(dB)",
        "昼间等效声级是否达标",
        "Ln(dB)",
        "夜间等效声级是否达标",
    )

    def value_at(row: tuple[Any, ...], name: str) -> Any:
        """逐行转换时按已确定的列号读取字段。"""
        index = columns[name]
        return row[index] if index is not None and index < len(row) else None

    normalized: list[list[Any]] = []
    # 先筛出目标站点，再按当前行的声级与限值构造模板字段。
    for row in values[header_index + 1 :]:
        site = str(value_at(row, "站点") or "").strip()
        if site not in JDZ_SITES:
            continue
        try:
            station_type = int(float(value_at(row, "站点类型")))
            label, day_limit, night_limit = STATION_TYPE_RULES[station_type]
        except (KeyError, TypeError, ValueError) as error:
            raise DownloadError(f"备用接口中的站点类型无法识别：{site}") from error

        def level_and_status(name: str, limit: float) -> tuple[Any, str]:
            """转换当前行时根据声级和限值生成数值与状态。"""
            raw = value_at(row, name)
            level = parse_noise_level(raw)
            if level is None:
                return raw, "—"
            return level, "达标" if level <= limit else "不达标"

        day_level, day_status = level_and_status("Ld(dB)", day_limit)
        night_level, night_status = level_and_status("Ln(dB)", night_limit)
        normalized.append(
            [
                value_at(row, "城市"),
                value_at(row, "区县"),
                site,
                label,
                value_at(row, "唯一编码"),
                value_at(row, "数据时间"),
                day_level,
                day_status,
                night_level,
                night_status,
            ]
        )

    if not normalized:
        raise DownloadError(f"备用接口导出中没有景德镇7站数据：{source.name}")

    workbook = Workbook()
    try:
        sheet = workbook.active
        sheet.title = "Sheet"
        sheet.append(output_headers)
        for row in normalized:
            sheet.append(row)
        workbook.save(target)
    finally:
        workbook.close()
    return target


# ── 日报取数及备用查询，说明单段失败后走哪条路径 ──
def download_noise_daily_query_range(
    page: Page,
    start: date,
    end: date,
    archive: Path,
    filename: str,
    *,
    data_type: str,
) -> Path:
    """从“数据查询→噪声数据查询→日均值”下载景德镇7站数据。"""
    if end < start:
        raise DownloadError(f"噪声日均值日期范围错误：{start} 至 {end}。")
    if data_type not in {"原始", "审核"}:
        raise DownloadError(f"不支持的噪声日均值数据类型：{data_type}。")
    open_query(page, "噪声数据查询", archive)
    click_tab(page, "日均值", archive, "select_noise_daily_tab")
    choose_jdz_seven_sites(page, archive)
    set_visible_date_inputs(page, start, end, archive, "noise_daily_dates")
    click_exact(page, data_type, archive, f"noise_daily_{data_type}")
    click_exact(page, "查询", archive, "noise_daily_query")
    page.wait_for_timeout(1_000)
    return export_excel(page, archive, filename)


# [周图导航·噪声单段报表] 优先日报；导出失败或缺站时使用实时查询备用路径。
def download_station_range(
    page: Page,
    start: date,
    end: date,
    archive: Path,
    filename: str,
    *,
    data_type: str = "审核",
) -> Path:
    """优先导出站点日报，失败时按条件试用查询表并检查覆盖。"""
    if end < start:
        raise DownloadError(f"日报日期范围错误：{start} 至 {end}。")
    if data_type not in {"原始", "审核"}:
        raise DownloadError(f"不支持的日报数据类型：{data_type}。")
    report_export: Path | None = None
    try:
        open_report(page, "站点数据报表", archive)
        click_tab(page, "日报", archive, "select_daily_tab")
        choose_jdz_seven_sites(page, archive)
        set_visible_date_inputs(page, start, end, archive, "station_dates")
        click_exact(page, data_type, archive, f"station_{data_type}")
        click_exact(page, "查询", archive, "station_query")
        report_export = export_excel(page, archive, filename)
        validate_station_range_coverage(report_export, start=start, end=end)
        return report_export
    # 主报表下载或覆盖核验失败时保留诊断，转用查询页取得同一日期段。
    except DownloadError as report_error:
        if report_export is not None and report_export.is_file():
            preserved = archive / (
                f"{report_export.stem}_站点日报接口不完整{report_export.suffix}"
            )
            report_export.replace(preserved)
            print(f"  已保留不完整的官方站点日报：{preserved.name}", flush=True)
        print(
            f"  站点数据报表接口未能提供完整数据（{report_error}）\n"
            "  正在改用噪声数据查询实时接口……",
            flush=True,
        )
        fallback_name = f"{Path(filename).stem}_备用接口原始.xls"
        try:
            fallback = download_noise_daily_query_range(
                page,
                start,
                end,
                archive,
                fallback_name,
                data_type=data_type,
            )
            normalized = normalize_noise_query_export(fallback, archive / filename)
            missing = validate_station_range_coverage(
                normalized,
                start=start,
                end=end,
                allow_single_missing_per_day=True,
            )
            # 备用表也要检查站日覆盖，不能只凭文件下载成功就接受。
            if missing:
                details = "；".join(
                    f"{day.isoformat()}缺少{'、'.join(sites)}"
                    for day, sites in missing.items()
                )
                print(
                    f"  提示：备用接口仍缺少站点记录（{details}），"
                    "按断网缺测保留空白。",
                    flush=True,
                )
            return normalized
        except DownloadError as query_error:
            raise DownloadError(
                "两个实时接口均无法取得站点日报数据："
                f"站点数据报表：{report_error}；噪声数据查询：{query_error}"
            ) from query_error


def download_recent_station_days(
    page: Page, report_date: date, archive: Path
) -> Path:
    """按截止日下载近期原始日报。"""
    cutoff = report_date - timedelta(days=1)
    current_start = date(cutoff.year, 1, 1)
    raw_start = max(current_start, cutoff - timedelta(days=1))
    return download_station_range(
        page,
        raw_start,
        cutoff,
        archive,
        (
            "站点日报_原始_最近两日_"
            f"{raw_start.isoformat()}至{cutoff.isoformat()}.xlsx"
        ),
        data_type="原始",
    )


# ── 周表达标率、考核两期与功能区年报 ──
# [周图导航·噪声日期] build_weekly_noise_report_segments() 给出各段；循环调用 download_station_range() 并返回已导出的路径。
def download_weekly_compliance_ranges(
    page: Page,
    cutoff: date,
    archive: Path,
) -> list[Path]:
    """下载周表达标率所需的本年审核段和原始段。

    本年截止日前最近两天使用原始数据，更早日期使用审核数据；
    该表只统计本年中心城区达标率，不下载、不使用上年同期数据。
    优先使用与人工 Excel 流程相同的“站点数据报表→日报”；该页面
    导出失败或指定日期缺站时，download_station_range 调用实时查询备用接口。
    """
    completed: list[Path] = []
    # 逐段下载时沿用手补说明与周图检查使用的文件名和日期。
    for kind, filename, start, end in build_weekly_noise_report_segments(cutoff):
        completed.append(
            download_station_range(
                page,
                start,
                end,
                archive,
                filename,
                data_type=kind,
            )
        )
    return completed


def download_assessment_ranges(page: Page, report_date: date, archive: Path) -> list[Path]:
    """组合本期和可用的上年同期报表。"""
    completed = download_assessment_current(page, report_date, archive)
    previous = download_assessment_previous(page, report_date, archive)
    if previous is not None:
        completed.append(previous)
    return completed


def download_assessment_current(page: Page, report_date: date, archive: Path) -> list[Path]:
    """分别取得年内审核段与近期原始段。"""
    cutoff = report_date - timedelta(days=1)
    current_start = date(cutoff.year, 1, 1)
    reviewed_end = cutoff - timedelta(days=2)
    completed: list[Path] = []
    if reviewed_end >= current_start:
        completed.append(
            download_station_range(
                page,
                current_start,
                reviewed_end,
                archive,
                (
                    f"站点日报_审核_本年截至末两日前_"
                    f"{current_start.isoformat()}至{reviewed_end.isoformat()}.xlsx"
                ),
                data_type="审核",
            )
        )
    completed.append(download_recent_station_days(page, report_date, archive))
    return completed


# ── 下载上年同期之后的审核日报，为考核余量提供对照 ──
def download_assessment_previous(page: Page, report_date: date, archive: Path) -> Path | None:
    """上年同期区间有效时才发起请求。"""
    previous_range = previous_noise_assessment_range(report_date - timedelta(days=1))
    if previous_range is None:
        return None
    previous_start, previous_end = previous_range
    return download_station_range(
        page,
        previous_start,
        previous_end,
        archive,
        (
            f"站点日报_审核_上年后续_"
            f"{previous_start.isoformat()}至{previous_end.isoformat()}.xlsx"
        ),
        data_type="审核",
    )


def download_functional_year(page: Page, report_date: date, archive: Path) -> Path:
    """按截止年度导出全省功能区审核年报。"""
    cutoff = report_date - timedelta(days=1)
    open_report(page, "功能区数据报表", archive)
    click_tab(page, "年", archive, "select_yearly_tab")
    select_radio(page, "search_areaType", "1", archive, "select_city_scope")
    choose_all_province_cities(page, archive)
    select_radio(page, "search_dataType", "1", archive, "functional_reviewed")
    set_year(page, cutoff.year, archive)
    click_exact(page, "查询", archive, "functional_query")
    page.wait_for_timeout(1_000)
    return export_excel(page, archive, f"功能区年报_审核_{cutoff.year}.xlsx")


# ── 命令分派 ──
def main() -> int:
    """在锁内复用登录状态，按任务选择报表并返回归档位置。"""
    options = parse_args()
    require_session()
    archive = make_archive(options.report_date, options.output_dir)
    try:
        with platform_access(PROVINCIAL_NOISE_PLATFORM), sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=not options.headed)
            context = browser.new_context(storage_state=str(STATE_FILE), locale="zh-CN", accept_downloads=True)
            try:
                page = open_authenticated_noise_page(context, archive)
                completed: list[Path] = []
                if options.only == "station":
                    completed.append(
                        download_recent_station_days(page, options.report_date, archive)
                    )
                if options.only in {"functional", "all"}:
                    completed.append(download_functional_year(page, options.report_date, archive))
                if options.only in {"assessment", "all"}:
                    completed.extend(download_assessment_ranges(page, options.report_date, archive))
                if options.only == "assessment-current":
                    completed.extend(
                        download_assessment_current(page, options.report_date, archive)
                    )
                if options.only == "assessment-previous":
                    previous = download_assessment_previous(page, options.report_date, archive)
                    if previous is not None:
                        completed.append(previous)
                # [周图导航·噪声入口] 周图子进程进入此分支 → download_weekly_compliance_ranges()。
                if options.only == "weekly-compliance":
                    cutoff = options.weekly_cutoff or (
                        options.report_date - timedelta(days=1)
                    )
                    completed.extend(
                        download_weekly_compliance_ranges(page, cutoff, archive)
                    )
                print("下载完成：")
                for item in completed:
                    print(item)
                print(f"归档文件夹：{archive}")
                print(f"ARCHIVE={archive}")
                return 0
            finally:
                context.close()
                browser.close()
    except (DownloadError, TimeoutError) as error:
        print(f"下载失败：{error}", file=sys.stderr)
        print(f"诊断文件夹：{archive}", file=sys.stderr)
        return 3


if __name__ == "__main__":
    raise SystemExit(main())
