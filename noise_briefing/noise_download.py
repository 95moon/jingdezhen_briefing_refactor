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

from platform_access_lock import (  # noqa: E402
    PROVINCIAL_NOISE_PLATFORM,
    platform_locked,
)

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


# [BEGINNER-GUIDE] 类 DownloadError
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class DownloadError(RuntimeError):
    pass


# [BEGINNER-GUIDE] 函数 parse_args()
# 用途：登记并解析当前脚本支持的命令行选项。
# 内部流程：主要使用 ArgumentParser()、add_argument()、parse_args()、today()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：parse_args() 的结果。
def parse_args() -> argparse.Namespace:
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


# [BEGINNER-GUIDE] 函数 make_archive()
# 关键输入：report_date：report_date 对应的业务日期；output_dir：output_dir 对应的目录位置。
# 内部流程：主要使用 mkdir()、resolve()、strftime()、isoformat()、now()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 archive。
def make_archive(report_date: date, output_dir: Path | None = None) -> Path:
    archive = (
        output_dir.resolve()
        if output_dir
        else DOWNLOAD_ROOT
        / report_date.isoformat()
        / datetime.now().strftime("%Y%m%d_%H%M%S")
    )
    archive.mkdir(parents=True, exist_ok=output_dir is not None)
    return archive


# [BEGINNER-GUIDE] 函数 require_session()
# 内部流程：主要使用 is_file()、DownloadError()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def require_session() -> None:
    if not STATE_FILE.is_file():
        raise DownloadError("未找到登录会话；调用方应先执行按需登录。")


# [BEGINNER-GUIDE] 函数 visible_top_menu_item()
# 用途：兼容平台样式/ARIA未完整加载时仍可见的顶栏LI。
# 内部流程：主要使用 get_by_role()、next()、all()、compile()、locator()、escape()、is_visible()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：next() 的结果、变量 target。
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


# [BEGINNER-GUIDE] 函数 authenticated()
# 内部流程：主要使用 new_page()、DownloadError()、goto()、wait_for_timeout()、save_diagnostics()、count()、visible_top_menu_item()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 page。
def authenticated(context: BrowserContext, archive: Path | None = None) -> Page:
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


# [BEGINNER-GUIDE] 函数 save_diagnostics()
# 用途：失败时只保存页面结构和截图，不保存请求头、Cookie 或登录字段。
# 内部流程：主要使用 screenshot()、write_text()、evaluate_all()、dumps()、locator()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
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


# [BEGINNER-GUIDE] 函数 open_menu_item()
# 用途：打开顶栏 hover 子菜单中的指定页面。
# 内部流程：主要使用 visible_top_menu_item()、hover()、wait_for_timeout()、all()、next()、click()、DownloadError()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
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
        target = next(
            (
                item
                for item in candidates
                if item.is_visible() and item.inner_text().strip() == item_name
            ),
            None,
        )
        if target is None:
            raise DownloadError(f"菜单中没有可见的“{item_name}”。")
        previous_url = page.url
        target.click(timeout=15_000)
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


# [BEGINNER-GUIDE] 函数 open_report()
# 用途：进入“数据报表”下的指定报表。
# 内部流程：主要使用 open_menu_item()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def open_report(page: Page, report_name: str, archive: Path) -> None:
    """进入“数据报表”下的指定报表。"""
    open_menu_item(page, "数据报表", report_name, archive)


# [BEGINNER-GUIDE] 函数 open_query()
# 用途：进入“数据查询”下的指定查询页面。
# 内部流程：主要使用 open_menu_item()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def open_query(page: Page, query_name: str, archive: Path) -> None:
    """进入“数据查询”下的指定查询页面。"""
    open_menu_item(page, "数据查询", query_name, archive)


# [BEGINNER-GUIDE] 函数 click_exact()
# 内部流程：主要使用 all()、next()、click()、DownloadError()、save_diagnostics()、get_by_text()、is_visible()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def click_exact(page: Page, text: str, archive: Path, label: str) -> None:
    try:
        candidates = page.get_by_text(text, exact=True).all()
        target = next((item for item in candidates if item.is_visible()), None)
        if target is None:
            raise DownloadError(f"页面中没有可见的“{text}”。")
        target.click(timeout=12_000)
    except Exception as error:
        save_diagnostics(page, archive, label)
        raise DownloadError(f"页面中未找到可点击的“{text}”。") from error


# [BEGINNER-GUIDE] 函数 click_tab()
# 用途：点击可见报表页签，避免同名隐藏面板干扰。
# 内部流程：主要使用 get_by_role()、click()、wait_for_timeout()、save_diagnostics()、DownloadError()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def click_tab(page: Page, text: str, archive: Path, label: str) -> None:
    """点击可见报表页签，避免同名隐藏面板干扰。"""
    try:
        tab = page.get_by_role("tab", name=text, exact=True)
        tab.click(timeout=12_000)
        page.wait_for_timeout(400)
    except Exception as error:
        save_diagnostics(page, archive, label)
        raise DownloadError(f"页面中未找到“{text}”页签。") from error


# [BEGINNER-GUIDE] 函数 select_radio()
# 用途：选择指定 Ant Design 单选按钮。
# 内部流程：主要使用 locator()、wait_for_timeout()、count()、DownloadError()、is_checked()、click()、save_diagnostics()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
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


# [BEGINNER-GUIDE] 函数 set_visible_date_inputs()
# 用途：通过真实日历交互设置日期范围，并核对组件最终值。
# 内部流程：主要使用 locator()、wait_for()、DownloadError()、click()、click_day()、wait_for_timeout()、evaluate_all()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：None、计算结果。
def set_visible_date_inputs(page: Page, start: date, end: date, archive: Path, label: str) -> None:
    """通过真实日历交互设置日期范围，并核对组件最终值。"""

    # [BEGINNER-GUIDE] 函数 click_day()
    # 内部流程：主要使用 locator()、wait_for()、DownloadError()、count()、month_index()、click()、wait_for_timeout()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：None、计算结果。
    def click_day(target: date) -> None:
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

            # [BEGINNER-GUIDE] 函数 month_index()
            # 内部流程：主要使用 inner_text()、group()、locator()、search()；真实执行顺序由下面的条件分支和提前返回决定。
            # 返回结果：可能返回：计算结果。
            def month_index(panel) -> int:
                year_text = panel.locator(".ant-calendar-year-select").inner_text()
                month_text = panel.locator(".ant-calendar-month-select").inner_text()
                shown_year = int(re.search(r"\d{4}", year_text).group())
                shown_month = int(re.search(r"\d{1,2}", month_text).group())
                return shown_year * 12 + shown_month

            left_index = month_index(left)
            right_index = month_index(right)
            target_index = target.year * 12 + target.month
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
        if actual != expected:
            raise DownloadError(f"日期设置未生效：页面为 {actual}，预期为 {expected}。")
    except Exception as error:
        save_diagnostics(page, archive, label)
        if isinstance(error, DownloadError):
            raise
        raise DownloadError(f"无法设置日报日期范围：{error}") from error


# [BEGINNER-GUIDE] 函数 set_year()
# 用途：设置功能区年报的年份选择器。
# 内部流程：主要使用 locator()、click()、wait_for_timeout()、count()、DownloadError()、input_value()、save_diagnostics()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：None。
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


# [BEGINNER-GUIDE] 函数 choose_jdz_seven_sites()
# 用途：选择景德镇全部 7 个功能区点；名称取自用户提供的日报截图。
# 内部流程：主要使用 locator()、click()、wait_for()、wait_for_timeout()、inner_text()、input_value()、count()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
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


# [BEGINNER-GUIDE] 函数 choose_all_province_cities()
# 用途：在功能区年报的城市树中选择江西省全部11个设区市。
# 内部流程：主要使用 locator()、click()、wait_for()、count()、wait_for_timeout()、DownloadError()、save_diagnostics()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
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


# [BEGINNER-GUIDE] 函数 export_excel()
# 用途：把程序数据导出成人工可查看成果。
# 内部流程：主要使用 visible_button()、save_as()、all()、next()、DownloadError()、wait_until_export_enabled()、click()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 target、next() 的结果、计算结果。
def export_excel(page: Page, archive: Path, filename: str) -> Path:
    try:
        # [BEGINNER-GUIDE] 函数 visible_button()
        # 内部流程：主要使用 all()、next()、get_by_text()、is_visible()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：可能返回：next() 的结果。
        def visible_button(text: str):
            candidates = page.get_by_text(text, exact=True).all()
            return next((item for item in candidates if item.is_visible()), None)

        if visible_button("导出Excel") is None:
            raise DownloadError("页面中没有可见的“导出Excel”按钮。")

        # [BEGINNER-GUIDE] 函数 wait_until_export_enabled()
        # 内部流程：主要使用 visible_button()、wait_for_timeout()、count()、inner_text()、join()、is_enabled()、split()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：可能返回：计算结果。
        def wait_until_export_enabled(seconds: int) -> bool:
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
        target = archive / filename
        download.save_as(str(target))
        if not target.is_file() or target.stat().st_size < 1_000:
            raise DownloadError("平台返回的 Excel 文件为空或不完整。")
        return target
    except Exception as error:
        save_diagnostics(page, archive, "export")
        if isinstance(error, DownloadError):
            raise
        raise DownloadError(
            f"导出 Excel 失败（{type(error).__name__}: {error}），"
            "已保存诊断截图与控件清单。"
        ) from error


# [BEGINNER-GUIDE] 函数 read_export_matrix()
# 用途：Read platform exports by signature because some .xlsx files are BIFF8/OLE.。
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 startswith()、DownloadError()、read_bytes()、fromhex()、open_workbook()、load_workbook()、sheet_by_index()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果、list() 的结果。
def read_export_matrix(path: Path) -> list[tuple[Any, ...]]:
    """Read platform exports by signature because some .xlsx files are BIFF8/OLE."""
    signature = path.read_bytes()[:8]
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


# [BEGINNER-GUIDE] 函数 station_range_missing_records()
# 用途：Return missing Jingdezhen site/day keys from one official export.。
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 read_export_matrix()、next()、DownloadError()、strip()、date()、add()、timedelta()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 missing。
def station_range_missing_records(
    path: Path,
    *,
    start: date,
    end: date,
) -> dict[date, list[str]]:
    """Return missing Jingdezhen site/day keys from one official export."""

    values = read_export_matrix(path)
    header_index: int | None = None
    site_index: int | None = None
    time_index: int | None = None
    for index, row in enumerate(values[:20]):
        headers = [str(value or "").strip() for value in row]
        site_index = next(
            (
                column
                for column, value in enumerate(headers)
                if value in {"站点", "站点名称"}
            ),
            None,
        )
        time_index = next(
            (
                column
                for column, value in enumerate(headers)
                if value in {"时间", "数据时间", "日期"}
            ),
            None,
        )
        if site_index is not None and time_index is not None:
            header_index = index
            break
    if header_index is None or site_index is None or time_index is None:
        raise DownloadError(f"站点日报缺少站点或时间字段：{path.name}")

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


# [BEGINNER-GUIDE] 函数 validate_station_range_coverage()
# 用途：检查输入材料是否满足项目规定。
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置；allow_single_missing_per_day：控制 allow_single_missing_per_day 对应行为是否启用的开关。
# 内部流程：主要使用 station_range_missing_records()、join()、DownloadError()、all()、values()、isoformat()、items()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：字典数据、变量 missing。
def validate_station_range_coverage(
    path: Path,
    *,
    start: date,
    end: date,
    allow_single_missing_per_day: bool = False,
) -> dict[date, list[str]]:
    missing = station_range_missing_records(path, start=start, end=end)
    if not missing:
        return {}
    if allow_single_missing_per_day and all(len(sites) == 1 for sites in missing.values()):
        return missing
    details = "；".join(
        f"{day.isoformat()}缺少{'、'.join(sites)}"
        for day, sites in list(missing.items())[:5]
    )
    raise DownloadError(f"站点日报导出数据不完整：{details}")


# [BEGINNER-GUIDE] 函数 normalize_noise_query_export()
# 用途：Convert the live noise-query export to the station-report schema.。
# 内部流程：主要使用 read_export_matrix()、Workbook()、DownloadError()、next()、column()、strip()、level_and_status()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 target、next() 的结果、计算结果、多个值组成的元组。
def normalize_noise_query_export(source: Path, target: Path) -> Path:
    """Convert the live noise-query export to the station-report schema."""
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

    # [BEGINNER-GUIDE] 函数 column()
    # 内部流程：主要使用 next()、index()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：next() 的结果。
    def column(options: tuple[str, ...]) -> int | None:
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

    # [BEGINNER-GUIDE] 函数 value_at()
    # 返回结果：可能返回：计算结果。
    def value_at(row: tuple[Any, ...], name: str) -> Any:
        index = columns[name]
        return row[index] if index is not None and index < len(row) else None

    normalized: list[list[Any]] = []
    for row in values[header_index + 1 :]:
        site = str(value_at(row, "站点") or "").strip()
        if site not in JDZ_SITES:
            continue
        try:
            station_type = int(float(value_at(row, "站点类型")))
            label, day_limit, night_limit = STATION_TYPE_RULES[station_type]
        except (KeyError, TypeError, ValueError) as error:
            raise DownloadError(f"备用接口中的站点类型无法识别：{site}") from error

        # [BEGINNER-GUIDE] 函数 level_and_status()
        # 内部流程：主要使用 value_at()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：可能返回：多个值组成的元组。
        def level_and_status(name: str, limit: float) -> tuple[Any, str]:
            raw = value_at(row, name)
            try:
                level = float(raw)
            except (TypeError, ValueError):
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


# [BEGINNER-GUIDE] 函数 download_station_range()
# 用途：从业务平台下载需要的报表或监测数据。
# 内部流程：主要使用 DownloadError()、open_report()、click_tab()、choose_jdz_seven_sites()、set_visible_date_inputs()、click_exact()、export_excel()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 report_export、变量 normalized。
def download_station_range(
    page: Page,
    start: date,
    end: date,
    archive: Path,
    filename: str,
    *,
    data_type: str = "审核",
) -> Path:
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
            if missing:
                details = "；".join(
                    f"{day.isoformat()}缺少{'、'.join(sites)}"
                    for day, sites in missing.items()
                )
                print(
                    f"  提示：平台两个接口均缺少同一站点数据（{details}），"
                    "按断网缺测保留空白。",
                    flush=True,
                )
            return normalized
        except DownloadError as query_error:
            raise DownloadError(
                "两个实时接口均无法取得站点日报数据："
                f"站点数据报表：{report_error}；噪声数据查询：{query_error}"
            ) from query_error


# [BEGINNER-GUIDE] 函数 download_recent_station_days()
# 用途：从业务平台下载需要的报表或监测数据。
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 date()、download_station_range()、timedelta()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：download_station_range() 的结果。
def download_recent_station_days(
    page: Page, report_date: date, archive: Path
) -> Path:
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


# [BEGINNER-GUIDE] 函数 download_noise_daily_query_range()
# 用途：从“数据查询→噪声数据查询→日均值”下载景德镇7站数据。
# 内部流程：主要使用 open_query()、click_tab()、choose_jdz_seven_sites()、set_visible_date_inputs()、click_exact()、wait_for_timeout()、export_excel()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：export_excel() 的结果。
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


# [BEGINNER-GUIDE] 函数 download_weekly_compliance_ranges()
# 用途：下载周表达标率所需的本年审核段和原始段。
# 内部流程：主要使用 date()、append()、timedelta()、download_station_range()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 completed。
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
    current_start = date(cutoff.year, 1, 1)
    reviewed_end = cutoff - timedelta(days=2)
    raw_start = max(current_start, cutoff - timedelta(days=1))
    completed: list[Path] = []
    if reviewed_end >= current_start:
        completed.append(
            download_station_range(
                page,
                current_start,
                reviewed_end,
                archive,
                (
                    "噪声日均值_审核_本年截至末两日前_"
                    f"{current_start.isoformat()}至{reviewed_end.isoformat()}.xlsx"
                ),
                data_type="审核",
            )
        )
    completed.append(
        download_station_range(
            page,
            raw_start,
            cutoff,
            archive,
            (
                "噪声日均值_原始_本年末两日_"
                f"{raw_start.isoformat()}至{cutoff.isoformat()}.xlsx"
            ),
            data_type="原始",
        )
    )
    return completed


# [BEGINNER-GUIDE] 函数 download_assessment_ranges()
# 用途：从业务平台下载需要的报表或监测数据。
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 date()、download_station_range()、timedelta()、append()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：列表数据。
def download_assessment_ranges(page: Page, report_date: date, archive: Path) -> list[Path]:
    cutoff = report_date - timedelta(days=1)
    current_start = date(cutoff.year, 1, 1)
    reviewed_end = cutoff - timedelta(days=2)
    raw_start = max(current_start, cutoff - timedelta(days=1))
    previous_start = date(cutoff.year - 1, cutoff.month, cutoff.day) + timedelta(days=1)
    previous_end = date(cutoff.year - 1, 12, 31)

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
    recent_raw = download_station_range(
        page,
        raw_start,
        cutoff,
        archive,
        (
            f"站点日报_原始_最近两日_"
            f"{raw_start.isoformat()}至{cutoff.isoformat()}.xlsx"
        ),
        data_type="原始",
    )
    previous = download_station_range(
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
    return [*completed, recent_raw, previous]


# [BEGINNER-GUIDE] 函数 download_assessment_current()
# 用途：从业务平台下载需要的报表或监测数据。
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 date()、download_station_range()、timedelta()、append()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：列表数据。
def download_assessment_current(page: Page, report_date: date, archive: Path) -> list[Path]:
    cutoff = report_date - timedelta(days=1)
    current_start = date(cutoff.year, 1, 1)
    reviewed_end = cutoff - timedelta(days=2)
    raw_start = max(current_start, cutoff - timedelta(days=1))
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
    raw = download_station_range(
        page,
        raw_start,
        cutoff,
        archive,
        (
            f"站点日报_原始_最近两日_"
            f"{raw_start.isoformat()}至{cutoff.isoformat()}.xlsx"
        ),
        data_type="原始",
    )
    return [*completed, raw]


# [BEGINNER-GUIDE] 函数 download_assessment_previous()
# 用途：从业务平台下载需要的报表或监测数据。
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 date()、download_station_range()、timedelta()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：download_station_range() 的结果。
def download_assessment_previous(page: Page, report_date: date, archive: Path) -> Path:
    cutoff = report_date - timedelta(days=1)
    try:
        previous_cutoff = date(cutoff.year - 1, cutoff.month, cutoff.day)
    except ValueError:
        previous_cutoff = date(cutoff.year - 1, 2, 28)
    previous_start = previous_cutoff + timedelta(days=1)
    previous_end = date(cutoff.year - 1, 12, 31)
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


# [BEGINNER-GUIDE] 函数 download_functional_year()
# 用途：从业务平台下载需要的报表或监测数据。
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 open_report()、click_tab()、select_radio()、choose_all_province_cities()、set_year()、click_exact()、wait_for_timeout()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：export_excel() 的结果。
def download_functional_year(page: Page, report_date: date, archive: Path) -> Path:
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


# [BEGINNER-GUIDE] 函数 main()
# 用途：当前文件的启动入口，负责组织参数、主流程和退出状态。
# 内部流程：主要使用 platform_locked()、parse_args()、require_session()、make_archive()、sync_playwright()、launch()、new_context()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
@platform_locked(PROVINCIAL_NOISE_PLATFORM)
def main() -> int:
    options = parse_args()
    require_session()
    archive = make_archive(options.report_date, options.output_dir)
    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=not options.headed)
            context = browser.new_context(storage_state=str(STATE_FILE), locale="zh-CN", accept_downloads=True)
            try:
                page = authenticated(context, archive)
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
                    completed.append(
                        download_assessment_previous(page, options.report_date, archive)
                    )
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
