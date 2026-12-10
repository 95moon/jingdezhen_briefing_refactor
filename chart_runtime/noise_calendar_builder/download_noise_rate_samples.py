from __future__ import annotations

import sys
from datetime import date, datetime
from pathlib import Path

from playwright.sync_api import sync_playwright


ROOT = Path(__file__).resolve().parents[2]
NOISE = ROOT / "noise_briefing"
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(NOISE))

from platform_access_lock import (  # noqa: E402
    PROVINCIAL_NOISE_PLATFORM,
    platform_locked,
)

from noise_download import (  # noqa: E402
    STATE_FILE,
    authenticated,
    choose_all_province_cities,
    click_exact,
    click_tab,
    download_station_range,
    export_excel,
    open_report,
    select_radio,
    set_visible_date_inputs,
)


SAMPLES = (
    (date(2026, 7, 3), date(2026, 7, 5)),
    (date(2026, 7, 17), date(2026, 7, 19)),
    (date(2026, 7, 22), date(2026, 7, 24)),
)


# [BEGINNER-GUIDE] 函数 download_functional_daily_range()
# 用途：从业务平台下载需要的报表或监测数据。
# 内部流程：主要使用 open_report()、click_tab()、select_radio()、choose_all_province_cities()、set_visible_date_inputs()、click_exact()、wait_for_timeout()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：export_excel() 的结果。
def download_functional_daily_range(page, start: date, end: date, archive: Path) -> Path:
    open_report(page, "功能区数据报表", archive)
    click_tab(page, "日", archive, "select_functional_daily_tab")
    select_radio(page, "search_areaType", "1", archive, "select_city_scope")
    choose_all_province_cities(page, archive)
    select_radio(page, "search_dataType", "1", archive, "functional_reviewed")
    set_visible_date_inputs(page, start, end, archive, "functional_daily_dates")
    click_exact(page, "查询", archive, "functional_daily_query")
    page.wait_for_timeout(1_000)
    return export_excel(
        page,
        archive,
        f"功能区日统计_审核_{start.isoformat()}至{end.isoformat()}.xlsx",
    )


# [BEGINNER-GUIDE] 函数 main()
# 用途：当前文件的启动入口，负责组织参数、主流程和退出状态。
# 内部流程：主要使用 platform_locked()、mkdir()、strftime()、sync_playwright()、launch()、new_context()、authenticated()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
@platform_locked(PROVINCIAL_NOISE_PLATFORM)
def main() -> int:
    output = ROOT / "噪声达标率口径抽查" / datetime.now().strftime("%Y%m%d_%H%M%S")
    output.mkdir(parents=True, exist_ok=False)

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=True)
        context = browser.new_context(
            storage_state=str(STATE_FILE), locale="zh-CN", accept_downloads=True
        )
        try:
            page = authenticated(context, output)
            completed: list[Path] = []
            for start, end in SAMPLES:
                sample = output / f"{start.isoformat()}至{end.isoformat()}"
                sample.mkdir()
                completed.append(download_functional_daily_range(page, start, end, sample))
                completed.append(
                    download_station_range(
                        page,
                        start,
                        end,
                        sample,
                        f"站点日报_审核_{start.isoformat()}至{end.isoformat()}.xlsx",
                        data_type="审核",
                    )
                )

            print("抽样下载完成：")
            for item in completed:
                print(item)
            print(f"SAMPLE_ARCHIVE={output}")
            return 0
        finally:
            context.close()
            browser.close()


if __name__ == "__main__":
    raise SystemExit(main())
