# 导读：噪声达标率专项样本下载脚本（带平台互斥锁），用于采集并保存独立验证样本。
from __future__ import annotations

import sys
from datetime import date, datetime
from pathlib import Path

from playwright.sync_api import sync_playwright


ROOT = Path(__file__).resolve().parents[2]
NOISE = ROOT / "noise_briefing"
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(NOISE))

from jingdezhen_air.portal.access_lock import (  # noqa: E402
    PROVINCIAL_NOISE_PLATFORM,
    platform_access,
)

from noise_download import (  # noqa: E402
    STATE_FILE,
    open_authenticated_noise_page,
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


# ── 下载指定期间的功能区日数据，入口负责组织样本 ──
def download_functional_daily_range(page, start: date, end: date, archive: Path) -> Path:
    """在功能区日报页选择查询范围并导出样本。"""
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


def main() -> int:
    """建立样本目录并调度噪声报表下载。"""
    sample_archive_dir = ROOT / "噪声达标率口径抽查" / datetime.now().strftime("%Y%m%d_%H%M%S")
    sample_archive_dir.mkdir(parents=True, exist_ok=False)

    with platform_access(PROVINCIAL_NOISE_PLATFORM), sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=True)
        noise_browser_context = browser.new_context(
            storage_state=str(STATE_FILE), locale="zh-CN", accept_downloads=True
        )
        try:
            noise_report_page = open_authenticated_noise_page(noise_browser_context, sample_archive_dir)
            completed: list[Path] = []
            for start, end in SAMPLES:
                sample = sample_archive_dir / f"{start.isoformat()}至{end.isoformat()}"
                sample.mkdir()
                completed.append(download_functional_daily_range(noise_report_page, start, end, sample))
                completed.append(
                    download_station_range(
                        noise_report_page,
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
            print(f"SAMPLE_ARCHIVE={sample_archive_dir}")
            return 0
        finally:
            noise_browser_context.close()
            browser.close()


if __name__ == "__main__":
    raise SystemExit(main())
