from __future__ import annotations

import json
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path
from unittest.mock import patch

from playwright.sync_api import sync_playwright

from generate_daily_charts import (
    PRIOR_DUST_NS_TYPE,
    TARGET_STATIONS,
    _click_comparison_report_tab,
    assess_city_daily_quality,
    assess_city_daily_with_station_hours,
    apply_city_daily_quality_corrections,
    apply_pollution_days,
    apply_prior_good_rates_from_dust,
    build_accumulation_rows_from_daily,
    build_jingdezhen_ganzhou_pm25_difference,
    crop_rendered_pngs,
    current_year_daily_periods,
    daily_download_directory,
    main as daily_main,
    new_run_directory,
    parse_args as parse_daily_args,
    parse_flagged_number,
    parse_hourly,
    parse_hourly_heatmap_number,
    parse_partial_hourly,
    replace_target_daily_with_reviewed,
    select_all_national_stations,
    select_target_stations,
    target_daily_is_complete,
    write_city_daily_quality_control,
    write_station_hourly_daily_quality_control,
)


# [BEGINNER-GUIDE] 类 DailyChartTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class DailyChartTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_prior_dust_report_uses_new_standard()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_prior_dust_report_uses_new_standard(self) -> None:
        self.assertEqual(PRIOR_DUST_NS_TYPE, "2")

    # [BEGINNER-GUIDE] 函数 test_daily_archive_uses_download_data_subfolder_and_migrates_old_name()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、mkdir()、write_bytes()、daily_download_directory()、assertEqual()、assertTrue()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_archive_uses_download_data_subfolder_and_migrates_old_name(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            run_dir = Path(temporary)
            legacy = run_dir / "原始下载"
            legacy.mkdir()
            (legacy / "历史下载.xls").write_bytes(b"xls")

            download_dir = daily_download_directory(run_dir)

            self.assertEqual(download_dir, run_dir / "下载数据")
            self.assertTrue((download_dir / "历史下载.xls").is_file())
            self.assertFalse(legacy.exists())

    # [BEGINNER-GUIDE] 函数 test_explicit_report_date_controls_archive_without_changing_data_date()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 parse_daily_args()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_explicit_report_date_controls_archive_without_changing_data_date(self) -> None:
        args = parse_daily_args(
            ["--date", "2026-08-09", "--report-date", "2026-08-10"]
        )
        self.assertEqual(args.date, date(2026, 8, 9))
        self.assertEqual(args.report_date, date(2026, 8, 10))

    # [BEGINNER-GUIDE] 函数 test_ledger_only_cli_is_explicit_and_rejects_online_options()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 parse_daily_args()、assertTrue()、assertRaises()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_ledger_only_cli_is_explicit_and_rejects_online_options(self) -> None:
        args = parse_daily_args(["--ledger-only", "--date", "2026-08-27"])
        self.assertTrue(args.ledger_only)
        with self.assertRaises(SystemExit):
            parse_daily_args(["--ledger-only", "--show-browser"])
        with self.assertRaises(SystemExit):
            parse_daily_args(["--ledger-only", "--sample"])
        with self.assertRaises(SystemExit):
            parse_daily_args(["--ledger-only", "--download-only"])

    # [BEGINNER-GUIDE] 函数 test_ledger_only_run_dispatches_before_all_online_paths()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 loads()、read_text()、TemporaryDirectory()、AssertionError()、assert_called_once()、assertEqual()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_ledger_only_run_dispatches_before_all_online_paths(self) -> None:
        sample = json.loads(
            (__import__("generate_daily_charts").SAMPLE_PAYLOAD).read_text(encoding="utf-8")
        )
        sample["daily"]["date"] = "2026-08-27"
        sample["data_mode"] = "ledger_only_offline"
        with tempfile.TemporaryDirectory() as temporary:
            output_root = Path(temporary) / "archive"
            forbidden = AssertionError("ledger-only must not enter online path")
            with (
                patch(
                    "generate_daily_charts.build_ledger_only_payload",
                    return_value=sample,
                ) as offline_builder,
                patch(
                    "generate_daily_charts.build_live_payload",
                    side_effect=forbidden,
                ),
                patch("generate_daily_charts.sync_playwright", side_effect=forbidden),
                patch("platform_access_lock.platform_access", side_effect=forbidden),
                patch("generate_daily_charts.run_builder"),
                patch("generate_daily_charts.crop_rendered_pngs"),
            ):
                result = __import__("generate_daily_charts").run(
                    parse_daily_args(
                        [
                            "--ledger-only",
                            "--date",
                            "2026-08-27",
                            "--report-date",
                            "2026-08-28",
                            "--output-root",
                            str(output_root),
                        ]
                    )
                )
            offline_builder.assert_called_once()
            manifest = json.loads(
                (result / "数据口径与文件清单.json").read_text(encoding="utf-8")
            )
            self.assertEqual(manifest["mode"], "ledger_only_offline")
            self.assertEqual(manifest["network_access"], "forbidden")

    # [BEGINNER-GUIDE] 函数 test_successful_generation_opens_actual_daily_run_directory()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、assert_called_once_with()、TemporaryDirectory()、resolve()、patch()、daily_main()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_successful_generation_opens_actual_daily_run_directory(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            run_dir = Path(temporary).resolve()
            with (
                patch("generate_daily_charts.run", return_value=run_dir),
                patch("generate_daily_charts.open_output_directory") as opener,
            ):
                result = daily_main(["--sample"])

        self.assertEqual(result, 0)
        opener.assert_called_once_with(run_dir)

    # [BEGINNER-GUIDE] 函数 test_daily_download_only_does_not_open_result_directory()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、assert_not_called()、TemporaryDirectory()、resolve()、patch()、daily_main()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_download_only_does_not_open_result_directory(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            run_dir = Path(temporary).resolve()
            with (
                patch("generate_daily_charts.run", return_value=run_dir),
                patch("generate_daily_charts.open_output_directory") as opener,
            ):
                result = daily_main(["--sample", "--download-only"])

        self.assertEqual(result, 0)
        opener.assert_not_called()

    # [BEGINNER-GUIDE] 函数 test_comparison_tab_waits_for_slow_iframe_without_reclicking()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 sync_playwright()、launch()、new_page()、set_content()、_click_comparison_report_tab()、assertEqual()、close()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_comparison_tab_waits_for_slow_iframe_without_reclicking(self) -> None:
        label = "区县浓度及同比变化情况表(PM2.5保留一位小数)"
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=True)
            page = browser.new_page()
            page.set_content(
                f"""
                <span id="comparison-tab">{label}</span>
                <iframe id="report-frame"></iframe>
                <script>
                window.comparisonClicks = 0;
                window.pendingLoad = null;
                document.querySelector('#comparison-tab').onclick = () => {{
                    window.comparisonClicks += 1;
                    clearTimeout(window.pendingLoad);
                    window.pendingLoad = setTimeout(() => {{
                        document.querySelector('#report-frame').srcdoc = `
                            <input id="sdtDate"><input id="edtDate">
                            <input id="sdtCompareDate"><input id="edtCompareDate">
                            <button id="btnSearch">查询</button>
                            <button id="btnExportExcel">导出 Excel</button>`;
                    }}, 5200);
                }};
                </script>
                """
            )

            scope = _click_comparison_report_tab(page, (label,))

            self.assertEqual(page.evaluate("window.comparisonClicks"), 1)
            self.assertEqual(scope.locator("#sdtCompareDate").count(), 1)
            self.assertEqual(scope.locator("#btnExportExcel").count(), 1)
            browser.close()

    # [BEGINNER-GUIDE] 函数 test_partial_hourly_builds_17h_pm25_and_o3_8h_proxy()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、assertTrue()、patch()、parse_partial_hourly()、append()、Path()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_partial_hourly_builds_17h_pm25_and_o3_8h_proxy(self) -> None:
        matrix = [["说明"], ["站点", "时间", "PM2.5", "O3"]]
        for station in TARGET_STATIONS:
            for hour in range(1, 18):
                matrix.append([
                    station,
                    f"2026-08-05 {hour:02d}:00",
                    10 + hour,
                    10 * hour,
                ])
        with patch("generate_daily_charts.read_xls_matrix", return_value=matrix):
            result = parse_partial_hourly(
                Path("unused.xls"), observation_date=date(2026, 8, 5)
            )
        self.assertEqual(result["actual_latest_hour"], 17)
        self.assertEqual(result["pm25_partial_mean"], 19.0)
        self.assertEqual(result["o3_partial_max_8h"], 135.0)
        self.assertEqual(result["o3_proxy_window_hours"], 8)
        self.assertTrue(result["o3_proxy_is_full_8h"])
        self.assertEqual(result["o3_max_8h_window"]["start"], "2026-08-05T10:00:00")

    # [BEGINNER-GUIDE] 函数 test_morning_partial_hourly_accepts_latest_complete_hours_before_8h()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、assertFalse()、assertIn()、patch()、parse_partial_hourly()、append()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_morning_partial_hourly_accepts_latest_complete_hours_before_8h(self) -> None:
        matrix = [["说明"], ["站点", "时间", "PM2.5", "O3"]]
        for station in TARGET_STATIONS:
            for hour in range(1, 7):
                matrix.append([
                    station,
                    f"2026-08-11 {hour:02d}:00",
                    10 + hour,
                    10 * hour,
                ])
        with patch("generate_daily_charts.read_xls_matrix", return_value=matrix):
            result = parse_partial_hourly(
                Path("unused.xls"),
                observation_date=date(2026, 8, 11),
                cutoff_hour=7,
                minimum_valid_hours=3,
                allow_short_o3_window=True,
            )
        self.assertEqual(result["actual_latest_hour"], 6)
        self.assertEqual(result["pm25_valid_hours"], 6)
        self.assertEqual(result["o3_proxy_window_hours"], 6)
        self.assertFalse(result["o3_proxy_is_full_8h"])
        self.assertEqual(result["o3_max_8h_window"]["start"], "2026-08-11T01:00:00")
        self.assertIn("连续6小时窗口", result["status"])

    # [BEGINNER-GUIDE] 函数 test_prediction_partial_hourly_rejects_flagged_values_and_audits_them()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、assertIsNone()、patch()、parse_partial_hourly()、append()、Path()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_prediction_partial_hourly_rejects_flagged_values_and_audits_them(self) -> None:
        matrix = [["说明"], ["站点", "时间", "PM2.5", "O3"]]
        for station_index, station in enumerate(TARGET_STATIONS):
            for hour in range(1, 9):
                pm25: object = 10 + hour
                o3: object = 20 + hour
                if station_index == 0 and hour == 3:
                    o3 = "23(H)"
                if station_index in (0, 1) and hour == 4:
                    pm25 = "14*"
                matrix.append([station, f"2026-08-12 {hour:02d}:00", pm25, o3])
        with patch("generate_daily_charts.read_xls_matrix", return_value=matrix):
            result = parse_partial_hourly(
                Path("unused.xls"), observation_date=date(2026, 8, 12),
                cutoff_hour=8, minimum_valid_hours=7,
            )
        hour3 = result["city_hourly"][2]
        hour4 = result["city_hourly"][3]
        self.assertEqual(hour3["O3_valid_stations"], 3)
        self.assertEqual(hour4["PM2.5_valid_stations"], 2)
        self.assertIsNone(hour4["PM2.5"])
        qc = result["quality_control"]
        self.assertEqual(qc["rejected_flagged_count"], 3)
        self.assertEqual(qc["rejected_flagged_values"][0]["raw_value"], "23(H)")
        self.assertEqual(qc["invalid_city_hours"][0]["time"], "2026-08-12T04:00:00")

    # [BEGINNER-GUIDE] 函数 test_prediction_stops_when_flagged_values_leave_too_few_valid_hours()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、assertTrue()、loads()、assertEqual()、append()、Path()、patch()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_prediction_stops_when_flagged_values_leave_too_few_valid_hours(self) -> None:
        matrix = [["说明"], ["站点", "时间", "PM2.5", "O3"]]
        for station_index, station in enumerate(TARGET_STATIONS):
            for hour in range(1, 9):
                pm25: object = 10 + hour
                if station_index in (0, 1) and hour in (2, 3):
                    pm25 = f"{10 + hour}(H)"
                matrix.append([station, f"2026-08-12 {hour:02d}:00", pm25, 20 + hour])
        with tempfile.TemporaryDirectory() as folder:
            audit = Path(folder) / "小时预测输入质控记录.json"
            with patch("generate_daily_charts.read_xls_matrix", return_value=matrix):
                with self.assertRaisesRegex(Exception, "有效城市小时值只有6个"):
                    parse_partial_hourly(
                        Path("unused.xls"), observation_date=date(2026, 8, 12),
                        cutoff_hour=8, minimum_valid_hours=8,
                        quality_control_path=audit,
                    )
            self.assertTrue(audit.is_file())
            payload = json.loads(audit.read_text(encoding="utf-8"))
            self.assertEqual(payload["rejected_flagged_count"], 4)
            self.assertEqual(len(payload["invalid_city_hours"]), 2)

    # [BEGINNER-GUIDE] 函数 test_days_one_through_nine_keep_whole_previous_month_raw()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 current_year_daily_periods()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_days_one_through_nine_keep_whole_previous_month_raw(self) -> None:
        reviewed_end, raw_start = current_year_daily_periods(date(2026, 8, 1))
        self.assertEqual(reviewed_end, date(2026, 6, 30))
        self.assertEqual(raw_start, date(2026, 7, 1))

        reviewed_end, raw_start = current_year_daily_periods(date(2026, 8, 8))
        self.assertEqual(reviewed_end, date(2026, 6, 30))
        self.assertEqual(raw_start, date(2026, 7, 1))

        reviewed_end, raw_start = current_year_daily_periods(date(2026, 8, 9))
        self.assertEqual(reviewed_end, date(2026, 6, 30))
        self.assertEqual(raw_start, date(2026, 7, 1))

    # [BEGINNER-GUIDE] 函数 test_tenth_day_switches_previous_month_to_reviewed()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 current_year_daily_periods()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_tenth_day_switches_previous_month_to_reviewed(self) -> None:
        reviewed_end, raw_start = current_year_daily_periods(date(2026, 8, 10))
        self.assertEqual(reviewed_end, date(2026, 7, 31))
        self.assertEqual(raw_start, date(2026, 8, 1))

    # [BEGINNER-GUIDE] 函数 test_report_day_ten_switches_review_for_previous_day_data()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 current_year_daily_periods()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_report_day_ten_switches_review_for_previous_day_data(self) -> None:
        reviewed_end, raw_start = current_year_daily_periods(
            date(2026, 9, 9), policy_date=date(2026, 9, 10)
        )
        self.assertEqual(reviewed_end, date(2026, 8, 31))
        self.assertEqual(raw_start, date(2026, 9, 1))

    # [BEGINNER-GUIDE] 函数 test_january_has_only_current_year_raw_segment()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 current_year_daily_periods()、assertIsNone()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_january_has_only_current_year_raw_segment(self) -> None:
        reviewed_end, raw_start = current_year_daily_periods(date(2026, 1, 5))
        self.assertIsNone(reviewed_end)
        self.assertEqual(raw_start, date(2026, 1, 1))

    # [BEGINNER-GUIDE] 函数 test_flagged_numbers_keep_value()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、assertIsNone()、parse_flagged_number()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_flagged_numbers_keep_value(self) -> None:
        self.assertEqual(parse_flagged_number("24(H)"), 24.0)
        self.assertEqual(parse_flagged_number("0.7(B)"), 0.7)
        self.assertIsNone(parse_flagged_number("—"))

    # [BEGINNER-GUIDE] 函数 test_hourly_heatmap_number_rejects_all_flagged_text()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、parse_hourly_heatmap_number()、subTest()、assertIsNone()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_hourly_heatmap_number_rejects_all_flagged_text(self) -> None:
        self.assertEqual(parse_hourly_heatmap_number(24), 24.0)
        self.assertEqual(parse_hourly_heatmap_number("0.7"), 0.7)
        for value in (
            "24(H)",
            "0.7(B)",
            "5(M)",
            "526(PF)",
            "18.6(TSL)",
            "5(PM)",
            "—",
        ):
            with self.subTest(value=value):
                self.assertIsNone(parse_hourly_heatmap_number(value))

    # [BEGINNER-GUIDE] 函数 test_city_daily_quality_control_flags_ganzhou_like_spike()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、values()、assess_city_daily_quality()、assertEqual()、assertFalse()、fromordinal()、__import__()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_city_daily_quality_control_flags_ganzhou_like_spike(self) -> None:
        target = date(2026, 8, 26)
        daily = {}
        for city in __import__("generate_daily_charts").CITY_NAMES.values():
            daily[city] = {}
            for offset in range(14, 0, -1):
                day = target.fromordinal(target.toordinal() - offset)
                daily[city][day] = {"pm25": 9.0, "o3": 80.0, "aqi": 40.0}
            daily[city][target] = {"pm25": 10.0, "o3": 82.0, "aqi": 41.0}
        daily["赣州市"][target]["pm25"] = 25.0

        report = assess_city_daily_quality(daily, target_date=target)

        self.assertEqual(report["status"], "blocked")
        self.assertEqual(report["alert_count"], 1)
        alert = report["alerts"][0]
        self.assertEqual(alert["city"], "赣州市")
        self.assertEqual(alert["pollutant"], "PM2.5")
        self.assertEqual(alert["history_median"], 9.0)
        self.assertFalse(report["policy"]["automatic_exclusion"])

    # [BEGINNER-GUIDE] 函数 test_city_daily_quality_control_does_not_flag_normal_variation()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assess_city_daily_quality()、assertEqual()、fromordinal()、toordinal()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_city_daily_quality_control_does_not_flag_normal_variation(self) -> None:
        target = date(2026, 8, 26)
        daily = {"赣州市": {}}
        for offset, value in enumerate((7, 8, 9, 10, 11, 8, 9), start=1):
            day = target.fromordinal(target.toordinal() - offset)
            daily["赣州市"][day] = {"pm25": value, "o3": 80.0, "aqi": 40.0}
        daily["赣州市"][target] = {"pm25": 18.0, "o3": 90.0, "aqi": 45.0}

        report = assess_city_daily_quality(daily, target_date=target)

        self.assertEqual(report["status"], "passed")
        self.assertEqual(report["alert_count"], 0)

    # [BEGINNER-GUIDE] 函数 test_city_daily_quality_control_writes_auditable_files()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、write_city_daily_quality_control()、assertTrue()、assertIn()、Path()、is_file()、read_text()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_city_daily_quality_control_writes_auditable_files(self) -> None:
        report = {
            "target_date": "2026-08-26",
            "alerts": [],
            "alert_count": 0,
            "status": "passed",
        }
        with tempfile.TemporaryDirectory() as folder:
            json_path, text_path = write_city_daily_quality_control(
                Path(folder), report
            )
            self.assertTrue(json_path.is_file())
            self.assertTrue(text_path.is_file())
            self.assertIn("状态：通过", text_path.read_text(encoding="utf-8-sig"))

    # [BEGINNER-GUIDE] 函数 test_verified_city_daily_correction_updates_pm25_and_aqi()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertEqual()、TemporaryDirectory()、write_text()、apply_city_daily_quality_corrections()、Path()、dumps()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_verified_city_daily_correction_updates_pm25_and_aqi(self) -> None:
        target = date(2026, 8, 26)
        daily = {
            "赣州市": {
                target: {"pm25": 25.0, "o3": 68.0, "aqi": 36.0}
            }
        }
        correction = {
            "corrections": [
                {
                    "date": target.isoformat(),
                    "city": "赣州市",
                    "pollutant": "pm25",
                    "original_value": 25,
                    "corrected_value": 7,
                    "reason": "verified hourly outlier",
                },
                {
                    "date": target.isoformat(),
                    "city": "赣州市",
                    "pollutant": "aqi",
                    "original_value": 36,
                    "corrected_value": 34,
                    "reason": "recalculated AQI",
                },
            ]
        }
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "corrections.json"
            path.write_text(json.dumps(correction), encoding="utf-8")
            applied = apply_city_daily_quality_corrections(
                daily, target_date=target, corrections_path=path
            )

        self.assertEqual(daily["赣州市"][target]["pm25"], 7.0)
        self.assertEqual(daily["赣州市"][target]["aqi"], 34.0)
        self.assertEqual([item["status"] for item in applied], ["applied", "applied"])

    # [BEGINNER-GUIDE] 函数 test_verified_historical_correction_flows_into_later_target()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertEqual()、TemporaryDirectory()、write_text()、apply_city_daily_quality_corrections()、Path()、dumps()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_verified_historical_correction_flows_into_later_target(self) -> None:
        target = date(2026, 8, 27)
        correction_day = date(2026, 8, 26)
        daily = {
            "赣州市": {
                correction_day: {"pm25": 25.0, "o3": 68.0, "aqi": 36.0},
                target: {"pm25": 14.0, "o3": 86.0, "aqi": 43.0},
            }
        }
        correction = {
            "corrections": [
                {
                    "date": correction_day.isoformat(),
                    "city": "赣州市",
                    "pollutant": "pm25",
                    "original_value": 25,
                    "corrected_value": 7,
                    "reason": "business confirmed historical correction",
                }
            ]
        }
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "corrections.json"
            path.write_text(json.dumps(correction), encoding="utf-8")
            applied = apply_city_daily_quality_corrections(
                daily, target_date=target, corrections_path=path
            )

        self.assertEqual(daily["赣州市"][correction_day]["pm25"], 7.0)
        self.assertEqual(daily["赣州市"][target]["pm25"], 14.0)
        self.assertEqual(applied[0]["status"], "applied")

    # [BEGINNER-GUIDE] 函数 test_verified_correction_can_override_later_reviewed_revision()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertEqual()、TemporaryDirectory()、write_text()、apply_city_daily_quality_corrections()、Path()、dumps()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_verified_correction_can_override_later_reviewed_revision(self) -> None:
        target = date(2026, 8, 27)
        correction_day = date(2026, 8, 26)
        daily = {
            "赣州市": {
                correction_day: {"pm25": 10.0, "o3": 68.0, "aqi": 36.0},
                target: {"pm25": 14.0, "o3": 86.0, "aqi": 43.0},
            }
        }
        correction = {
            "corrections": [
                {
                    "date": correction_day.isoformat(),
                    "city": "赣州市",
                    "pollutant": "pm25",
                    "original_value": 25,
                    "accepted_original_values": [25, 10],
                    "corrected_value": 7,
                    "reason": "business confirmed correction",
                }
            ]
        }
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "corrections.json"
            path.write_text(json.dumps(correction), encoding="utf-8")
            applied = apply_city_daily_quality_corrections(
                daily, target_date=target, corrections_path=path
            )
        self.assertEqual(daily["赣州市"][correction_day]["pm25"], 7.0)
        self.assertEqual(applied[0]["status"], "applied_over_reviewed_revision")

    # [BEGINNER-GUIDE] 函数 test_parse_hourly_blanks_flagged_values_in_heatmap_payload()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 next()、assertIsNone()、assertEqual()、patch()、parse_hourly()、append()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_parse_hourly_blanks_flagged_values_in_heatmap_payload(self) -> None:
        matrix = [["说明"], ["站点", "时间", "PM2.5", "PM10", "SO2", "NO2", "CO", "O3"]]
        for station in TARGET_STATIONS:
            for offset in range(31):
                hour = 1 + offset
                day = 11 if hour < 24 else 12
                display_hour = hour if hour < 24 else hour - 24
                values: list[object] = [10, 20, 3, 4, 0.6, 30]
                if station == "部陶研所" and offset == 11:
                    values[2] = "526(H)"
                if station == "部陶研所" and offset == 13:
                    values[4] = "18.6(TSL)"
                matrix.append(
                    [
                        station,
                        f"2026-08-{day:02d} {display_hour:02d}:00",
                        *values,
                    ]
                )

        with patch("generate_daily_charts.read_xls_matrix", return_value=matrix):
            result = parse_hourly(
                Path("unused.xls"),
                start_date=date(2026, 8, 11),
                end_date=date(2026, 8, 12),
            )

        pollutants = result["pollutants"]
        so2 = next(item for item in pollutants["SO2"] if item["station"] == "部陶研所")
        co = next(item for item in pollutants["CO"] if item["station"] == "部陶研所")
        self.assertIsNone(so2["values"][11])
        self.assertIsNone(co["values"][13])
        self.assertEqual(so2["values"][10], 3.0)
        self.assertEqual(co["values"][12], 0.6)

    # [BEGINNER-GUIDE] 函数 test_target_station_order_is_fixed()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 select_target_stations()、assertEqual()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_target_station_order_is_fixed(self) -> None:
        stations = [
            {"code": "1155A", "name": "兽医站"},
            {"code": "1336A", "name": "青少年活动中心"},
            {"code": "1157A", "name": "老干部活动中心"},
            {"code": "1158A", "name": "部陶研所"},
        ]
        codes, names = select_target_stations(stations)
        self.assertEqual(names, list(TARGET_STATIONS))
        self.assertEqual(codes, ["1158A", "1157A", "1336A", "1155A"])

    # [BEGINNER-GUIDE] 函数 test_all_station_selector_rejects_duplicate_names()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertRaisesRegex()、select_all_national_stations()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_all_station_selector_rejects_duplicate_names(self) -> None:
        stations = [
            {"code": f"{1000 + index:04d}A", "name": f"站点{index}"}
            for index in range(49)
        ]
        stations[-1]["name"] = stations[0]["name"]
        with self.assertRaisesRegex(Exception, "重复站名"):
            select_all_national_stations(stations)

    # [BEGINNER-GUIDE] 函数 test_station_hourly_qc_reproduces_ganzhou_spike_and_does_not_auto_delete()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、next()、assertEqual()、assertAlmostEqual()、assertFalse()、assertTrue()、patch()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_station_hourly_qc_reproduces_ganzhou_spike_and_does_not_auto_delete(self) -> None:
        target = date(2026, 8, 26)
        stations = ["赣县区卫计委", "地委", "气象台", "市图书馆", "华坚鞋城"]
        ordinary = {
            "赣县区卫计委": 6,
            "地委": 7,
            "气象台": 8,
            "市图书馆": 5,
            "华坚鞋城": 10,
        }
        matrix = [["说明"], ["城市", "区域", "站点", "时间", "PM2.5"]]
        for hour in [*range(1, 24), 0]:
            observation_date = target if hour else target + timedelta(days=1)
            for station in stations:
                value = ordinary[station]
                if station == "市图书馆" and hour == 19:
                    value = 1680
                if station == "市图书馆" and hour == 20:
                    value = 348
                matrix.append(
                    [
                        "赣州市",
                        "测试区",
                        station,
                        f"{observation_date} {hour:02d}:00",
                        value,
                    ]
                )
        daily = {
            "赣州市": {
                target: {"pm25": 25.0, "o3": 68.0, "aqi": 36.0}
            }
        }
        with patch("generate_daily_charts.read_xls_matrix", return_value=matrix):
            report = assess_city_daily_with_station_hours(
                daily,
                Path("unused.xls"),
                target_date=target,
                expected_station_names=stations,
            )

        ganzhou = next(item for item in report["city_checks"] if item["city"] == "赣州市")
        self.assertEqual(report["suspicious_numeric_hour_count"], 2)
        self.assertEqual(
            [item["value"] for item in report["suspicious_numeric_hours"]],
            [1680.0, 348.0],
        )
        self.assertAlmostEqual(ganzhou["recomputed_from_all_numeric_hours"], 24.0167, places=4)
        self.assertAlmostEqual(
            ganzhou["diagnostic_mean_after_suspect_exclusion"], 7.2, places=4
        )
        self.assertEqual(ganzhou["direct_city_daily_pm25"], 25.0)
        self.assertEqual(daily["赣州市"][target]["pm25"], 25.0)
        self.assertFalse(report["policy"]["automatic_exclusion"])
        self.assertEqual(report["status"], "review_required_but_output_allowed")
        self.assertFalse(report["blocks_output"])
        self.assertTrue(
            all("不影响出图" in item["decision"] for item in report["suspicious_numeric_hours"])
        )

    # [BEGINNER-GUIDE] 函数 test_complete_reviewed_target_replaces_all_output_values()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertTrue()、replace_target_daily_with_reviewed()、target_daily_is_complete()、all()、values()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_complete_reviewed_target_replaces_all_output_values(self) -> None:
        from generate_daily_charts import CITY_NAMES

        target = date(2026, 8, 26)
        raw = {
            city: {target: {"pm25": 25.0, "o3": 68.0, "aqi": 36.0}}
            for city in CITY_NAMES.values()
        }
        reviewed = {
            city: {target: {"pm25": 10.0, "o3": 66.0, "aqi": 34.0}}
            for city in CITY_NAMES.values()
        }
        self.assertTrue(target_daily_is_complete(reviewed, target_date=target))
        replace_target_daily_with_reviewed(raw, reviewed, target_date=target)
        self.assertTrue(
            all(raw[city][target]["pm25"] == 10.0 for city in CITY_NAMES.values())
        )

    # [BEGINNER-GUIDE] 函数 test_station_hourly_qc_passes_consistent_all_city_data()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertEqual()、assertFalse()、assertTrue()、values()、patch()、assess_city_daily_with_station_hours()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_station_hourly_qc_passes_consistent_all_city_data(self) -> None:
        from generate_daily_charts import CITY_NAMES

        target = date(2026, 8, 25)
        stations: list[str] = []
        daily = {}
        matrix = [["说明"], ["城市", "站点", "时间", "PM2.5"]]
        for city_index, city in enumerate(CITY_NAMES.values()):
            city_value = float(10 + city_index)
            daily[city] = {
                target: {"pm25": city_value, "o3": 70.0, "aqi": 40.0}
            }
            for station_index in range(3):
                station = f"{city}测试站{station_index + 1}"
                stations.append(station)
                for hour in [*range(1, 24), 0]:
                    observation_date = target if hour else target + timedelta(days=1)
                    matrix.append(
                        [
                            city,
                            station,
                            f"{observation_date} {hour:02d}:00",
                            city_value,
                        ]
                    )
        with patch("generate_daily_charts.read_xls_matrix", return_value=matrix):
            report = assess_city_daily_with_station_hours(
                daily,
                Path("unused.xls"),
                target_date=target,
                expected_station_names=stations,
            )

        self.assertEqual(report["status"], "passed")
        self.assertFalse(report["blocks_output"])
        self.assertEqual(report["alert_count"], 0)
        self.assertEqual(
            report["policy"]["window_start"], "2026-08-25T01:00:00"
        )
        self.assertEqual(
            report["policy"]["window_end"], "2026-08-26T00:00:00"
        )
        self.assertTrue(
            all(item["credibility"] == "可信" for item in report["city_checks"])
        )

    # [BEGINNER-GUIDE] 函数 test_station_hourly_qc_writes_auditable_files()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、write_station_hourly_daily_quality_control()、assertTrue()、read_text()、assertIn()、Path()、is_file()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_station_hourly_qc_writes_auditable_files(self) -> None:
        report = {
            "target_date": "2026-08-26",
            "status": "resolved_by_reviewed",
            "suspicious_numeric_hour_count": 2,
            "rejected_flagged_count": 0,
            "reviewed_target_available": True,
            "city_checks": [],
            "suspicious_numeric_hours": [],
            "alerts": [],
        }
        with tempfile.TemporaryDirectory() as folder:
            json_path, text_path = write_station_hourly_daily_quality_control(
                Path(folder), report
            )
            self.assertTrue(json_path.is_file())
            self.assertTrue(text_path.is_file())
            text = text_path.read_text(encoding="utf-8-sig")
            self.assertIn("已改用完整审核值", text)
            self.assertIn("质控仅供复核，不影响出图", text)

    # [BEGINNER-GUIDE] 函数 test_daily_rows_keep_aqi_as_supplementary_material()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、build_daily_rows()、assertEqual()、values()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_rows_keep_aqi_as_supplementary_material(self) -> None:
        from generate_daily_charts import CITY_NAMES, build_daily_rows

        target = date(2026, 8, 16)
        daily = {
            city: {target: {"pm25": 10.0, "o3": 88.0, "aqi": 47.0}}
            for city in CITY_NAMES.values()
        }
        rows = build_daily_rows(daily, target_date=target)
        self.assertEqual(rows[0]["aqi"], 47.0)

    # [BEGINNER-GUIDE] 函数 test_province_pollution_days_sum_city_days()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 apply_pollution_days()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_province_pollution_days_sum_city_days(self) -> None:
        rows = [{"city": "景德镇市"}, {"city": "赣州市"}, {"city": "江西省"}]
        daily = {
            "景德镇市": {
                date(2026, 1, 1): {"aqi": 101.0},
                date(2026, 1, 2): {"aqi": 80.0},
            },
            "赣州市": {
                date(2026, 1, 1): {"aqi": 130.0},
                date(2026, 1, 2): {"aqi": 110.0},
            },
        }
        apply_pollution_days(
            rows,
            daily,
            start_date=date(2026, 1, 1),
            end_date=date(2026, 1, 2),
        )
        self.assertEqual(rows[0]["pollution_days"], 1)
        self.assertEqual(rows[1]["pollution_days"], 2)
        self.assertEqual(rows[2]["pollution_days"], 3)

    # [BEGINNER-GUIDE] 函数 test_prior_good_rate_uses_new_standard_dust_report()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 apply_prior_good_rates_from_dust()、assertEqual()、append()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_prior_good_rate_uses_new_standard_dust_report(self) -> None:
        rows = [
            {"city": "景德镇市", "good_prior": 0.0},
            {"city": "江西省", "good_prior": 0.0},
        ]
        new_standard_rows = [
            {"city": "景德镇市", "good_current": 98.5},
            {"city": "江西省", "good_current": 95.8},
        ]
        # 单元测试仅使用两行，因此把函数期望的全省集合临时扩展为完整映射。
        from generate_daily_charts import ALL_AREAS

        for city in sorted(ALL_AREAS - {"景德镇市", "江西省"}):
            rows.append({"city": city, "good_prior": 0.0})
            new_standard_rows.append({"city": city, "good_current": 90.0})
        apply_prior_good_rates_from_dust(rows, new_standard_rows)
        by_city = {str(row["city"]): row for row in rows}
        self.assertEqual(by_city["景德镇市"]["good_prior"], 98.5)
        self.assertEqual(by_city["江西省"]["good_prior"], 95.8)

    # [BEGINNER-GUIDE] 函数 test_current_accumulation_uses_merged_daily_data()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 append()、build_accumulation_rows_from_daily()、next()、assertEqual()、values()、iter()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_current_accumulation_uses_merged_daily_data(self) -> None:
        from generate_daily_charts import CITY_NAMES

        daily = {}
        prior = []
        for index, city in enumerate(CITY_NAMES.values()):
            daily[city] = {
                date(2026, 7, 1): {"pm25": 10.0 + index, "aqi": 50.0},
                date(2026, 7, 2): {"pm25": 11.0 + index, "aqi": 101.0},
            }
            prior.append(
                {
                    "city": city,
                    "pm25_current": 20.0 + index,
                    "good_current": 90.0 + index / 10,
                }
            )
        prior.append(
            {"city": "江西省", "pm25_current": 99.0, "good_current": 99.0}
        )

        rows = build_accumulation_rows_from_daily(
            daily,
            prior,
            start_date=date(2026, 7, 1),
            end_date=date(2026, 7, 2),
        )
        by_city = {str(row["city"]): row for row in rows}
        first_city = next(iter(CITY_NAMES.values()))
        self.assertEqual(by_city[first_city]["pm25_current"], 10.5)
        self.assertEqual(by_city[first_city]["good_current"], 50.0)
        self.assertEqual(by_city[first_city]["pollution_days"], 1)
        self.assertEqual(by_city[first_city]["pm25_prior"], 20.0)
        # 省级行按原模板对11市结果求平均，而不是直接采用报表中的99。
        self.assertEqual(by_city["江西省"]["pm25_current"], 15.5)
        self.assertEqual(by_city["江西省"]["pm25_prior"], 25.0)
        self.assertEqual(by_city["江西省"]["pollution_days"], 11)

    # [BEGINNER-GUIDE] 函数 test_current_pm25_uses_template_round_half_even()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 values()、build_accumulation_rows_from_daily()、next()、assertEqual()、append()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_current_pm25_uses_template_round_half_even(self) -> None:
        from generate_daily_charts import CITY_NAMES

        daily = {}
        prior = []
        for city in CITY_NAMES.values():
            daily[city] = {
                date(2026, 7, 1): {"pm25": 9.2, "aqi": 50.0},
                date(2026, 7, 2): {"pm25": 9.3, "aqi": 50.0},
            }
            prior.append(
                {"city": city, "pm25_current": 13.9, "good_current": 98.0}
            )
        rows = build_accumulation_rows_from_daily(
            daily,
            prior,
            start_date=date(2026, 7, 1),
            end_date=date(2026, 7, 2),
        )
        city_row = next(row for row in rows if row["city"] != "江西省")
        self.assertEqual(city_row["pm25_current"], 9.2)
        self.assertEqual(city_row["pm25_growth"], -33.8)

    # [BEGINNER-GUIDE] 函数 test_jingdezhen_ganzhou_difference_uses_cumulative_daily_totals()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 build_jingdezhen_ganzhou_pm25_difference()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_jingdezhen_ganzhou_difference_uses_cumulative_daily_totals(self) -> None:
        daily = {
            "景德镇市": {
                date(2026, 1, 1): {"pm25": 20.0},
                date(2026, 1, 2): {"pm25": 30.0},
            },
            "赣州市": {
                date(2026, 1, 1): {"pm25": 18.0},
                date(2026, 1, 2): {"pm25": 25.0},
            },
        }
        result = build_jingdezhen_ganzhou_pm25_difference(
            daily,
            start_date=date(2026, 1, 1),
            end_date=date(2026, 1, 2),
        )
        self.assertEqual(result["jingdezhen_total"], 50)
        self.assertEqual(result["ganzhou_total"], 43)
        self.assertEqual(result["difference"], 7)

    # [BEGINNER-GUIDE] 函数 test_repeated_run_never_overwrites()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、new_run_directory()、assertNotEqual()、assertTrue()、date()、is_dir()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_repeated_run_never_overwrites(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            first = new_run_directory(root, date(2026, 7, 23))
            second = new_run_directory(root, date(2026, 7, 23))
            self.assertNotEqual(first, second)
            self.assertTrue(first.is_dir())
            self.assertTrue(second.is_dir())

    # [BEGINNER-GUIDE] 函数 test_rendered_png_headers_are_cropped()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、date()、items()、crop_rendered_pngs()、new()、save()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_rendered_png_headers_are_cropped(self) -> None:
        from PIL import Image, ImageDraw

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            target = date(2026, 7, 23)
            names_and_sizes = {
                f"年累计_{target}.png": (200, 100),
                f"月累计_{target}.png": (200, 100),
                f"小时热力图_{target}.png": (200, 100),
                f"PM2.5全省排名_{target}.png": (200, 100),
                f"O3全省排名_{target}.png": (200, 100),
            }
            for name, size in names_and_sizes.items():
                image = Image.new("RGB", size, "white")
                if "全省排名" in name:
                    ImageDraw.Draw(image).rectangle((70, 30, 150, 80), fill="black")
                image.save(root / name)
            crop_rendered_pngs(root, target)
            with Image.open(root / f"年累计_{target}.png") as image:
                self.assertEqual(image.size, (144, 66))
            with Image.open(root / f"小时热力图_{target}.png") as image:
                self.assertEqual(image.size, (154, 75))
            with Image.open(root / f"O3全省排名_{target}.png") as image:
                self.assertEqual(image.size, (105, 71))
            with Image.open(root / f"PM2.5全省排名_{target}.png") as image:
                self.assertEqual(image.size, (105, 71))

    # [BEGINNER-GUIDE] 函数 test_native_ranking_labels_are_large_compact_single_columns()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()、assertNotIn()、assertEqual()、count()、resolve()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_native_ranking_labels_are_large_compact_single_columns(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "chart_runtime"
            / "update_excel_native.ps1"
        ).read_text(encoding="utf-8")
        self.assertIn("$categoryAxis.TickLabels.Orientation = $xlVertical", script)
        self.assertNotIn("$categoryAxis.TickLabels.AutoScaleFont = $false", script)
        self.assertIn("$categoryAxis.TickLabels.Font.Size = 14", script)
        self.assertNotIn(".ToCharArray() -join [Environment]::NewLine", script)
        self.assertIn("$actualCityCompact", script)
        self.assertIn("$plotArea.InsideHeight - 12.0", script)
        self.assertNotIn("$plotArea.InsideHeight - 18.0", script)
        self.assertEqual(script.count('-Address "O1:AD27"'), 2)
        self.assertIn('if ($Pollutant -eq "O3")', script)
        self.assertIn('Set-CellPollutantSubscript $displayTitle "$dateText$titleSuffix" $Pollutant', script)
        self.assertIn("$duplicatePm25Title.ClearContents()", script)
        self.assertIn("PM2.5使用O2:AB2，O3使用O4:AB4", script)
        self.assertIn("Set-CellPollutantSubscript $pollutantLabel $Pollutant $Pollutant", script)
        self.assertIn("Set-AxisPollutantSubscript $chart $Pollutant", script)
        self.assertIn("$Cell.Characters($position + 2, 1)", script)
        self.assertIn("$chart.HasTitle = $false", script)

    # [BEGINNER-GUIDE] 函数 test_renderers_never_reapply_city_daily_audit_records()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertNotIn()、assertIn()、resolve()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_renderers_never_reapply_city_daily_audit_records(self) -> None:
        runtime = Path(__file__).resolve().parents[1] / "chart_runtime"
        native = (runtime / "update_excel_native.ps1").read_text(encoding="utf-8")
        default = (runtime / "update_original_template.mjs").read_text(
            encoding="utf-8"
        )

        for audit_field in (
            "city_daily_corrections",
            "city_daily_excel_overrides",
        ):
            self.assertNotIn(f"$Payload.{audit_field}", native)
            self.assertNotIn(audit_field, default)

        self.assertNotIn("Write-RankingResultSafe", native)
        self.assertNotIn("VLOOKUP(B$excelRow", native)
        self.assertIn(
            'Write-RankingResult $pm25Sheet $payload "PM2.5" 3 16 24',
            native,
        )
        self.assertIn(
            'Write-RankingResult $o3Sheet $payload "O3" 5 18 24',
            native,
        )
        self.assertIn(
            "ranking publish area validated against the final payload",
            native,
        )


if __name__ == "__main__":
    unittest.main()
