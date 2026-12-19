from __future__ import annotations

import ast
import inspect
import json
import tempfile
import unittest
from contextlib import nullcontext
from dataclasses import fields
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from playwright.sync_api import sync_playwright

import jingdezhen_air.workflows.daily_charts as daily_charts_module
from jingdezhen_air.workflows.daily_charts import (
    PRIOR_DUST_NS_TYPE,
    DailyMaterials,
    _DailyDates,
    _ReportQueryValues,
    _calculate_daily_dates,
    _decimal_to_number,
    _find_dust_column,
    _spike_exceeds,
    TARGET_STATIONS,
    _click_comparison_report_tab,
    _fill_query_fields,
    _save_exported_report,
    _submit_report_query,
    _validate_exported_file,
    _verify_query_fields,
    assess_city_daily_quality,
    assess_city_daily_with_station_hours,
    apply_city_daily_quality_corrections,
    build_accumulation_rows_from_daily,
    build_jingdezhen_ganzhou_pm25_difference,
    crop_rendered_pngs,
    current_year_daily_periods,
    daily_download_directory,
    download_text_report,
    main as daily_main,
    new_run_directory,
    parse_args as parse_daily_args,
    parse_flagged_number,
    parse_hourly,
    parse_hourly_heatmap_number,
    parse_partial_hourly_for_forecast,
    select_all_national_stations,
    select_target_stations,
    write_city_daily_quality_control,
    write_station_hourly_daily_quality_control,
)


REMOVED_MANIFEST_NAME = "数据口径" "与文件清单.json"


class DailyChartTests(unittest.TestCase):
    # 验证上年沙尘表采用新标准。
    def test_prior_dust_report_uses_new_standard(self) -> None:
        self.assertEqual(PRIOR_DUST_NS_TYPE, "2")

    # 验证归档使用下载数据子目录且兼容旧名。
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

    # 验证汇报日控制归档而不改变统计日期。
    def test_explicit_report_date_controls_archive_without_changing_data_date(self) -> None:
        args = parse_daily_args(
            ["--date", "2026-08-09", "--report-date", "2026-08-10"]
        )
        self.assertEqual(args.date, date(2026, 8, 9))
        self.assertEqual(args.report_date, date(2026, 8, 10))

    # 验证纯台账参数拒绝在线选项。
    def test_ledger_only_cli_is_explicit_and_rejects_online_options(self) -> None:
        args = parse_daily_args(["--ledger-only", "--date", "2026-08-27"])
        self.assertTrue(args.ledger_only)
        with self.assertRaises(SystemExit):
            parse_daily_args(["--ledger-only", "--show-browser"])
        with self.assertRaises(SystemExit):
            parse_daily_args(["--ledger-only", "--sample"])
        with self.assertRaises(SystemExit):
            parse_daily_args(["--ledger-only", "--download-only"])

    # 验证纯台账模式优先于在线流程分派，且不再写出已删除的旧版口径清单文件。
    def test_ledger_only_run_dispatches_before_all_online_paths(self) -> None:
        materials = DailyMaterials(
            city_daily_data={"景德镇市": {date(2026, 8, 27): {"pm25": 28.0}}},
            four_station_hourly_data={"stations": []},
            prior_year_dust_path=Path("prior-year.xls"),
            prior_month_dust_path=Path("prior-month.xls"),
            prior_year_dust_rows=[{"city": "景德镇市", "pm25_current": 22.0, "pm25_prior": 21.5,
                                   "good_current": 96.8, "good_prior": 95.8, "pollution_days": 0}],
            prior_month_dust_rows=[{"city": "江西省", "pm25_current": 24.6, "pm25_prior": 23.9,
                                    "good_current": 96.8, "good_prior": 93.5, "pollution_days": 0}],
            station_hourly_qc_data={"blocks_output": False},
            excel_manual_import_data={"status": "imported", "overrides": []},
            source_file_paths_dict={"raw": None},
            local_reuse_audit_dict={},
            data_mode="ledger_only_offline",
        )
        payload = {
            "data_mode": "ledger_only_offline",
            "daily": {"date": "2026-08-27", "rows": []},
        }
        with tempfile.TemporaryDirectory() as temporary:
            output_root = Path(temporary) / "archive"
            forbidden = AssertionError("ledger-only must not enter online path")
            with (
                patch("jingdezhen_air.workflows.daily_charts.load_daily_materials", return_value=materials) as offline_loader,
                patch("jingdezhen_air.workflows.daily_charts.prepare_daily_materials", side_effect=forbidden),
                patch(
                    "jingdezhen_air.workflows.daily_charts._assemble_daily_payload",
                    return_value=payload,
                ) as assemble,
                patch("jingdezhen_air.workflows.daily_charts.sync_playwright", side_effect=forbidden),
                patch("jingdezhen_air.portal.access_lock.platform_access", side_effect=forbidden),
                patch("jingdezhen_air.workflows.daily_charts.run_daily_chart_builder"),
                patch("jingdezhen_air.workflows.daily_charts.crop_rendered_pngs"),
            ):
                result = daily_charts_module.run(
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
            offline_loader.assert_called_once()
            assemble.assert_called_once()
            self.assertFalse((result / REMOVED_MANIFEST_NAME).exists())
            saved = json.loads((result / "出图数据.json").read_text(encoding="utf-8"))
            self.assertEqual(saved["data_mode"], "ledger_only_offline")

    # 验证成功后打开本次实际运行目录。
    def test_successful_generation_opens_actual_daily_run_directory(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            run_dir = Path(temporary).resolve()
            with (
                patch("jingdezhen_air.workflows.daily_charts.run", return_value=run_dir),
                patch("jingdezhen_air.workflows.daily_charts.open_output_directory") as opener,
            ):
                result = daily_main(["--sample"])

        self.assertEqual(result, 0)
        opener.assert_called_once_with(run_dir)

    # 验证仅下载不打开结果目录。
    def test_daily_download_only_does_not_open_result_directory(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            run_dir = Path(temporary).resolve()
            with (
                patch("jingdezhen_air.workflows.daily_charts.run", return_value=run_dir),
                patch("jingdezhen_air.workflows.daily_charts.open_output_directory") as opener,
            ):
                result = daily_main(["--sample", "--download-only"])

        self.assertEqual(result, 0)
        opener.assert_not_called()

    # 验证慢加载的内嵌页不会触发重复点击。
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

    # 验证按截至 17 时的资料计算 PM2.5 和臭氧八小时代理值。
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
        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
            result = parse_partial_hourly_for_forecast(
                Path("unused.xls"), observation_date=date(2026, 8, 5)
            )
        self.assertEqual(result["actual_latest_hour"], 17)
        self.assertEqual(result["pm25_partial_mean"], 19.0)
        self.assertEqual(result["o3_partial_max_8h"], 135.0)
        self.assertEqual(result["o3_proxy_window_hours"], 8)
        self.assertTrue(result["o3_proxy_is_full_8h"])
        self.assertEqual(result["o3_max_8h_window"]["start"], "2026-08-05T10:00:00")

    # 验证晨间接受八点前最近的完整时段。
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
        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
            result = parse_partial_hourly_for_forecast(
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

    # 验证带标记值被剔除并留有记录。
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
        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
            result = parse_partial_hourly_for_forecast(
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

    # 验证剔除后有效小时不足时终止预测。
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
            with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
                with self.assertRaisesRegex(Exception, "有效城市小时值只有6个"):
                    parse_partial_hourly_for_forecast(
                        Path("unused.xls"), observation_date=date(2026, 8, 12),
                        cutoff_hour=8, minimum_valid_hours=8,
                        quality_control_path=audit,
                    )
            self.assertTrue(audit.is_file())
            payload = json.loads(audit.read_text(encoding="utf-8"))
            self.assertEqual(payload["rejected_flagged_count"], 4)
            self.assertEqual(len(payload["invalid_city_hours"]), 2)

    # 验证一日至九日保留上月原始段。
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

    # 验证十日切换上月审核段。
    def test_tenth_day_switches_previous_month_to_reviewed(self) -> None:
        reviewed_end, raw_start = current_year_daily_periods(date(2026, 8, 10))
        self.assertEqual(reviewed_end, date(2026, 7, 31))
        self.assertEqual(raw_start, date(2026, 8, 1))

    # 验证以汇报日十日为切换依据，即使统计日是九日。
    def test_report_day_ten_switches_review_for_previous_day_data(self) -> None:
        reviewed_end, raw_start = current_year_daily_periods(
            date(2026, 9, 9), policy_date=date(2026, 9, 10)
        )
        self.assertEqual(reviewed_end, date(2026, 8, 31))
        self.assertEqual(raw_start, date(2026, 9, 1))

    # 验证一月只取本年原始段。
    def test_january_has_only_current_year_raw_segment(self) -> None:
        reviewed_end, raw_start = current_year_daily_periods(date(2026, 1, 5))
        self.assertIsNone(reviewed_end)
        self.assertEqual(raw_start, date(2026, 1, 1))

    # 验证普通数值解析保留带标记的数字。
    def test_flagged_numbers_keep_value(self) -> None:
        self.assertEqual(parse_flagged_number("24(H)"), 24.0)
        self.assertEqual(parse_flagged_number("0.7(B)"), 0.7)
        self.assertIsNone(parse_flagged_number("—"))

    # 验证热力图拒绝带标记文本。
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

    # 验证赣州式突增触发城市日值告警。
    def test_city_daily_quality_control_flags_ganzhou_like_spike(self) -> None:
        target = date(2026, 8, 26)
        daily = {}
        for city in daily_charts_module.CITY_NAMES.values():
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

    # 验证正常波动不产生异常告警。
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

    # 验证日值质控输出可追溯文件。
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

    # 验证确认修正同时更新 PM2.5 和 AQI。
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

    # 验证历史修正进入后续统计。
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

    # 验证确认修正优先于后续审核修订。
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

    # 验证小时热力图将带标记浓度留空。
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

        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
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

    # 验证目标站点使用固定顺序。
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

    # 验证全站选择拒绝重复站名。
    def test_all_station_selector_rejects_duplicate_names(self) -> None:
        stations = [
            {"code": f"{1000 + index:04d}A", "name": f"站点{index}"}
            for index in range(49)
        ]
        stations[-1]["name"] = stations[0]["name"]
        with self.assertRaisesRegex(Exception, "重复站名"):
            select_all_national_stations(stations)

    # 验证赣州异常触发核查且不自动删值。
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
        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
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

    # 验证全市数据一致时通过交叉核验。
    def test_station_hourly_qc_passes_consistent_all_city_data(self) -> None:
        from jingdezhen_air.workflows.daily_charts import CITY_NAMES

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
        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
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

    # 验证小时核验生成可追溯文件。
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

    # 验证日图数据行保留辅助 AQI。
    def test_daily_rows_keep_aqi_as_supplementary_material(self) -> None:
        from jingdezhen_air.workflows.daily_charts import CITY_NAMES, build_daily_rows

        target = date(2026, 8, 16)
        daily = {
            city: {target: {"pm25": 10.0, "o3": 88.0, "aqi": 47.0}}
            for city in CITY_NAMES.values()
        }
        rows = build_daily_rows(daily, target_date=target)
        self.assertEqual(rows[0]["aqi"], 47.0)

    # 验证本年累计取拼接后的日值。
    def test_current_accumulation_uses_merged_daily_data(self) -> None:
        from jingdezhen_air.workflows.daily_charts import CITY_NAMES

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

    # 验证本年 PM2.5 均值使用半偶舍入。
    def test_current_pm25_uses_template_round_half_even(self) -> None:
        from jingdezhen_air.workflows.daily_charts import CITY_NAMES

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

    # 验证景德镇与赣州差值使用逐日累计量。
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

    # 验证重复运行不覆盖旧结果。
    def test_repeated_run_never_overwrites(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            first = new_run_directory(root, date(2026, 7, 23))
            second = new_run_directory(root, date(2026, 7, 23))
            self.assertNotEqual(first, second)
            self.assertTrue(first.is_dir())
            self.assertTrue(second.is_dir())

    # 验证裁去输出图片的页头。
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

    # 验证本机排名标签采用紧凑大字单列。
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

    # 验证渲染器不重复应用日值修正。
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


class D01DailyEntryTests(unittest.TestCase):
    # 固定统计日与数据总包，供 run() 分派用例复用。
    def _dummy_materials(self, data_mode: str = "online_local_first") -> DailyMaterials:
        return DailyMaterials(
            city_daily_data={"景德镇市": {date(2026, 8, 27): {"pm25": 28.0, "o3": 90.0, "aqi": 60.0}}},
            four_station_hourly_data={"stations": []},
            prior_year_dust_path=Path("prior-year.xls"),
            prior_month_dust_path=Path("prior-month.xls"),
            prior_year_dust_rows=[{"city": "景德镇市", "pm25_current": 22.0, "pm25_prior": 21.5,
                                   "good_current": 96.8, "good_prior": 95.8, "pollution_days": 0}],
            prior_month_dust_rows=[{"city": "江西省", "pm25_current": 24.6, "pm25_prior": 23.9,
                                    "good_current": 96.8, "good_prior": 93.5, "pollution_days": 0}],
            station_hourly_qc_data={"blocks_output": False},
            excel_manual_import_data={"status": "imported", "overrides": []},
            source_file_paths_dict={"raw": None},
            local_reuse_audit_dict={},
            data_mode=data_mode,
        )

    # D01-1：本日日期表只存 4 个基础字段，6 个派生日期覆盖 1 月无审核段与闰日映射。
    def test_d01_1_daily_dates_fields_and_derived_properties(self) -> None:
        dates = _calculate_daily_dates(date(2026, 8, 27))
        self.assertIsInstance(dates, _DailyDates)
        self.assertEqual(
            [field.name for field in fields(dates)],
            ["target_date", "decision_date", "reviewed_end", "raw_start"],
        )
        self.assertEqual(dates.target_date, date(2026, 8, 27))
        self.assertEqual(dates.decision_date, date(2026, 8, 28))
        self.assertEqual(dates.reviewed_end, date(2026, 7, 31))
        self.assertEqual(dates.raw_start, date(2026, 8, 1))
        self.assertEqual(dates.year_start, date(2026, 1, 1))
        self.assertEqual(dates.month_start, date(2026, 8, 1))
        self.assertEqual(dates.reviewed_start, date(2026, 1, 1))
        self.assertEqual(dates.prior_year_start, date(2025, 1, 1))
        self.assertEqual(dates.prior_month_start, date(2025, 8, 1))
        self.assertEqual(dates.prior_target_date, date(2025, 8, 27))

        january = _calculate_daily_dates(date(2026, 1, 5))
        self.assertIsNone(january.reviewed_end)
        self.assertIsNone(january.reviewed_start)
        self.assertEqual(january.raw_start, date(2026, 1, 1))

        leap = _calculate_daily_dates(date(2024, 2, 29))
        self.assertEqual(leap.prior_target_date, date(2023, 2, 28))

    # D01-2：--sample 只创建一次归档目录并写入样例说明。
    def test_d01_2_sample_run_creates_directory_once(self) -> None:
        sample_payload = {"daily": {"date": "2026-08-27", "rows": []}, "data_mode": "sample"}
        with tempfile.TemporaryDirectory() as temporary:
            output_root = Path(temporary) / "archive"
            with (
                patch(
                    "jingdezhen_air.workflows.daily_charts.load_sample_payload",
                    return_value=(sample_payload, date(2026, 8, 27)),
                ) as loader,
                patch(
                    "jingdezhen_air.workflows.daily_charts.new_run_directory",
                    wraps=daily_charts_module.new_run_directory,
                ) as make_directory,
                patch("jingdezhen_air.workflows.daily_charts.write_jingdezhen_ganzhou_pm25_difference"),
                patch("jingdezhen_air.workflows.daily_charts.run_daily_chart_builder"),
                patch("jingdezhen_air.workflows.daily_charts.crop_rendered_pngs"),
            ):
                result = daily_charts_module.run(
                    parse_daily_args(["--sample", "--output-root", str(output_root)])
                )
            loader.assert_called_once()
            self.assertEqual(make_directory.call_count, 1)
            self.assertTrue((result / "样例说明.txt").is_file())
            self.assertTrue((result / "出图数据.json").is_file())
            self.assertFalse((result / REMOVED_MANIFEST_NAME).exists())

    # D01-3：--ledger-only 走离线材料加载与唯一组装点，不进入在线分支。
    def test_d01_3_ledger_only_run_loads_materials_and_assembles_once(self) -> None:
        materials = self._dummy_materials("ledger_only_offline")
        payload = {"data_mode": "ledger_only_offline", "daily": {"date": "2026-08-27", "rows": []}}
        with tempfile.TemporaryDirectory() as temporary:
            output_root = Path(temporary) / "archive"
            with (
                patch("jingdezhen_air.workflows.daily_charts.load_daily_materials", return_value=materials) as load,
                patch("jingdezhen_air.workflows.daily_charts.prepare_daily_materials") as prepare,
                patch(
                    "jingdezhen_air.workflows.daily_charts._assemble_daily_payload",
                    return_value=payload,
                ) as assemble,
                patch("jingdezhen_air.workflows.daily_charts.run_daily_chart_builder"),
                patch("jingdezhen_air.workflows.daily_charts.crop_rendered_pngs"),
            ):
                result = daily_charts_module.run(
                    parse_daily_args(
                        [
                            "--ledger-only", "--date", "2026-08-27", "--report-date", "2026-08-28",
                            "--output-root", str(output_root),
                        ]
                    )
                )
            load.assert_called_once()
            prepare.assert_not_called()
            assemble.assert_called_once()
            load_kwargs = load.call_args.kwargs
            self.assertNotIn("target_date", load_kwargs)
            self.assertIsInstance(load_kwargs["dates"], _DailyDates)
            self.assertEqual(load_kwargs["dates"].target_date, date(2026, 8, 27))
            assemble_kwargs = assemble.call_args.kwargs
            self.assertIsInstance(assemble_kwargs["dates"], _DailyDates)
            self.assertEqual(assemble_kwargs["dates"].target_date, date(2026, 8, 27))
            self.assertIs(assemble_kwargs["materials"], materials)
            self.assertEqual(assemble_kwargs["run_dir"], result)
            self.assertFalse((result / REMOVED_MANIFEST_NAME).exists())

    # D01-4：在线模式调用 prepare_daily_materials 并只组装一次，登录状态路径正确传入。
    def test_d01_4_online_run_prepares_materials_and_assembles_once(self) -> None:
        materials = self._dummy_materials()
        payload = {"data_mode": "online_local_first", "daily": {"date": "2026-08-27", "rows": []}}
        state_path = Path("unused-state.json")
        with tempfile.TemporaryDirectory() as temporary:
            output_root = Path(temporary) / "archive"
            with (
                patch("jingdezhen_air.workflows.daily_charts.prepare_daily_materials", return_value=materials) as prepare,
                patch("jingdezhen_air.workflows.daily_charts.load_daily_materials") as load,
                patch(
                    "jingdezhen_air.workflows.daily_charts._assemble_daily_payload",
                    return_value=payload,
                ) as assemble,
                patch("jingdezhen_air.workflows.daily_charts.run_daily_chart_builder"),
                patch("jingdezhen_air.workflows.daily_charts.crop_rendered_pngs"),
            ):
                result = daily_charts_module.run(
                    parse_daily_args(
                        [
                            "--date", "2026-08-27", "--report-date", "2026-08-28",
                            "--state", str(state_path), "--output-root", str(output_root),
                        ]
                    )
                )
            prepare.assert_called_once()
            load.assert_not_called()
            assemble.assert_called_once()
            prepare_kwargs = prepare.call_args.kwargs
            self.assertNotIn("target_date", prepare_kwargs)
            self.assertEqual(prepare_kwargs["login_state_path"], state_path.expanduser().resolve())
            self.assertIsInstance(prepare_kwargs["dates"], _DailyDates)
            self.assertEqual(prepare_kwargs["dates"].target_date, date(2026, 8, 27))
            assemble_kwargs = assemble.call_args.kwargs
            self.assertIsInstance(assemble_kwargs["dates"], _DailyDates)
            self.assertEqual(assemble_kwargs["dates"].target_date, date(2026, 8, 27))
            self.assertIs(assemble_kwargs["materials"], materials)
            self.assertEqual(assemble_kwargs["run_dir"], result)
            self.assertEqual(assemble_kwargs["allow_daily_qc_alerts"], False)
            self.assertFalse((result / REMOVED_MANIFEST_NAME).exists())

    # D01-5：--manual-screenshot 路径不再生成或覆写旧版口径清单文件。
    def test_d01_5_manual_screenshot_path_never_writes_manifest(self) -> None:
        materials = self._dummy_materials()
        payload = {"data_mode": "online_local_first", "daily": {"date": "2026-08-27", "rows": []}}
        with tempfile.TemporaryDirectory() as temporary:
            output_root = Path(temporary) / "archive"
            with (
                patch("jingdezhen_air.workflows.daily_charts.prepare_daily_materials", return_value=materials),
                patch(
                    "jingdezhen_air.workflows.daily_charts._assemble_daily_payload",
                    return_value=payload,
                ),
                patch(
                    "jingdezhen_air.workflows.daily_charts.run_native_excel_update",
                    return_value=(Path("book.xlsx"), "native"),
                ) as native,
                patch("jingdezhen_air.workflows.daily_charts.crop_ranking_pngs") as crop,
            ):
                result = daily_charts_module.run(
                    parse_daily_args(
                        [
                            "--date", "2026-08-27", "--report-date", "2026-08-28",
                            "--manual-screenshot", "--output-root", str(output_root),
                        ]
                    )
                )
            native.assert_called_once()
            crop.assert_called_once()
            self.assertFalse((result / REMOVED_MANIFEST_NAME).exists())


class D02OnlinePrepareTests(unittest.TestCase):
    target = date(2026, 8, 27)
    policy = date(2026, 8, 28)

    # 构造在线取材 4 个专职函数的固定返回值，供顺序调度用例复用。
    def _stub_helper_results(self, root: Path):
        daily = {"景德镇市": {self.target: {"pm25": 28.0, "o3": 118.0, "aqi": 64.0}}}
        stations = [{"code": "1090A", "name": "景德镇市"}]
        excel_manual = {"status": "imported", "overrides": []}
        city_paths = {
            "reviewed": "reviewed.xls", "raw": "raw.xls",
            "city_daily_ledger": "city.json", "city_daily_ledger_excel": "city.xlsx",
            "city_daily_ledger_audit": "city_audit.json",
        }
        qc_path = root / "全省国控站小时质控_2026-08-27_01至2026-08-28_00.xls"
        qc_data = {"target_date": "2026-08-27", "status": "passed", "blocks_output": False}
        qc_audit = {"status": "reused_existing_archive", "downloaded": False}
        hourly = {"stations": ["部陶研所"], "hours": 31}
        four_paths = {"hourly": "hourly.xls", "station_hourly_manual_workbook": "manual.xlsx"}
        four_audit = {"status": "reused_existing_archive", "downloaded": False}
        return daily, stations, excel_manual, city_paths, qc_path, qc_data, qc_audit, hourly, four_paths, four_audit

    # D02-1：年/月剔沙参考报表调用统一走同一套参数与来源记录。
    def test_d02_1_dust_reference_helper_parameters_for_year_and_month(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            raw_dir = root / "下载数据"
            raw_dir.mkdir()
            state = root / "state.json"
            reported = root / "剔沙审核_新标准_年同期_2025-01-01_2025-08-27.xls"
            audit = {"status": "reused_existing_archive", "downloaded": False}
            downloaded_arguments: dict[str, object] = {}

            def fake_download(**kwargs):
                downloaded_arguments.update(kwargs)
                return Path(kwargs["output_path"])

            with (
                patch.object(
                    daily_charts_module, "acquire_official_report", return_value=(reported, audit)
                ) as acquire,
                patch.object(
                    daily_charts_module, "download_text_report", side_effect=fake_download
                ) as download_report,
            ):
                path, returned_audit = daily_charts_module._acquire_dust_reference_report(
                    report_type="prior_year_dust", filename_prefix="年同期",
                    start_date=date(2025, 1, 1), end_date=date(2025, 8, 27),
                    raw_dir=raw_dir, login_state_path=state, show_browser=True)
                kwargs = acquire.call_args.kwargs
                self.assertEqual(kwargs["category"], "dust_reference")
                self.assertEqual(
                    kwargs["query"],
                    daily_charts_module.build_dust_reference_query(
                        report_type="prior_year_dust",
                        start_date=date(2025, 1, 1), end_date=date(2025, 8, 27)))
                self.assertEqual(
                    kwargs["destination"],
                    raw_dir / "剔沙审核_新标准_年同期_2025-01-01_2025-08-27.xls")
                self.assertEqual(kwargs["manual_directory"], daily_charts_module.DAILY_MANUAL_IMPORT_ROOT / "同比参考报表")
                self.assertEqual(kwargs["historical_roots"], [daily_charts_module.OUTPUT_ROOT])
                destination = raw_dir / "剔沙审核_新标准_年同期_2025-01-01_2025-08-27.xls"
                kwargs["downloader"](destination)
            download_report.assert_called_once()
            self.assertEqual(downloaded_arguments["state_path"], state)
            self.assertEqual(downloaded_arguments["output_path"], destination)
            self.assertEqual(downloaded_arguments["start_date"], date(2025, 1, 1))
            self.assertEqual(downloaded_arguments["end_date"], date(2025, 8, 27))
            self.assertEqual(downloaded_arguments["verity_state"], "1")
            self.assertEqual(downloaded_arguments["ns_type"], PRIOR_DUST_NS_TYPE)
            self.assertEqual(downloaded_arguments["show_browser"], True)
            self.assertEqual(downloaded_arguments["direct_report_path"], "/Page/CityPollutantAnChangeNSD_Copy_2")
            self.assertEqual((path, returned_audit), (reported, audit))

            month_audit = {"status": "reused_existing_archive", "downloaded": False}
            with patch.object(
                daily_charts_module, "acquire_official_report",
                return_value=(root / "month.xls", month_audit),
            ) as month_acquire:
                daily_charts_module._acquire_dust_reference_report(
                    report_type="prior_month_dust", filename_prefix="月同期",
                    start_date=date(2025, 8, 1), end_date=date(2025, 8, 27),
                    raw_dir=raw_dir, login_state_path=state, show_browser=False)
            month_kwargs = month_acquire.call_args.kwargs
            self.assertEqual(
                month_kwargs["destination"],
                raw_dir / "剔沙审核_新标准_月同期_2025-08-01_2025-08-27.xls")
            self.assertEqual(
                month_kwargs["query"],
                daily_charts_module.build_dust_reference_query(
                    report_type="prior_month_dust",
                    start_date=date(2025, 8, 1), end_date=date(2025, 8, 27)))

            with patch.object(
                daily_charts_module, "acquire_official_report",
                side_effect=daily_charts_module.OfficialReportCacheError("缓存缺失"),
            ):
                with self.assertRaisesRegex(daily_charts_module.DailyChartError, "缓存缺失"):
                    daily_charts_module._acquire_dust_reference_report(
                        report_type="prior_year_dust", filename_prefix="年同期",
                        start_date=date(2025, 1, 1), end_date=date(2025, 8, 27),
                        raw_dir=raw_dir, login_state_path=state, show_browser=False)

    # D02-2：prepare_daily_materials 按 1/4～4/4 顺序调用 4 个专职函数并原样回填 DailyMaterials。
    def test_d02_2_prepare_daily_materials_calls_four_helpers_in_order(self) -> None:
        dates = _calculate_daily_dates(self.target, policy_date=self.policy)
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            (
                daily, stations, excel_manual, city_paths, qc_path, qc_data, qc_audit,
                hourly, four_paths, four_audit,
            ) = self._stub_helper_results(root)
            order: list[str] = []

            def run_dust(**kwargs):
                order.append(f"dust:{kwargs['report_type']}:{kwargs['filename_prefix']}")
                if kwargs["report_type"] == "prior_year_dust":
                    return Path("year.xls"), {"audit": "year"}
                return Path("month.xls"), {"audit": "month"}

            year_rows = [{"city": "景德镇市", "pm25_current": 22.0, "pm25_prior": 21.5,
                          "good_current": 96.8, "good_prior": 95.8, "pollution_days": 0}]
            month_rows = [{"city": "江西省", "pm25_current": 24.6, "pm25_prior": 23.9,
                           "good_current": 96.8, "good_prior": 93.5, "pollution_days": 0}]

            def run_parse(path):
                order.append(f"parse:{Path(path).name}")
                return year_rows if Path(path).name == "year.xls" else month_rows

            def run_city(**kwargs):
                order.append("city")
                self.assertEqual(kwargs["dates"], dates)
                return daily, stations, excel_manual, city_paths

            def run_qc(**kwargs):
                order.append("qc")
                self.assertEqual(kwargs["national_stations"], stations)
                self.assertEqual(kwargs["city_daily_data"], daily)
                return qc_path, qc_data, qc_audit

            def run_station(**kwargs):
                order.append("station")
                self.assertEqual(kwargs["national_stations"], stations)
                return hourly, four_paths, four_audit

            with (
                patch.object(daily_charts_module, "_acquire_dust_reference_report", side_effect=run_dust),
                patch.object(daily_charts_module, "parse_dust_accumulation", side_effect=run_parse),
                patch.object(daily_charts_module, "_prepare_online_city_daily_data", side_effect=run_city),
                patch.object(daily_charts_module, "_prepare_province_hourly_qc_data", side_effect=run_qc),
                patch.object(daily_charts_module, "_prepare_four_station_hourly_data", side_effect=run_station),
            ):
                materials = daily_charts_module.prepare_daily_materials(
                    dates=dates, run_dir=root / "run", login_state_path=root / "state.json", show_browser=False)

            self.assertEqual(order, [
                "dust:prior_year_dust:年同期", "parse:year.xls",
                "dust:prior_month_dust:月同期", "parse:month.xls", "city", "qc", "station"])
            self.assertIsInstance(materials, DailyMaterials)
            self.assertEqual(materials.city_daily_data, daily)
            self.assertEqual(materials.four_station_hourly_data, hourly)
            self.assertEqual(materials.prior_year_dust_path, Path("year.xls"))
            self.assertEqual(materials.prior_month_dust_path, Path("month.xls"))
            self.assertEqual(materials.prior_year_dust_rows, year_rows)
            self.assertEqual(materials.prior_month_dust_rows, month_rows)
            self.assertEqual(materials.station_hourly_qc_data, qc_data)
            self.assertEqual(materials.excel_manual_import_data, excel_manual)
            self.assertEqual(materials.data_mode, "online_local_first")
            self.assertEqual(materials.local_reuse_audit_dict, {
                "prior_year_dust": {"audit": "year"}, "prior_month_dust": {"audit": "month"},
                "province_hourly_pm25_qc": qc_audit, "four_station_hourly": four_audit})
            self.assertEqual(list(materials.source_file_paths_dict), [
                "reviewed", "raw", "hourly", "station_hourly_manual_workbook",
                "station_hourly_quality_control", "city_daily_ledger",
                "city_daily_ledger_excel", "city_daily_ledger_audit"])
            self.assertEqual(materials.source_file_paths_dict["reviewed"], "reviewed.xls")
            self.assertEqual(materials.source_file_paths_dict["raw"], "raw.xls")
            self.assertEqual(materials.source_file_paths_dict["hourly"], "hourly.xls")
            self.assertEqual(materials.source_file_paths_dict["station_hourly_manual_workbook"], "manual.xlsx")
            self.assertEqual(materials.source_file_paths_dict["station_hourly_quality_control"], str(qc_path.resolve()))
            self.assertEqual(materials.source_file_paths_dict["city_daily_ledger_audit"], "city_audit.json")

    # D02-3：城市日值长期台账缺少必要日期时阻断在线取材。
    def test_d02_3_online_city_daily_missing_dates_block_output(self) -> None:
        dates = _calculate_daily_dates(self.target, policy_date=self.policy)
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            raw_dir = root / "下载数据"
            raw_dir.mkdir()
            city_sync = SimpleNamespace(
                ledger={}, stations=[{"code": "1090A", "name": "景德镇市"}],
                raw_path=root / "raw.xls", reviewed_path=root / "reviewed.xls",
                updates=[], monthly_review_record={"status": "not_applicable"})
            with (
                patch.object(
                    daily_charts_module, "import_excel_manual_overrides",
                    return_value={"status": "imported", "overrides": []}),
                patch.object(daily_charts_module, "sync_city_daily_ledger", return_value=city_sync),
                patch.object(
                    daily_charts_module, "export_city_daily_ledger_excel",
                    return_value=root / "ledger.xlsx"),
                patch.object(
                    daily_charts_module, "missing_city_daily_dates",
                    side_effect=[[], [date(2026, 8, 20)]]),
                patch.object(
                    daily_charts_module, "materialize_city_daily_ledger") as materialize,
                patch.object(daily_charts_module, "download_city_daily_data"),
            ):
                with self.assertRaisesRegex(daily_charts_module.DailyChartError, "2026-08-20及附近的原始数据"):
                    daily_charts_module._prepare_online_city_daily_data(
                        dates=dates, run_dir=root / "run", raw_dir=raw_dir,
                        login_state_path=root / "state.json", show_browser=False)
            materialize.assert_not_called()
            self.assertFalse((root / "run" / "所有地市日数据更新台账记录.json").exists())

    # D02-4：run() 用 is_online 把在线取材放主分支、离线取材放 else。
    def test_d02_4_run_uses_is_online_branch_for_prepare_and_load(self) -> None:
        materials = DailyMaterials(
            city_daily_data={"景德镇市": {self.target: {"pm25": 28.0}}},
            four_station_hourly_data={"stations": []},
            prior_year_dust_path=Path("year.xls"), prior_month_dust_path=Path("month.xls"),
            prior_year_dust_rows=[{"city": "景德镇市", "pm25_current": 22.0, "pm25_prior": 21.5,
                                   "good_current": 96.8, "good_prior": 95.8, "pollution_days": 0}],
            prior_month_dust_rows=[{"city": "江西省", "pm25_current": 24.6, "pm25_prior": 23.9,
                                    "good_current": 96.8, "good_prior": 93.5, "pollution_days": 0}],
            station_hourly_qc_data={"blocks_output": False},
            excel_manual_import_data={"status": "imported", "overrides": []},
            source_file_paths_dict={"raw": None}, local_reuse_audit_dict={},
            data_mode="online_local_first")
        payload = {"data_mode": "online_local_first", "daily": {"date": "2026-08-27", "rows": []}}
        cases = (
            (["--date", "2026-08-27", "--report-date", "2026-08-28"], "prepare"),
            (["--ledger-only", "--date", "2026-08-27", "--report-date", "2026-08-28"], "load"),
        )
        for arguments, expected_branch in cases:
            with self.subTest(expected_branch=expected_branch), tempfile.TemporaryDirectory() as temporary:
                output_root = Path(temporary) / "archive"
                with (
                    patch.object(daily_charts_module, "prepare_daily_materials", return_value=materials) as prepare,
                    patch.object(daily_charts_module, "load_daily_materials", return_value=materials) as load,
                    patch.object(
                        daily_charts_module, "_assemble_daily_payload", return_value=payload),
                    patch.object(daily_charts_module, "run_daily_chart_builder"),
                    patch.object(daily_charts_module, "crop_rendered_pngs"),
                ):
                    result = daily_charts_module.run(
                        parse_daily_args([*arguments, "--output-root", str(output_root)]))
                if expected_branch == "prepare":
                    prepare.assert_called_once()
                    load.assert_not_called()
                else:
                    load.assert_called_once()
                    prepare.assert_not_called()
                self.assertTrue((result / "出图数据.json").is_file())

class D03AssemblePayloadTests(unittest.TestCase):
    target = date(2026, 8, 27)
    policy = date(2026, 8, 28)

    # 固定 11 个设区市齐全的合成城市日值，覆盖 1 月 1 日至统计日。
    def _daily(self):
        daily = {}
        for city_index, city in enumerate(daily_charts_module.CITY_NAMES.values()):
            rows = {}
            day = date(2026, 1, 1)
            while day <= self.target:
                rows[day] = {"pm25": round(20.0 + city_index * 0.5, 1),
                             "o3": round(80.0 + city_index, 1), "aqi": 60.0}
                day += timedelta(days=1)
            daily[city] = rows
        return daily

    # 构造 11 个设区市齐全的剔沙行样本，年、月用不同 PM2.5 区分。
    def _dust_rows(self, pm25):
        return [
            {"city": city, "pm25_current": pm25, "pm25_prior": 21.5, "good_current": 96.8,
             "good_prior": 95.8, "pollution_days": 0}
            for city in daily_charts_module.CITY_NAMES.values()
        ]

    def _materials(self, *, qc=None):
        return DailyMaterials(
            city_daily_data=self._daily(), four_station_hourly_data={"stations": [], "hours": []},
            prior_year_dust_path=Path("year.xls"), prior_month_dust_path=Path("month.xls"),
            prior_year_dust_rows=self._dust_rows(22.0), prior_month_dust_rows=self._dust_rows(24.6),
            station_hourly_qc_data=qc if qc is not None else {
                "target_date": self.target.isoformat(), "status": "passed", "blocks_output": False,
                "alerts": [], "city_checks": [], "suspicious_numeric_hours": [],
                "suspicious_numeric_hour_count": 0, "rejected_flagged_count": 0},
            excel_manual_import_data={"status": "imported", "overrides": []},
            source_file_paths_dict={"raw": None}, local_reuse_audit_dict={}, data_mode="comparison")

    # D03-1：组装函数只有 dates、materials、run_dir、allow_daily_qc_alerts 四个关键字参数。
    def test_d03_1_assemble_payload_signature_has_four_keyword_parameters(self) -> None:
        signature = inspect.signature(daily_charts_module._assemble_daily_payload)
        self.assertEqual(
            list(signature.parameters), ["dates", "materials", "run_dir", "allow_daily_qc_alerts"])
        self.assertTrue(
            all(item.kind is inspect.Parameter.KEYWORD_ONLY for item in signature.parameters.values()))
        self.assertIs(signature.parameters["allow_daily_qc_alerts"].default, False)
        for old_name in ("target_date", "daily", "hourly", "data_mode", "reviewed_start", "source_files"):
            self.assertNotIn(old_name, signature.parameters)
        old_name = "build_payload_from_prepared_" + "daily_data"
        self.assertFalse(hasattr(daily_charts_module, old_name))

    # D03-2：组装阶段零读 Excel，年、月累计行直接来自材料总包中的两份解析结果。
    def test_d03_2_assemble_payload_reads_no_excel(self) -> None:
        dates = _calculate_daily_dates(self.target, policy_date=self.policy)
        materials = self._materials()
        forbidden = AssertionError("组装阶段不得读取 Excel")
        with tempfile.TemporaryDirectory() as temporary:
            run_dir = Path(temporary)
            with (
                patch.object(daily_charts_module, "parse_dust_accumulation", side_effect=forbidden),
                patch.object(daily_charts_module, "read_xls_matrix", side_effect=forbidden),
            ):
                payload = daily_charts_module._assemble_daily_payload(
                    dates=dates, materials=materials, run_dir=run_dir)
        year_row = next(row for row in payload["year"]["rows"] if row["city"] == "景德镇市")
        month_row = next(row for row in payload["month"]["rows"] if row["city"] == "景德镇市")
        self.assertEqual(year_row["pm25_prior"], 22.0)
        self.assertEqual(month_row["pm25_prior"], 24.6)
        self.assertEqual(payload["source_files"]["prior_year_dust"], str(Path("year.xls").resolve()))
        self.assertEqual(payload["source_files"]["prior_month_dust"], str(Path("month.xls").resolve()))

    # D03-3：日值告警与小时阻断的四种状态组合只改状态标签，返回前 blocks_output 恒为 False。
    def test_d03_3_assemble_payload_quality_status_paths(self) -> None:
        dates = _calculate_daily_dates(self.target, policy_date=self.policy)
        alert_report = {
            "status": "blocked", "target_date": self.target.isoformat(), "policy": {},
            "alert_count": 1, "checks": [],
            "alerts": [{"city": "景德镇市", "pollutant": "PM2.5", "value": 100.0,
                        "history_count": 14, "history_median": 20.0, "increase_from_median": 80.0,
                        "ratio_to_median": 5.0, "robust_z": 8.0, "recommended_action": "核对原始值"}],
        }
        passed_report = {"status": "passed", "target_date": self.target.isoformat(), "policy": {},
                         "alert_count": 0, "alerts": [], "checks": []}
        cases = (
            ("daily_allowed", alert_report, "passed", True, "allowed_after_review", "passed"),
            ("daily_review", alert_report, "passed", False,
             "review_required_but_output_allowed", "passed"),
            ("hourly_review", passed_report, "blocked", False,
             "passed", "review_required_but_output_allowed"),
            ("hourly_allowed", passed_report, "blocked", True, "passed", "allowed_after_review"),
        )
        for name, quality_report, hourly_status, allow, daily_status, hourly_expected in cases:
            with self.subTest(name=name), tempfile.TemporaryDirectory() as temporary:
                qc = {"target_date": self.target.isoformat(), "status": hourly_status,
                      "blocks_output": hourly_status == "blocked", "alerts": [], "city_checks": [],
                      "suspicious_numeric_hours": [], "suspicious_numeric_hour_count": 0,
                      "rejected_flagged_count": 0}
                materials = self._materials(qc=qc)
                with patch.object(
                    daily_charts_module, "assess_city_daily_quality", return_value=dict(quality_report)
                ):
                    payload = daily_charts_module._assemble_daily_payload(
                        dates=dates, materials=materials, run_dir=Path(temporary),
                        allow_daily_qc_alerts=allow)
                daily_qc = payload["city_daily_quality_control"]
                hourly_qc = payload["station_hourly_quality_control"]
                self.assertEqual(daily_qc["status"], daily_status)
                self.assertEqual(hourly_qc["status"], hourly_expected)
                self.assertFalse(hourly_qc["blocks_output"])
                self.assertEqual(daily_qc["manual_override"], allow and quality_report["alert_count"] > 0)
                self.assertEqual(hourly_qc["manual_override"], allow and hourly_status == "blocked")

    # D03-4：两份剔沙审核表在取材阶段各解析 1 次，年、月结果分别进入对应字段且不互换。
    def test_d03_4_stage_one_parses_year_and_month_dust_rows(self) -> None:
        dates = _calculate_daily_dates(self.target, policy_date=self.policy)
        year_rows = [{"city": "景德镇市", "pm25_current": 22.0, "pm25_prior": 21.5,
                      "good_current": 96.8, "good_prior": 95.8, "pollution_days": 0}]
        month_rows = [{"city": "江西省", "pm25_current": 24.6, "pm25_prior": 23.9,
                       "good_current": 96.8, "good_prior": 93.5, "pollution_days": 0}]
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            parse_calls: list[str] = []

            def track_parse(path):
                parse_calls.append(Path(path).name)
                return year_rows if Path(path).name == "year.xls" else month_rows

            def fake_acquire(**kwargs):
                name = "year.xls" if kwargs["report_type"] == "prior_year_dust" else "month.xls"
                return Path(name), {"status": "reused_existing_archive", "downloaded": False}

            with (
                patch.object(daily_charts_module, "_acquire_dust_reference_report", side_effect=fake_acquire),
                patch.object(daily_charts_module, "parse_dust_accumulation", side_effect=track_parse),
                patch.object(
                    daily_charts_module, "_prepare_online_city_daily_data",
                    return_value=(
                        self._daily(), [], {"status": "imported", "overrides": []},
                        {"reviewed": None, "raw": None, "city_daily_ledger": "city.json",
                         "city_daily_ledger_excel": "city.xlsx", "city_daily_ledger_audit": "city_audit.json"})),
                patch.object(
                    daily_charts_module, "_prepare_province_hourly_qc_data",
                    return_value=(Path("qc.xls"), {"status": "passed"}, {"downloaded": False})),
                patch.object(
                    daily_charts_module, "_prepare_four_station_hourly_data",
                    return_value=({"stations": []}, {"hourly": "hourly.xls",
                                                     "station_hourly_manual_workbook": "manual.xlsx"},
                                  {"downloaded": False})),
            ):
                online = daily_charts_module.prepare_daily_materials(
                    dates=dates, run_dir=root / "online", login_state_path=root / "state.json",
                    show_browser=False)
            self.assertEqual(parse_calls, ["year.xls", "month.xls"])
            self.assertEqual(online.prior_year_dust_rows, year_rows)
            self.assertEqual(online.prior_month_dust_rows, month_rows)

            workbook = root / "ledger.xlsx"
            workbook.write_bytes(b"local-test")
            offline_materials = {
                "daily": self._daily(), "hourly": {"stations": []},
                "prior_year_dust_path": Path("year.xls"), "prior_month_dust_path": Path("month.xls"),
                "city_ledger_workbook": workbook,
                "station_hourly_manual_workbook": root / "station-hourly.xlsx",
                "excel_manual_import": {"status": "imported", "overrides": []},
                "offline_audit": {"prior_year_dust": {"offline": True, "downloaded": False}},
            }
            offline_parse_calls: list[str] = []

            def track_offline_parse(path):
                offline_parse_calls.append(Path(path).name)
                return year_rows if Path(path).name == "year.xls" else month_rows

            with (
                patch.object(daily_charts_module, "load_ledger_only_materials", return_value=offline_materials),
                patch.object(daily_charts_module, "parse_dust_accumulation", side_effect=track_offline_parse),
                patch.object(daily_charts_module, "DAILY_QC_CORRECTIONS_PATH", root / "corrections.json"),
                patch.object(daily_charts_module, "CITY_DAILY_MANUAL_OVERRIDES_PATH", root / "overrides.json"),
                patch.object(daily_charts_module, "CITY_DAILY_LEDGER_PATH", root / "city.json"),
                patch.object(daily_charts_module, "FOUR_STATION_HOURLY_LEDGER_PATH", root / "hourly.json"),
            ):
                offline = daily_charts_module.load_daily_materials(dates=dates, run_dir=root / "offline")
            self.assertEqual(offline_parse_calls, ["year.xls", "month.xls"])
            self.assertEqual(offline.prior_year_dust_rows, year_rows)
            self.assertEqual(offline.prior_month_dust_rows, month_rows)
            self.assertTrue((root / "offline" / "本地台账离线材料检查.json").is_file())

    # D03-5：离线剔沙表解析失败时原样上抛 DailyChartError，且不写出本地台账离线材料检查.json。
    def test_d03_5_offline_bad_dust_table_fails_before_offline_check_file(self) -> None:
        dates = _calculate_daily_dates(self.target, policy_date=self.policy)
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            workbook = root / "ledger.xlsx"
            workbook.write_bytes(b"local-test")
            offline_materials = {
                "daily": self._daily(), "hourly": {"stations": []},
                "prior_year_dust_path": Path("year.xls"), "prior_month_dust_path": Path("month.xls"),
                "city_ledger_workbook": workbook,
                "station_hourly_manual_workbook": root / "station-hourly.xlsx",
                "excel_manual_import": {"status": "imported", "overrides": []},
                "offline_audit": {"prior_year_dust": {"offline": True, "downloaded": False}},
            }
            with (
                patch.object(daily_charts_module, "load_ledger_only_materials", return_value=offline_materials),
                patch.object(
                    daily_charts_module, "parse_dust_accumulation",
                    side_effect=daily_charts_module.DailyChartError("无法识别剔沙报表表头：year.xls")),
                patch.object(daily_charts_module, "DAILY_QC_CORRECTIONS_PATH", root / "corrections.json"),
                patch.object(daily_charts_module, "CITY_DAILY_MANUAL_OVERRIDES_PATH", root / "overrides.json"),
                patch.object(daily_charts_module, "CITY_DAILY_LEDGER_PATH", root / "city.json"),
                patch.object(daily_charts_module, "FOUR_STATION_HOURLY_LEDGER_PATH", root / "hourly.json"),
            ):
                with self.assertRaisesRegex(daily_charts_module.DailyChartError, "无法识别剔沙报表表头"):
                    daily_charts_module.load_daily_materials(dates=dates, run_dir=root / "run")
            self.assertTrue((root / "run" / "下载数据").is_dir())
            self.assertFalse((root / "run" / "本地台账离线材料检查.json").exists())


class D03StationHourSplitTests(unittest.TestCase):
    # 固定赣州尖峰矩阵，供拆分后的兼容回归使用。
    def _ganzhou_case(self):
        target = date(2026, 8, 26)
        stations = ["赣县区卫计委", "地委", "气象台", "市图书馆", "华坚鞋城"]
        ordinary = {"赣县区卫计委": 6, "地委": 7, "气象台": 8, "市图书馆": 5, "华坚鞋城": 10}
        matrix = [["说明"], ["城市", "区域", "站点", "时间", "PM2.5"]]
        for hour in [*range(1, 24), 0]:
            observation_date = target if hour else target + timedelta(days=1)
            for station in stations:
                value = ordinary[station]
                if station == "市图书馆" and hour == 19:
                    value = 1680
                if station == "市图书馆" and hour == 20:
                    value = 348
                matrix.append(["赣州市", "测试区", station, f"{observation_date} {hour:02d}:00", value])
        daily = {"赣州市": {target: {"pm25": 25.0, "o3": 68.0, "aqi": 36.0}}}
        return target, matrix, daily, stations

    # 混合边界矩阵：重复小时、2 个未选站点、1 站城市冲突、1 条 526(H)、1 站仅 19 个有效小时。
    def _mixed_case(self):
        target = date(2026, 8, 26)
        stations = ["部陶研所", "老干部活动中心", "青少年活动中心", "兽医站"]
        matrix = [["说明"], ["城市", "站点", "时间", "PM2.5"]]
        for hour in [*range(1, 24), 0]:
            observation_date = target if hour else target + timedelta(days=1)
            stamp = f"{observation_date} {hour:02d}:00"
            matrix.append(["景德镇市", "部陶研所", stamp, 20.0])
            if hour in range(1, 20):
                matrix.append(["景德镇市", "老干部活动中心", stamp, 21.0])
            matrix.append(["景德镇市", "兽医站", stamp, 20.0])
            if hour == 23:
                matrix.append(["景德镇市", "青少年活动中心", stamp, 22.0])
            else:
                matrix.append(["赣州市", "青少年活动中心", stamp, "526(H)" if hour == 9 else 22.0])
        matrix.append(["景德镇市", "部陶研所", f"{target} 09:00", 99.0])
        matrix.append(["赣州市", "赣县区卫计委", f"{target} 01:00", 15.0])
        matrix.append(["赣州市", "地委", f"{target} 02:00", 16.0])
        daily = {
            "景德镇市": {target: {"pm25": 20.5, "o3": 70.0, "aqi": 40.0}},
            "赣州市": {target: {"pm25": 22.5, "o3": 70.0, "aqi": 40.0}},
        }
        return target, matrix, daily, stations

    # D03-6：拆分后赣州尖峰案例的异常小时顺序、复算均值与状态和改前一致。
    def test_d03_6_ganzhou_spike_report_matches_baseline(self) -> None:
        target, matrix, daily, stations = self._ganzhou_case()
        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
            report = assess_city_daily_with_station_hours(
                daily, Path("unused.xls"), target_date=target, expected_station_names=stations)
        self.assertEqual(
            [item["value"] for item in report["suspicious_numeric_hours"]], [1680.0, 348.0])
        self.assertEqual(report["suspicious_numeric_hour_count"], 2)
        ganzhou = next(item for item in report["city_checks"] if item["city"] == "赣州市")
        self.assertAlmostEqual(ganzhou["recomputed_from_all_numeric_hours"], 24.0167, places=4)
        self.assertAlmostEqual(ganzhou["diagnostic_mean_after_suspect_exclusion"], 7.2, places=4)
        self.assertEqual(ganzhou["credibility"], "需复核")
        self.assertEqual(report["status"], "review_required_but_output_allowed")
        self.assertFalse(report["blocks_output"])

    # D03-7：预期站点清单重复时先报重复站名，不读小时 Excel。
    def test_d03_7_duplicate_station_names_raise_before_reading_matrix(self) -> None:
        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", side_effect=AssertionError("不应读表")):
            with self.assertRaisesRegex(daily_charts_module.DailyChartError, "重复站名"):
                assess_city_daily_with_station_hours(
                    {}, Path("unused.xls"), target_date=date(2026, 8, 26),
                    expected_station_names=["部陶研所", "兽医站", "部陶研所"])

    # D03-8：混合边界矩阵的六类结构提示、带标值与 19 个有效小时提示保持原规则。
    def test_d03_8_mixed_boundaries_keep_structure_alerts(self) -> None:
        target, matrix, daily, stations = self._mixed_case()
        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
            report = assess_city_daily_with_station_hours(
                daily, Path("unused.xls"), target_date=target, expected_station_names=stations)
        alerts = report["alerts"]
        duplicate = [item for item in alerts if item["type"] == "duplicate_hour"]
        self.assertEqual(len(duplicate), 1)
        self.assertIn("部陶研所", duplicate[0]["message"])
        unexpected = [item for item in alerts if item["type"] == "unexpected_station"]
        self.assertEqual(
            [item["message"] for item in unexpected], ["小时报表出现未选择站点：地委、赣县区卫计委"])
        conflict = [item for item in alerts if item["type"] == "station_city_conflict"]
        self.assertEqual(len(conflict), 1)
        self.assertEqual(conflict[0]["city"], "景德镇市、赣州市")
        insufficient = [item for item in alerts if item["type"] == "insufficient_valid_hours"]
        self.assertEqual(len(insufficient), 1)
        self.assertIn("只有19个有效PM2.5小时值", insufficient[0]["message"])
        self.assertEqual(report["rejected_flagged_count"], 1)
        rejected = report["rejected_flagged_values"][0]
        self.assertEqual((rejected["station"], rejected["raw_value"]), ("青少年活动中心", "526(H)"))
        summaries = {item["station"]: item for item in report["station_summaries"]}
        self.assertEqual(summaries["部陶研所"]["row_count"], 24)
        self.assertEqual(summaries["部陶研所"]["raw_station_mean"], 20.0)
        self.assertEqual(summaries["老干部活动中心"]["valid_hour_count"], 19)
        self.assertIsNone(summaries["青少年活动中心"]["city"])
        checks = {item["city"]: item for item in report["city_checks"]}
        self.assertEqual(checks["景德镇市"]["station_count"], 3)
        self.assertEqual(checks["赣州市"]["station_count"], 0)

    # D03-9：复算均值与平台日值差值恰为 1.0 不告警，超过 1.0 才出 daily_mismatch。
    def test_d03_9_tolerance_boundary_between_recomputed_and_direct_daily(self) -> None:
        target = date(2026, 8, 26)
        matrix = [["说明"], ["城市", "站点", "时间", "PM2.5"]]
        for hour in [*range(1, 24), 0]:
            observation_date = target if hour else target + timedelta(days=1)
            matrix.append(["景德镇市", "部陶研所", f"{observation_date} {hour:02d}:00", 20.0])
        for direct_value, expect_alert in ((21.0, False), (21.01, True)):
            daily = {"景德镇市": {target: {"pm25": direct_value, "o3": 70.0, "aqi": 40.0}}}
            with self.subTest(direct_value=direct_value), patch(
                "jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix
            ):
                report = assess_city_daily_with_station_hours(
                    daily, Path("unused.xls"), target_date=target, expected_station_names=["部陶研所"])
            city_alerts = [
                item for item in report["alerts"]
                if item["city"] == "景德镇市" and item["type"] == "daily_mismatch"]
            self.assertEqual(bool(city_alerts), expect_alert)
            jingdezhen = next(item for item in report["city_checks"] if item["city"] == "景德镇市")
            self.assertEqual(jingdezhen["credibility"], "需复核" if expect_alert else "可信")
            self.assertEqual(
                jingdezhen["difference_recomputed_minus_direct"], -1.01 if expect_alert else -1.0)

    # D03-10：报告顶层 13 个键顺序固定，结构提示全部排在城市级提示之前。
    def test_d03_10_report_key_order_and_alert_ordering(self) -> None:
        target, matrix, daily, stations = self._mixed_case()
        with patch("jingdezhen_air.workflows.daily_charts.read_xls_matrix", return_value=matrix):
            report = assess_city_daily_with_station_hours(
                daily, Path("unused.xls"), target_date=target, expected_station_names=stations)
        self.assertEqual(list(report), [
            "status", "blocks_output", "target_date", "source_file", "policy", "alert_count", "alerts",
            "suspicious_numeric_hour_count", "suspicious_numeric_hours", "rejected_flagged_count",
            "rejected_flagged_values", "city_checks", "station_summaries"])
        types = [item["type"] for item in report["alerts"]]
        structural_types = {"duplicate_hour", "unexpected_station", "missing_station",
                            "station_city_conflict", "missing_hours", "insufficient_valid_hours"}
        city_types = {"missing_direct_daily", "cannot_recompute", "daily_mismatch",
                      "suspicious_numeric_hours"}
        last_structural = max(index for index, kind in enumerate(types) if kind in structural_types)
        first_city = min(index for index, kind in enumerate(types) if kind in city_types)
        self.assertLess(last_structural, first_city)
        self.assertEqual(types[: last_structural + 1], [kind for kind in types if kind in structural_types])



class _FakeQueryField:
    # 记录测试用查询控件的写入、事件与回读。
    def __init__(self, selector: str, log: list[tuple[str, str, str]]) -> None:
        self.selector = selector
        self.log = log
        self.value = ""
        self.dispatched: list[str] = []

    def count(self) -> int:
        return 1

    @property
    def first(self) -> "_FakeQueryField":
        return self

    def fill(self, value: str) -> None:
        self.value = value
        self.log.append(("fill", self.selector, value))

    def dispatch_event(self, name: str) -> None:
        self.dispatched.append(name)

    def evaluate(self, script: str, value: str | None = None) -> None:
        if value is not None:
            self.value = value
            self.log.append(("evaluate", self.selector, value))

    def input_value(self) -> str:
        return self.value


class _FakeQueryScope:
    # 记录测试用查询范围，未提供的控件返回 count() 为 0 的占位对象。
    def __init__(self, available: list[str]) -> None:
        self.log: list[tuple[str, str, str]] = []
        self.fields = {selector: _FakeQueryField(selector, self.log) for selector in available}
        self.locator_calls = 0

    def locator(self, selector: str):
        self.locator_calls += 1
        if selector in self.fields:
            return self.fields[selector]
        return SimpleNamespace(count=lambda: 0)


class D04QueryExportStepsTests(unittest.TestCase):
    # D04-1：公共下载入口与查询导出入口的参数名、默认值和步骤函数齐全。
    def test_d04_1_query_export_and_download_signatures_unchanged(self) -> None:
        query_signature = inspect.signature(daily_charts_module._query_and_export)
        self.assertEqual(list(query_signature.parameters), [
            "page", "scope", "output_path", "start_date", "end_date", "verity_state",
            "station_codes", "station_names", "ns_type", "hourly_window", "hourly_start_hour",
            "hourly_end_hour"])
        self.assertTrue(
            all(parameter.kind is inspect.Parameter.KEYWORD_ONLY
                for parameter in query_signature.parameters.values()))
        query_defaults = {
            name: parameter.default for name, parameter in query_signature.parameters.items()
            if parameter.default is not inspect.Parameter.empty}
        self.assertEqual(query_defaults, {
            "station_codes": None, "station_names": None, "ns_type": None,
            "hourly_window": False, "hourly_start_hour": 1, "hourly_end_hour": 7})
        download_signature = inspect.signature(download_text_report)
        self.assertEqual(list(download_signature.parameters), [
            "state_path", "output_path", "parent_labels", "report_labels", "intermediate_labels",
            "start_date", "end_date", "verity_state", "show_browser", "station_codes",
            "station_names", "ns_type", "select_hourly", "select_daily", "hourly_window",
            "hourly_start_hour", "hourly_end_hour", "direct_report_path"])
        self.assertEqual(download_signature.parameters["state_path"].default, inspect.Parameter.empty)
        download_defaults = {
            name: parameter.default for name, parameter in download_signature.parameters.items()
            if parameter.default is not inspect.Parameter.empty}
        self.assertEqual(download_defaults, {
            "intermediate_labels": None, "station_codes": None, "station_names": None,
            "ns_type": None, "select_hourly": False, "select_daily": False,
            "hourly_window": False, "hourly_start_hour": 1, "hourly_end_hour": 7,
            "direct_report_path": None})
        for function in (
            _fill_query_fields, _verify_query_fields, _submit_report_query,
            _save_exported_report, _validate_exported_file, download_text_report,
        ):
            self.assertTrue(callable(function))
        self.assertEqual([item.name for item in fields(_ReportQueryValues)], [
            "start_value", "end_value", "compare_start", "compare_end"])

    # D04-2：主函数按 1/5～5/5 顺序调用五个步骤函数并返回校验后的路径。
    def test_d04_2_query_export_calls_five_steps_in_order(self) -> None:
        calls: list[str] = []
        output_path = Path("unused.xls")
        query_values = _ReportQueryValues(
            start_value="2026-08-27", end_value="2026-08-27", compare_start=None, compare_end=None)

        def fill(*args, **kwargs):
            calls.append("fill")
            return query_values

        def verify(*args, **kwargs):
            calls.append("verify")

        def submit(*args, **kwargs):
            calls.append("submit")

        def save(*args, **kwargs):
            calls.append("save")

        def validate(path):
            calls.append("validate")
            self.assertEqual(path, output_path)
            return path

        with (
            patch.object(daily_charts_module, "_fill_query_fields", side_effect=fill),
            patch.object(daily_charts_module, "_verify_query_fields", side_effect=verify),
            patch.object(daily_charts_module, "_submit_report_query", side_effect=submit),
            patch.object(daily_charts_module, "_save_exported_report", side_effect=save),
            patch.object(daily_charts_module, "_validate_exported_file", side_effect=validate),
        ):
            result = daily_charts_module._query_and_export(
                page=Mock(), scope=Mock(), output_path=output_path,
                start_date=date(2026, 8, 27), end_date=date(2026, 8, 27), verity_state="0")
        self.assertIs(result, output_path)
        self.assertEqual(calls, ["fill", "verify", "submit", "save", "validate"])

    # D04-3：表单写入覆盖日均同比四框与小时窗口，并核对边界报错先于控件询问。
    def test_d04_3_fill_query_fields_writes_dates_hidden_and_station_values(self) -> None:
        page = Mock()
        daily_scope = _FakeQueryScope([
            "#sdtDate", "#edtDate", "#sdtCompareDate", "#edtCompareDate",
            'input[name="VerityState"]', 'input[name="NsType"]'])
        daily_values = _fill_query_fields(
            page, daily_scope, start_date=date(2026, 8, 27), end_date=date(2026, 8, 27),
            verity_state="1", ns_type="2")
        self.assertEqual(
            (daily_values.start_value, daily_values.end_value,
             daily_values.compare_start, daily_values.compare_end),
            ("2026-08-27", "2026-08-27", "2025-08-27", "2025-08-27"))
        self.assertEqual(
            [entry for entry in daily_scope.log if entry[0] == "fill"],
            [("fill", "#sdtDate", "2026-08-27"), ("fill", "#edtDate", "2026-08-27"),
             ("fill", "#sdtCompareDate", "2025-08-27"), ("fill", "#edtCompareDate", "2025-08-27")])
        self.assertEqual(
            [entry for entry in daily_scope.log if entry[0] == "evaluate"],
            [("evaluate", 'input[name="VerityState"]', "1"),
             ("evaluate", 'input[name="NsType"]', "2")])
        self.assertEqual(daily_scope.fields["#sdtDate"].dispatched, ["input", "change"])
        page.wait_for_timeout.assert_called_once_with(800)

        page = Mock()
        hourly_scope = _FakeQueryScope([
            "#sdtDate", "#edtDate", 'input[name="VerityState"]', 'input[name="NsType"]',
            "#StationCode", "#StationCode_Text"])
        hourly_values = _fill_query_fields(
            page, hourly_scope, start_date=date(2026, 8, 27), end_date=date(2026, 8, 28),
            verity_state="0", station_codes=["1158A", "1157A", "1336A", "1155A"],
            station_names=["部陶研所", "老干部活动中心", "青少年活动中心", "兽医站"],
            ns_type="1", hourly_window=True, hourly_start_hour=1, hourly_end_hour=7)
        self.assertEqual(
            (hourly_values.start_value, hourly_values.end_value,
             hourly_values.compare_start, hourly_values.compare_end),
            ("2026-08-27 01:00", "2026-08-28 07:00", None, None))
        self.assertEqual(
            [entry for entry in hourly_scope.log if entry[0] == "fill"],
            [("fill", "#sdtDate", "2026-08-27 01:00"), ("fill", "#edtDate", "2026-08-28 07:00")])
        self.assertEqual(
            [entry for entry in hourly_scope.log if entry[0] == "evaluate"],
            [("evaluate", 'input[name="VerityState"]', "0"),
             ("evaluate", 'input[name="NsType"]', "1"),
             ("evaluate", "#StationCode", "1158A,1157A,1336A,1155A"),
             ("evaluate", "#StationCode_Text", "部陶研所,老干部活动中心,青少年活动中心,兽医站")])

        forbidden_scope = Mock()
        with self.assertRaises(daily_charts_module.DailyChartError) as caught:
            _fill_query_fields(
                Mock(), forbidden_scope, start_date=date(2026, 8, 27), end_date=date(2026, 8, 28),
                verity_state="0", hourly_window=True, hourly_start_hour=-1)
        self.assertIn("小时报表起止时次必须在00—23时之间", str(caught.exception))
        forbidden_scope.locator.assert_not_called()
        partial_scope = _FakeQueryScope(["#sdtDate", "#edtDate", "#sdtCompareDate"])
        with self.assertRaises(daily_charts_module.DailyChartError) as caught:
            _fill_query_fields(
                Mock(), partial_scope, start_date=date(2026, 8, 27), end_date=date(2026, 8, 27),
                verity_state="0")
        self.assertIn("同比报表的同期起止日期控件不完整", str(caught.exception))

    # D04-4：提交前核对覆盖 5 类控件不一致文案，全部一致时通过。
    def test_d04_4_verify_query_fields_checks_five_kinds_and_passes(self) -> None:
        query_values = _ReportQueryValues(
            start_value="2026-08-27 01:00", end_value="2026-08-28 07:00",
            compare_start="2025-08-27 01:00", compare_end="2025-08-28 07:00")

        def build_scope(overrides: dict[str, str]) -> SimpleNamespace:
            values = {
                "#sdtDate": "2026-08-27 01:00", "#edtDate": "2026-08-28 07:00",
                "#sdtCompareDate": "2025-08-27 01:00", "#edtCompareDate": "2025-08-28 07:00",
                'input[name="VerityState"]': "0", "#StationCode": "1158A,1157A"}
            values.update(overrides)

            def locator(selector: str):
                field = SimpleNamespace(input_value=lambda: values[selector], count=lambda: 1)
                field.first = field
                return field

            return SimpleNamespace(locator=locator)

        cases = [
            ({"#sdtDate": "2026-08-26 01:00"}, "平台未接受起始日期，已停止下载。"),
            ({"#edtDate": "2026-08-27 07:00"}, "平台未接受截止日期，已停止下载。"),
            ({"#sdtCompareDate": "2025-08-26 01:00"}, "平台未接受同期起始日期，已停止下载。"),
            ({"#edtCompareDate": "2025-08-27 07:00"}, "平台未接受同期截止日期，已停止下载。"),
            ({'input[name="VerityState"]': "1"}, "平台数据源不是预期的审核/原始状态。"),
            ({"#StationCode": "1158A,1155A"}, "平台站点编码与预期站点清单不一致。"),
        ]
        for overrides, message in cases:
            with self.subTest(message=message):
                with self.assertRaises(daily_charts_module.DailyChartError) as caught:
                    _verify_query_fields(
                        build_scope(overrides), query_values, verity_state="0",
                        station_codes=["1158A", "1157A"])
                self.assertIn(message, str(caught.exception))
        _verify_query_fields(
            build_scope({}), query_values, verity_state="0", station_codes=["1158A", "1157A"])

    # D04-5：导出保存覆盖 HTTP 报错、浏览器下载分支、监听清理、5 分钟超时与文件头核对。
    def test_d04_5_save_exported_report_and_validate_file(self) -> None:
        scope = Mock()
        scope.url = "https://example.test/Page/StationSearchHourQuery"
        scope.locator.return_value = SimpleNamespace(count=lambda: 1, first=Mock())
        scope.evaluate.side_effect = [None, "https://example.test/export.xls", None]
        page = Mock()
        page.context.request.get.return_value = SimpleNamespace(ok=False, status=500)
        with tempfile.TemporaryDirectory() as folder, patch.object(
            daily_charts_module, "_click_with_force_fallback"
        ):
            output_path = Path(folder) / "下载数据" / "四国控站小时值_2026-08-27_01至2026-08-28_07.xls"
            with self.assertRaises(daily_charts_module.DailyChartError) as caught:
                _save_exported_report(page, scope, output_path)
        self.assertIn("平台导出接口返回HTTP 500，未能下载 Excel。", str(caught.exception))
        page.context.request.get.assert_called_once_with(
            "https://example.test/export.xls",
            headers={"Referer": "https://example.test/Page/StationSearchHourQuery"}, timeout=300_000)
        self.assertEqual(scope.evaluate.call_count, 3)
        page.remove_listener.assert_called_once()
        page.context.remove_listener.assert_called_once()

        download = Mock()
        download.save_as.side_effect = lambda path: Path(path).write_bytes(bytes.fromhex("D0CF11E0A1B11AE1"))
        page = Mock()
        scope = Mock()
        scope.locator.return_value = SimpleNamespace(count=lambda: 1, first=Mock())
        scope.evaluate.side_effect = [None, None, None]
        registered: dict[str, object] = {}
        page.on.side_effect = lambda event, handler: registered.__setitem__(event, handler)
        page.context.on.side_effect = (
            lambda event, handler: registered.__setitem__("context_" + event, handler))

        def click_export(button, *, timeout):
            registered["download"](download)

        with tempfile.TemporaryDirectory() as folder, patch.object(
            daily_charts_module, "_click_with_force_fallback", side_effect=click_export
        ):
            output_path = Path(folder) / "四国控站小时值.xls"
            _save_exported_report(page, scope, output_path)
            self.assertTrue(output_path.is_file())
            self.assertEqual(output_path.read_bytes(), bytes.fromhex("D0CF11E0A1B11AE1"))
        download.save_as.assert_called_once_with(str(output_path))
        self.assertEqual(scope.evaluate.call_count, 3)
        page.on.assert_called_once()
        page.context.on.assert_called_once()
        page.remove_listener.assert_called_once()
        page.context.remove_listener.assert_called_once()

        page = Mock()
        scope = Mock()
        scope.locator.return_value = SimpleNamespace(count=lambda: 1, first=Mock())
        scope.evaluate.side_effect = [None, None]
        with tempfile.TemporaryDirectory() as folder, patch.object(
            daily_charts_module, "_click_with_force_fallback"
        ), patch.object(daily_charts_module.time_module, "monotonic", side_effect=[0, 301]):
            output_path = Path(folder) / "无文件.xls"
            with self.assertRaises(daily_charts_module.DailyChartError) as caught:
                _save_exported_report(page, scope, output_path)
        self.assertIn(
            "点击导出后等待5分钟仍未收到文件；可手动导出并使用每周七图的手动补数功能。",
            str(caught.exception))

        with tempfile.TemporaryDirectory() as folder:
            valid_path = Path(folder) / "valid.xls"
            valid_path.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"payload")
            self.assertEqual(_validate_exported_file(valid_path), valid_path)
            self.assertTrue(valid_path.is_file())
            invalid_path = Path(folder) / "invalid.xls"
            invalid_path.write_bytes(b"<html>login</html>")
            with self.assertRaises(daily_charts_module.DailyChartError) as caught:
                _validate_exported_file(invalid_path)
            self.assertIn("平台返回的文件不是有效的 Excel .xls 文件。", str(caught.exception))
            self.assertFalse(invalid_path.exists())


class D04DownloadReportTests(unittest.TestCase):
    # D04-6：公共下载入口在启动浏览器前核对登录会话与报表类型。
    def test_d04_6_download_entry_checks_session_and_selection_before_browser(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            missing_state = root / "missing.json"
            with (
                patch("jingdezhen_air.portal.access_lock.platform_access", return_value=nullcontext()),
                patch.object(daily_charts_module, "_open_authenticated_context") as opener,
            ):
                with self.assertRaises(daily_charts_module.DailyChartError) as caught:
                    download_text_report(
                        state_path=missing_state, output_path=root / "x.xls", parent_labels=("数据查询",),
                        report_labels=("站点监测数据查询",), start_date=date(2026, 8, 27),
                        end_date=date(2026, 8, 27), verity_state="0", show_browser=False)
                self.assertIn("尚未找到登录会话，请先在主菜单进入“登录数据平台”。", str(caught.exception))
                opener.assert_not_called()
            state = root / "state.json"
            state.write_text("{}", encoding="utf-8")
            with (
                patch("jingdezhen_air.portal.access_lock.platform_access", return_value=nullcontext()),
                patch.object(daily_charts_module, "_open_authenticated_context") as opener,
            ):
                with self.assertRaises(daily_charts_module.DailyChartError) as caught:
                    download_text_report(
                        state_path=state, output_path=root / "x.xls", parent_labels=("数据查询",),
                        report_labels=("站点监测数据查询",), start_date=date(2026, 8, 27),
                        end_date=date(2026, 8, 27), verity_state="0", show_browser=False,
                        select_hourly=True, select_daily=True)
                self.assertIn("小时值和日均值不能同时选择。", str(caught.exception))
                opener.assert_not_called()

    # D04-7：直达页 502 回退菜单导航，200 只定位报表区域，403 原样报错。
    def test_d04_7_open_report_page_direct_fallback_and_errors(self) -> None:
        labels = {
            "parent_labels": ("数据查询",), "intermediate_labels": ("站点",),
            "report_labels": ("站点监测数据查询",), "select_hourly": True, "select_daily": False}
        page = Mock()
        page.url = "https://example.test/Page/StationSearchHourQuery"
        page.goto.return_value = SimpleNamespace(ok=False, status=502)
        with (
            patch.object(daily_charts_module, "_open_report_from_navigation", return_value="menu_scope") as nav,
            patch.object(daily_charts_module, "_find_report_scope") as finder,
        ):
            scope = daily_charts_module._open_report_page(
                page, direct_report_path="/Page/StationSearchHourQuery", **labels)
        self.assertEqual(scope, "menu_scope")
        nav.assert_called_once_with(page, **labels)
        finder.assert_not_called()

        page = Mock()
        page.url = "https://example.test/Page/StationSearchHourQuery"
        page.goto.return_value = SimpleNamespace(ok=True, status=200)
        with (
            patch.object(daily_charts_module, "_open_report_from_navigation") as nav,
            patch.object(daily_charts_module, "_find_report_scope", return_value="direct_scope") as finder,
        ):
            scope = daily_charts_module._open_report_page(
                page, direct_report_path="/Page/StationSearchHourQuery", **labels)
        self.assertEqual(scope, "direct_scope")
        nav.assert_not_called()
        finder.assert_called_once_with(
            page, preferred_url_fragment="/Page/StationSearchHourQuery",
            require_compare_dates=False, timeout_seconds=25)

        page = Mock()
        page.url = "https://example.test/Page/StationSearchHourQuery"
        page.goto.return_value = SimpleNamespace(ok=False, status=403)
        with patch.object(daily_charts_module, "_open_report_from_navigation") as nav:
            with self.assertRaises(daily_charts_module.DailyChartError) as caught:
                daily_charts_module._open_report_page(
                    page, direct_report_path="/Page/StationSearchHourQuery", **labels)
        self.assertIn(
            "平台打开报表直达页失败（HTTP 403）：/Page/StationSearchHourQuery。",
            str(caught.exception))
        nav.assert_not_called()

    # D04-8：查询导出抛错时保存页面诊断、释放浏览器并原样上抛；诊断写盘失败被吞掉。
    def test_d04_8_download_failure_saves_diagnostics_closes_browser_and_reraises(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            (root / "下载数据").mkdir()
            state = root / "state.json"
            state.write_text("{}", encoding="utf-8")
            output_path = root / "下载数据" / "四国控站小时值_2026-08-27_01至2026-08-28_07.xls"
            playwright, browser, context, page = Mock(), Mock(), Mock(), Mock()
            context.new_page.return_value = page
            page.screenshot.side_effect = lambda path, full_page: Path(path).write_bytes(b"png")
            page.content.return_value = "<html>页面诊断</html>"
            with (
                patch("jingdezhen_air.portal.access_lock.platform_access", return_value=nullcontext()),
                patch.object(
                    daily_charts_module, "_open_authenticated_context",
                    return_value=(playwright, browser, context)),
                patch.object(daily_charts_module, "_open_report_page", return_value="scope"),
                patch.object(
                    daily_charts_module, "_query_and_export",
                    side_effect=daily_charts_module.DailyChartError("平台未接受起始日期，已停止下载。")),
            ):
                with self.assertRaises(daily_charts_module.DailyChartError) as caught:
                    download_text_report(
                        state_path=state, output_path=output_path, parent_labels=("数据查询",),
                        intermediate_labels=("站点",), report_labels=("站点监测数据查询",),
                        start_date=date(2026, 8, 27), end_date=date(2026, 8, 28), verity_state="0",
                        show_browser=False, select_hourly=True)
            self.assertIn("平台未接受起始日期，已停止下载。", str(caught.exception))
            self.assertTrue(output_path.with_suffix(".页面诊断.png").is_file())
            self.assertEqual(
                output_path.with_suffix(".页面诊断.html").read_text(encoding="utf-8"),
                "<html>页面诊断</html>")
            context.close.assert_called_once()
            browser.close.assert_called_once()
            playwright.stop.assert_called_once()

            failing_page = Mock()
            failing_page.screenshot.side_effect = OSError("截图失败")
            diagnostic_path = root / "失败诊断.xls"
            daily_charts_module._save_failure_diagnostics(failing_page, diagnostic_path)
            failing_page.content.side_effect = OSError("读取 HTML 失败")
            failing_page.screenshot.side_effect = None
            daily_charts_module._save_failure_diagnostics(failing_page, diagnostic_path)
            self.assertFalse(diagnostic_path.with_suffix(".页面诊断.html").exists())


class D04LegacyCleanupTests(unittest.TestCase):
    # D04-9：方案 A 删除 4 个业务零引用遗留函数，parse_hourly 暂留。
    def test_d04_9_removed_legacy_functions_are_gone_and_parse_hourly_kept(self) -> None:
        removed = [
            "replace_target_daily_with_" + "reviewed",
            "target_daily_is_" + "complete",
            "apply_pollution_" + "days",
            "apply_prior_good_rates_" + "from_dust",
        ]
        for name in removed:
            self.assertFalse(hasattr(daily_charts_module, name), name)
        self.assertTrue(callable(daily_charts_module.parse_hourly))


class D05CleanupTests(unittest.TestCase):
    # D05-1：仅下载模式只写出图数据 JSON 与样例说明，不写旧完成标记。
    def test_d05_1_download_only_returns_run_dir_without_marker(self) -> None:
        sample_payload = {"daily": {"date": "2026-08-27", "rows": []}, "data_mode": "sample"}
        with tempfile.TemporaryDirectory() as temporary:
            output_root = Path(temporary) / "archive"
            with (
                patch("jingdezhen_air.workflows.daily_charts.load_sample_payload",
                      return_value=(sample_payload, date(2026, 8, 27))),
                patch("jingdezhen_air.workflows.daily_charts.write_jingdezhen_ganzhou_pm25_difference"),
                patch("jingdezhen_air.workflows.daily_charts.open_output_directory") as opener,
            ):
                result = daily_charts_module.run(
                    parse_daily_args(["--sample", "--download-only", "--output-root", str(output_root)]))
            old_marker = "仅下载" + "完成.txt"
            self.assertFalse((result / old_marker).exists())
            self.assertEqual(sorted(p.name for p in result.iterdir()), ["出图数据.json", "样例说明.txt"])
            opener.assert_not_called()

    # D05-2：模块全部函数与类的文档为中文且不含省略号或旧禁用词。
    def test_d05_2_module_docstrings_are_chinese_and_free_of_placeholders(self) -> None:
        source = Path(daily_charts_module.__file__).read_text(encoding="utf-8")
        tree = ast.parse(source)
        for word in ("正名", "落盘", "锚定", "探针", "物化", "交接容器", "锁死", "契约", "试读", "候选表"):
            self.assertNotIn(word, source, word)
        for node in ast.walk(tree):
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                doc = ast.get_docstring(node) or ""
                label = f"L{node.lineno} {node.name}"
                self.assertTrue(doc.strip(), label)
                self.assertTrue(any("\u4e00" <= ch <= "\u9fff" for ch in doc), label)
                self.assertNotIn("...", doc, label)
                self.assertNotIn("{...}", doc, label)

    # D05-3：只剩下载回调 download_city_update 一个嵌套函数，三个助手已是顶层函数。
    def test_d05_3_only_download_city_update_remains_nested(self) -> None:
        source = Path(daily_charts_module.__file__).read_text(encoding="utf-8")
        tree = ast.parse(source)
        nested: set[str] = set()

        def collect(node: ast.AST, inside_function: bool) -> None:
            for child in ast.iter_child_nodes(node):
                if isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef)):
                    if inside_function and not isinstance(node, ast.ClassDef):
                        nested.add(child.name)
                    collect(child, True)
                elif isinstance(child, ast.ClassDef):
                    collect(child, False)
                else:
                    collect(child, inside_function)

        collect(tree, False)
        self.assertEqual(nested, {"download_city_update"})
        for name in ("_find_dust_column", "_spike_exceeds", "_decimal_to_number"):
            self.assertTrue(callable(getattr(daily_charts_module, name)), name)

    # D05-4：三个新顶层函数的返回值、类型与缺列报错文案与原嵌套函数一致。
    def test_d05_4_extracted_helpers_keep_original_results(self) -> None:
        self.assertIsInstance(_decimal_to_number(Decimal("12.0")), int)
        self.assertEqual(_decimal_to_number(Decimal("12.0")), 12)
        self.assertIsInstance(_decimal_to_number(Decimal("12.5")), float)
        self.assertEqual(_decimal_to_number(Decimal("12.5")), 12.5)
        self.assertTrue(_spike_exceeds(1680.0, 7.0))
        self.assertFalse(_spike_exceeds(1680.0, None))
        self.assertEqual(_find_dust_column(["PM2.5", "PM2.5"], ["基础值", "对比值"], "PM2.5", "对比值"), 1)
        with self.assertRaises(daily_charts_module.DailyChartError) as caught:
            _find_dust_column(["PM2.5"], ["基础值"], "PM2.5", "对比值")
        self.assertEqual(str(caught.exception), "剔沙报表字段“PM2.5/对比值”数量为 0，应为1。")


if __name__ == "__main__":
    unittest.main()
