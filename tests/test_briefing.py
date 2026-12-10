from __future__ import annotations

import unittest
import json
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import call, patch

import briefing_launcher

from generate_briefing import (
    BriefingError,
    CitySummary,
    CountySummary,
    aqi_category,
    calculate_summaries,
    make_county_section,
    make_sentence,
    rank_eq,
    merge_reviewed_baseline,
    Observation,
    CITY_NAMES,
    current_year_source_periods,
    parse_args as parse_briefing_args,
    run as run_briefing,
    validate_export_url,
)


# [BEGINNER-GUIDE] 类 DirectMenuEntryTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class DirectMenuEntryTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_download_menu_starts_the_module_without_a_batch_wrapper()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、object()、download_center()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_download_menu_starts_the_module_without_a_batch_wrapper(self):
        with patch.object(briefing_launcher.subprocess, "run") as run:
            run.return_value.returncode = 7
            self.assertEqual(briefing_launcher.download_center(), 7)
        command = run.call_args.args[0]
        self.assertEqual(command, [str(briefing_launcher.PYTHON), "-X", "utf8", "download_center.py"])
        self.assertEqual(run.call_args.kwargs["cwd"], briefing_launcher.PROJECT)

    # [BEGINNER-GUIDE] 函数 test_noise_menu_starts_the_module_without_a_batch_wrapper()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、object()、noise_briefing()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noise_menu_starts_the_module_without_a_batch_wrapper(self):
        with patch.object(briefing_launcher.subprocess, "run") as run:
            run.return_value.returncode = 3
            self.assertEqual(briefing_launcher.noise_briefing(), 3)
        command = run.call_args.args[0]
        self.assertEqual(command, [str(briefing_launcher.PYTHON), "-X", "utf8", "noise_briefing/noise_menu.py"])
        self.assertEqual(run.call_args.kwargs["cwd"], briefing_launcher.PROJECT)


# [BEGINNER-GUIDE] 类 BriefingCalculationTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class BriefingCalculationTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_briefing_download_only_keeps_downloads_in_subfolder()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 mkdir()、write_bytes()、write_text()、TemporaryDirectory()、Path()、parse_briefing_args()、assertTrue()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：多个值组成的元组。
    def test_briefing_download_only_keeps_downloads_in_subfolder(self) -> None:
        stations = [{"code": "1090A", "name": "测试站"}]

        # [BEGINNER-GUIDE] 函数 fake_city_download()
        # 内部流程：主要使用 mkdir()、write_bytes()、write_text()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：可能返回：多个值组成的元组。
        def fake_city_download(**kwargs):
            output_dir = kwargs["output_dir"]
            output_dir.mkdir(parents=True, exist_ok=True)
            path = output_dir / f"city_daily_{kwargs['file_tag']}.xls"
            path.write_bytes(b"xls")
            (output_dir / "national_stations.json").write_text("[]", encoding="utf-8")
            return path, stations

        # [BEGINNER-GUIDE] 函数 fake_county_download()
        # 内部流程：主要使用 mkdir()、write_bytes()、write_text()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：可能返回：多个值组成的元组。
        def fake_county_download(**kwargs):
            output_dir = kwargs["output_dir"]
            output_dir.mkdir(parents=True, exist_ok=True)
            path = output_dir / "county_daily.xls"
            path.write_bytes(b"xls")
            (output_dir / "county_stations.json").write_text("[]", encoding="utf-8")
            return path, [{"code": "county", "name": "测试区县站"}]

        with TemporaryDirectory() as temporary:
            output_root = Path(temporary)
            args = parse_briefing_args([
                "--date", "2026-08-14",
                "--output-root", str(output_root),
                "--download-only",
            ])
            with (
                patch("generate_briefing.download_city_daily_data", side_effect=fake_city_download),
                patch("generate_briefing.download_county_daily_data", side_effect=fake_county_download),
                patch(
                    "generate_briefing.read_city_records",
                    return_value={
                        code: [Observation(date(2026, 8, 14), 10.0, 40.0)]
                        for code in CITY_NAMES
                    },
                ),
                patch("generate_briefing.monthly_review_refresh_required", return_value=False),
                patch("generate_briefing.missing_city_daily_dates", return_value=[]),
                patch("generate_briefing.save_ledger"),
                patch("generate_briefing.merge_city_daily_source", return_value={}),
                patch(
                    "generate_briefing.materialize_city_daily_ledger",
                    return_value={
                        city: {
                            date(2026, 8, 14): {
                                "pm25": 10.0,
                                "o3": 80.0,
                                "aqi": 40.0,
                            }
                        }
                        for city in CITY_NAMES.values()
                    },
                ),
                patch("generate_briefing.apply_manual_corrections", return_value=[]),
                patch(
                    "generate_briefing.read_county_summaries",
                    return_value=[CountySummary(1, "昌江区", 10.0)],
                ),
                patch("generate_briefing.update_county_ledger", return_value={}),
                patch(
                    "generate_briefing.export_city_daily_ledger_excel",
                    return_value=output_root / "ledger.xlsx",
                ),
            ):
                _text, output_dir = run_briefing(args)

            download_dir = output_dir / "下载数据"
            self.assertTrue((download_dir / "city_daily_raw_daily_update.xls").is_file())
            self.assertFalse((download_dir / "city_daily_reviewed.xls").exists())
            self.assertTrue((download_dir / "county_daily.xls").is_file())
            self.assertTrue((output_dir / "下载清单.json").is_file())
            self.assertFalse((output_dir / "city_daily_raw.xls").exists())

    # [BEGINNER-GUIDE] 函数 test_reviewed_export_requires_verity_state_one()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 validate_export_url()、assertRaises()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_reviewed_export_requires_verity_state_one(self):
        base = (
            "http://example.test/export?sdtDate=2026-01-01&edtDate=2026-06-30&"
            "StationCode=1090A%252C1147A&NsType=2&VerityState="
        )
        validate_export_url(
            base + "1", start_date=date(2026, 1, 1), end_date=date(2026, 6, 30),
            national_codes=["1090A", "1147A"], verity_state="1",
        )
        with self.assertRaises(BriefingError):
            validate_export_url(
                base + "0", start_date=date(2026, 1, 1), end_date=date(2026, 6, 30),
                national_codes=["1090A", "1147A"], verity_state="1",
            )

    # [BEGINNER-GUIDE] 函数 test_reviewed_baseline_replaces_portal_history_but_not_new_day()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 merge_reviewed_baseline()、assertEqual()、Observation()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_reviewed_baseline_replaces_portal_history_but_not_new_day(self):
        portal = {code: [] for code in CITY_NAMES}
        baseline = {code: [] for code in CITY_NAMES}
        portal["360200"] = [
            Observation(date(2026, 7, 15), 10, 30),
            Observation(date(2026, 7, 16), 8, 28),
        ]
        baseline["360200"] = [Observation(date(2026, 7, 15), 5, 25)]
        merged, cutoff = merge_reviewed_baseline(portal, baseline)
        self.assertEqual(cutoff, date(2026, 7, 15))
        self.assertEqual([x.pm25 for x in merged["360200"]], [5, 8])

    # [BEGINNER-GUIDE] 函数 test_reviewed_baseline_cannot_replace_raw_period()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 merge_reviewed_baseline()、assertIsNone()、assertEqual()、Observation()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_reviewed_baseline_cannot_replace_raw_period(self):
        portal = {code: [] for code in CITY_NAMES}
        baseline = {code: [] for code in CITY_NAMES}
        portal["360200"] = [Observation(date(2026, 7, 15), 8, 28)]
        baseline["360200"] = [Observation(date(2026, 7, 15), 5, 25)]
        merged, cutoff = merge_reviewed_baseline(
            portal,
            baseline,
            replace_through=date(2026, 6, 30),
        )
        self.assertIsNone(cutoff)
        self.assertEqual([x.pm25 for x in merged["360200"]], [8])
    # [BEGINNER-GUIDE] 函数 test_rank_eq_ascending_keeps_ties()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、rank_eq()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_rank_eq_ascending_keeps_ties(self) -> None:
        values = [8, 9, 10, 10, 10, 10, 12, 12, 14, 15, 17]
        self.assertEqual(rank_eq(12, values, ascending=True), 7)

    # [BEGINNER-GUIDE] 函数 test_rank_eq_descending_keeps_ties()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、rank_eq()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_rank_eq_descending_keeps_ties(self) -> None:
        values = [99.5, 99.5, 98.0, 97.5]
        self.assertEqual(rank_eq(99.5, values, ascending=False), 1)
        self.assertEqual(rank_eq(98.0, values, ascending=False), 3)

    # [BEGINNER-GUIDE] 函数 test_annual_summary_matches_excel_template_rounding_and_denominator()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 calculate_summaries()、assertEqual()、Observation()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_annual_summary_matches_excel_template_rounding_and_denominator(self) -> None:
        records = {}
        for code in CITY_NAMES:
            records[code] = [
                Observation(date(2026, 1, 1), 9.2, None),
                Observation(date(2026, 1, 2), 9.3, 50.0),
            ]
        summaries = calculate_summaries(
            records,
            start_date=date(2026, 1, 1),
            end_date=date(2026, 1, 2),
        )
        target = summaries[0]
        self.assertEqual(target.annual_pm25_mean, 9.2)
        self.assertEqual(target.good_rate, 50.0)
        self.assertEqual(target.aqi_valid_days, 1)
        self.assertEqual(target.annual_pm25_rank, 1)

    # [BEGINNER-GUIDE] 函数 test_month_start_keeps_whole_previous_month_raw()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 current_year_source_periods()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_month_start_keeps_whole_previous_month_raw(self) -> None:
        reviewed, raw = current_year_source_periods(date(2026, 8, 3))
        self.assertEqual(reviewed, (date(2026, 1, 1), date(2026, 6, 30)))
        self.assertEqual(raw, (date(2026, 7, 1), date(2026, 8, 3)))

    # [BEGINNER-GUIDE] 函数 test_day_eight_still_keeps_previous_month_raw()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 current_year_source_periods()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_day_eight_still_keeps_previous_month_raw(self) -> None:
        reviewed, raw = current_year_source_periods(date(2026, 8, 8))
        self.assertEqual(reviewed, (date(2026, 1, 1), date(2026, 6, 30)))
        self.assertEqual(raw, (date(2026, 7, 1), date(2026, 8, 8)))

    # [BEGINNER-GUIDE] 函数 test_day_nine_still_keeps_previous_month_raw()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 current_year_source_periods()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_day_nine_still_keeps_previous_month_raw(self) -> None:
        reviewed, raw = current_year_source_periods(date(2026, 8, 9))
        self.assertEqual(reviewed, (date(2026, 1, 1), date(2026, 6, 30)))
        self.assertEqual(raw, (date(2026, 7, 1), date(2026, 8, 9)))

    # [BEGINNER-GUIDE] 函数 test_day_ten_switches_previous_month_to_reviewed()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 current_year_source_periods()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_day_ten_switches_previous_month_to_reviewed(self) -> None:
        reviewed, raw = current_year_source_periods(date(2026, 8, 10))
        self.assertEqual(reviewed, (date(2026, 1, 1), date(2026, 7, 31)))
        self.assertEqual(raw, (date(2026, 8, 1), date(2026, 8, 10)))

    # [BEGINNER-GUIDE] 函数 test_aqi_category_boundaries()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、aqi_category()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_aqi_category_boundaries(self) -> None:
        self.assertEqual(aqi_category(50), "优")
        self.assertEqual(aqi_category(51), "良")
        self.assertEqual(aqi_category(100), "良")
        self.assertEqual(aqi_category(101), "轻度污染")

    # [BEGINNER-GUIDE] 函数 test_county_section_matches_official_format()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、CountySummary()、make_county_section()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_county_section_matches_official_format(self) -> None:
        counties = [
            CountySummary(rank=1, county="浮梁县", pm25=4.0),
            CountySummary(rank=2, county="乐平市", pm25=5.0),
            CountySummary(rank=3, county="珠山区", pm25=7.0),
            CountySummary(rank=4, county="昌江区", pm25=8.0),
        ]
        self.assertEqual(
            make_county_section(counties),
            "二、昨日PM2.5县（市、区）排名\n"
            "1、浮梁县：4微克/立方米\n"
            "2、乐平市：5微克/立方米\n"
            "3、珠山区：7微克/立方米\n"
            "4、昌江区：8微克/立方米",
        )

    # [BEGINNER-GUIDE] 函数 test_city_sentence_is_not_empty()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 CitySummary()、assertIn()、make_sentence()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_city_sentence_is_not_empty(self) -> None:
        summary = CitySummary(
            city_code="360200",
            city="景德镇市",
            row_count=200,
            first_date="2026-01-01",
            last_date="2026-07-19",
            pm25_valid_days=200,
            aqi_valid_days=200,
            good_days=199,
            target_pm25=8.0,
            target_aqi=33.0,
            annual_pm25_mean=21.58,
            good_rate=99.5,
            target_pm25_rank=2,
            annual_pm25_rank=2,
            good_rate_rank=1,
        )
        self.assertIn("PM2.5日均值8微克/立方米", make_sentence(summary))
        self.assertIn("年均值21.6微克/立方米", make_sentence(summary))


# [BEGINNER-GUIDE] 类 FullSuiteLauncherTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class FullSuiteLauncherTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_portable_forecast_configuration_uses_local_paths()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、write_text()、assertEqual()、loads()、mkdir()、write_bytes()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_portable_forecast_configuration_uses_local_paths(self) -> None:
        with TemporaryDirectory() as temp_name:
            project = Path(temp_name)
            for relative in (
                "forecast_models/city_forecast_model.json",
                "forecast_data/jingdezhen_city_daily.csv",
                "forecast_data/era5_daily.csv",
                "templates/briefing_template.docx",
            ):
                path = project / relative
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(b"test")
            api_key = project / "my-api-key.csv"
            api_key.write_text("key,endpoint\n", encoding="utf-8")
            with (
                patch.object(briefing_launcher, "PROJECT", project),
                patch.object(briefing_launcher, "pause"),
                patch("builtins.input", return_value=f'"{api_key}"'),
            ):
                result = briefing_launcher.configure_forecast_api()

            self.assertEqual(result, 0)
            settings = json.loads(
                (project / "private" / "forecast_settings.json").read_text(
                    encoding="utf-8"
                )
            )
            self.assertEqual(settings["api_key_csv"], str(api_key.resolve()))
            self.assertEqual(
                settings["template"],
                str((project / "templates" / "briefing_template.docx").resolve()),
            )

    # [BEGINNER-GUIDE] 函数 test_login_center_only_exposes_active_platforms()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、assert_called_once_with()、assertFalse()、patch()、login_center()、any()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_login_center_only_exposes_active_platforms(self) -> None:
        with (
            patch("briefing_launcher.os.system"),
            patch("briefing_launcher.run_air_login", return_value=0) as air_login,
            patch("briefing_launcher.run_python", return_value=0) as run_python,
            patch("builtins.input", side_effect=["1", "", "0"]),
        ):
            code = briefing_launcher.login_center()

        self.assertEqual(code, 0)
        air_login.assert_called_once_with()
        run_python.assert_called_once_with(
            "noise_briefing/noise_menu.py", "--login-audit"
        )
        self.assertFalse(
            any("--login-source" in str(item) for item in run_python.call_args_list)
        )

    # [BEGINNER-GUIDE] 函数 test_daily_suite_runs_three_independent_tasks_with_one_date()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、Path()、assertEqual()、assert_called_once_with()、object()、run_full_suite()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_suite_runs_three_independent_tasks_with_one_date(self) -> None:
        report_date = date(2026, 8, 10)
        short_report_dir = Path("short-report")
        chart_dir = Path("daily-charts")
        noise_dir = Path("noise")
        with (
            patch.object(
                briefing_launcher,
                "generate_short_report_for_date",
                return_value=(0, short_report_dir),
            ) as short_report,
            patch.object(
                briefing_launcher,
                "generate_daily_charts_for_date",
                return_value=(0, chart_dir),
            ) as charts,
            patch.object(
                briefing_launcher,
                "generate_noise_briefing_for_date",
                return_value=(0, noise_dir),
            ) as noise,
            patch.object(briefing_launcher, "ensure_air_session", return_value=0),
            patch.object(briefing_launcher, "open_output_directory") as opener,
        ):
            result = briefing_launcher.run_full_suite(
                report_date, include_weekly=False
            )

        self.assertEqual(result, 0)
        for runner in (short_report, charts, noise):
            runner.assert_called_once_with(report_date, suppress_auto_open=True)
        opener.assert_called_once_with(chart_dir)

    # [BEGINNER-GUIDE] 函数 test_weekly_suite_adds_weekly_stage_without_another_prompt()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertEqual()、assert_not_called()、assert_called_once_with()、object()、patch()、run_full_suite()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_weekly_suite_adds_weekly_stage_without_another_prompt(self) -> None:
        report_date = date(2026, 8, 10)
        with (
            patch.object(
                briefing_launcher,
                "generate_short_report_for_date",
                return_value=(0, Path("short-report")),
            ),
            patch.object(
                briefing_launcher,
                "generate_daily_charts_for_date",
                return_value=(0, Path("daily-charts")),
            ),
            patch.object(
                briefing_launcher,
                "generate_noise_briefing_for_date",
                return_value=(0, Path("noise")),
            ),
            patch.object(
                briefing_launcher,
                "generate_weekly_charts_for_date",
                return_value=(0, Path("weekly")),
            ) as weekly,
            patch.object(briefing_launcher, "ensure_air_session", return_value=0),
            patch.object(briefing_launcher, "open_output_directory") as opener,
            patch("builtins.input") as input_mock,
        ):
            result = briefing_launcher.run_full_suite(
                report_date, include_weekly=True
            )

        self.assertEqual(result, 0)
        input_mock.assert_not_called()
        weekly.assert_called_once_with(report_date, suppress_auto_open=True)
        opener.assert_called_once_with(Path("weekly"))

    # [BEGINNER-GUIDE] 函数 test_weekly_suite_preserves_partial_success_and_skips_weekly()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、Path()、assertEqual()、assert_not_called()、assert_called_once_with()、object()、run_full_suite()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_weekly_suite_preserves_partial_success_and_skips_weekly(self) -> None:
        report_date = date(2026, 8, 10)
        chart_dir = Path("daily-charts")
        failed_noise_dir = Path("failed-noise")
        with (
            patch.object(
                briefing_launcher,
                "generate_short_report_for_date",
                return_value=(0, Path("short-report")),
            ),
            patch.object(
                briefing_launcher,
                "generate_daily_charts_for_date",
                return_value=(0, chart_dir),
            ),
            patch.object(
                briefing_launcher,
                "generate_noise_briefing_for_date",
                return_value=(7, failed_noise_dir),
            ),
            patch.object(
                briefing_launcher, "generate_weekly_charts_for_date"
            ) as weekly,
            patch.object(briefing_launcher, "ensure_air_session", return_value=0),
            patch.object(briefing_launcher, "open_output_directory") as opener,
        ):
            result = briefing_launcher.run_full_suite(
                report_date, include_weekly=True
            )

        self.assertEqual(result, 7)
        weekly.assert_not_called()
        opener.assert_called_once_with(chart_dir)

    # [BEGINNER-GUIDE] 函数 test_daily_suite_retries_only_failed_task_from_queue()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertEqual()、assert_called_once_with()、object()、run_full_suite()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_suite_retries_only_failed_task_from_queue(self) -> None:
        report_date = date(2026, 8, 10)
        with (
            patch.object(
                briefing_launcher,
                "generate_short_report_for_date",
                side_effect=[(3, Path("failed-short")), (0, Path("short-report"))],
            ) as short_report,
            patch.object(
                briefing_launcher,
                "generate_daily_charts_for_date",
                return_value=(0, Path("daily-charts")),
            ) as charts,
            patch.object(
                briefing_launcher,
                "generate_noise_briefing_for_date",
                return_value=(0, Path("noise")),
            ) as noise,
            patch.object(briefing_launcher, "ensure_air_session", return_value=0),
            patch.object(briefing_launcher, "open_output_directory"),
        ):
            result = briefing_launcher.run_full_suite(
                report_date, include_weekly=False
            )

        self.assertEqual(result, 0)
        self.assertEqual(short_report.call_count, 2)
        charts.assert_called_once_with(report_date, suppress_auto_open=True)
        noise.assert_called_once_with(report_date, suppress_auto_open=True)

    # [BEGINNER-GUIDE] 函数 test_explicit_report_date_reaches_recap_sms_and_daily_chart_cli()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertEqual()、assert_called_once_with()、object()、generate_recap_and_sms()、TemporaryDirectory()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：计算结果。
    def test_explicit_report_date_reaches_recap_sms_and_daily_chart_cli(self) -> None:
        report_date = date(2026, 8, 10)
        with patch.object(briefing_launcher, "run_python", return_value=0) as runner:
            result = briefing_launcher.generate_recap_and_sms(
                report_date, suppress_auto_open=True
            )

        self.assertEqual(result, 0)
        self.assertEqual(
            runner.call_args_list,
            [
                call(
                    "generate_briefing.py",
                    "--date",
                    "2026-08-09",
                    suppress_auto_open=True,
                ),
                call(
                    "forecast_system.py",
                    "sms",
                    "--reference-date",
                    "2026-08-10",
                    suppress_auto_open=True,
                ),
            ],
        )

        with TemporaryDirectory() as temporary:
            project = Path(temporary)
            state = project / "private" / "storage_state.json"
            state.parent.mkdir(parents=True)
            state.write_text("{}", encoding="utf-8")
            chart_root = project / "每日图表归档"

            # [BEGINNER-GUIDE] 函数 fake_daily_chart()
            # 内部流程：主要使用 mkdir()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
            # 返回结果：可能返回：计算结果。
            def fake_daily_chart(*arguments: str, **kwargs: object) -> int:
                (chart_root / report_date.isoformat() / "20260810_120000").mkdir(
                    parents=True
                )
                return 0

            with (
                patch.object(briefing_launcher, "PROJECT", project),
                patch.object(briefing_launcher, "DAILY_CHART_ROOT", chart_root),
                patch.object(
                    briefing_launcher,
                    "run_python",
                    side_effect=fake_daily_chart,
                ) as daily_runner,
            ):
                code, output_dir = briefing_launcher.generate_daily_charts_for_date(
                    report_date, suppress_auto_open=True
                )

        self.assertEqual(code, 0)
        self.assertEqual(output_dir, chart_root / "2026-08-10" / "20260810_120000")
        daily_runner.assert_called_once_with(
            "generate_daily_charts.py",
            "--date",
            "2026-08-09",
            "--report-date",
            "2026-08-10",
            "--manual-screenshot",
            suppress_auto_open=True,
        )

    # [BEGINNER-GUIDE] 函数 test_short_report_suite_task_does_not_require_forecast_materials()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertEqual()、assert_called_once_with()、TemporaryDirectory()、Path()、mkdir()、write_text()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：计算结果。
    def test_short_report_suite_task_does_not_require_forecast_materials(self) -> None:
        report_date = date(2026, 8, 11)
        with TemporaryDirectory() as temporary:
            project = Path(temporary)
            state = project / "private" / "storage_state.json"
            state.parent.mkdir(parents=True)
            state.write_text("{}", encoding="utf-8")
            archive_root = project / "每日简报归档"

            # [BEGINNER-GUIDE] 函数 fake_short_report()
            # 内部流程：主要使用 mkdir()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
            # 返回结果：可能返回：计算结果。
            def fake_short_report(*_args: object, **_kwargs: object) -> int:
                (archive_root / report_date.isoformat()).mkdir(parents=True)
                return 0

            with (
                patch.object(briefing_launcher, "PROJECT", project),
                patch.object(briefing_launcher, "DAILY_BRIEFING_ROOT", archive_root),
                patch.object(
                    briefing_launcher,
                    "generate_recap_and_sms",
                    side_effect=fake_short_report,
                ) as generator,
            ):
                code, output_dir = briefing_launcher.generate_short_report_for_date(
                    report_date, suppress_auto_open=True
                )

        self.assertEqual(code, 0)
        self.assertEqual(output_dir, archive_root / "2026-08-11")
        generator.assert_called_once_with(
            report_date, suppress_auto_open=True
        )

    # [BEGINNER-GUIDE] 函数 test_noise_and_weekly_helpers_use_same_historical_report_date()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、assertEqual()、next()、assertIn()、assertNotIn()、assertTrue()、TemporaryDirectory()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：计算结果。
    def test_noise_and_weekly_helpers_use_same_historical_report_date(self) -> None:
        report_date = date(2026, 7, 20)
        with TemporaryDirectory() as temporary:
            project = Path(temporary)
            noise_root = project / "噪声每日图表归档"
            weekly_root = project / "每周图表归档"
            calls: list[tuple[tuple[str, ...], dict[str, object]]] = []

            # [BEGINNER-GUIDE] 函数 fake_run()
            # 内部流程：主要使用 append()、mkdir()、write_text()；真实执行顺序由下面的条件分支和提前返回决定。
            # 返回结果：可能返回：计算结果。
            def fake_run(*arguments: str, **kwargs: object) -> int:
                calls.append((arguments, kwargs))
                if arguments[0] == "noise_briefing/noise_menu.py":
                    (noise_root / "2026-07-20" / "20260720_120000").mkdir(
                        parents=True
                    )
                elif "--download-only" in arguments:
                    run_dir = weekly_root / "2026-07-20" / "20260720_130000"
                    (run_dir / "原始数据").mkdir(parents=True)
                    (run_dir / "数据准备完成.txt").write_text(
                        "完成\n", encoding="utf-8"
                    )
                return 0

            with (
                patch.object(briefing_launcher, "PROJECT", project),
                patch.object(briefing_launcher, "NOISE_DAILY_ROOT", noise_root),
                patch.object(briefing_launcher, "WEEKLY_CHART_ROOT", weekly_root),
                patch.object(briefing_launcher, "run_python", side_effect=fake_run),
            ):
                noise_code, _ = briefing_launcher.generate_noise_briefing_for_date(
                    report_date, suppress_auto_open=True
                )
                weekly_code, _ = briefing_launcher.generate_weekly_charts_for_date(
                    report_date, suppress_auto_open=True
                )

        self.assertEqual((noise_code, weekly_code), (0, 0))
        noise_call = next(
            arguments
            for arguments, _kwargs in calls
            if arguments[0] == "noise_briefing/noise_menu.py"
        )
        self.assertIn("--download-only", noise_call)
        self.assertNotIn("--download-and-generate", noise_call)
        self.assertTrue(
            all(
                "2026-07-20" in arguments
                for arguments, _kwargs in calls
            )
        )
        self.assertTrue(
            all(kwargs == {"suppress_auto_open": True} for _args, kwargs in calls)
        )


if __name__ == "__main__":
    unittest.main()
