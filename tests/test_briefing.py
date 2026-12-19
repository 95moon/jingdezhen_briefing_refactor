"""从城市原始报表到回顾文字，分别核对数据读取、人工复核、排名和输出。"""

from __future__ import annotations

import io
import unittest
import json
from contextlib import redirect_stderr, redirect_stdout
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import call, patch

import jingdezhen_air.workflows.launcher as briefing_launcher
import jingdezhen_air.workflows.briefing as generate_briefing

from jingdezhen_air.workflows.briefing import (
    BriefingError,
    CitySummary,
    CountySummary,
    aqi_category,
    calculate_summaries,
    make_county_section,
    format_city_recap_sentence,
    rank_eq,
    merge_reviewed_baseline,
    Observation,
    CITY_NAMES,
    current_year_source_periods,
    parse_args as parse_briefing_args,
    run as run_briefing,
    validate_export_url,
)


class DirectMenuEntryTests(unittest.TestCase):
    # 验证下载菜单直接启动模块。
    def test_download_menu_starts_the_module_without_a_batch_wrapper(self):
        with patch.object(briefing_launcher.subprocess, "run") as run:
            run.return_value.returncode = 7
            self.assertEqual(briefing_launcher.download_center(), 7)
        command = run.call_args.args[0]
        self.assertEqual(command, [str(briefing_launcher.PYTHON), "-X", "utf8", "-m", "jingdezhen_air.workflows.download_center"])
        self.assertEqual(run.call_args.kwargs["cwd"], briefing_launcher.PROJECT)

    # 验证噪声菜单直接启动模块。
    def test_noise_menu_starts_the_module_without_a_batch_wrapper(self):
        with patch.object(briefing_launcher.subprocess, "run") as run:
            run.return_value.returncode = 3
            self.assertEqual(briefing_launcher.noise_briefing(), 3)
        command = run.call_args.args[0]
        self.assertEqual(command, [str(briefing_launcher.PYTHON), "-X", "utf8", "noise_briefing/noise_menu.py"])
        self.assertEqual(run.call_args.kwargs["cwd"], briefing_launcher.PROJECT)


class BriefingCalculationTests(unittest.TestCase):
    # 验证仅下载模式将原件留在子目录。
    def test_briefing_download_only_keeps_downloads_in_subfolder(self) -> None:
        stations = [{"code": "1090A", "name": "测试站"}]

        # 替代城市请求，向本次测试返回城市材料。
        def fake_city_download(**kwargs):
            output_dir = kwargs["output_dir"]
            output_dir.mkdir(parents=True, exist_ok=True)
            path = output_dir / f"city_daily_{kwargs['file_tag']}.xls"
            path.write_bytes(b"xls")
            (output_dir / "national_stations.json").write_text("[]", encoding="utf-8")
            return path, stations

        # 替代区县请求，向测试提供区县报表。
        def fake_county_download(**kwargs):
            output_dir = kwargs["output_dir"]
            output_dir.mkdir(parents=True, exist_ok=True)
            path = output_dir / "county_daily.xls"
            path.write_bytes(b"xls")
            (output_dir / "county_stations.json").write_text("[]", encoding="utf-8")
            return path, [{"code": "county", "name": "测试区县站"}]

        with TemporaryDirectory() as temporary:
            output_root = Path(temporary)
            manual_path = output_root / "manual.json"
            manual_path.write_text(json.dumps({"overrides": [{
                "date": "2026-08-14", "city": "景德镇市", "pollutant": "pm25", "confirmed_value": 8,
            }]}), encoding="utf-8")
            args = parse_briefing_args([
                "--date", "2026-08-14",
                "--output-root", str(output_root),
                "--download-only",
            ])
            with (
                patch("jingdezhen_air.workflows.briefing.download_city_daily_data", side_effect=fake_city_download),
                patch("jingdezhen_air.workflows.briefing.download_county_daily_data", side_effect=fake_county_download),
                patch(
                    "jingdezhen_air.workflows.briefing.read_city_records",
                    return_value={
                        code: [Observation(date(2026, 8, 14), 10.0, 40.0)]
                        for code in CITY_NAMES
                    },
                ),
                patch("jingdezhen_air.workflows.briefing.CITY_DAILY_LEDGER_PATH", output_root / "ledger.json"),
                patch("jingdezhen_air.workflows.briefing.CITY_DAILY_MANUAL_OVERRIDES_PATH", manual_path),
                patch("jingdezhen_air.workflows.briefing.import_excel_manual_overrides"),
                patch("jingdezhen_air.workflows.briefing.missing_city_daily_dates", return_value=[]),
                patch(
                    "jingdezhen_air.workflows.briefing.materialize_city_daily_ledger",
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
                patch("jingdezhen_air.workflows.briefing.apply_manual_corrections", return_value=[]),
                patch(
                    "jingdezhen_air.workflows.briefing.read_county_summaries",
                    return_value=[CountySummary(1, "昌江区", 10.0)],
                ),
                patch("jingdezhen_air.workflows.briefing.update_county_ledger", return_value={}),
                patch(
                    "jingdezhen_air.workflows.briefing.export_city_daily_ledger_excel",
                    return_value=output_root / "ledger.xlsx",
                ),
            ):
                _text, output_dir = run_briefing(args)

            download_dir = output_dir / "下载数据"
            self.assertTrue((download_dir / "city_daily_raw_daily_update.xls").is_file())
            self.assertFalse((download_dir / "city_daily_reviewed.xls").exists())
            self.assertTrue((download_dir / "county_daily.xls").is_file())
            self.assertTrue((output_dir / "下载清单.json").is_file())
            self.assertTrue((output_root / "ledger.json").is_file())
            audit = json.loads((output_dir / "所有地市日数据更新台账记录.json").read_text(encoding="utf-8"))
            self.assertEqual(audit["excel_manual_overrides"][0]["value_before_excel_override"], 10)
            self.assertEqual(audit["excel_manual_overrides"][0]["confirmed_value"], 8)
            self.assertFalse((output_dir / "city_daily_raw.xls").exists())

    # 验证审核导出必须指定审核状态 1。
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

    # 验证审核基线替换历史记录但保留新增日期。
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

    # 验证审核基线不能替换原始段。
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
    # 验证升序排名保留并列。
    def test_rank_eq_ascending_keeps_ties(self) -> None:
        values = [8, 9, 10, 10, 10, 10, 12, 12, 14, 15, 17]
        self.assertEqual(rank_eq(12, values, ascending=True), 7)

    # 验证降序排名保留并列。
    def test_rank_eq_descending_keeps_ties(self) -> None:
        values = [99.5, 99.5, 98.0, 97.5]
        self.assertEqual(rank_eq(99.5, values, ascending=False), 1)
        self.assertEqual(rank_eq(98.0, values, ascending=False), 3)

    # 验证年度统计的舍入和分母符合模板。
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

    # 验证月初上月全部采用原始值。
    def test_month_start_keeps_whole_previous_month_raw(self) -> None:
        reviewed, raw = current_year_source_periods(date(2026, 8, 3))
        self.assertEqual(reviewed, (date(2026, 1, 1), date(2026, 6, 30)))
        self.assertEqual(raw, (date(2026, 7, 1), date(2026, 8, 3)))

    # 验证八日仍使用上月原始值。
    def test_day_eight_still_keeps_previous_month_raw(self) -> None:
        reviewed, raw = current_year_source_periods(date(2026, 8, 8))
        self.assertEqual(reviewed, (date(2026, 1, 1), date(2026, 6, 30)))
        self.assertEqual(raw, (date(2026, 7, 1), date(2026, 8, 8)))

    # 验证九日仍使用上月原始值。
    def test_day_nine_still_keeps_previous_month_raw(self) -> None:
        reviewed, raw = current_year_source_periods(date(2026, 8, 9))
        self.assertEqual(reviewed, (date(2026, 1, 1), date(2026, 6, 30)))
        self.assertEqual(raw, (date(2026, 7, 1), date(2026, 8, 9)))

    # 验证十日切换为上月审核值。
    def test_day_ten_switches_previous_month_to_reviewed(self) -> None:
        reviewed, raw = current_year_source_periods(date(2026, 8, 10))
        self.assertEqual(reviewed, (date(2026, 1, 1), date(2026, 7, 31)))
        self.assertEqual(raw, (date(2026, 8, 1), date(2026, 8, 10)))

    # 验证AQI 等级临界值的归属。
    def test_aqi_category_boundaries(self) -> None:
        self.assertEqual(aqi_category(50), "优")
        self.assertEqual(aqi_category(51), "良")
        self.assertEqual(aqi_category(100), "良")
        self.assertEqual(aqi_category(101), "轻度污染")

    # 验证区县文字符合正式格式。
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

    # 验证城市回顾句含有效内容。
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
        self.assertIn("PM2.5日均值8微克/立方米", format_city_recap_sentence(summary))
        self.assertIn("年均值21.6微克/立方米", format_city_recap_sentence(summary))


class FullSuiteLauncherTests(unittest.TestCase):
    # 验证便携配置引用本机路径。
    def test_portable_forecast_configuration_uses_local_paths(self) -> None:
        with TemporaryDirectory() as temp_name:
            project = Path(temp_name)
            for relative in (
                "forecast_models/city_forecast_model.json",
                "forecast_data/jingdezhen_city_daily.csv",
                "forecast_data/era5_daily.csv",
                "templates/简报模板/briefing_template.docx",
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
                str((project / "templates" / "简报模板" / "briefing_template.docx").resolve()),
            )

    # 验证登录菜单只展示现用平台。
    def test_login_center_only_exposes_active_platforms(self) -> None:
        with (
            patch("jingdezhen_air.workflows.launcher.os.system"),
            patch("jingdezhen_air.workflows.launcher.run_air_login", return_value=0) as air_login,
            patch("jingdezhen_air.workflows.launcher.run_python", return_value=0) as run_python,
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

    # 验证每日套件三项任务共用一个日期。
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
                "prepare_noise_status_for_date",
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

    # 验证周套件追加周图时无需重问日期。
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
                "prepare_noise_status_for_date",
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

    # 验证前置失败时保留成功项并跳过周图。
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
                "prepare_noise_status_for_date",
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

    # 验证只重试队列中失败的任务。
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
                "prepare_noise_status_for_date",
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

    # 验证指定日期传给回顾、短信和日图命令。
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
                    "-m",
                    "jingdezhen_air.workflows.briefing",
                    "--date",
                    "2026-08-09",
                    suppress_auto_open=True,
                ),
                call(
                    "-m",
                    "jingdezhen_forecast.system",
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

            # 替代日图进程，供外层检查实际参数。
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
            "-m",
            "jingdezhen_air.workflows.daily_charts",
            "--date",
            "2026-08-09",
            "--report-date",
            "2026-08-10",
            "--manual-screenshot",
            suppress_auto_open=True,
        )

    # 验证文字短报无需预测资料。
    def test_short_report_suite_task_does_not_require_forecast_materials(self) -> None:
        report_date = date(2026, 8, 11)
        with TemporaryDirectory() as temporary:
            project = Path(temporary)
            state = project / "private" / "storage_state.json"
            state.parent.mkdir(parents=True)
            state.write_text("{}", encoding="utf-8")
            archive_root = project / "每日简报归档"

            # 模拟短报任务，隔离预测资料依赖。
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

    # 验证噪声与周图使用同一历史汇报日。
    def test_noise_and_weekly_helpers_use_same_historical_report_date(self) -> None:
        report_date = date(2026, 7, 20)
        with TemporaryDirectory() as temporary:
            project = Path(temporary)
            noise_root = project / "噪声每日图表归档"
            weekly_root = project / "每周图表归档"
            calls: list[tuple[tuple[str, ...], dict[str, object]]] = []

            # 替代子进程，供用例检查日期和归档参数。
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
                noise_code, _ = briefing_launcher.prepare_noise_status_for_date(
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


class B01ErrorLogTests(unittest.TestCase):
    # 验证错误日志统一由 _record_failure() 写出并打印，main() 按结果写入或清理 ERROR_LOG。
    def test_record_failure_writes_error_log_and_returns_one(self) -> None:
        with TemporaryDirectory() as temporary:
            error_log = Path(temporary) / "private" / "last_briefing_error.txt"
            stderr = io.StringIO()
            try:
                raise BriefingError("尚未找到登录会话。")
            except BriefingError:
                with redirect_stderr(stderr):
                    code = generate_briefing._record_failure(error_log, "生成失败：尚未找到登录会话。")
            self.assertEqual(code, 1)
            self.assertTrue(error_log.is_file())
            content = error_log.read_text(encoding="utf-8")
            self.assertIn("Traceback (most recent call last)", content)
            self.assertIn("BriefingError: 尚未找到登录会话。", content)
            self.assertIn("生成失败：尚未找到登录会话。", stderr.getvalue())

    def test_main_uses_error_log_and_clears_on_success(self) -> None:
        with TemporaryDirectory() as temporary:
            error_log = Path(temporary) / "private" / "last_briefing_error.txt"
            argv = ["--date", "2026-08-27", "--output-root", temporary]
            with (
                patch.object(generate_briefing, "ERROR_LOG", error_log),
                patch.object(generate_briefing, "run",
                             side_effect=BriefingError("所有地市日数据更新台账缺少2026-08-27，已停止计算。")),
                redirect_stderr(io.StringIO()),
            ):
                failure_code = generate_briefing.main(argv)
            self.assertEqual(failure_code, 1)
            self.assertTrue(error_log.is_file())
            self.assertIn("所有地市日数据更新台账缺少2026-08-27", error_log.read_text(encoding="utf-8"))
            with (
                patch.object(generate_briefing, "ERROR_LOG", error_log),
                patch.object(generate_briefing, "run", return_value=("一、空气质量回顾", Path(temporary))),
                redirect_stdout(io.StringIO()),
            ):
                success_code = generate_briefing.main(argv)
            self.assertEqual(success_code, 0)
            self.assertFalse(error_log.exists())


if __name__ == "__main__":
    unittest.main()
