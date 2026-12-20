"""复查日期边界、异常处理和失败后的行为，尤其留意跨年和闰日。"""

# 标准库
import json
import os
import subprocess
import sys
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path
from unittest.mock import Mock, patch

# 第三方库
from openpyxl import Workbook
from playwright.sync_api import Error as PlaywrightError

# 项目内部模块
import jingdezhen_air.workflows.launcher as briefing_launcher
import jingdezhen_air.workflows.daily_charts as daily
import noise_briefing.noise_download as noise_download
import noise_briefing.noise_generate as noise_generate
import noise_briefing.noise_menu as noise_menu
import noise_briefing.source_noise_download as source_noise
import jingdezhen_air.storage.station_hourly as hourly
from noise_briefing.report_rules import parse_noise_level
from jingdezhen_air.common.organize_daily_archives import ArchiveOrganizer
from jingdezhen_air.common.runtime_tools import find_node_executable


PROJECT = Path(__file__).resolve().parents[1]
NIGHT_HEADERS = ("站点", "站点类型", "数据时间", "Ln(dB)", "夜间等效声级是否达标")


# 把指定测试行写成临时工作簿。
def write_xlsx(path, rows, sheet_name="Sheet"):
    workbook = Workbook()
    try:
        workbook.active.title = sheet_name
        for row in rows:
            workbook.active.append(row)
        workbook.save(path)
    finally:
        workbook.close()


# 调用 Node 脚本并收集测试结果。
def run_node(script, *args, extra_env=None):
    node = find_node_executable()
    if not node or not (PROJECT / "chart_runtime/node_modules/@oai/artifact-tool").is_dir():
        raise unittest.SkipTest("缺少 Node 或工作簿运行库")
    return subprocess.run(
        [node, str(PROJECT / "chart_runtime" / script), *map(str, args)],
        cwd=PROJECT, timeout=180, encoding="utf-8", errors="replace", capture_output=True,
        env={**os.environ, "JINGDEZHEN_SUPPRESS_AUTO_OPEN": "1", **(extra_env or {})})


class Batch8DailyTests(unittest.TestCase):
    # 验证闰日查询使用有效的上年日期。
    def test_query_uses_valid_prior_date_for_leap_day(self):
        page, scope = Mock(), Mock()
        fields = {}

        # 替代定位操作，记录查询中实际使用的条件。
        def locate(selector):
            if selector not in fields:
                field = Mock()
                field.count.return_value = 0 if selector == 'input[name="VerityState"]' else 1
                field.fill.side_effect = lambda value: setattr(field.input_value, "return_value", value)
                fields[selector] = field
            return fields[selector]

        scope.locator.side_effect = locate
        scope.evaluate.side_effect = [None, "https://example.test/daily.xls", None]
        page.context.request.get.return_value.body.return_value = bytes.fromhex("D0CF11E0A1B11AE1")
        with tempfile.TemporaryDirectory() as folder, patch.object(daily, "_wait_for_report_idle"), patch.object(daily, "_set_hidden"):
            result = daily._query_and_export(
                page=page, scope=scope, output_path=Path(folder) / "daily.xls",
                start_date=date(2024, 2, 29), end_date=date(2024, 3, 1), verity_state="1")
            self.assertTrue(result.is_file())
        fields["#sdtCompareDate"].fill.assert_called_once_with("2023-02-28")
        fields["#edtCompareDate"].fill.assert_called_once_with("2023-03-01")
        page.remove_listener.assert_called_once()
        page.context.remove_listener.assert_called_once()

    # 验证页面探测失败可重试，超时保留最终错误。
    def test_report_wait_retries_failed_probes_and_reports_final_error(self):
        page = Mock()
        error = PlaywrightError("iframe 导航中")
        page.locator.side_effect = [error, Mock(**{"count.return_value": 0})]
        page.get_by_text.return_value.count.return_value = 0
        with patch.object(daily.time_module, "monotonic", side_effect=[0, 1, 2]):
            daily._wait_for_report_idle(page, page)
        self.assertEqual(page.locator.call_count, 2)
        page.locator.side_effect = error
        for report_scope in (page, Mock(**{"locator.side_effect": error})):
            # 父页面无忙碌提示仍不能代替缺失的报表框架观察。
            if report_scope is not page:
                page.locator.side_effect = None
                page.locator.return_value.count.return_value = 0
            with patch.object(daily.time_module, "monotonic", side_effect=[0, 1, 241]):
                with self.assertRaisesRegex(daily.DailyChartError, "无法检查") as failure:
                    daily._wait_for_report_idle(page, report_scope)
            self.assertIs(failure.exception.__cause__, error)

    # 验证只有浏览器操作错误才能触发强制点击。
    def test_force_click_only_handles_browser_errors(self):
        locator = Mock()
        locator.click.side_effect = [PlaywrightError("遮罩"), None]
        daily._click_with_force_fallback(locator, timeout=4000)
        self.assertEqual(locator.click.call_count, 2)
        self.assertEqual(locator.click.call_args.kwargs, {"force": True, "timeout": 4000})
        locator.reset_mock()
        locator.click.side_effect = TypeError("bad caller")
        with self.assertRaises(TypeError):
            daily._click_with_force_fallback(locator, timeout=4000)
        self.assertEqual(locator.click.call_count, 1)

    # 验证导入时保护未改动的空白和其他年份的值。
    def test_excel_import_protects_blank_untouched_and_other_year_values(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            workbook, ledger, corrections, overrides = (root / name for name in (
                "人工.xlsx", "ledger.json", "corrections.json", "overrides.json",
            ))
            headers = ["城市", "日期", "有效PM2.5", "有效O3", "有效AQI", "人工修改说明"]
            city = "景德镇市"
            days = ("2025-12-31", "2026-01-01", "2026-01-02", "2026-01-03")
            initial = [
                {"city": city, "date": day, "pollutant": "pm25", "confirmed_value": 50, "note": "原确认",
                 "imported_at": "original"} for day in days
            ]
            ledger.write_text(json.dumps({"records": {city: {
                day: {"raw": {"values": {"pm25": 30, "o3": 60, "aqi": 35}}} for day in days
            }}}), encoding="utf-8")
            corrections.write_text('{"corrections":[]}', encoding="utf-8")
            overrides.write_text(json.dumps({"overrides": initial, "change_history": []}), encoding="utf-8")
            script = "ledger_export_runtime/import_city_daily_manual_overrides.mjs"
            env = dict(zip(
                ("CITY_LEDGER_XLSX", "CITY_LEDGER_JSON", "CITY_CORRECTIONS_JSON", "CITY_MANUAL_OVERRIDES_JSON"),
                map(str, (workbook, ledger, corrections, overrides)),
            ))
            good = [
                [city, days[1], None, 0, None, "明确确认臭氧"],
                [city, days[2], 50, None, None, "原确认"],
                [city, days[3], 30, None, None, None],
            ]
            write_xlsx(workbook, [headers, *good, [city, "2026-01-04", "坏值"]], "所有地市日数据更新")
            before = overrides.read_bytes()
            rejected = run_node(script, extra_env=env)
            self.assertNotEqual(rejected.returncode, 0)
            self.assertIn("不是有效数值", rejected.stderr)
            self.assertEqual(overrides.read_bytes(), before)
            write_xlsx(workbook, [headers, *good], "所有地市日数据更新")
            result = run_node(script, extra_env=env)
            self.assertEqual(result.returncode, 0, result.stderr)
            saved = json.loads(overrides.read_text(encoding="utf-8"))
            self.assertEqual(saved["overrides"][:3], initial[:3])
            self.assertEqual(saved["overrides"][-1]["confirmed_value"], 0)
            self.assertEqual(len(saved["change_history"]), 2)


class Batch8NoiseTests(unittest.TestCase):
    # 验证考核日期兼容闰日和年末。
    def test_assessment_handles_leap_day_and_year_end(self):
        with patch.object(noise_download, "download_station_range", side_effect=lambda *args, **kw: Path(args[4])) as download:
            leap = noise_download.download_assessment_ranges(Mock(), date(2024, 3, 1), Path("."))
            self.assertEqual(len(leap), 3)
            self.assertEqual(download.call_args.args[1:3], (date(2023, 3, 1), date(2023, 12, 31)))
            download.reset_mock()
            year_end = noise_download.download_assessment_ranges(Mock(), date(2027, 1, 1), Path("."))
            self.assertEqual(len(year_end), 2)
            self.assertEqual(download.call_count, 2)
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for filename in year_end + [Path("功能区年报_审核_2026.xlsx")]:
                (root / filename).touch()
            self.assertIsNone(noise_generate.find_noise_assessment_files(root, date(2026, 12, 31))[-1])

    # 验证零声级和允许的观测标记得到正确解析。
    def test_noise_level_keeps_zero_and_observed_marker(self):
        self.assertEqual([parse_noise_level(value) for value in ("56(R)", "56（R）", 0)], [56, 56, 0])
        self.assertEqual([parse_noise_level(value) for value in ("—", "缺测56", "56(X)", float("inf"))], [None] * 4)
        matrix = [(), (), ("景德镇市", *([0] * 19), "—", 0)]
        with self.assertRaisesRegex(noise_generate.GenerateError, "景德镇市.*夜间达标率无效"):
            noise_generate.build_annual_noise_ranking_payload(matrix)

    # 验证损坏的声源台账保持原样。
    def test_corrupt_source_ledger_remains_unmodified(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            report = root / "声源.xlsx"
            write_xlsx(report, [
                ["录音开始时间", "站点名称", "声源小类别"],
                ["2026-01-01 23:00:00", "景兴大道", "交通噪声"],
            ])
            ledger = root / "source.json"
            ledger.write_bytes(b"{damaged")
            with patch.object(source_noise, "SOURCE_LEDGER", ledger):
                with self.assertRaisesRegex(source_noise.SourceDownloadError, "已保留原文件"):
                    source_noise.summarize_source(report, root)
                self.assertEqual(ledger.read_bytes(), b"{damaged")
                self.assertFalse((root / "声源识别结果.json").exists())
                ledger.write_text("[]", encoding="utf-8")
                summary = source_noise.summarize_source(report, root)
                self.assertEqual(json.loads(ledger.read_text(encoding="utf-8")),
                                 json.loads(summary.read_text(encoding="utf-8")))

    # 验证回退时只采用一套校验通过的材料，并保留失败原件。
    def test_fallback_publishes_one_validated_set_and_keeps_failed_download(self):
        report_date = date(2026, 1, 2)
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder)
            day_root = output / report_date.isoformat()
            successful = day_root / "01"
            damaged = day_root / "02"
            failed = day_root / "03"
            for path in (successful, damaged, failed):
                path.mkdir(parents=True)
            raw_name = "站点日报_原始_最近两日_2026-01-01至2026-01-01.xlsx"
            prior_name = "站点日报_审核_上年后续_2025-01-02至2025-12-31.xlsx"
            annual_name = "功能区年报_审核_2026.xlsx"
            write_xlsx(successful / raw_name, [("站点日报",), NIGHT_HEADERS] + [
                (site, 4, "2026-01-01", 40, "达标") for site in noise_download.JDZ_SITES
            ])
            write_xlsx(successful / prior_name, [NIGHT_HEADERS] + [
                (site, 4, (date(2025, 1, 2) + timedelta(days=offset)).isoformat(), 40, "达标")
                for offset in range(364) for site in noise_download.JDZ_SITES
            ])
            write_xlsx(successful / annual_name, [
                ["年报"], ["表头"], ["景德镇市", *([0] * 19), 90.0, 0],
            ])
            for path in successful.iterdir():
                (damaged / path.name).write_bytes(path.read_bytes())
            (damaged / raw_name).write_bytes(b"broken")
            (failed / raw_name).write_bytes(b"failed download")
            with (
                patch.object(noise_menu, "OUTPUT_ROOT", output),
                patch.object(noise_menu, "make_run_folder", return_value=failed),
                patch.object(noise_menu, "download_audit_data", return_value=3),
                patch.object(noise_menu, "prepare_status_records", return_value=0) as prepare,
            ):
                reused = day_root / "03_复用"
                real_copy = noise_menu.shutil.copy2
                copied = []

                # 替换复制操作，在复制中途制造异常以检查原件保护。
                def interrupted_copy(source, target):
                    if copied:
                        raise OSError("模拟第二份材料无法复制")
                    copied.append(source)
                    return real_copy(source, target)

                with patch.object(noise_menu.shutil, "copy2", side_effect=interrupted_copy):
                    self.assertEqual(noise_menu.run_download_and_prepare(report_date), 3)
                prepare.assert_not_called()
                self.assertFalse(reused.exists())
                self.assertEqual(noise_menu.run_download_and_prepare(report_date), 0)
            prepare.assert_called_once_with(report_date, reused)
            self.assertEqual((failed / raw_name).read_bytes(), b"failed download")
            self.assertEqual({path.name for path in reused.iterdir()}, {raw_name, prior_name, annual_name})
            for path in reused.iterdir():
                self.assertEqual(path.read_bytes(), (successful / path.name).read_bytes())
            self.assertEqual(len(noise_generate.read_xlsx_rows(reused / raw_name)), len(noise_download.JDZ_SITES))

    # 验证可选表已存在但格式错误时阻止覆盖。
    def test_calendar_rejects_malformed_existing_optional_sheet_before_replacing(self):
        script = "noise_calendar_builder/build_july_august_cross_table.mjs"
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            old_ledger = root / "景德镇市噪声源人工确认周表.xlsx"
            write_xlsx(old_ledger, [["损坏的表头"]], "人工记录存档")
            before = old_ledger.read_bytes()
            result = run_node(script, "--report-date", "2026-01-02", "--input-dir", root,
                              "--output-dir", root, "--ledger-dir", root)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("人工记录存档存在，但表头无法识别", result.stderr)
            self.assertEqual(old_ledger.read_bytes(), before)
            self.assertFalse((root / "景德镇市噪声日历_2026.xlsx").exists())


class Batch8CloseoutTests(unittest.TestCase):
    # 验证同名异内容记冲突，图表移动计数正确。
    def test_archive_treats_different_bytes_as_conflict_and_counts_chart_moves(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            run = root / "每日图表归档" / "2026-09-01" / "第1次"
            legacy, destination = run / "原始下载", run / "下载数据"
            legacy.mkdir(parents=True)
            destination.mkdir()
            source, target = legacy / "annual.xls", destination / "annual.xls"
            source.write_bytes(b"different metadata")
            target.write_bytes(b"official")
            (legacy / "extra.xls").write_bytes(b"data")
            organizer = ArchiveOrganizer(root, apply=False)
            organizer.run()
            self.assertEqual(len(organizer.conflicts), 1)
            self.assertEqual(organizer.stats["chart_downloads_moved"], 1)
            self.assertEqual(organizer.stats["recap_downloads_moved"], 0)
            self.assertEqual(source.read_bytes(), b"different metadata")
            self.assertEqual(target.read_bytes(), b"official")

    # 验证区分缺小时记录、缺来源标识与缺文件。
    def test_hourly_status_distinguishes_missing_record_id_and_file(self):
        day = date(2026, 1, 1)
        times = hourly.build_expected_window_hours(day, day + timedelta(days=1))
        ledger = {"records": {"站点": {
            times[0].isoformat(): {},
            times[1].isoformat(): {"latest_source_export": "missing-file"},
        }}}
        status = hourly.check_hourly_window_coverage(ledger, stations=["站点"], start_date=day, end_date=day + timedelta(days=1))
        self.assertEqual(status["missing_record_count"], len(times) - 2)
        self.assertEqual(status["missing_source_records"], [{"station": "站点", "time": times[0].isoformat()}])
        self.assertEqual(status["missing_source_exports"], ["missing-file"])
        self.assertFalse(status["complete"])

    # 验证重新配置预测接口时保留已有设置。
    def test_forecast_reconfiguration_preserves_existing_settings(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for relative in (
                "forecast_models/city_forecast_model.json", "forecast_data/jingdezhen_city_daily.csv",
                "forecast_data/era5_daily.csv", "templates/简报模板/briefing_template.docx", "private/forecast_settings.json",
            ):
                path = root / relative
                path.parent.mkdir(parents=True, exist_ok=True)
                path.touch()
            settings = root / "private/forecast_settings.json"
            originals = {"llm_advice_enabled": False, "vision_model": "local-choice", "unknown": "preserve"}
            settings.write_text(json.dumps(originals), encoding="utf-8")
            api = root / "dummy.csv"
            api.touch()
            with (
                patch.object(briefing_launcher, "PROJECT", root),
                patch.object(briefing_launcher, "pause"),
                patch("builtins.input", return_value=str(api)),
            ):
                self.assertEqual(briefing_launcher.configure_forecast_api(), 0)
            saved = json.loads(settings.read_text(encoding="utf-8"))
            self.assertEqual({key: saved[key] for key in originals}, originals)
            self.assertEqual(saved["api_key_csv"], str(api))
