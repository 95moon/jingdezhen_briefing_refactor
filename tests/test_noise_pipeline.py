from __future__ import annotations

import unittest
from contextlib import contextmanager
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from openpyxl import Workbook

from noise_briefing.noise_download import (
    DownloadError,
    JDZ_SITES,
    download_assessment_ranges,
    download_station_range,
    download_weekly_compliance_ranges,
    normalize_noise_query_export,
    station_range_missing_records,
)
from noise_briefing.noise_generate import (
    GenerateError,
    SITE_ORDER,
    WEEK_TABLE_ORDER,
    _png_is_complete,
    assessment_payload,
    load_persistent_source_map,
    load_source_map,
    merge_current_station_rows,
    merge_assessment_station_rows,
    read_xlsx_rows,
    week_payload,
)
from noise_briefing.noise_login import parse_captcha_text
from noise_briefing.noise_menu import (
    generate_three_images,
    latest_complete_archive,
    parse_args as parse_noise_menu_args,
    prepare_status_records,
    run_download_and_prepare,
)
from noise_briefing.source_noise_download import write_source_statistics
from noise_briefing import source_noise_download
from noise_briefing.source_noise_login import (
    SourceLoginError,
    authenticated_source_context,
    ensure_captcha_image_loaded,
)


# [BEGINNER-GUIDE] 函数 row()
# 返回结果：可能返回：字典数据。
def row(day: str, site: str, status: str) -> dict[str, object]:
    return {
        "数据时间": day,
        "站点": site,
        "夜间等效声级是否达标": status,
    }


# [BEGINNER-GUIDE] 类 NoisePipelineTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class NoisePipelineTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_incomplete_png_during_excel_reexport_is_not_ready()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、write_bytes()、assertFalse()、Path()、_png_is_complete()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_incomplete_png_during_excel_reexport_is_not_ready(self) -> None:
        with TemporaryDirectory() as folder:
            image = Path(folder) / "rewriting.png"
            image.write_bytes(b"\x89PNG\r\n\x1a\n" + b"incomplete")
            self.assertFalse(_png_is_complete(image))

    # [BEGINNER-GUIDE] 函数 test_authenticated_source_context_logs_in_once_and_closes_owned_objects()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 object()、MagicMock()、SimpleNamespace()、assert_called_once_with()、assertEqual()、patch()、authenticated_source_context()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_authenticated_source_context_logs_in_once_and_closes_owned_objects(self) -> None:
        page = object()
        context = MagicMock()
        context.new_page.return_value = page
        browser = MagicMock()
        browser.new_context.return_value = context
        playwright = SimpleNamespace(chromium=MagicMock())
        playwright.chromium.launch.return_value = browser
        manager = MagicMock()
        manager.__enter__.return_value = playwright

        with (
            patch("noise_briefing.source_noise_login.sync_playwright", return_value=manager),
            patch("noise_briefing.source_noise_login.login") as source_login,
        ):
            with authenticated_source_context(
                "user", "password", headed=True, accept_downloads=True
            ) as (actual_context, actual_page):
                self.assertIs(actual_context, context)
                self.assertIs(actual_page, page)
                actual_context.new_page()

        playwright.chromium.launch.assert_called_once_with(headless=False)
        browser.new_context.assert_called_once_with(
            locale="zh-CN", timezone_id="Asia/Shanghai", accept_downloads=True
        )
        source_login.assert_called_once_with(page, "user", "password")
        self.assertEqual(context.new_page.call_count, 2)
        context.close.assert_called_once_with()
        browser.close.assert_called_once_with()

    # [BEGINNER-GUIDE] 函数 test_source_download_main_reuses_one_authenticated_context()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 object()、assertEqual()、assert_called_once_with()、TemporaryDirectory()、Path()、write_text()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_source_download_main_reuses_one_authenticated_context(self) -> None:
        page = object()
        context = object()

        # [BEGINNER-GUIDE] 函数 fake_authenticated_context()
        # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
        @contextmanager
        def fake_authenticated_context(*_args, **_kwargs):
            yield context, page

        with TemporaryDirectory() as folder:
            output_dir = Path(folder)
            excel = output_dir / "source.xlsx"
            result = output_dir / "声源识别结果.json"
            result.write_text("[]", encoding="utf-8")
            with (
                patch(
                    "noise_briefing.source_noise_download.parse_args",
                    return_value=SimpleNamespace(
                        output_dir=output_dir,
                        report_date=date(2026, 8, 12),
                        headed=False,
                    ),
                ),
                patch(
                    "noise_briefing.source_noise_download.read_credentials",
                    return_value=("user", "password"),
                ),
                patch(
                    "noise_briefing.source_noise_download.authenticated_source_context",
                    side_effect=fake_authenticated_context,
                ) as authenticated,
                patch(
                    "noise_briefing.source_noise_download.download_source_excel",
                    return_value=excel,
                ) as download,
                patch(
                    "noise_briefing.source_noise_download.summarize_source",
                    return_value=result,
                ) as summarize,
            ):
                code = source_noise_download.main()

        self.assertEqual(code, 0)
        authenticated.assert_called_once_with(
            "user", "password", headed=False, accept_downloads=True
        )
        download.assert_called_once_with(page, date(2026, 8, 12), output_dir)
        summarize.assert_called_once_with(excel, output_dir)

    # [BEGINNER-GUIDE] 函数 test_noise_first_stage_has_noninteractive_report_date_cli()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 parse_noise_menu_args()、assertTrue()、assertEqual()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noise_first_stage_has_noninteractive_report_date_cli(self) -> None:
        args = parse_noise_menu_args(
            ["--download-only", "--report-date", "2026-08-10"]
        )
        self.assertTrue(args.download_only)
        self.assertEqual(args.report_date, date(2026, 8, 10))

    # [BEGINNER-GUIDE] 函数 test_noise_calendar_has_standalone_update_cli()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 parse_noise_menu_args()、assertTrue()、assertEqual()、read_text()、assertIn()、assertNotIn()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noise_calendar_has_standalone_update_cli(self) -> None:
        args = parse_noise_menu_args(
            ["--update-calendar", "--report-date", "2026-08-16"]
        )
        self.assertTrue(args.update_calendar)
        self.assertEqual(args.report_date, date(2026, 8, 16))
        menu = (
            Path(__file__).resolve().parents[1] / "noise_briefing" / "noise_menu.py"
        ).read_text(encoding="utf-8")
        self.assertIn("refresh_code = update_persistent_noise_records(report_date, input_dir)", menu)
        self.assertIn("if refresh_code == LOCKED_WORKBOOK_CODE", menu)
        self.assertIn("补同步全年台账、周确认表和月日历（通常无需运行）", menu)
        self.assertIn("下载数据并刷新是否达标台账（暂不出图）", menu)
        self.assertIn("填完声源后读取台账，生成正式Excel和三张图", menu)
        self.assertNotIn("应急一键", menu)
        self.assertIn("[A] 专项统计 / 旧版工具", menu)

    # [BEGINNER-GUIDE] 函数 test_first_step_prepares_status_then_refreshes_ledgers_without_images()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、Path()、assertEqual()、assertIn()、assert_called_once_with()、patch()、prepare_status_records()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_first_step_prepares_status_then_refreshes_ledgers_without_images(self) -> None:
        report_date = date(2026, 8, 16)
        archive = Path("noise-output")
        with (
            patch(
                "noise_briefing.noise_menu.run_stream",
                return_value=(0, ["STATUS_ONLY=1", "OUTPUT_DIR=noise-output"]),
            ) as stream,
            patch(
                "noise_briefing.noise_menu.update_persistent_noise_records",
                return_value=0,
            ) as update,
        ):
            code = prepare_status_records(report_date, archive)

        self.assertEqual(code, 0)
        command = stream.call_args.args[0]
        self.assertIn("--status-only", command)
        update.assert_called_once_with(report_date, archive)

    # [BEGINNER-GUIDE] 函数 test_daily_images_still_succeed_when_persistent_ledger_is_open()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、assert_called_once_with()、patch()、generate_three_images()、date()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_images_still_succeed_when_persistent_ledger_is_open(self) -> None:
        with (
            patch(
                "noise_briefing.noise_menu.run_stream",
                return_value=(0, ["OUTPUT_DIR=C:/noise-output"]),
            ),
            patch(
                "noise_briefing.noise_menu.update_persistent_noise_records",
                return_value=4,
            ) as update,
        ):
            code = generate_three_images(date(2026, 8, 16), Path("noise-output"))

        self.assertEqual(code, 0)
        update.assert_called_once_with(date(2026, 8, 16), Path("noise-output"))

    # [BEGINNER-GUIDE] 函数 test_noise_daily_opens_output_after_final_images_are_checked()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、rindex()、assertGreater()、index()、resolve()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noise_daily_opens_output_after_final_images_are_checked(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "noise_briefing"
            / "noise_generate.py"
        ).read_text(encoding="utf-8")
        helper_call = script.rindex("open_output_directory(output_dir)")
        self.assertGreater(
            helper_call,
            script.index("artifact_errors = validate_final_artifacts"),
        )
        self.assertGreater(helper_call, script.index("shutil.copy2(source, destination)"))
        self.assertGreater(helper_call, script.index('print(f"OUTPUT_DIR={output_dir}")'))

    # [BEGINNER-GUIDE] 函数 test_noise_excel_process_has_bounded_safe_cleanup()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()、assertNotIn()、resolve()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noise_excel_process_has_bounded_safe_cleanup(self) -> None:
        root = Path(__file__).resolve().parents[1]
        generator = (root / "noise_briefing" / "noise_generate.py").read_text(
            encoding="utf-8"
        )
        updater = (
            root / "noise_briefing" / "update_noise_template.ps1"
        ).read_text(encoding="utf-8-sig")

        self.assertIn("EXCEL_PROCESS_TIMEOUT_SECONDS = 300", generator)
        self.assertIn("EXCEL_SHUTDOWN_GRACE_SECONDS = 30", generator)
        self.assertIn("def run_excel_updater(", generator)
        self.assertIn("validate_final_artifacts", generator)
        self.assertIn("protected_excel_pids", generator)
        self.assertIn('_windows_process_ids_by_name("EXCEL.EXE")', generator)
        self.assertNotIn("taskkill /IM EXCEL.EXE", generator)
        self.assertIn("New-Object -ComObject Excel.Application", updater)

        for phase in (
            "Workbook保存完成",
            "Workbook.Close开始",
            "Workbook.Close完成",
            "Excel.Quit开始",
            "Excel.Quit完成",
            "COM对象释放开始",
            "COM对象释放完成",
            "GC开始",
            "GC完成（未等待终结器）",
            "PowerShell准备退出",
        ):
            self.assertIn(phase, updater)
        self.assertNotIn("WaitForPendingFinalizers", updater)

    # [BEGINNER-GUIDE] 函数 test_noise_calendar_opens_output_only_after_final_validation()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、rindex()、assertIn()、assertGreater()、index()、resolve()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noise_calendar_opens_output_only_after_final_validation(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "chart_runtime"
            / "noise_calendar_builder"
            / "build_july_august_cross_table.mjs"
        ).read_text(encoding="utf-8")
        helper_call = script.rindex("openOutputDirectory(sourceLedgerDir);")
        self.assertIn('path.join(ROOT, "output_directory.py")', script)
        self.assertGreater(helper_call, script.index("savedFormulaErrors"))
        self.assertGreater(helper_call, script.index("await output.save(workbookPath)"))

    # [BEGINNER-GUIDE] 函数 test_noise_calendar_uses_mixed_daily_file_and_noise2_annual_rate()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()、index()、assertEqual()、assertNotIn()、resolve()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noise_calendar_uses_mixed_daily_file_and_noise2_annual_rate(self) -> None:
        script = (
            Path(__file__).resolve().parents[1]
            / "chart_runtime"
            / "noise_calendar_builder"
            / "build_july_august_cross_table.mjs"
        ).read_text(encoding="utf-8")
        self.assertIn("站点日报_混合口径_本年截至昨日_", script)
        self.assertIn("loadAnnualRateFromNoise2Payload", script)
        self.assertIn('payload.annual?.rows?.find', script)
        self.assertIn('const TARGET_REGION = "景德镇市"', script)
        self.assertIn("年累计达标率（截至", script)
        self.assertIn("title: 46", script)
        self.assertIn('sheet.getRange("B:H").format.columnWidth = 34', script)
        self.assertIn("joinedUniqueTextExpression", script)
        self.assertIn("主要噪声源（手工填写）", script)
        self.assertIn("景德镇市噪声日历_${PERIOD_YEAR}.xlsx", script)
        self.assertIn('workbook.worksheets.add("每日确认周表")', script)
        self.assertIn('workbook.worksheets.add("自然周历史记录")', script)
        self.assertIn('workbook.worksheets.add("人工记录存档")', script)
        self.assertIn('return "无效"', script)
        self.assertIn('status === "不达标" ? "是" : "否"', script)
        self.assertIn("aggregateConfirmedSources", script)
        self.assertIn("const mondayOffset = (cutoffDate.getDay() + 6) % 7", script)
        self.assertIn("const weekStart = addDays(cutoffDate, -mondayOffset)", script)
        self.assertIn("await assertWorkbookWritable(sourceLedgerPath)", script)
        self.assertIn("await assertWorkbookWritable(fullYearLedgerPath)", script)
        self.assertIn("loadFullYearLedgerState", script)
        self.assertIn('["达标", "不达标", "—", "无效"].includes(status)', script)
        self.assertIn("loadCurrentWeekSources", script)
        self.assertIn('previous.worksheets.getItem("自然周历史记录")', script)
        self.assertIn("updateFullYearLedgerWorkbook", script)
        chart1_order = [
            '"昌江区高新区"',
            '"珠山区新厂街道"',
            '"景兴大道"',
            '"珠山区新村街道"',
            '"珠山区里村街道"',
            '"昌江区新枫街道"',
            '"昌江区西郊街道"',
        ]
        order_start = script.index("const SITE_ORDER = [")
        order_end = script.index("];", order_start)
        order_block = script[order_start:order_end]
        positions = [order_block.index(site) for site in chart1_order]
        self.assertEqual(positions, sorted(positions))
        self.assertIn("function pairedSiteColumns(values)", script)
        self.assertIn("for (const [site, { sourceColumn }] of columns)", script)
        self.assertIn("const previousOrder = [...previousColumns.keys()]", script)
        self.assertIn('values: ["达标", "不达标", "—"]', script)
        self.assertIn('console.log(`FULL_YEAR_LEDGER=${fullYearLedgerPath}`)', script)
        self.assertIn('console.error(`WORKBOOK_LOCKED=${lockedPath}`)', script)
        self.assertNotIn("cropRenderedImage", script)
        self.assertIn("header: 22", script)
        self.assertIn("annualValue: 30", script)
        self.assertIn("assertSavedCalendarValues", script)

    # [BEGINNER-GUIDE] 函数 test_source_captcha_reports_platform_502_without_manual_input()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 MissingCaptchaPage()、assertRaisesRegex()、ensure_captcha_image_loaded()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：计算结果、变量 self。
    def test_source_captcha_reports_platform_502_without_manual_input(self) -> None:
        # [BEGINNER-GUIDE] 类 MissingCaptchaPage
        # 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
        class MissingCaptchaPage:
            now = 0

            # [BEGINNER-GUIDE] 函数 evaluate()
            # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
            # 返回结果：可能返回：计算结果。
            def evaluate(self, _script: str) -> int:
                return self.now

            # [BEGINNER-GUIDE] 函数 locator()
            # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
            # 返回结果：可能返回：变量 self。
            def locator(self, _selector: str):
                return self

            # [BEGINNER-GUIDE] 函数 get_by_role()
            # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
            # 返回结果：可能返回：变量 self。
            def get_by_role(self, *_args, **_kwargs):
                return self

            # [BEGINNER-GUIDE] 函数 count()
            # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
            # 返回结果：可能返回：计算结果。
            def count(self) -> int:
                return 1

            # [BEGINNER-GUIDE] 函数 wait_for_timeout()
            # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
            # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
            def wait_for_timeout(self, milliseconds: int) -> None:
                self.now += milliseconds

        page = MissingCaptchaPage()
        page.evaluate = lambda script: (
            {
                "found": True,
                "src": "",
                "natural_width": 0,
                "complete": True,
            }
            if "element =>" in script
            else page.now
        )

        with self.assertRaisesRegex(SourceLoginError, "HTTP 502"):
            ensure_captcha_image_loaded(
                page,
                [(502, "http://example.test/validata/code/123")],
                timeout_ms=250,
            )

    # [BEGINNER-GUIDE] 函数 test_first_stage_downloads_then_prepares_without_generating_images()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、Path()、assertEqual()、assert_called_once_with()、assert_not_called()、patch()、run_download_and_prepare()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_first_stage_downloads_then_prepares_without_generating_images(self) -> None:
        report_date = date(2026, 8, 5)
        archive = Path("one-click-archive")
        with (
            patch("noise_briefing.noise_menu.make_run_folder", return_value=archive),
            patch("noise_briefing.noise_menu.download_audit_data", return_value=0) as audit,
            patch("noise_briefing.noise_menu.prepare_status_records", return_value=0) as prepare,
            patch("noise_briefing.noise_menu.generate_three_images") as generate,
        ):
            code = run_download_and_prepare(report_date)

        self.assertEqual(code, 0)
        audit.assert_called_once_with(report_date, archive)
        prepare.assert_called_once_with(report_date, archive)
        generate.assert_not_called()

    # [BEGINNER-GUIDE] 函数 test_first_stage_stops_when_download_fails_without_cache()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、Path()、assertEqual()、assert_not_called()、patch()、run_download_and_prepare()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_first_stage_stops_when_download_fails_without_cache(self) -> None:
        report_date = date(2026, 8, 5)
        archive = Path("one-click-archive")
        with (
            patch("noise_briefing.noise_menu.make_run_folder", return_value=archive),
            patch("noise_briefing.noise_menu.download_audit_data", return_value=3),
            patch("noise_briefing.noise_menu.latest_complete_archive", return_value=None),
            patch("noise_briefing.noise_menu.prepare_status_records") as prepare,
            patch("noise_briefing.noise_menu.generate_three_images") as generate,
        ):
            code = run_download_and_prepare(report_date)

        self.assertEqual(code, 3)
        prepare.assert_not_called()
        generate.assert_not_called()

    # [BEGINNER-GUIDE] 函数 test_standard_flow_does_not_call_legacy_source_statistics()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、TemporaryDirectory()、Path()、assertEqual()、assert_not_called()、assert_called_once_with()、patch()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_standard_flow_does_not_call_legacy_source_statistics(self) -> None:
        report_date = date(2026, 8, 6)
        with TemporaryDirectory() as folder:
            archive = Path(folder)
            with (
                patch("noise_briefing.noise_menu.make_run_folder", return_value=archive),
                patch("noise_briefing.noise_menu.download_audit_data", return_value=0),
                patch(
                    "noise_briefing.noise_menu.run_legacy_source_statistics"
                ) as source,
                patch(
                    "noise_briefing.noise_menu.prepare_status_records", return_value=0
                ) as prepare,
                patch("noise_briefing.noise_menu.generate_three_images") as generate,
            ):
                code = run_download_and_prepare(report_date)

            self.assertEqual(code, 0)
            source.assert_not_called()
            prepare.assert_called_once_with(report_date, archive)
            generate.assert_not_called()

    # [BEGINNER-GUIDE] 函数 test_daily_noise_reads_persistent_sources_and_overwrites_old_daily_cells()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()、assertNotIn()、split()、resolve()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_noise_reads_persistent_sources_and_overwrites_old_daily_cells(self) -> None:
        root = Path(__file__).resolve().parents[1]
        generator = (root / "noise_briefing" / "noise_generate.py").read_text(
            encoding="utf-8"
        )
        updater = (root / "noise_briefing" / "update_noise_template.ps1").read_text(
            encoding="utf-8-sig"
        )
        expected_block = generator.split("expected_images = (", 1)[1].split(")", 1)[0]
        self.assertIn("图1_一周站点夜间达标及声源.png", expected_block)
        self.assertIn("图2_全省功能区夜间累计达标率.png", expected_block)
        self.assertIn("图3_噪声考核余量.png", expected_block)
        self.assertIn('Export-RangePicture $excel $weekSheet "B4:Q13"', updater)
        self.assertIn("load_persistent_source_map", generator)
        self.assertIn('"source_authority": "persistent_ledger"', generator)
        self.assertIn("$confirmedSource = [string]$cell.source", updater)
        self.assertIn('$statusValue -eq "不达标"', updater)
        self.assertIn("$sourceCell.Value = [string]$confirmedSource", updater)
        self.assertNotIn("$existingSource = [string]$sourceCell.Value2", updater)
        self.assertIn(
            "$temporaryChartInner.ChartArea.Border.LineStyle = $xlLineStyleNone",
            updater,
        )

    # [BEGINNER-GUIDE] 函数 test_historical_source_is_retained_but_hidden_when_not_currently_failed()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()、assertNotIn()、resolve()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_historical_source_is_retained_but_hidden_when_not_currently_failed(self) -> None:
        root = Path(__file__).resolve().parents[1]
        builder = (
            root
            / "chart_runtime"
            / "noise_calendar_builder"
            / "build_july_august_cross_table.mjs"
        ).read_text(encoding="utf-8")
        self.assertIn('if (confirmedSource) {', builder)
        self.assertIn('status === "不达标" ? savedSource', builder)
        self.assertIn('visibleSource && !isDash(visibleSource)', builder)
        self.assertNotIn('pruneSourcesWithoutCurrentFailure', builder)

    # [BEGINNER-GUIDE] 函数 test_missing_current_source_is_blank_instead_of_using_ledger()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、TemporaryDirectory()、write_text()、Path()、patch()、load_source_map()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_missing_current_source_is_blank_instead_of_using_ledger(self) -> None:
        with TemporaryDirectory() as folder:
            ledger = Path(folder) / "ledger.json"
            ledger.write_text(
                '[{"date":"2026-08-04","site":"站点甲","source":"鸟叫"},'
                '{"date":"2026-08-05","site":"站点乙","source":"虫鸣"}]',
                encoding="utf-8",
            )
            with patch("noise_briefing.noise_generate.SOURCE_LEDGER", ledger):
                source_map = load_source_map(Path(folder), date(2026, 8, 5))

        self.assertEqual(source_map, {"2026-08-04|站点甲": "鸟叫"})

    # [BEGINNER-GUIDE] 函数 test_compliant_station_uses_two_unspaced_dashes()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 week_payload()、next()、assertEqual()、date()、row()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_compliant_station_uses_two_unspaced_dashes(self) -> None:
        payload = week_payload(
            [row("2026-08-05", SITE_ORDER[0], "达标")],
            date(2026, 8, 6),
            {},
        )
        current_day = next(item for item in payload["days"] if item["date"] == "2026-08-05")
        cell = next(item for item in current_day["cells"] if item["site"] == SITE_ORDER[0])
        self.assertEqual(cell["source"], "——")

    # [BEGINNER-GUIDE] 函数 test_persistent_source_map_prefers_current_week_over_annual_ledger()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、TemporaryDirectory()、Path()、Workbook()、cell()、index()、save()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_persistent_source_map_prefers_current_week_over_annual_ledger(self) -> None:
        with TemporaryDirectory() as folder:
            ledger_dir = Path(folder)
            annual = Workbook()
            annual_sheet = annual.active
            annual_sheet.title = "全年历史台账"
            weekly = Workbook()
            weekly_sheet = weekly.active
            weekly_sheet.title = "每日确认周表"
            for site_index, site in enumerate(WEEK_TABLE_ORDER):
                status_column = 3 + site_index * 2
                annual_sheet.cell(1, status_column, site)
                weekly_sheet.cell(2, status_column, site)
            annual_sheet.cell(3, 1, date(2026, 8, 15))
            weekly_sheet.cell(4, 1, date(2026, 8, 15))
            target_index = WEEK_TABLE_ORDER.index("珠山区新厂街道")
            source_column = 4 + target_index * 2
            annual_sheet.cell(3, source_column, "全年旧声源")
            weekly_sheet.cell(4, source_column, "交通噪声")
            annual.save(ledger_dir / "景德镇市噪声全年历史台账_2026.xlsx")
            weekly.save(ledger_dir / "景德镇市噪声源人工确认周表.xlsx")
            annual.close()
            weekly.close()

            result = load_persistent_source_map(date(2026, 8, 16), ledger_dir)

        self.assertEqual(result["2026-08-15|珠山区新厂街道"], "交通噪声")

    # [BEGINNER-GUIDE] 函数 test_second_step_selects_latest_complete_archive()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、mkdir()、touch()、assertEqual()、patch()、latest_complete_archive()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_second_step_selects_latest_complete_archive(self) -> None:
        with TemporaryDirectory() as folder:
            output_root = Path(folder)
            report_root = output_root / "2026-08-05"
            complete = report_root / "20260805_080347"
            incomplete = report_root / "20260805_080950"
            complete.mkdir(parents=True)
            incomplete.mkdir()

            for filename in (
                "站点日报_原始_最近两日_2026-08-03至2026-08-04.xlsx",
                "站点日报_审核_本年截至末两日前_2026-01-01至2026-08-02.xlsx",
                "功能区年报_审核_2026.xlsx",
                "站点日报_审核_上年后续_2025-08-05至2025-12-31.xlsx",
            ):
                (complete / filename).touch()
            (incomplete / "站点日报_原始_最近两日_未完成.xlsx").touch()

            with patch("noise_briefing.noise_menu.OUTPUT_ROOT", output_root):
                selected = latest_complete_archive(date(2026, 8, 5))

            self.assertEqual(selected, complete)

    # [BEGINNER-GUIDE] 函数 test_source_statistics_lists_all_types_and_dominant_source()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertIn()、TemporaryDirectory()、write_source_statistics()、read_text()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_source_statistics_lists_all_types_and_dominant_source(self) -> None:
        records = [
            {
                "date": "2026-08-03",
                "site": "站点甲",
                "source": "鸟叫",
                "count": 3,
                "all_sources": {"鸟叫": 3, "虫鸣": 2},
                "all_large_sources": {"自然界噪声": 5},
            },
            {
                "date": "2026-08-03",
                "site": "站点乙",
                "source": "雨声",
                "count": 4,
                "all_sources": {"雨声": 4, "鸟叫": 1},
                "all_large_sources": {"自然界噪声": 5},
            },
        ]
        with TemporaryDirectory() as folder:
            output = write_source_statistics(records, Path(folder))
            text = output.read_text(encoding="utf-8-sig")

        self.assertIn("有效识别记录：10条", text)
        self.assertIn("鸟叫：4条（40.0%）", text)
        self.assertIn("雨声：4条（40.0%）", text)
        self.assertIn("站点甲：共5条；主导声源=鸟叫（3条）", text)
        self.assertIn("虫鸣：2条", text)

    # [BEGINNER-GUIDE] 函数 test_provincial_noise_captcha_supports_arithmetic_variants()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 items()、subTest()、parse_captcha_text()、assertEqual()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_provincial_noise_captcha_supports_arithmetic_variants(self) -> None:
        cases = {
            "6+9=?": "15",
            "12－5＝？": "7",
            "8×7=?": "56",
            "10减13＝?": "-3",
            "4乘6": "24",
            "24÷6=?": "4",
            "20／5＝？": "4",
            "18除以3": "6",
            "16/4": "4",
        }
        for raw, expected in cases.items():
            with self.subTest(raw=raw):
                answer, _detail = parse_captcha_text(raw)
                self.assertEqual(answer, expected)

    # [BEGINNER-GUIDE] 函数 test_provincial_noise_captcha_rejects_unsafe_division()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 subTest()、parse_captcha_text()、assertIsNone()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_provincial_noise_captcha_rejects_unsafe_division(self) -> None:
        for raw in ("1÷0=?", "7÷2=?"):
            with self.subTest(raw=raw):
                answer, _detail = parse_captcha_text(raw)
                self.assertIsNone(answer)

    # [BEGINNER-GUIDE] 函数 test_provincial_noise_captcha_keeps_four_character_codes()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 parse_captcha_text()、assertEqual()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_provincial_noise_captcha_keeps_four_character_codes(self) -> None:
        answer, _detail = parse_captcha_text("A2xB")
        self.assertEqual(answer, "A2xB")

    # [BEGINNER-GUIDE] 函数 test_mixed_code_is_not_mistaken_for_arithmetic()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 parse_captcha_text()、assertEqual()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_mixed_code_is_not_mistaken_for_arithmetic(self) -> None:
        answer, _detail = parse_captcha_text("2x1A")
        self.assertEqual(answer, "2x1A")

    # [BEGINNER-GUIDE] 函数 test_weekly_download_prefers_station_daily_report()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、assertEqual()、patch()、download_weekly_compliance_ranges()、object()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：计算结果。
    def test_weekly_download_prefers_station_daily_report(self) -> None:
        with TemporaryDirectory() as folder:
            archive = Path(folder)

            # [BEGINNER-GUIDE] 函数 completed()
            # 返回结果：可能返回：计算结果。
            def completed(
                _page: object,
                _start: date,
                _end: date,
                _archive: Path,
                filename: str,
                *,
                data_type: str,
            ) -> Path:
                return archive / filename

            with patch(
                "noise_briefing.noise_download.download_station_range",
                side_effect=completed,
            ) as download:
                results = download_weekly_compliance_ranges(
                    object(), date(2026, 8, 2), archive
                )

            self.assertEqual(len(results), 2)
            self.assertEqual(download.call_args_list[0].args[1:3], (
                date(2026, 1, 1),
                date(2026, 7, 31),
            ))
            self.assertEqual(download.call_args_list[1].args[1:3], (
                date(2026, 8, 1),
                date(2026, 8, 2),
            ))

    # [BEGINNER-GUIDE] 函数 test_daily_download_uses_raw_for_latest_two_days()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、assertEqual()、assertIn()、patch()、download_assessment_ranges()、object()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：计算结果。
    def test_daily_download_uses_raw_for_latest_two_days(self) -> None:
        with TemporaryDirectory() as folder:
            archive = Path(folder)

            # [BEGINNER-GUIDE] 函数 completed()
            # 返回结果：可能返回：计算结果。
            def completed(
                _page: object,
                _start: date,
                _end: date,
                _archive: Path,
                filename: str,
                *,
                data_type: str,
            ) -> Path:
                return archive / filename

            with patch(
                "noise_briefing.noise_download.download_station_range",
                side_effect=completed,
            ) as download:
                results = download_assessment_ranges(
                    object(), date(2026, 8, 3), archive
                )

            first = download.call_args_list[0]
            self.assertEqual(first.args[1:3], (date(2026, 1, 1), date(2026, 7, 31)))
            self.assertIn("本年截至末两日前", first.args[4])
            self.assertEqual(download.call_args_list[1].args[1:3], (
                date(2026, 8, 1),
                date(2026, 8, 2),
            ))
            self.assertEqual(len(results), 3)

    # [BEGINNER-GUIDE] 函数 test_station_report_falls_back_to_live_noise_query()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、write_bytes()、assertEqual()、assert_called_once()、assert_called_once_with()、patch()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_station_report_falls_back_to_live_noise_query(self) -> None:
        with TemporaryDirectory() as folder:
            archive = Path(folder)
            fallback = archive / "fallback.xls"
            fallback.write_bytes(b"live export")
            normalized = archive / "站点日报_原始_昨日_2026-08-01.xlsx"

            with (
                patch(
                    "noise_briefing.noise_download.open_report",
                    side_effect=DownloadError("0 rows"),
                ),
                patch(
                    "noise_briefing.noise_download.download_noise_daily_query_range",
                    return_value=fallback,
                ) as live_query,
                patch(
                    "noise_briefing.noise_download.normalize_noise_query_export",
                    return_value=normalized,
                ) as normalize,
                patch(
                    "noise_briefing.noise_download.validate_station_range_coverage"
                ) as validate,
            ):
                result = download_station_range(
                    object(),
                    date(2026, 8, 1),
                    date(2026, 8, 1),
                    archive,
                    normalized.name,
                    data_type="原始",
                )

            self.assertEqual(result, normalized)
            live_query.assert_called_once()
            normalize.assert_called_once_with(fallback, normalized)
            validate.assert_called_once_with(
                normalized,
                start=date(2026, 8, 1),
                end=date(2026, 8, 1),
                allow_single_missing_per_day=True,
            )

    # [BEGINNER-GUIDE] 函数 test_incomplete_station_report_is_preserved_and_triggers_fallback()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 Workbook()、append()、save()、close()、TemporaryDirectory()、Path()、write_station_file()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：可能返回：变量 destination。
    def test_incomplete_station_report_is_preserved_and_triggers_fallback(self) -> None:
        # [BEGINNER-GUIDE] 函数 write_station_file()
        # 用途：把结果写入指定文件。
        # 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
        # 内部流程：主要使用 Workbook()、append()、save()、close()；真实执行顺序由下面的条件分支和提前返回决定。
        # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
        def write_station_file(path: Path, sites: tuple[str, ...]) -> None:
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(
                [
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
                ]
            )
            for index, site in enumerate(sites):
                sheet.append(
                    [
                        "景德镇市",
                        "测试区",
                        site,
                        "2类功能区",
                        f"site-{index}",
                        "2026-08-30 00:00:00",
                        50,
                        "达标",
                        45,
                        "达标",
                    ]
                )
            workbook.save(path)
            workbook.close()

        with TemporaryDirectory() as folder:
            archive = Path(folder)
            target = archive / "站点日报_原始_最近两日_2026-08-30至2026-08-30.xlsx"
            write_station_file(
                target,
                tuple(site for site in JDZ_SITES if site != "昌江区西郊街道"),
            )
            fallback = archive / "fallback.xls"
            fallback.write_bytes(b"live export")

            # [BEGINNER-GUIDE] 函数 normalize_complete()
            # 用途：把不同写法整理成统一格式。
            # 关键输入：destination：本次归档中要保存报表的目标文件位置。
            # 内部流程：主要使用 write_station_file()；真实执行顺序由下面的条件分支和提前返回决定。
            # 返回结果：可能返回：变量 destination。
            def normalize_complete(_source: Path, destination: Path) -> Path:
                write_station_file(destination, JDZ_SITES)
                return destination

            with (
                patch("noise_briefing.noise_download.open_report"),
                patch("noise_briefing.noise_download.click_tab"),
                patch("noise_briefing.noise_download.choose_jdz_seven_sites"),
                patch("noise_briefing.noise_download.set_visible_date_inputs"),
                patch("noise_briefing.noise_download.click_exact"),
                patch(
                    "noise_briefing.noise_download.export_excel",
                    return_value=target,
                ),
                patch(
                    "noise_briefing.noise_download.download_noise_daily_query_range",
                    return_value=fallback,
                ) as live_query,
                patch(
                    "noise_briefing.noise_download.normalize_noise_query_export",
                    side_effect=normalize_complete,
                ),
            ):
                result = download_station_range(
                    object(),
                    date(2026, 8, 30),
                    date(2026, 8, 30),
                    archive,
                    target.name,
                    data_type="原始",
                )

            preserved = archive / (
                "站点日报_原始_最近两日_2026-08-30至2026-08-30"
                "_站点日报接口不完整.xlsx"
            )
            self.assertEqual(result, target)
            self.assertTrue(preserved.is_file())
            self.assertEqual(
                station_range_missing_records(
                    preserved,
                    start=date(2026, 8, 30),
                    end=date(2026, 8, 30),
                ),
                {date(2026, 8, 30): ["昌江区西郊街道"]},
            )
            self.assertEqual(
                station_range_missing_records(
                    target,
                    start=date(2026, 8, 30),
                    end=date(2026, 8, 30),
                ),
                {},
            )
            live_query.assert_called_once()

    # [BEGINNER-GUIDE] 函数 test_noise_query_export_is_normalized_for_daily_generator()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Workbook()、append()、save()、close()、normalize_noise_query_export()、read_xlsx_rows()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_noise_query_export_is_normalized_for_daily_generator(self) -> None:
        with TemporaryDirectory() as folder:
            source = Path(folder) / "query.xlsx"
            target = Path(folder) / "station.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(
                [
                    "城市",
                    "区县",
                    "站点",
                    "唯一编码",
                    "站点类型",
                    "时间",
                    "Ld(dB)",
                    "Ln(dB)",
                ]
            )
            sheet.append(
                [
                    "景德镇市",
                    "珠山区",
                    "珠山区新厂街道",
                    "360203320013",
                    5,
                    "2026-08-01T00:00:00",
                    60,
                    51,
                ]
            )
            workbook.save(source)
            workbook.close()

            normalize_noise_query_export(source, target)
            rows = read_xlsx_rows(target)

            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["站点类型"], "2类功能区")
            self.assertEqual(rows[0]["数据时间"], "2026-08-01T00:00:00")
            self.assertEqual(rows[0]["昼间等效声级是否达标"], "达标")
            self.assertEqual(rows[0]["夜间等效声级是否达标"], "不达标")

    # [BEGINNER-GUIDE] 函数 test_daily_figures_share_reviewed_plus_two_raw_days()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 date()、merge_assessment_station_rows()、assertEqual()、append()、merge_current_station_rows()、row()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_figures_share_reviewed_plus_two_raw_days(self) -> None:
        reviewed = []
        raw = []
        for site in SITE_ORDER:
            reviewed.append(row("2026-07-31", site, "达标"))
            reviewed.append(row("2026-08-01", site, "不达标"))
            raw.append(row("2026-08-01", site, "达标"))
            raw.append(row("2026-08-02", site, "不达标"))

        cutoff = date(2026, 8, 2)
        merged = merge_assessment_station_rows(reviewed, raw, cutoff)
        self.assertEqual(
            merged,
            merge_current_station_rows(reviewed, raw, cutoff),
        )
        by_key = {(item["数据时间"], item["站点"]): item for item in merged}
        self.assertEqual(len(merged), 21)
        for site in SITE_ORDER:
            self.assertEqual(
                by_key[("2026-08-01", site)]["夜间等效声级是否达标"],
                "达标",
            )
            self.assertEqual(
                by_key[("2026-08-02", site)]["夜间等效声级是否达标"],
                "不达标",
            )

    # [BEGINNER-GUIDE] 函数 test_daily_figures_leave_one_missing_station_blank()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 extend()、merge_current_station_rows()、assertEqual()、assertNotIn()、row()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_figures_leave_one_missing_station_blank(self) -> None:
        raw = [row("2026-07-31", site, "达标") for site in SITE_ORDER]
        raw.extend(
            row("2026-08-01", site, "达标")
            for site in SITE_ORDER
            if site != "昌江区西郊街道"
        )

        merged = merge_current_station_rows([], raw, date(2026, 8, 1))

        self.assertEqual(len(merged), len(SITE_ORDER) * 2 - 1)
        by_key = {(item["数据时间"], item["站点"]) for item in merged}
        self.assertNotIn(("2026-08-01", "昌江区西郊街道"), by_key)

    # [BEGINNER-GUIDE] 函数 test_daily_figures_stop_when_two_stations_are_missing()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 extend()、row()、assertRaisesRegex()、merge_current_station_rows()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_figures_stop_when_two_stations_are_missing(self) -> None:
        raw = [row("2026-07-31", site, "达标") for site in SITE_ORDER]
        raw.extend(row("2026-08-01", site, "达标") for site in SITE_ORDER[2:])

        with self.assertRaisesRegex(GenerateError, "缺少站点"):
            merge_current_station_rows([], raw, date(2026, 8, 1))

    # [BEGINNER-GUIDE] 函数 test_assessment_city_summary_matches_seven_sites()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 append()、assessment_payload()、assertEqual()、row()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_assessment_city_summary_matches_seven_sites(self) -> None:
        current = [row("2026-08-01", site, "达标") for site in SITE_ORDER]
        current.append(row("2026-08-02", SITE_ORDER[0], "不达标"))
        payload = assessment_payload(current, [], date(2026, 8, 2))
        self.assertEqual(payload["city"]["passed"], 7)
        self.assertEqual(payload["city"]["failed"], 1)
        self.assertEqual(payload["city"]["remaining"], 349)


if __name__ == "__main__":
    unittest.main()
