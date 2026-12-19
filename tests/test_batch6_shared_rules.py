from __future__ import annotations

import os
import subprocess
import sys
import unittest
from datetime import date, datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

import jingdezhen_air.workflows.briefing as briefing
import jingdezhen_air.workflows.daily_charts as daily_charts
from jingdezhen_air.storage.city_daily import (
    CityDailyLedgerError,
    load_ledger,
    merge_city_daily_source,
    new_ledger,
    save_ledger,
    sync_city_daily_ledger,
)
from jingdezhen_air.common.excel_io import find_excel_column_index, find_excel_header_row, parse_hourly_time, read_xls_matrix
from jingdezhen_air.common.file_io import write_json_atomically
from jingdezhen_air.config.policy import split_reviewed_and_raw_periods
from jingdezhen_air.common.runtime_tools import find_node_executable


class Batch6LedgerTests(unittest.TestCase):
    # 验证日报、日图和周图各自的跨月跨年日期边界。
    def test_report_dates_keep_the_existing_month_and_year_boundaries(self):
        cutoff = date(2026, 8, 9)
        publication = date(2026, 8, 10)
        reviewed, raw = briefing.current_year_source_periods(cutoff, policy_date=publication)
        self.assertEqual((reviewed[1], raw[0]), (date(2026, 7, 31), date(2026, 8, 1)))
        self.assertEqual(daily_charts.current_year_daily_periods(cutoff, policy_date=publication), (reviewed[1], raw[0]))
        self.assertEqual(split_reviewed_and_raw_periods(date(2026, 7, 1), cutoff), (None, (date(2026, 7, 1), cutoff)))
        self.assertEqual(
            daily_charts.current_year_daily_periods(date(2026, 8, 31), policy_date=date(2026, 9, 1)),
            (date(2026, 6, 30), date(2026, 7, 1)),
        )
        self.assertEqual(daily_charts.current_year_daily_periods(date(2026, 1, 10)), (None, date(2026, 1, 1)))

    # 验证两种读取器都拒绝同键异值的记录。
    def test_conflicting_duplicates_are_rejected_in_both_readers(self):
        day = date(2026, 8, 9)
        path = Path("source.xls")
        with patch.object(briefing, "read_city_records", return_value={
            "360200": [briefing.Observation(day, 10, 40), briefing.Observation(day, 99, 40)],
        }):
            with self.assertRaisesRegex(briefing.BriefingError, "source.xls.*景德镇市/2026-08-09"):
                briefing.read_briefing_city_daily(path, start_date=day, end_date=day)
        header = ["城市", "日期", "PM2.5", "O3", "AQI"]
        first = ["景德镇市", day.isoformat(), 10, 70, 40]
        second = ["景德镇市", day.isoformat(), 99, 70, 40]
        with patch.object(daily_charts, "read_xls_matrix", return_value=[header, first, second]):
            with self.assertRaisesRegex(daily_charts.DailyChartError, "source.xls.*景德镇市/2026-08-09"):
                daily_charts.parse_city_daily([path])
        with patch.object(daily_charts, "read_xls_matrix", side_effect=[[header, first, first], [header, second]]):
            daily = daily_charts.parse_city_daily([path, Path("next.xls")])
        self.assertEqual(daily["景德镇市"][day]["pm25"], 99)

    # 验证审核段不全时原始段和完成标记都不落盘。
    def test_incomplete_review_does_not_save_raw_or_the_review_marker(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            ledger_path = root / "ledger.json"
            ledger = new_ledger()
            merge_city_daily_source(
                ledger, {"景德镇市": {date(2026, 7, 31): {"pm25": 10}}},
                source_kind="raw", source_file=root / "july.xls",
            )
            save_ledger(ledger_path, ledger)
            before = ledger_path.read_bytes()
            day = date(2026, 8, 9)
            download = Mock(side_effect=[(root / "raw.xls", []), (root / "reviewed.xls", [])])
            read_daily = Mock(side_effect=[
                {"景德镇市": {day: {"pm25": 12}}},
                {"景德镇市": {date(2026, 7, 31): {"pm25": 11}}},
            ])
            with self.assertRaisesRegex(CityDailyLedgerError, "审核文件不完整"):
                sync_city_daily_ledger(
                    ledger_path, target_date=day, policy_date=date(2026, 8, 10),
                    cities=["景德镇市"], raw_pollutants=("pm25",),
                    download=download, read_daily=read_daily,
                )
            self.assertEqual(ledger_path.read_bytes(), before)

    # 验证两进程写入后两份更新、审核标记与臭氧值都保留。
    def test_two_processes_keep_both_updates_review_marker_and_o3(self):
        worker = """
import sys, time
from datetime import date, timedelta
from pathlib import Path
from jingdezhen_air.storage.city_daily import sync_city_daily_ledger

root, day_text, other_text = sys.argv[1:]
root = Path(root)
day = date.fromisoformat(day_text)
def download(**request):
    return root / (request["verity_state"] + ".xls"), []
def read_daily(path, *, start_date, end_date):
    if path.name == "0.xls":
        (root / day_text).touch()
        deadline = time.monotonic() + 8
        while not (root / other_text).is_file():
            if time.monotonic() > deadline:
                raise TimeoutError("test rendezvous")
            time.sleep(0.02)
    return {"city": {
        start_date + timedelta(days=offset): {"pm25": float(day.day)}
        for offset in range((end_date - start_date).days + 1)
    }}
sync_city_daily_ledger(root / "ledger.json", target_date=day, policy_date=day + timedelta(days=1),
                       cities=["city"], raw_pollutants=("pm25",), download=download, read_daily=read_daily)
"""
        with TemporaryDirectory() as folder:
            root = Path(folder)
            path = root / "ledger.json"
            ledger = new_ledger()
            merge_city_daily_source(
                ledger, {"city": {date(2026, 7, 31): {"pm25": 5}, date(2026, 8, 9): {"pm25": 5, "o3": 70}}},
                source_kind="raw", source_file=root / "initial.xls",
            )
            save_ledger(path, ledger)
            with (
                subprocess.Popen([sys.executable, "-B", "-c", worker, folder, "2026-08-08", "2026-08-09"]) as first,
                subprocess.Popen([sys.executable, "-B", "-c", worker, folder, "2026-08-09", "2026-08-08"]) as second,
            ):
                self.assertEqual(first.wait(timeout=15), 0)
                self.assertEqual(second.wait(timeout=15), 0)
            updated = load_ledger(path)
            records = updated["records"]["city"]
            self.assertEqual(records["2026-08-08"]["raw"]["values"]["pm25"], 8)
            self.assertEqual(records["2026-08-09"]["raw"]["values"], {"pm25": 9.0, "o3": 70.0, "aqi": None})
            self.assertEqual(set(records["2026-07-31"]), {"raw", "reviewed"})
            self.assertEqual(updated["monthly_review_records"]["2026-07"]["status"], "completed")
            self.assertEqual(updated["monthly_review_records"]["2026-08"]["latest_raw_date"], "2026-08-09")
            self.assertEqual(len(updated["change_history"]), 1)

    # 验证替换失败后旧文件内容不变。
    def test_atomic_replacement_keeps_previous_bytes_on_failure(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "ledger.json"
            write_json_atomically(path, {"version": 1})
            before = path.read_bytes()
            with patch.object(Path, "replace", side_effect=PermissionError):
                with self.assertRaises(PermissionError):
                    write_json_atomically(path, {"version": 2})
            self.assertEqual(path.read_bytes(), before)
            self.assertEqual(list(Path(folder).iterdir()), [path])


class Batch6UtilityTests(unittest.TestCase):
    # 验证重复列优先取左侧，读表失败仍释放工作簿。
    def test_excel_helpers_keep_leftmost_match_and_release_failed_workbook(self):
        self.assertEqual(find_excel_column_index(["日均PM2.5", "PM2.5"], ("PM2.5",)), 0)
        self.assertEqual(find_excel_header_row([["说明"], ["PM₂.₅", "时间"]], ("PM2.5", "时间")), (1, ["PM2.5", "时间"]))
        self.assertEqual(parse_hourly_time("2026-08-10 00:59:00"), datetime(2026, 8, 10))
        self.assertIsNone(parse_hourly_time("2026-08-10 24时"))
        book = Mock()
        book.sheet_by_index.side_effect = IndexError
        with patch("jingdezhen_air.common.excel_io.xlrd.open_workbook", return_value=book):
            with self.assertRaises(IndexError):
                read_xls_matrix(Path("empty.xls"))
        book.release_resources.assert_called_once_with()

    # 验证显式指定的 Node 路径无效时不静默改用其他程序。
    def test_node_override_is_explicit_and_missing_override_does_not_fall_back(self):
        with TemporaryDirectory() as folder:
            binary = Path(folder) / "custom node.exe"
            binary.touch()
            with patch.dict(os.environ, JDZ_NODE=str(binary)):
                self.assertEqual(find_node_executable(), str(binary.resolve()))
            with patch.dict(os.environ, JDZ_NODE=str(binary.with_name("missing.exe"))):
                self.assertIsNone(find_node_executable())
