from __future__ import annotations

import json
import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

from station_daily_ledger import (
    contiguous_date_ranges,
    export_station_daily_workbook,
    load_station_daily_ledger,
    materialize_station_daily,
    merge_station_daily_source,
    missing_station_daily_dates,
    save_station_daily_ledger,
)


STATIONS = ("部陶研所", "老干部活动中心", "青少年活动中心", "兽医站")


# [BEGINNER-GUIDE] 类 StationDailyLedgerTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class StationDailyLedgerTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_merge_deduplicates_and_retains_platform_change_history()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 load_station_daily_ledger()、merge_station_daily_source()、assertEqual()、Path()、date()、items()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_merge_deduplicates_and_retains_platform_change_history(self) -> None:
        ledger = load_station_daily_ledger(Path("missing.json"))
        rows = {
            station: {date(2026, 8, 17): 10.0, date(2026, 8, 18): 11.0}
            for station in STATIONS
        }
        result = merge_station_daily_source(
            ledger,
            rows,
            source_file=Path(__file__),
            query_start=date(2026, 8, 17),
            query_end=date(2026, 8, 18),
            downloaded_at="2026-08-19T08:00:00+08:00",
        )
        self.assertEqual(result["inserted"], 8)
        duplicate = merge_station_daily_source(
            ledger,
            rows,
            source_file=Path(__file__),
            query_start=date(2026, 8, 17),
            query_end=date(2026, 8, 18),
            downloaded_at="2026-08-19T09:00:00+08:00",
        )
        self.assertEqual(duplicate["unchanged"], 8)
        self.assertEqual(len(ledger["change_history"]), 0)
        changed_rows = {station: dict(values) for station, values in rows.items()}
        changed_rows[STATIONS[0]][date(2026, 8, 18)] = 12.0
        changed = merge_station_daily_source(
            ledger,
            changed_rows,
            source_file=Path(__file__),
            query_start=date(2026, 8, 17),
            query_end=date(2026, 8, 18),
            downloaded_at="2026-08-19T10:00:00+08:00",
        )
        self.assertEqual(changed["changed"], 1)
        self.assertEqual(
            ledger["records"][STATIONS[0]]["2026-08-18"]["pm25_raw"], 12.0
        )
        self.assertEqual(ledger["change_history"][0]["previous_pm25_raw"], 11.0)

    # [BEGINNER-GUIDE] 函数 test_missing_ranges_and_materialize_use_station_date_key()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 load_station_daily_ledger()、merge_station_daily_source()、missing_station_daily_dates()、assertEqual()、materialize_station_daily()、Path()、contiguous_date_ranges()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_missing_ranges_and_materialize_use_station_date_key(self) -> None:
        ledger = load_station_daily_ledger(Path("missing.json"))
        rows = {
            station: {
                date(2026, 8, 17): 10.0,
                date(2026, 8, 19): 12.0,
            }
            for station in STATIONS
        }
        merge_station_daily_source(
            ledger,
            rows,
            source_file=Path(__file__),
            query_start=date(2026, 8, 17),
            query_end=date(2026, 8, 19),
        )
        missing = missing_station_daily_dates(
            ledger,
            stations=STATIONS,
            start_date=date(2026, 8, 17),
            end_date=date(2026, 8, 20),
        )
        self.assertEqual(missing, [date(2026, 8, 18), date(2026, 8, 20)])
        self.assertEqual(
            contiguous_date_ranges(missing),
            [(date(2026, 8, 18), date(2026, 8, 18)), (date(2026, 8, 20), date(2026, 8, 20))],
        )
        materialized = materialize_station_daily(
            ledger,
            stations=STATIONS,
            start_date=date(2026, 8, 17),
            end_date=date(2026, 8, 17),
        )
        self.assertEqual(materialized[STATIONS[2]][date(2026, 8, 17)], 10.0)

    # [BEGINNER-GUIDE] 函数 test_official_missing_value_is_a_covered_record()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 load_station_daily_ledger()、merge_station_daily_source()、assertEqual()、materialize_station_daily()、assertIsNone()、Path()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_official_missing_value_is_a_covered_record(self) -> None:
        ledger = load_station_daily_ledger(Path("missing.json"))
        rows = {station: {date(2026, 8, 17): 10.0} for station in STATIONS}
        rows[STATIONS[0]][date(2026, 8, 17)] = None
        merge_station_daily_source(
            ledger,
            rows,
            source_file=Path(__file__),
            query_start=date(2026, 8, 17),
            query_end=date(2026, 8, 17),
        )
        self.assertEqual(
            missing_station_daily_dates(
                ledger,
                stations=STATIONS,
                start_date=date(2026, 8, 17),
                end_date=date(2026, 8, 17),
            ),
            [],
        )
        materialized = materialize_station_daily(
            ledger,
            stations=STATIONS,
            start_date=date(2026, 8, 17),
            end_date=date(2026, 8, 17),
        )
        self.assertIsNone(materialized[STATIONS[0]][date(2026, 8, 17)])

    # [BEGINNER-GUIDE] 函数 test_json_and_annual_excel_are_view_only_outputs()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、load_station_daily_ledger()、merge_station_daily_source()、save_station_daily_ledger()、assertEqual()、export_station_daily_workbook()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_json_and_annual_excel_are_view_only_outputs(self) -> None:
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            ledger_path = root / "private" / "station_daily.json"
            ledger = load_station_daily_ledger(ledger_path)
            merge_station_daily_source(
                ledger,
                {station: {date(2026, 8, 17): 10.0} for station in STATIONS},
                source_file=Path(__file__),
                query_start=date(2026, 8, 17),
                query_end=date(2026, 8, 17),
            )
            save_station_daily_ledger(ledger_path, ledger)
            self.assertEqual(json.loads(ledger_path.read_text(encoding="utf-8"))["version"], 1)
            workbook_path = export_station_daily_workbook(
                project_dir=Path(__file__).resolve().parents[1],
                ledger_path=ledger_path,
                year=2026,
                workbook_path=root / "station_daily.xlsx",
            )
            workbook = load_workbook(workbook_path, read_only=True, data_only=False)
            try:
                self.assertEqual(workbook["四国控站官方日均"]["A2"].value, STATIONS[0])
                self.assertEqual(workbook["四国控站官方日均"]["C2"].value, 10)
                self.assertEqual(workbook["数据说明"]["A4"].value, "人工修改")
            finally:
                workbook.close()


if __name__ == "__main__":
    unittest.main()
