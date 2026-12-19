import json
import tempfile
import unittest
from datetime import date
from pathlib import Path

from jingdezhen_air.storage.city_daily import (
    has_completed_monthly_review,
    load_ledger,
    materialize_city_daily,
    merge_city_daily_source,
    find_missing_city_daily_dates,
    monthly_review_refresh_required,
    record_completed_monthly_review,
    save_ledger,
)
from jingdezhen_air.storage.county_daily import load_county_ledger, update_county_ledger


class CityDailyLedgerTests(unittest.TestCase):
    # 验证按区间选用原始或审核版本。
    def test_raw_and_reviewed_versions_are_selected_by_period(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "source.xls"
            source.write_bytes(b"source")
            ledger = load_ledger(Path(folder) / "missing.json")
            raw = {
                "赣州市": {
                    date(2026, 7, 31): {"pm25": 25, "o3": 80, "aqi": 40},
                    date(2026, 8, 1): {"pm25": 14, "o3": 81, "aqi": 41},
                }
            }
            reviewed = {
                "赣州市": {
                    date(2026, 7, 31): {"pm25": 10, "o3": 79, "aqi": 38}
                }
            }
            merge_city_daily_source(ledger, raw, source_kind="raw", source_file=source)
            merge_city_daily_source(ledger, reviewed, source_kind="reviewed", source_file=source)
            effective = materialize_city_daily(
                ledger,
                cities=["赣州市"],
                start_date=date(2026, 7, 31),
                end_date=date(2026, 8, 1),
                raw_start=date(2026, 8, 1),
            )
            self.assertEqual(effective["赣州市"][date(2026, 7, 31)]["pm25"], 10)
            self.assertEqual(effective["赣州市"][date(2026, 8, 1)]["pm25"], 14)

    # 验证审核完成需要明确登记。
    def test_month_review_requires_explicit_completion_record(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "reviewed.xls"
            source.write_bytes(b"source")
            ledger = load_ledger(Path(folder) / "ledger.json")
            self.assertFalse(
                has_completed_monthly_review(ledger, month_start=date(2026, 7, 1))
            )
            record = record_completed_monthly_review(
                ledger,
                month_start=date(2026, 7, 1),
                month_end=date(2026, 7, 31),
                source_file=source,
                city_count=11,
            )
            self.assertTrue(
                has_completed_monthly_review(ledger, month_start=date(2026, 7, 1))
            )
            self.assertEqual(record["covered_days"], 31)
            self.assertEqual(record["status"], "completed")
            self.assertFalse(record["refresh_required"])

    # 验证审核前原始月份标记为待审核。
    def test_raw_month_is_explicitly_marked_pending_until_reviewed(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "raw.xls"
            source.write_bytes(b"source")
            ledger = load_ledger(Path(folder) / "ledger.json")
            merge_city_daily_source(
                ledger,
                {"赣州市": {date(2026, 8, 27): {"pm25": 14, "o3": 83, "aqi": 42}}},
                source_kind="raw",
                source_file=source,
            )
            record = ledger["monthly_review_records"]["2026-08"]
            self.assertEqual(record["status"], "pending")
            self.assertTrue(record["refresh_required"])
            self.assertEqual(record["review_due_date"], "2026-09-10")
            self.assertEqual(record["latest_raw_date"], "2026-08-27")
            self.assertFalse(
                monthly_review_refresh_required(
                    ledger,
                    month_start=date(2026, 8, 1),
                    as_of_date=date(2026, 9, 9),
                )
            )
            self.assertTrue(
                monthly_review_refresh_required(
                    ledger,
                    month_start=date(2026, 8, 1),
                    as_of_date=date(2026, 9, 10),
                )
            )

    # 验证平台修订前的值保留在历史记录。
    def test_changed_platform_value_is_retained_in_history(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "raw.xls"
            source.write_bytes(b"source")
            ledger_path = Path(folder) / "ledger.json"
            ledger = load_ledger(ledger_path)
            first = {"赣州市": {date(2026, 8, 27): {"pm25": 14, "o3": 80, "aqi": 40}}}
            second = {"赣州市": {date(2026, 8, 27): {"pm25": 15, "o3": 80, "aqi": 40}}}
            merge_city_daily_source(ledger, first, source_kind="raw", source_file=source)
            merge_city_daily_source(ledger, second, source_kind="raw", source_file=source)
            save_ledger(ledger_path, ledger)
            saved = json.loads(ledger_path.read_text(encoding="utf-8"))
            self.assertEqual(len(saved["change_history"]), 1)
            self.assertEqual(saved["change_history"][0]["previous_values"]["pm25"], 14)

    # 验证缺日判断支持只能遍历一次的生成器。
    def test_missing_dates_handles_single_pass_generator(self) -> None:
        ledger = {
            "records": {
                "景德镇市": {
                    "2026-08-01": {"raw": {"pm25": 10}},
                    "2026-08-02": {"raw": {"pm25": 11}},
                },
                "南昌市": {
                    "2026-08-01": {"raw": {"pm25": 12}},
                },
            }
        }
        cities = (city for city in ("景德镇市", "南昌市"))
        result = find_missing_city_daily_dates(
            ledger,
            cities=cities,
            start_date=date(2026, 8, 1),
            end_date=date(2026, 8, 2),
            source_kind="raw",
        )
        self.assertEqual(result, [date(2026, 8, 2)])


class CountyDailyLedgerTests(unittest.TestCase):
    # 验证重复更新区县日值不会重复登记。
    def test_county_daily_update_is_idempotent(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "county.xls"
            source.write_bytes(b"source")
            ledger_path = Path(folder) / "county.json"
            values = {"昌江区": 11.0, "珠山区": 12.0}
            first = update_county_ledger(
                ledger_path,
                observation_date=date(2026, 8, 27),
                values=values,
                source_file=source,
            )
            second = update_county_ledger(
                ledger_path,
                observation_date=date(2026, 8, 27),
                values=values,
                source_file=source,
            )
            self.assertEqual(first["inserted"], 2)
            self.assertEqual(second["unchanged"], 2)
            self.assertEqual(
                load_county_ledger(ledger_path)["records"]["昌江区"]["2026-08-27"]["pm25"],
                11.0,
            )


if __name__ == "__main__":
    unittest.main()
