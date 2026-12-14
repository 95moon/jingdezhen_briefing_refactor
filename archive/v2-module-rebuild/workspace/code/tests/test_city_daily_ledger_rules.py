import json
import tempfile
import unittest
from datetime import date
from pathlib import Path

import city_daily_ledger as city_ledger
from business.air_quality import city_daily_ledger_rules as ledger_rules
from data_sources.air_quality import city_daily_ledger_storage as ledger_storage

from city_daily_ledger import (
    CityDailyLedgerError,
    apply_excel_manual_overrides,
    apply_manual_corrections,
    load_ledger,
    merge_source,
    record_completed_monthly_review,
)


class CityDailyLedgerCompatibilityTests(unittest.TestCase):
    def test_existing_module_reexports_ledger_rules_and_error_type(self) -> None:
        self.assertIs(city_ledger.CityDailyLedgerError, ledger_rules.CityDailyLedgerError)
        self.assertIs(city_ledger.new_ledger, ledger_rules.new_ledger)
        self.assertIs(city_ledger.merge_source, ledger_rules.merge_source)
        self.assertIs(city_ledger.materialize, ledger_rules.materialize)

    def test_existing_module_reexports_storage_adapters(self) -> None:
        self.assertIs(city_ledger.load_ledger, ledger_storage.load_ledger)
        self.assertIs(city_ledger.save_ledger, ledger_storage.save_ledger)
        self.assertIs(city_ledger.import_excel_manual_overrides, ledger_storage.import_excel_manual_overrides)
        self.assertIs(city_ledger.export_excel_view, ledger_storage.export_excel_view)


class CityDailyLedgerRuleTests(unittest.TestCase):
    def test_manual_corrections_apply_only_eligible_records(self) -> None:
        target = date(2026, 8, 28)
        correction_day = date(2026, 8, 26)
        daily = {
            "赣州市": {
                correction_day: {"pm25": 14.0, "o3": 80.0, "aqi": 40.0}
            }
        }
        records = [
            {
                "date": correction_day.isoformat(),
                "city": "赣州市",
                "pollutant": "pm25",
                "original_value": 14,
                "accepted_original_values": [14],
                "corrected_value": 7,
                "reason": "test correction",
            },
            {
                "date": "2026-08-29",
                "city": "赣州市",
                "pollutant": "pm25",
                "original_value": 14,
                "accepted_original_values": [14],
                "corrected_value": 8,
                "reason": "future record",
            },
            {
                "date": "2025-08-26",
                "city": "赣州市",
                "pollutant": "pm25",
                "original_value": 14,
                "accepted_original_values": [14],
                "corrected_value": 9,
                "reason": "prior year record",
            },
        ]
        applied = ledger_rules.apply_manual_correction_records(
            daily, records, target_date=target
        )

        self.assertEqual(len(applied), 1)
        self.assertEqual(applied[0]["source_value"], 14.0)
        self.assertEqual(applied[0]["status"], "applied")
        self.assertEqual(daily["赣州市"][correction_day]["pm25"], 7.0)

    def test_manual_correction_rejects_unrecognized_source_value(self) -> None:
        correction_day = date(2026, 8, 26)
        daily = {"赣州市": {correction_day: {"pm25": 12.0}}}
        with tempfile.TemporaryDirectory() as folder:
            corrections_path = Path(folder) / "corrections.json"
            corrections_path.write_text(
                json.dumps(
                    {
                        "corrections": [
                            {
                                "date": correction_day.isoformat(),
                                "city": "赣州市",
                                "pollutant": "pm25",
                                "original_value": 14,
                                "accepted_original_values": [14],
                                "corrected_value": 7,
                            }
                        ]
                    }
                ),
                encoding="utf-8",
            )
            with self.assertRaisesRegex(
                CityDailyLedgerError, "人工修正与台账来源值不一致"
            ):
                apply_manual_corrections(
                    daily,
                    corrections_path=corrections_path,
                    target_date=date(2026, 8, 28),
                )
        self.assertEqual(daily["赣州市"][correction_day]["pm25"], 12.0)

    def test_excel_overrides_respect_year_target_and_start_date(self) -> None:
        target = date(2026, 8, 28)
        included_day = date(2026, 8, 26)
        daily = {
            "赣州市": {
                included_day: {"pm25": 14.0},
                date(2026, 8, 10): {"pm25": 20.0},
            }
        }
        items = [
            {
                "date": included_day.isoformat(),
                "city": "赣州市",
                "pollutant": "pm25",
                "confirmed_value": 7,
            },
            {
                "date": "2026-08-10",
                "city": "赣州市",
                "pollutant": "pm25",
                "confirmed_value": 8,
            },
            {
                "date": "2026-08-29",
                "city": "赣州市",
                "pollutant": "pm25",
                "confirmed_value": 9,
            },
            {
                "date": "2025-08-26",
                "city": "赣州市",
                "pollutant": "pm25",
                "confirmed_value": 10,
            },
        ]
        applied = ledger_rules.apply_excel_manual_override_records(
            daily,
            items,
            target_date=target,
            start_date=date(2026, 8, 20),
        )

        self.assertEqual(len(applied), 1)
        self.assertEqual(applied[0]["value_before_excel_override"], 14.0)
        self.assertEqual(applied[0]["status"], "applied_from_excel_ledger")
        self.assertEqual(daily["赣州市"][included_day]["pm25"], 7.0)
        self.assertEqual(daily["赣州市"][date(2026, 8, 10)]["pm25"], 20.0)

    def test_excel_override_rejects_unknown_record(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            overrides_path = Path(folder) / "overrides.json"
            overrides_path.write_text(
                json.dumps(
                    {
                        "overrides": [
                            {
                                "date": "2026-08-26",
                                "city": "赣州市",
                                "pollutant": "pm25",
                                "confirmed_value": 7,
                            }
                        ]
                    }
                ),
                encoding="utf-8",
            )
            with self.assertRaisesRegex(
                CityDailyLedgerError, "Excel台账人工值找不到对应数据"
            ):
                apply_excel_manual_overrides(
                    {},
                    overrides_path=overrides_path,
                    target_date=date(2026, 8, 28),
                )

    def test_manual_correction_file_adapter_reads_json(self) -> None:
        correction_day = date(2026, 8, 26)
        daily = {"赣州市": {correction_day: {"pm25": 14.0}}}
        with tempfile.TemporaryDirectory() as folder:
            corrections_path = Path(folder) / "corrections.json"
            corrections_path.write_text(
                json.dumps(
                    {
                        "corrections": [
                            {
                                "date": correction_day.isoformat(),
                                "city": "赣州市",
                                "pollutant": "pm25",
                                "original_value": 14,
                                "corrected_value": 7,
                                "reason": "test correction",
                            }
                        ]
                    }
                ),
                encoding="utf-8",
            )
            applied = apply_manual_corrections(
                daily,
                corrections_path=corrections_path,
                target_date=date(2026, 8, 28),
            )
        self.assertEqual(applied[0]["status"], "applied")
        self.assertEqual(daily["赣州市"][correction_day]["pm25"], 7.0)

    def test_excel_override_file_adapter_reads_json(self) -> None:
        override_day = date(2026, 8, 26)
        daily = {"赣州市": {override_day: {"pm25": 14.0}}}
        with tempfile.TemporaryDirectory() as folder:
            overrides_path = Path(folder) / "overrides.json"
            overrides_path.write_text(
                json.dumps(
                    {
                        "overrides": [
                            {
                                "date": override_day.isoformat(),
                                "city": "赣州市",
                                "pollutant": "pm25",
                                "confirmed_value": 7,
                            }
                        ]
                    }
                ),
                encoding="utf-8",
            )
            applied = apply_excel_manual_overrides(
                daily,
                overrides_path=overrides_path,
                target_date=date(2026, 8, 28),
            )
        self.assertEqual(applied[0]["status"], "applied_from_excel_ledger")
        self.assertEqual(daily["赣州市"][override_day]["pm25"], 7.0)

    def test_completed_month_is_not_reset_by_later_raw_merge(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "raw.xls"
            source.write_bytes(b"test input")
            ledger = load_ledger(root / "ledger.json")
            merge_source(
                ledger,
                {"赣州市": {date(2026, 8, 27): {"pm25": 14, "o3": 83, "aqi": 42}}},
                source_kind="raw",
                source_file=source,
            )
            record_completed_monthly_review(
                ledger,
                month_start=date(2026, 8, 1),
                month_end=date(2026, 8, 31),
                source_file=source,
                city_count=11,
            )
            merge_source(
                ledger,
                {"赣州市": {date(2026, 8, 28): {"pm25": 15, "o3": 84, "aqi": 43}}},
                source_kind="raw",
                source_file=source,
            )
            review = ledger["monthly_review_records"]["2026-08"]

        self.assertEqual(review["status"], "completed")
        self.assertFalse(review["refresh_required"])

    def test_missing_manual_files_are_ignored(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            daily = {"赣州市": {date(2026, 8, 26): {"pm25": 14.0}}}
            self.assertEqual(
                apply_manual_corrections(
                    daily,
                    corrections_path=root / "missing-corrections.json",
                    target_date=date(2026, 8, 28),
                ),
                [],
            )
            self.assertEqual(
                apply_excel_manual_overrides(
                    daily,
                    overrides_path=root / "missing-overrides.json",
                    target_date=date(2026, 8, 28),
                ),
                [],
            )


if __name__ == "__main__":
    unittest.main()
