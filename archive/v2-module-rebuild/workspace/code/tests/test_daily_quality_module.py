import json
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path

from business.air_quality.daily_quality import (
    CITY_DAILY_QC_RULES,
    assess_city_daily_quality,
    apply_city_daily_quality_corrections,
)


class DailyQualityModuleTests(unittest.TestCase):
    def test_recent_median_mad_flags_spikes_without_changing_source_data(self) -> None:
        target = date(2026, 8, 27)
        cities = ["景德镇市", "赣州市", "九江市"]
        daily = {city: {} for city in cities}
        for city in cities:
            for offset in range(7, 0, -1):
                daily[city][target - timedelta(days=offset)] = {
                    "pm25": 10.0,
                    "o3": 50.0,
                    "aqi": 40.0,
                }
            daily[city][target] = {"pm25": 30.0, "o3": 50.0, "aqi": 40.0}

        report = assess_city_daily_quality(
            daily,
            target_date=target,
            city_names=cities,
        )

        self.assertEqual(report["status"], "blocked")
        self.assertEqual(report["alert_count"], 3)
        self.assertEqual(daily["赣州市"][target]["pm25"], 30.0)
        self.assertEqual(report["policy"]["rules"], CITY_DAILY_QC_RULES)

    def test_insufficient_history_does_not_raise_an_alert(self) -> None:
        target = date(2026, 8, 27)
        daily = {
            "赣州市": {
                target - timedelta(days=offset): {"pm25": 10.0}
                for offset in range(6, 0, -1)
            }
        }
        daily["赣州市"][target] = {"pm25": 100.0}

        report = assess_city_daily_quality(
            daily,
            target_date=target,
            city_names=["赣州市"],
        )

        self.assertEqual(report["status"], "passed")
        self.assertEqual(report["checks"], [])

    def test_verified_correction_accepts_reviewed_revision_and_skips_other_dates(self) -> None:
        target = date(2026, 8, 27)
        correction_day = date(2026, 8, 26)
        daily = {"赣州市": {correction_day: {"pm25": 11.0}}}
        rows = [
            {
                "date": correction_day.isoformat(),
                "city": "赣州市",
                "pollutant": "pm25",
                "original_value": 10,
                "accepted_original_values": [10, 11],
                "corrected_value": 7,
            },
            {
                "date": "2026-08-28",
                "city": "赣州市",
                "pollutant": "pm25",
                "original_value": 10,
                "corrected_value": 8,
            },
            {
                "date": "2025-08-26",
                "city": "赣州市",
                "pollutant": "pm25",
                "original_value": 10,
                "corrected_value": 9,
            },
        ]
        with tempfile.TemporaryDirectory() as folder:
            corrections_path = Path(folder) / "corrections.json"
            corrections_path.write_text(
                json.dumps({"corrections": rows}), encoding="utf-8"
            )
            applied = apply_city_daily_quality_corrections(
                daily,
                corrections_path=corrections_path,
                target_date=target,
                start_date=date(2026, 8, 1),
                error_type=RuntimeError,
            )

        self.assertEqual(len(applied), 1)
        self.assertEqual(applied[0]["status"], "applied_over_reviewed_revision")
        self.assertEqual(daily["赣州市"][correction_day]["pm25"], 7.0)

    def test_correction_rejects_unrecognized_source_value(self) -> None:
        target = date(2026, 8, 27)
        correction_day = date(2026, 8, 26)
        daily = {"赣州市": {correction_day: {"pm25": 12.0}}}
        row = {
            "date": correction_day.isoformat(),
            "city": "赣州市",
            "pollutant": "pm25",
            "original_value": 10,
            "corrected_value": 7,
        }
        with tempfile.TemporaryDirectory() as folder:
            corrections_path = Path(folder) / "corrections.json"
            corrections_path.write_text(
                json.dumps({"corrections": [row]}), encoding="utf-8"
            )
            with self.assertRaisesRegex(RuntimeError, "人工质控修正原值不一致"):
                apply_city_daily_quality_corrections(
                    daily,
                    corrections_path=corrections_path,
                    target_date=target,
                    error_type=RuntimeError,
                )

        self.assertEqual(daily["赣州市"][correction_day]["pm25"], 12.0)


if __name__ == "__main__":
    unittest.main()
