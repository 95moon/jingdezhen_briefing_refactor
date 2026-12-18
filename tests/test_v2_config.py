"""V2-01 验收：jingdezhen_air 配置骨架迁移与旧入口转发。"""

import unittest
from datetime import date
from pathlib import Path

import data_paths
import pollutant_source_policy
from jingdezhen_air.config import paths as v2_paths
from jingdezhen_air.config import policy as v2_policy


REPO_ROOT = Path(__file__).resolve().parents[1]


class V2ConfigTest(unittest.TestCase):
    def test_project_root_points_to_repo_root(self):
        self.assertEqual(v2_paths.PROJECT_ROOT, REPO_ROOT)
        self.assertEqual(data_paths.PROJECT_ROOT, REPO_ROOT)

    def test_path_constants_match_legacy_module(self):
        names = (
            "PROJECT_ROOT",
            "AIR_QUALITY_DATA_ROOT",
            "SYSTEM_LEDGER_ROOT",
            "CITY_DAILY_LEDGER_PATH",
            "CITY_DAILY_MANUAL_OVERRIDES_PATH",
            "COUNTY_DAILY_LEDGER_PATH",
            "FOUR_STATION_HOURLY_LEDGER_PATH",
            "STATION_DAILY_LEDGER_PATH",
            "DAILY_LOCAL_CACHE_ROOT",
            "WEEKLY_LOCAL_CACHE_ROOT",
            "DAILY_OFFICIAL_CACHE_INDEX_PATH",
            "WEEKLY_OFFICIAL_CACHE_INDEX_PATH",
        )
        for name in names:
            self.assertEqual(getattr(data_paths, name), getattr(v2_paths, name), name)
        self.assertEqual(data_paths.system_ledger_root, v2_paths.system_ledger_root)

    def test_policy_symbols_forwarded(self):
        self.assertIs(
            pollutant_source_policy.split_reviewed_and_raw_periods,
            v2_policy.split_reviewed_and_raw_periods,
        )
        self.assertEqual(
            pollutant_source_policy.PREVIOUS_MONTH_RAW_THROUGH_DAY,
            v2_policy.PREVIOUS_MONTH_RAW_THROUGH_DAY,
        )

    def test_cutoff_day_9_and_10_switch(self):
        day9 = pollutant_source_policy.split_reviewed_and_raw_periods(
            date(2026, 3, 1), date(2026, 4, 9)
        )
        self.assertEqual(day9, (None, (date(2026, 3, 1), date(2026, 4, 9))))

        day10 = pollutant_source_policy.split_reviewed_and_raw_periods(
            date(2026, 3, 1), date(2026, 4, 10)
        )
        self.assertEqual(
            day10,
            ((date(2026, 3, 1), date(2026, 3, 31)), (date(2026, 4, 1), date(2026, 4, 10))),
        )


if __name__ == "__main__":
    unittest.main()
