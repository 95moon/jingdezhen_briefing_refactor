"""V2-01 验收：jingdezhen_air 配置包路径常量与统计口径规则。"""

import unittest
from datetime import date
from pathlib import Path

from jingdezhen_air.config import paths as v2_paths
from jingdezhen_air.config import policy as v2_policy


REPO_ROOT = Path(__file__).resolve().parents[1]


class V2ConfigTest(unittest.TestCase):
    def test_project_root_points_to_repo_root(self):
        self.assertEqual(v2_paths.PROJECT_ROOT, REPO_ROOT)
        self.assertEqual(
            v2_paths.system_ledger_root(REPO_ROOT), v2_paths.SYSTEM_LEDGER_ROOT
        )

    def test_path_constants_stay_under_project_root(self):
        names = (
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
            value = getattr(v2_paths, name)
            self.assertIsInstance(value, Path, name)
            self.assertTrue(value.is_relative_to(REPO_ROOT), name)

    def test_policy_symbols_exposed(self):
        self.assertEqual(v2_policy.PREVIOUS_MONTH_RAW_THROUGH_DAY, 9)
        self.assertTrue(callable(v2_policy.split_reviewed_and_raw_periods))

    def test_cutoff_day_9_and_10_switch(self):
        day9 = v2_policy.split_reviewed_and_raw_periods(
            date(2026, 3, 1), date(2026, 4, 9)
        )
        self.assertEqual(day9, (None, (date(2026, 3, 1), date(2026, 4, 9))))

        day10 = v2_policy.split_reviewed_and_raw_periods(
            date(2026, 3, 1), date(2026, 4, 10)
        )
        self.assertEqual(
            day10,
            ((date(2026, 3, 1), date(2026, 3, 31)), (date(2026, 4, 1), date(2026, 4, 10))),
        )


if __name__ == "__main__":
    unittest.main()
