"""V2-04 验收：工作流统一入口可干净导入且 main 与原模块同一对象。"""

import unittest

import briefing_launcher
import generate_briefing
import generate_daily_charts
import generate_weekly_charts
from jingdezhen_air.workflows import briefing, daily_charts, launcher, weekly_charts


class V2WorkflowsTest(unittest.TestCase):
    def test_briefing_entry_matches_original(self):
        self.assertIs(briefing.main, generate_briefing.main)
        self.assertIs(briefing.run, generate_briefing.run)
        self.assertIs(briefing.parse_args, generate_briefing.parse_args)
        self.assertIn("main", briefing.__all__)

    def test_daily_charts_entry_matches_original(self):
        self.assertIs(daily_charts.main, generate_daily_charts.main)
        self.assertIs(daily_charts.run, generate_daily_charts.run)
        self.assertIs(daily_charts.DailyMaterials, generate_daily_charts.DailyMaterials)
        self.assertIn("main", daily_charts.__all__)

    def test_weekly_charts_entry_matches_original(self):
        self.assertIs(weekly_charts.main, generate_weekly_charts.main)
        self.assertIs(weekly_charts.parse_args, generate_weekly_charts.parse_args)
        self.assertIs(weekly_charts.WeeklyMaterials, generate_weekly_charts.WeeklyMaterials)
        self.assertIn("main", weekly_charts.__all__)

    def test_launcher_entry_matches_original(self):
        self.assertIs(launcher.main, briefing_launcher.main)
        self.assertIs(launcher.main_menu, briefing_launcher.main_menu)
        self.assertIs(launcher.daily_full_suite, briefing_launcher.daily_full_suite)
        self.assertIn("main", launcher.__all__)


if __name__ == "__main__":
    unittest.main()
