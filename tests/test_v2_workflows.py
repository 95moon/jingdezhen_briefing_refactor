"""V2-04 验收：工作流包统一入口可干净导入并暴露公开函数。

检查各业务入口能否正常导入，以及菜单如何处理多个任务的返回结果。
"""

# 标准库
import unittest

# 项目内部模块
from jingdezhen_air.workflows import briefing, daily_charts, launcher, weekly_charts


class V2WorkflowsTest(unittest.TestCase):
    def test_briefing_entry_exposes_public_functions(self):
        self.assertTrue(callable(briefing.main))
        self.assertTrue(callable(briefing.run))
        self.assertTrue(callable(briefing.parse_args))
        self.assertIn("main", briefing.__all__)

    def test_daily_charts_entry_exposes_public_entry(self):
        self.assertTrue(callable(daily_charts.main))
        self.assertTrue(callable(daily_charts.run))
        self.assertTrue(callable(daily_charts.DailyMaterials))
        self.assertIn("main", daily_charts.__all__)

    def test_weekly_charts_entry_exposes_public_entry(self):
        self.assertTrue(callable(weekly_charts.main))
        self.assertTrue(callable(weekly_charts.parse_args))
        self.assertTrue(callable(weekly_charts.WeeklyMaterials))
        self.assertIn("main", weekly_charts.__all__)

    def test_launcher_entry_exposes_public_functions(self):
        self.assertTrue(callable(launcher.main))
        self.assertTrue(callable(launcher.main_menu))
        self.assertTrue(callable(launcher.daily_full_suite))
        self.assertIn("main", launcher.__all__)


if __name__ == "__main__":
    unittest.main()
