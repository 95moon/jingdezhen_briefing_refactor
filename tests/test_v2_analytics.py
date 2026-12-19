"""V2-10 验收：简报纯计算迁入 analytics.briefing_metrics 后的隔离性、重导出与口径边界。"""

from __future__ import annotations

import ast
import subprocess
import sys
import unittest
from dataclasses import fields
from datetime import date
from decimal import Decimal
from pathlib import Path

import generate_briefing
from jingdezhen_air import analytics
from jingdezhen_air.analytics import briefing_metrics
from jingdezhen_air.workflows import briefing

REPO_ROOT = Path(__file__).resolve().parents[1]
MOVED_NAMES = (
    "CitySummary",
    "aqi_category",
    "build_recap_and_county_text",
    "calculate_summaries",
    "current_year_source_periods",
    "format_city_recap_sentence",
    "format_concentration",
    "make_county_section",
    "rank_eq",
    "round_excel_one",
    "round_pm25_mean",
)


class V2AnalyticsTest(unittest.TestCase):
    # 验证单独导入 analytics 不会带起任何 workflow 模块或根目录旧入口。
    def test_analytics_import_does_not_load_workflows(self) -> None:
        code = (
            "import sys\n"
            "import jingdezhen_air.analytics as analytics\n"
            "import jingdezhen_air.analytics.briefing_metrics as metrics\n"
            "loaded = sorted(name for name in sys.modules if name.startswith('jingdezhen_air.workflows'))\n"
            "assert not loaded, loaded\n"
            "for name in ('generate_briefing', 'generate_daily_charts', 'generate_weekly_charts'):\n"
            "    assert name not in sys.modules, name\n"
            "assert analytics.rank_eq is metrics.rank_eq\n"
            "print('analytics_isolation_ok')\n"
        )
        result = subprocess.run(
            [sys.executable, "-c", code],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("analytics_isolation_ok", result.stdout)

    # 验证工作流与根入口的 11 个旧属性都与新模块是同一对象。
    def test_all_reexported_symbols_are_same_objects(self) -> None:
        for name in MOVED_NAMES:
            self.assertIn(name, analytics.__all__)
            self.assertIn(name, briefing_metrics.__all__)
            moved = getattr(briefing_metrics, name)
            self.assertIs(getattr(analytics, name), moved, name)
            self.assertIs(getattr(briefing, name), moved, name)
            self.assertIs(getattr(generate_briefing, name), moved, name)

    # 验证 CitySummary 字段顺序与后三项排名默认值保持原样。
    def test_city_summary_field_order_and_defaults(self) -> None:
        summary_fields = fields(briefing_metrics.CitySummary)
        self.assertEqual(
            [item.name for item in summary_fields],
            [
                "city_code",
                "city",
                "row_count",
                "first_date",
                "last_date",
                "pm25_valid_days",
                "aqi_valid_days",
                "good_days",
                "target_pm25",
                "target_aqi",
                "annual_pm25_mean",
                "good_rate",
                "target_pm25_rank",
                "annual_pm25_rank",
                "good_rate_rank",
            ],
        )
        for item in summary_fields[-3:]:
            self.assertEqual(item.default, 0, item.name)
        summary = briefing_metrics.CitySummary(
            city_code="360200",
            city="景德镇市",
            row_count=239,
            first_date="2026-01-01",
            last_date="2026-08-27",
            pm25_valid_days=239,
            aqi_valid_days=239,
            good_days=238,
            target_pm25=28.0,
            target_aqi=64.0,
            annual_pm25_mean=24.6,
            good_rate=99.6,
        )
        self.assertEqual(summary.target_pm25_rank, 0)
        self.assertEqual(summary.annual_pm25_rank, 0)
        self.assertEqual(summary.good_rate_rank, 0)

    # 验证排名、修约、空气等级与数据来源区间的边界样本。
    def test_ranking_rounding_and_category_boundaries(self) -> None:
        self.assertEqual(briefing_metrics.rank_eq(21.0, [28.0, 21.0, 35.0]), 1)
        self.assertEqual(briefing_metrics.rank_eq(28.0, [28.0, 21.0, 35.0]), 2)
        self.assertEqual(briefing_metrics.rank_eq(35.0, [28.0, 21.0, 35.0]), 3)
        self.assertEqual(briefing_metrics.rank_eq(99.5, [98.0, 99.5, 99.5], ascending=False), 1)
        self.assertEqual(briefing_metrics.round_pm25_mean([0.25, 0.25]), 0.2)
        self.assertEqual(briefing_metrics.round_pm25_mean([23.0, 24.0]), 23.5)
        with self.assertRaisesRegex(ValueError, "PM2.5 有效值不能为空"):
            briefing_metrics.round_pm25_mean([])
        self.assertEqual(briefing_metrics.round_excel_one(Decimal("98.85")), 98.9)
        self.assertEqual(briefing_metrics.round_excel_one(Decimal("94.35")), 94.4)
        expected_categories = {
            50: "优",
            51: "良",
            100: "良",
            101: "轻度污染",
            150: "轻度污染",
            151: "中度污染",
            200: "中度污染",
            201: "重度污染",
            300: "重度污染",
            301: "严重污染",
        }
        for aqi, label in expected_categories.items():
            self.assertEqual(briefing_metrics.aqi_category(aqi), label, aqi)
        self.assertEqual(
            briefing_metrics.current_year_source_periods(
                date(2026, 8, 9), policy_date=date(2026, 8, 10)
            ),
            ((date(2026, 1, 1), date(2026, 7, 31)), (date(2026, 8, 1), date(2026, 8, 9))),
        )
        self.assertEqual(
            briefing_metrics.current_year_source_periods(
                date(2026, 8, 8), policy_date=date(2026, 8, 9)
            ),
            ((date(2026, 1, 1), date(2026, 6, 30)), (date(2026, 7, 1), date(2026, 8, 8))),
        )

    # 验证 analytics 模块文档全为中文、无省略号占位与禁用词，且无上层包依赖字样。
    def test_analytics_docstrings_follow_chinese_rules(self) -> None:
        for path in (
            Path(briefing_metrics.__file__),
            Path(analytics.__file__),
        ):
            source = path.read_text(encoding="utf-8")
            for word in ("正名", "落盘", "锚定", "探针", "物化", "交接容器", "锁死", "契约", "试读", "候选表"):
                self.assertNotIn(word, source, f"{path.name}:{word}")
        source = Path(briefing_metrics.__file__).read_text(encoding="utf-8")
        for token in ("workflows", "storage", "downloads", "access_lock", "playwright", "generate_"):
            self.assertNotIn(token, source, token)
        tree = ast.parse(source)
        self.assertTrue(ast.get_docstring(tree))
        for node in ast.walk(tree):
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                doc = ast.get_docstring(node) or ""
                label = f"L{node.lineno} {node.name}"
                self.assertTrue(doc.strip(), label)
                self.assertTrue(any("\u4e00" <= ch <= "\u9fff" for ch in doc), label)
                self.assertNotIn("...", doc, label)
                self.assertNotIn("{...}", doc, label)


if __name__ == "__main__":
    unittest.main()
