import csv
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

import forecast_backtest
from forecast_backtest import (
    history_baseline,
    published_forecast_comparison,
    release_improvement_summaries,
    summarize,
    wind_direction,
    wmo_condition,
)


# [BEGINNER-GUIDE] 类 ForecastBacktestTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class ForecastBacktestTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_weather_code_and_wind_are_normalized()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、wmo_condition()、wind_direction()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_weather_code_and_wind_are_normalized(self):
        self.assertEqual(wmo_condition(0), "晴")
        self.assertEqual(wmo_condition(95), "雷阵雨")
        self.assertEqual(wind_direction(181), "南")
        self.assertEqual(wind_direction(359), "北")

    # [BEGINNER-GUIDE] 函数 test_summary_uses_absolute_error_and_signed_bias()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 next()、assertEqual()、append()、summarize()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_summary_uses_absolute_error_and_signed_bias(self):
        rows = []
        for error, hit in ((2.0, "是"), (-4.0, "否")):
            row = {"数据组": "测试", "提前天数": 0}
            for pollutant in ("PM2.5", "O3", "AQI"):
                row[f"{pollutant}误差(预测-真实)"] = error
                row[f"{pollutant}区间命中"] = hit
            rows.append(row)
        overall = next(item for item in summarize(rows) if item["提前天数"] == "全部")
        self.assertEqual(overall["PM2.5平均绝对误差"], 3.0)
        self.assertEqual(overall["PM2.5平均偏差"], -1.0)
        self.assertEqual(overall["PM2.5区间命中率(%)"], 50.0)

    # [BEGINNER-GUIDE] 函数 test_three_year_baseline_uses_same_calendar_day()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、history_baseline()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_three_year_baseline_uses_same_calendar_day(self):
        rows = [
            {"date": f"{year}-07-15", "pm25": value, "o3": value * 2, "aqi": value * 3}
            for year, value in ((2021, 1), (2022, 2), (2023, 3), (2024, 6), (2025, 9))
        ]
        baseline = history_baseline(rows, [date(2026, 7, 15)])[date(2026, 7, 15)]
        self.assertEqual(baseline["PM2.5三年基线(项目历史)"], 6.0)
        self.assertEqual(baseline["PM2.5五年基线(项目历史)"], 4.2)

    # [BEGINNER-GUIDE] 函数 test_release_improvement_counts_are_separate_from_model_metrics()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 release_improvement_summaries()、next()、assertEqual()、endswith()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_release_improvement_counts_are_separate_from_model_metrics(self):
        rows = [
            {
                "预测批次ID": "base-1", "预测类型": "evening_base", "目标日": "2026-08-10",
                "PM2.5误差(预测-真实)": 4.0, "O3误差(预测-真实)": -2.0,
            },
            {
                "预测批次ID": "release-1", "预测类型": "daily_release",
                "来源预测批次ID": "base-1", "目标日": "2026-08-10",
                "PM2.5误差(预测-真实)": 1.0, "O3误差(预测-真实)": -3.0,
            },
        ]
        summaries = release_improvement_summaries(rows)
        pm25 = next(row for row in summaries if row["数据组"].endswith("PM2.5"))
        o3 = next(row for row in summaries if row["数据组"].endswith("O3"))
        self.assertEqual((pm25["提高次数"], pm25["降低次数"]), (1, 0))
        self.assertEqual((o3["提高次数"], o3["降低次数"]), (0, 1))
        self.assertEqual(pm25["平均绝对误差改善"], 3.0)

    # [BEGINNER-GUIDE] 函数 test_formal_backtest_excludes_preview_and_backfilled_base()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 assertEqual()、TemporaryDirectory()、Path()、open()、DictWriter()、writeheader()、writerows()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_formal_backtest_excludes_preview_and_backfilled_base(self):
        fields = [
            "是否首次正式预测", "是否补建", "预测类型", "发布日", "目标日", "提前天数",
            "预测时效(天)", "预测批次ID", "来源预测批次ID", "天气现象", "降水概率(%)",
            "最低气温(℃)", "最高气温(℃)", "风向", "风速(km/h)", "平均湿度(%)",
            "PM2.5预测", "PM2.5下限", "PM2.5上限", "O3预测", "O3下限", "O3上限",
            "AQI预测", "AQI下限", "AQI上限",
        ]
        common = {
            "是否首次正式预测": "否", "发布日": "2026-08-11", "目标日": "2026-08-11",
            "提前天数": "0", "预测时效(天)": "0", "天气现象": "晴", "降水概率(%)": "10",
            "最低气温(℃)": "27", "最高气温(℃)": "36", "风向": "南", "风速(km/h)": "8",
            "平均湿度(%)": "70", "PM2.5预测": "10", "PM2.5下限": "5", "PM2.5上限": "15",
            "O3预测": "80", "O3下限": "60", "O3上限": "100", "AQI预测": "40",
            "AQI下限": "30", "AQI上限": "50", "来源预测批次ID": "base-backfill",
        }
        rows = [
            common | {"预测批次ID": "preview", "预测类型": "daily_preview", "是否补建": "否"},
            common | {"预测批次ID": "base-backfill", "预测类型": "evening_base", "是否补建": "是"},
            common | {"预测批次ID": "release", "预测类型": "daily_release", "是否补建": "否"},
        ]
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger = root / "预测验证总表.csv"
            with ledger.open("w", encoding="utf-8-sig", newline="") as handle:
                writer = csv.DictWriter(handle, fieldnames=fields)
                writer.writeheader(); writer.writerows(rows)
            with (
                patch.object(forecast_backtest, "DAILY_ARCHIVE_ROOT", root),
                patch.object(forecast_backtest, "FORECAST_LEDGER_ROOT", root),
            ):
                result = published_forecast_comparison([
                    {"date": "2026-08-11", "pm25": 9, "o3": 82, "aqi": 41}
                ])
        self.assertEqual([row["数据组"] for row in result], ["daily_release"])


if __name__ == "__main__":
    unittest.main()
