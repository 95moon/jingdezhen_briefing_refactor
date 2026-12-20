"""检查历史预测与实况匹配后，误差统计是否符合预期。"""

# 标准库
import csv
import json
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import Mock, patch

# 项目内部模块
import jingdezhen_forecast.replay_2345 as forecast_2345_replay
import jingdezhen_forecast.backtest as forecast_backtest
from jingdezhen_forecast.backtest import (
    build_history_baseline,
    compare_published_forecasts,
    release_improvement_summaries,
    summarize,
    wind_direction,
    wmo_condition,
)


class ForecastBacktestTests(unittest.TestCase):
    # 验证天气码和风向转换符合约定。
    def test_weather_code_and_wind_are_normalized(self):
        self.assertEqual(wmo_condition(0), "晴")
        self.assertEqual(wmo_condition(95), "雷阵雨")
        self.assertEqual(wind_direction(181), "南")
        self.assertEqual(wind_direction(359), "北")

    # 验证历史天气码及风向缺失不默认为零。
    def test_missing_historical_weather_codes_and_wind_are_not_zero(self):
        day = date(2026, 7, 1)
        daily = {"time": [day.isoformat(), "2026-07-02"], "weather_code": [None, 0],
                 "wind_direction_10m_dominant": [None, 0], "temperature_2m_min": [20, 20],
                 "temperature_2m_max": [30, 30], "wind_speed_10m_max": [0, 0],
                 "relative_humidity_2m_mean": [60, 60], "precipitation_sum": [None, 0],
                 "precipitation_probability_max": [20, 20]}
        response = Mock(status_code=200, **{"json.return_value": {"daily": daily}})
        with patch.object(forecast_backtest.requests, "get", return_value=response):
            rows, _ = forecast_backtest.fetch_historical_forecast(day, date(2026, 7, 2))
        unknown, known = rows.values()
        self.assertEqual((unknown.condition, unknown.wind_direction), ("未知", "未知"))
        self.assertEqual(unknown.model_weather, {"precip": None, "solar": None})
        self.assertEqual((known.condition, known.wind_direction, known.wind_kmh), ("晴", "北", 0))
        del daily["weather_code"]
        daily["wind_direction_10m_dominant"] = [0]
        with patch.object(forecast_backtest.requests, "get", return_value=response):
            rows, _ = forecast_backtest.fetch_historical_forecast(day, date(2026, 7, 2))
        self.assertEqual(
            [(row.condition, row.wind_direction) for row in rows.values()],
            [("未知", "北"), ("未知", "未知")])
        self.assertEqual(wmo_condition(float("nan")), "未知")
        self.assertEqual(wind_direction(float("nan")), "未知")

    # 验证汇总区分绝对误差与带符号偏差。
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

    # 验证三年基准按同一日历日对齐。
    def test_three_year_baseline_uses_same_calendar_day(self):
        rows = [
            {"date": f"{year}-07-15", "pm25": value, "o3": value * 2, "aqi": value * 3}
            for year, value in ((2021, 1), (2022, 2), (2023, 3), (2024, 6), (2025, 9))
        ]
        baseline = build_history_baseline(rows, [date(2026, 7, 15)])[date(2026, 7, 15)]
        self.assertEqual(baseline["PM2.5三年基线(项目历史)"], 6.0)
        self.assertEqual(baseline["PM2.5五年基线(项目历史)"], 4.2)

    # 验证期次改善数和模型指标分开统计。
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

    # 验证无效值和重复期次不扩大分母。
    def test_invalid_values_and_duplicate_issues_do_not_inflate_denominators(self):
        row = {"数据组": "测试", "提前天数": 0, "预测类型": "daily_release", "目标日": "2026-08-10"}
        valid = row | {"预测批次ID": "valid", "PM2.5误差(预测-真实)": 2, "PM2.5区间命中": "是"}
        missing = row | {"预测批次ID": "missing", "PM2.5误差(预测-真实)": "NaN", "PM2.5区间命中": "待判"}
        duplicate = valid | {"预测批次ID": "duplicate"}
        overall = next(item for item in summarize([valid, missing, duplicate, duplicate])
                       if item["提前天数"] == "全部")
        self.assertEqual((overall["样本数"], overall["PM2.5误差有效数"], overall["PM2.5区间可判数"]), (2, 1, 1))
        self.assertEqual(overall["PM2.5区间命中率(%)"], 100.0)
        prediction = {"date": "2026-08-10", "pm25": 12, "pm25_range": (16, 8)}
        detail = forecast_backtest.detail_row("测试", date(2026, 8, 9), 1, prediction, {"pm25": 10}, "测试")
        self.assertEqual(detail["PM2.5误差(预测-真实)"], 2)
        self.assertEqual(detail["PM2.5区间命中"], "")
        self.assertIsNone(overall["O3区间命中率(%)"])

    # 验证重复或缺失的配对键不计改善。
    def test_release_improvement_rejects_duplicate_and_missing_pair_keys(self):
        rows = []
        for number in range(5):
            target = f"2026-08-{10 + number}"
            base = {"预测类型": "evening_base", "预测批次ID": "base", "目标日": target,
                    "PM2.5误差(预测-真实)": 4, "O3误差(预测-真实)": "NaN"}
            release = {"预测类型": "daily_release", "预测批次ID": "release", "来源预测批次ID": "base",
                       "目标日": target, "PM2.5误差(预测-真实)": 1, "O3误差(预测-真实)": 2}
            rows.extend((base, release) if number < 3 else (
                base, release | ({"预测批次ID": ""} if number == 3 else {"来源预测批次ID": "wrong"})
            ))
            if number == 1:
                rows.append(dict(base))
            if number == 2:
                rows.append(dict(release))
        pm25, o3 = release_improvement_summaries(rows)
        self.assertEqual((pm25["样本数"], pm25["有效配对数"], pm25["未配对发布记录数"],
                          pm25["重复期次目标键数"]), (1, 1, 5, 2))
        self.assertEqual(pm25["平均绝对误差改善"], 3.0)
        self.assertEqual(o3["样本数"], 0)

    # 验证固定模型按目标日划分训练内外样本。
    def test_backtest_partitions_fixed_model_replay_by_target_date(self):
        start = date(2026, 8, 10)
        archived = [
            {"数据组": "本地Weather.com留证重演", "提前天数": 1, "目标日": target}
            for target in ("2026-08-10", "2026-08-11")
        ]
        published = [{"数据组": "evening_base", "提前天数": 1, "目标日": "2026-08-10"}]
        actuals = [{"date": row["目标日"], "pm25": 10, "o3": 20, "aqi": 12} for row in archived]
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            with (
                patch.object(forecast_backtest, "PROJECT_DIR", root),
                patch.object(forecast_backtest, "load_actual_snapshot", return_value=(actuals, root / "copy", "test")),
                patch.object(forecast_backtest, "read_json", return_value={"training_period": {"end": start.isoformat()}}),
                patch.object(forecast_backtest, "compare_published_forecasts", return_value=published),
                patch.object(forecast_backtest, "replay_archived_weather", return_value=archived),
                patch.object(forecast_backtest, "fetch_historical_forecast", return_value=({}, {})) as fetch,
                patch.object(forecast_backtest, "replay_recent_weather_proxy", return_value=[]),
            ):
                output = forecast_backtest.run(date(2026, 8, 12), start)
            result = json.loads(output.with_name("回测明细.json").read_text(encoding="utf-8"))
            self.assertTrue(output.is_file())
        fetch.assert_called_once_with(date(2026, 8, 11), date(2026, 8, 11))
        self.assertEqual([row["区间性质"] for row in result["archived_weather_replay"]],
                         ["诊断（截至训练截止日）", "样本外评价"])
        self.assertEqual(result["published_forecast"][0]["数据组"], "evening_base")

    # 验证理想天气重放允许无训练期外样本。
    def test_perfect_weather_replay_can_have_no_outside_training_samples(self):
        summary = forecast_2345_replay.summarize([], "样本外回放")
        self.assertEqual(summary["样本数"], 0)
        self.assertIsNone(summary["PM2.5平均绝对误差"])
        self.assertIsNone(summary["PM2.5区间命中率(%)"])

    # 验证正式回测排除预览与回填底稿。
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
            common | {"预测批次ID": "preview", "预测类型": "daily_preview", "是否补建": "否", "是否首次正式预测": "是"},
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
                result = compare_published_forecasts([
                    {"date": "2026-08-11", "pm25": 9, "o3": 82, "aqi": 41}
                ])
        self.assertEqual([row["数据组"] for row in result], ["daily_release"])


if __name__ == "__main__":
    unittest.main()
