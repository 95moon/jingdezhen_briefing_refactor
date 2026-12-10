from __future__ import annotations

import csv
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path
from unittest.mock import patch

import forecast_system
from PIL import Image


# [BEGINNER-GUIDE] 函数 sample_predictions()
# 返回结果：可能返回：列表数据。
def sample_predictions() -> list[dict]:
    return [
        {
            "date": "2026-07-22",
            "condition": "多云",
            "precipitation_probability": 20.0,
            "low_c": 26.0,
            "high_c": 34.0,
            "wind_kmh": 10.0,
            "wind_direction": "西南偏南",
            "pm25": 12.1,
            "pm25_range": [7, 19],
            "o3": 70.5,
            "o3_range": [43, 96],
            "aqi": 36,
            "aqi_range": [22, 48],
            "category": "优",
            "primary_pollutant": "无",
        }
    ]


# [BEGINNER-GUIDE] 类 ForecastReadableExportTests
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class ForecastReadableExportTests(unittest.TestCase):
    # [BEGINNER-GUIDE] 函数 test_briefing_weather_wording_rules_are_in_template()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_briefing_weather_wording_rules_are_in_template(self) -> None:
        text = forecast_system.BRIEFING_PROMPT_TEMPLATE.read_text(encoding="utf-8")
        self.assertIn("截图写“雷雨”就必须写“雷雨", text)
        self.assertIn("中雨”时统一写“雨", text)
        self.assertIn("少云”时统一写“局部多云", text)

    # [BEGINNER-GUIDE] 函数 test_control_advice_template_separates_mobile_and_night_monitoring()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_control_advice_template_separates_mobile_and_night_monitoring(self) -> None:
        text = forecast_system.CONTROL_ADVICE_PROMPT_TEMPLATE.read_text(encoding="utf-8")
        self.assertIn("移动源巡查只承接车辆和道路移动源管控", text)
        self.assertIn("不得仅凭夜间静稳提示", text)
        self.assertIn("多措并举，防范污染物短时累积，保障全市空气质量持续优良", text)
        self.assertIn("督促商户正常使用油烟净化设施", text)
        self.assertIn("不得强制要求出现“重点路段”", text)
        self.assertIn("{{前一日管控建议}}", text)
        self.assertIn("不得再次写成首次部署", text)

    # [BEGINNER-GUIDE] 函数 test_control_advice_failure_is_a_manual_review_not_core_forecast_failure()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_control_advice_failure_is_a_manual_review_not_core_forecast_failure(self) -> None:
        source = Path(forecast_system.__file__).read_text(encoding="utf-8")
        self.assertIn("管控举措第二段属于人工审核材料", source)
        self.assertIn("manual_review_required", source)
        self.assertIn("核心预测已完成，管控建议需人工确认", source)

    # [BEGINNER-GUIDE] 函数 test_weather_card_labels_are_read_in_one_dom_snapshot()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()、assertNotIn()、Path()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_weather_card_labels_are_read_in_one_dom_snapshot(self) -> None:
        source = Path(forecast_system.__file__).read_text(encoding="utf-8")
        self.assertIn("button_labels = buttons.evaluate_all", source)
        self.assertNotIn("label = (button.inner_text().splitlines()", source)

    # [BEGINNER-GUIDE] 函数 test_advice_intro_template_uses_final_official_style_conditionally()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 read_text()、assertIn()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_advice_intro_template_uses_final_official_style_conditionally(self) -> None:
        text = forecast_system.BRIEFING_PROMPT_TEMPLATE.read_text(encoding="utf-8")
        self.assertIn("天气事实→湿清除作用（有明确依据时）→扩散条件→夜间风险", text)
        self.assertIn("短时强降水有利于污染物湿清除", text)
        self.assertIn("普通雷雨、阵雨或仅有降水概率时不得自行添加", text)

    # [BEGINNER-GUIDE] 函数 test_evening_pollution_result_contains_values_and_ranges_not_weather_copy()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 sample_predictions()、assertEqual()、assertIn()、assertNotIn()、TemporaryDirectory()、write_evening_pollution_result()、read_text()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_evening_pollution_result_contains_values_and_ranges_not_weather_copy(self) -> None:
        predictions = sample_predictions()
        with tempfile.TemporaryDirectory() as folder:
            path = forecast_system.write_evening_pollution_result(
                Path(folder), reference=date(2026, 7, 22),
                predictions=predictions, generated_at="2026-07-21T17:00:00+08:00",
            )
            text = path.read_text(encoding="utf-8")
        self.assertEqual(path.name, "未来三天空气质量预测结果.txt")
        self.assertIn("PM2.5：12.1 μg/m³（区间7—19 μg/m³）", text)
        self.assertIn("O3：70.5 μg/m³（区间43—96 μg/m³）", text)
        self.assertIn("AQI：36（区间22—48）", text)
        self.assertNotIn("最高气温", text)
        self.assertNotIn("风力", text)

    # [BEGINNER-GUIDE] 函数 test_operational_bias_requires_stable_formal_base_forecast_residuals()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、date()、_write_forecast_csv()、estimate_operational_bias_corrections()、assertEqual()、assertTrue()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_operational_bias_requires_stable_formal_base_forecast_residuals(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            ledger = root / "预测验证总表.csv"
            model = {
                "trained_at": "2026-07-21T23:41:35",
                "metrics": {"pm25": {"mae": 5.0}, "o3": {"mae": 10.0}},
            }
            pollution = []
            rows = []
            start = date(2026, 1, 1)
            for offset in range(30):
                target = start + timedelta(days=offset)
                predicted = sample_predictions()[0] | {
                    "date": target.isoformat(),
                    "model_version": model["trained_at"],
                    "base_pm25": 10.0,
                    "base_o3": 50.0,
                    "pm25": 10.0,
                    "o3": 50.0,
                }
                rows.append(forecast_system._forecast_ledger_row(
                    reference=target,
                    generated_at=f"{target.isoformat()}T08:00:00",
                    revision=1,
                    predicted=predicted,
                    actual=None,
                ))
                pollution.append({
                    "date": target.isoformat(), "pm25": 14.0, "o3": 47.0, "aqi": 30,
                })
            forecast_system._write_forecast_csv(ledger, rows)
            audit = forecast_system.estimate_operational_bias_corrections(
                reference=date(2026, 2, 1),
                pollution=pollution,
                model=model,
                ledger_path=ledger,
            )
            self.assertEqual(audit["corrections"]["0"]["pm25"], 4.0)
            self.assertEqual(audit["corrections"]["0"]["o3"], -3.0)
            self.assertTrue(audit["diagnostics"]["lead_0_pm25"]["stable"])
            self.assertEqual(audit["corrections"]["1"]["pm25"], 0.0)

    # [BEGINNER-GUIDE] 函数 test_weather_history_keeps_revision_evidence_and_seven_day_rows()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、mkdir()、write_bytes()、write_text()、assertTrue()、assertEqual()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_weather_history_keeps_revision_evidence_and_seven_day_rows(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            evidence = root / "2026-07-22"
            evidence.mkdir()
            (evidence / "Weather.com未来天气截图.png").write_bytes(b"png")
            (evidence / "weather_recognition.json").write_text("{}", encoding="utf-8")
            weather = [
                forecast_system.WeatherDay(
                    date(2026, 7, 22) + timedelta(days=index),
                    "多云", 20 + index, 25, 34, 10, "西南偏南", 70, 80,
                )
                for index in range(7)
            ]
            with (
                patch.object(forecast_system, "DAILY_ARCHIVE_ROOT", root),
                patch.object(forecast_system, "FORECAST_LEDGER_ROOT", root / "internal_ledgers"),
            ):
                ledger, archive = forecast_system.archive_weather_forecast(
                    reference=date(2026, 7, 22),
                    generated_at="2026-07-22T08:00:00",
                    revision=1,
                    weather=weather,
                    evidence_dir=evidence,
                )
            self.assertTrue((archive / "Weather.com未来天气截图.png").is_file())
            with ledger.open("r", encoding="utf-8-sig", newline="") as handle:
                saved = list(csv.DictReader(handle))
            self.assertEqual(len(saved), 7)
            self.assertEqual(saved[-1]["提前天数"], "6")
            self.assertEqual(saved[0]["风向"], "西南偏南")

    # [BEGINNER-GUIDE] 函数 test_ledger_preserves_revisions_and_backfills_actuals()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、object()、update_forecast_verification_ledger()、assertEqual()、open()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_ledger_preserves_revisions_and_backfills_actuals(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            with (
                patch.object(forecast_system, "DAILY_ARCHIVE_ROOT", root),
                patch.object(forecast_system, "FORECAST_LEDGER_ROOT", root / "internal_ledgers"),
            ):
                revision1, rows1, ledger = forecast_system.update_forecast_verification_ledger(
                    reference=date(2026, 7, 22),
                    generated_at="2026-07-22T08:00:00",
                    predictions=sample_predictions(),
                    pollution=[],
                )
                self.assertEqual(revision1, 1)
                self.assertEqual(rows1[0]["PM2.5实测"], "")

                revision2, rows2, _ = forecast_system.update_forecast_verification_ledger(
                    reference=date(2026, 7, 22),
                    generated_at="2026-07-22T09:00:00",
                    predictions=sample_predictions(),
                    pollution=[{"date": "2026-07-22", "pm25": 10, "o3": 80, "aqi": 42}],
                )
                self.assertEqual(revision2, 2)
                self.assertEqual(rows2[0]["PM2.5误差(预测-实测)"], 2.1)
                self.assertEqual(rows2[0]["PM2.5区间命中"], "是")
                with ledger.open("r", encoding="utf-8-sig", newline="") as handle:
                    saved = list(csv.DictReader(handle))
                self.assertEqual(len(saved), 2)
                self.assertEqual(saved[0]["是否首次正式预测"], "是")
                self.assertEqual(saved[0]["PM2.5实测"], "10.0")
                self.assertEqual(saved[1]["修订次数"], "2")

    # [BEGINNER-GUIDE] 函数 test_immutable_issue_cannot_be_overwritten()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、assertNotIn()、object()、save_immutable_issue()、assertTrue()、read_json()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_immutable_issue_cannot_be_overwritten(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            payload = {"issue_id": "evening_base_1", "issue_type": forecast_system.EVENING_BASE}
            issue_root = root / "internal_issues"
            with patch.object(forecast_system, "FORECAST_ISSUE_ROOT", issue_root):
                target = forecast_system.save_immutable_issue(root, payload)
                self.assertTrue(target.is_file())
                with self.assertRaises(forecast_system.ForecastError):
                    forecast_system.save_immutable_issue(root, payload | {"changed": True})
            self.assertNotIn("changed", forecast_system.read_json(target))

    # [BEGINNER-GUIDE] 函数 test_new_issue_archive_is_internal_and_legacy_issue_is_still_readable()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、object()、save_immutable_issue()、load_evening_base_issue()、assertEqual()、assertFalse()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_new_issue_archive_is_internal_and_legacy_issue_is_still_readable(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            archive_root = root / "每日简报归档"
            issue_root = root / "forecast_data" / "issue_archive"
            output = archive_root / "2026-08-12"
            base = {
                "issue_id": "evening_base_new",
                "issue_type": forecast_system.EVENING_BASE,
                "issue_time": "2026-08-11T17:00:00+08:00",
                "publication_date": "2026-08-12",
                "predictions": [{"date": "2026-08-12"}],
            }
            with (
                patch.object(forecast_system, "DAILY_ARCHIVE_ROOT", archive_root),
                patch.object(forecast_system, "FORECAST_ISSUE_ROOT", issue_root),
            ):
                target = forecast_system.save_immutable_issue(output, base)
                loaded, loaded_path = forecast_system.load_evening_base_issue(date(2026, 8, 12))
                self.assertEqual(target, issue_root / "2026-08-12" / "evening_base_new.json")
                self.assertFalse((output / forecast_system.FORECAST_ISSUE_DIR).exists())
                self.assertEqual(loaded["issue_id"], "evening_base_new")
                self.assertEqual(loaded_path, target)

                legacy = base | {"issue_id": "evening_base_legacy"}
                legacy_path = output / forecast_system.FORECAST_ISSUE_DIR / "legacy.json"
                forecast_system.write_json(legacy_path, legacy)
                matches = forecast_system.find_issues(output, forecast_system.EVENING_BASE)
                self.assertEqual(
                    {payload["issue_id"] for _path, payload in matches},
                    {"evening_base_new", "evening_base_legacy"},
                )

    # [BEGINNER-GUIDE] 函数 test_release_shortcut_prefers_daily_archive_and_falls_back_to_legacy_root()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、object()、write_json()、assertEqual()、daily_release_result_path()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_release_shortcut_prefers_daily_archive_and_falls_back_to_legacy_root(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            archive_root = Path(folder)
            output = archive_root / "2026-08-12"
            legacy = output / "forecast_result.json"
            current = output / forecast_system.DAILY_ARCHIVE_DIR / "forecast_result.json"
            with patch.object(forecast_system, "DAILY_ARCHIVE_ROOT", archive_root):
                forecast_system.write_json(legacy, {"mode": "legacy"})
                self.assertEqual(
                    forecast_system.daily_release_result_path(
                        date(2026, 8, 12), archive_root
                    ),
                    legacy,
                )
                forecast_system.write_json(current, {"mode": "daily_release"})
                self.assertEqual(
                    forecast_system.daily_release_result_path(
                        date(2026, 8, 12), archive_root
                    ),
                    current,
                )

    # [BEGINNER-GUIDE] 函数 test_release_shortcut_finds_latest_run_evidence_without_root_copy()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、write_json()、assertEqual()、daily_release_result_path()、date()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_release_shortcut_finds_latest_run_evidence_without_root_copy(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            archive_root = Path(folder)
            run_root = archive_root / "运行记录" / "2026-08-12" / forecast_system.DAILY_RELEASE
            older = run_root / "20260812_070000" / "forecast_result.json"
            newer = run_root / "20260812_080000" / "forecast_result.json"
            forecast_system.write_json(older, {"issue_id": "older"})
            forecast_system.write_json(newer, {"issue_id": "newer"})
            self.assertEqual(
                forecast_system.daily_release_result_path(
                    date(2026, 8, 12), archive_root, archive_root / "运行记录"
                ),
                newer,
            )

    # [BEGINNER-GUIDE] 函数 test_base_and_release_coexist_and_verification_preserves_predictions()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、date()、assertEqual()、object()、update_forecast_verification_ledger()、refresh_forecast_verification_ledger()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_base_and_release_coexist_and_verification_preserves_predictions(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            target = date(2026, 8, 10)
            base_prediction = sample_predictions()[0] | {
                "date": target.isoformat(), "pm25": 12.0, "o3": 70.0,
                "pm25_range": [8, 16], "o3_range": [55, 85],
            }
            release_prediction = base_prediction | {
                "pm25": 10.0, "o3": 78.0,
                "pm25_range": [7, 14], "o3_range": [65, 90],
            }
            with (
                patch.object(forecast_system, "DAILY_ARCHIVE_ROOT", root),
                patch.object(forecast_system, "FORECAST_LEDGER_ROOT", root / "internal_ledgers"),
            ):
                forecast_system.update_forecast_verification_ledger(
                    reference=target,
                    generated_at="2026-08-09T17:00:00+08:00",
                    predictions=[base_prediction], pollution=[],
                    issue_id="base-1", issue_type=forecast_system.EVENING_BASE,
                    issue_time="2026-08-09T17:00:00+08:00",
                    observation_cutoff_time="2026-08-09 17:00",
                )
                forecast_system.update_forecast_verification_ledger(
                    reference=target,
                    generated_at="2026-08-10T07:00:00+08:00",
                    predictions=[release_prediction], pollution=[],
                    issue_id="release-1", issue_type=forecast_system.DAILY_RELEASE,
                    issue_time="2026-08-10T07:00:00+08:00",
                    source_issue_id="base-1",
                    observation_cutoff_time="2026-08-10 06:00",
                )
                ledger = root / "internal_ledgers" / "预测验证总表.csv"
                with ledger.open("r", encoding="utf-8-sig", newline="") as handle:
                    before = list(csv.DictReader(handle))
                forecast_system.refresh_forecast_verification_ledger([
                    {"date": target.isoformat(), "pm25": 9, "o3": 80, "aqi": 40}
                ])
                with ledger.open("r", encoding="utf-8-sig", newline="") as handle:
                    after = list(csv.DictReader(handle))
            self.assertEqual([row["预测类型"] for row in after], ["evening_base", "daily_release"])
            self.assertEqual(after[1]["来源预测批次ID"], "base-1")
            self.assertEqual(after[1]["观测截止时间"], "2026-08-10 06:00")
            self.assertEqual(
                [(row["PM2.5预测"], row["O3预测"]) for row in before],
                [(row["PM2.5预测"], row["O3预测"]) for row in after],
            )
            self.assertEqual(after[1]["PM2.5相对基准改善"], "是")
            self.assertEqual(after[1]["O3相对基准改善"], "是")
            self.assertEqual(after[1]["AQI区间命中"], "是")

    # [BEGINNER-GUIDE] 函数 test_missing_actual_does_not_create_fake_verification()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 _forecast_ledger_row()、_refresh_verification_rows()、assertEqual()、date()、sample_predictions()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_missing_actual_does_not_create_fake_verification(self) -> None:
        row = forecast_system._forecast_ledger_row(
            reference=date(2026, 8, 11), generated_at="2026-08-11T07:00:00",
            revision=1,
            predicted=sample_predictions()[0] | {"date": "2026-08-11"},
            actual=None,
            issue_id="release-1", issue_type=forecast_system.DAILY_RELEASE,
        )
        refreshed = forecast_system._refresh_verification_rows([row], [])
        self.assertEqual(refreshed[0]["PM2.5实测"], "")
        self.assertEqual(refreshed[0]["空气质量等级命中"], "")

    # [BEGINNER-GUIDE] 函数 test_backfilled_metadata_is_explicit_in_ledger()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 _forecast_ledger_row()、assertEqual()、date()、sample_predictions()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_backfilled_metadata_is_explicit_in_ledger(self) -> None:
        row = forecast_system._forecast_ledger_row(
            reference=date(2026, 8, 11), generated_at="2026-08-11T02:00:00+08:00",
            revision=1,
            predicted=sample_predictions()[0] | {"date": "2026-08-11"},
            actual=None,
            issue_id="base-backfill", issue_type=forecast_system.EVENING_BASE,
            issue_time="2026-08-10T17:00:00+08:00", backfilled=True,
            actual_run_time="2026-08-11T02:00:00+08:00",
            weather_snapshot_time="2026-08-11T02:01:00+08:00",
        )
        self.assertEqual(row["是否补建"], "是")
        self.assertEqual(row["预测时效(天)"], 1)
        self.assertEqual(row["实际运行时间"], "2026-08-11T02:00:00+08:00")

    # [BEGINNER-GUIDE] 函数 test_daily_summary_writes_csv_and_txt()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、_forecast_ledger_row()、write_readable_forecast_summary()、assertTrue()、assertIn()、is_file()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_daily_summary_writes_csv_and_txt(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder)
            row = forecast_system._forecast_ledger_row(
                reference=date(2026, 7, 22),
                generated_at="2026-07-22T08:00:00",
                revision=1,
                predicted=sample_predictions()[0],
                actual=None,
            )
            csv_path, txt_path = forecast_system.write_readable_forecast_summary(
                output,
                reference=date(2026, 7, 22),
                generated_at="2026-07-22T08:00:00",
                revision=1,
                rows=[row],
            )
            self.assertTrue(csv_path.is_file())
            self.assertIn("PM2.5预测", csv_path.read_text(encoding="utf-8-sig"))
            self.assertIn("O3：70.5", txt_path.read_text(encoding="utf-8"))

    # [BEGINNER-GUIDE] 函数 test_release_report_only_contains_final_values_and_calibration()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 compare_release_to_base()、assertIn()、assertNotIn()、TemporaryDirectory()、write_daily_release_report()、read_text()、sample_predictions()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_release_report_only_contains_final_values_and_calibration(self) -> None:
        base = sample_predictions()[0] | {
            "pm25_range": [2, 12], "o3_range": [25, 74], "aqi_range": [13, 37],
        }
        release = sample_predictions()[0] | {
            "pm25_range": (3, 12), "o3_range": (18, 68), "aqi_range": (9, 34),
        }
        comparison = forecast_system.compare_release_to_base([base], [release])
        with tempfile.TemporaryDirectory() as folder:
            path = forecast_system.write_daily_release_report(
                Path(folder),
                reference=date(2026, 7, 22),
                predictions=[release],
                comparison=comparison,
                observation_cutoff="2026-07-22 07:00",
                verification_text="2026-07-21完整实况尚未形成，本次未生成虚假核验。",
            )
            text = path.read_text(encoding="utf-8")
        self.assertIn("PM2.5：3—12 μg/m³", text)
        self.assertIn("PM2.5：2—12 → 3—12 μg/m³", text)
        self.assertIn("不作为模型准确率评价", text)
        self.assertIn("昨晚简报结论可继续沿用", text)
        self.assertIn("不覆盖昨晚预测数值和简报预览", text)
        self.assertNotIn("最新未来7天天气信息", text)
        self.assertNotIn("可复制给AI的任务提示", text)
        self.assertNotIn("[2, 12]", text)

    # [BEGINNER-GUIDE] 函数 test_material_change_requests_manual_review_without_overwrite()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 compare_release_to_base()、assertEqual()、assertIn()、sample_predictions()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_material_change_requests_manual_review_without_overwrite(self) -> None:
        base = sample_predictions()[0]
        release = base | {"category": "良", "primary_pollutant": "O3"}
        comparison = forecast_system.compare_release_to_base([base], [release])
        self.assertEqual(comparison["revision_level"], "manual_review")
        self.assertIn("需要人工复核", comparison["recommendation"])
        self.assertIn("不自动覆盖昨晚预测或简报预览", comparison["recommendation"])
        self.assertIn("空气质量等级", comparison["material_change_reasons"])
        self.assertIn("首要污染物", comparison["material_change_reasons"])

    # [BEGINNER-GUIDE] 函数 test_fixed_ai_prompt_uses_screenshots_instead_of_weather_transcription()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 sample_predictions()、assertEqual()、assertIn()、assertNotIn()、WeatherDay()、TemporaryDirectory()、write_briefing_ai_prompt()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_fixed_ai_prompt_uses_screenshots_instead_of_weather_transcription(self) -> None:
        predictions = sample_predictions()
        weather = [forecast_system.WeatherDay(
            date(2026, 7, 22), "多云", 20, 26, 34, 10, "西南偏南", 70, 80,
        )]
        with tempfile.TemporaryDirectory() as folder:
            path = forecast_system.write_briefing_ai_prompt(Path(folder), predictions, weather)
            text = path.read_text(encoding="utf-8")
        self.assertEqual(path.name, "简报AI固定提示词.txt")
        self.assertIn("未来3天天气详细截图", text)
        self.assertIn("未来7天天气概览截图", text)
        self.assertIn("最终只输出五部分", text)
        self.assertNotIn("{{未来三天预测数据}}", text)
        self.assertIn("PM₂.₅预测浓度：7—19 μg/m³", text)

    # [BEGINNER-GUIDE] 函数 test_weather_cards_are_stacked_without_resizing()
    # 用途：验证具体行为，防止后续修改破坏结果。
    # 关键输入：self：当前对象或类本身，用于访问已经保存的状态和其他方法。
    # 内部流程：主要使用 TemporaryDirectory()、Path()、save()、_stack_png_cards()、assertEqual()、open()、new()；真实执行顺序由下面的条件分支和提前返回决定。
    # 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
    def test_weather_cards_are_stacked_without_resizing(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            first = root / "first.png"
            second = root / "second.png"
            Image.new("RGB", (320, 80), "white").save(first)
            Image.new("RGB", (320, 120), "white").save(second)
            target = root / "stacked.png"
            result = forecast_system._stack_png_cards([first, second], target)
            self.assertEqual(result, target)
            with Image.open(target) as image:
                self.assertEqual(image.size, (320, 200))


if __name__ == "__main__":
    unittest.main()
