from __future__ import annotations

import csv
import json
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from contextlib import chdir
from datetime import date, timedelta
from pathlib import Path
from threading import Barrier, Event
from types import SimpleNamespace
from unittest.mock import Mock, patch

import jingdezhen_forecast.system as forecast_system
from PIL import Image


# 生成多日预测样本供导出测试复用。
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


class ForecastReadableExportTests(unittest.TestCase):
    # 验证模板包含简报气象措辞规则。
    def test_briefing_weather_wording_rules_are_in_template(self) -> None:
        text = forecast_system.BRIEFING_PROMPT_TEMPLATE.read_text(encoding="utf-8")
        self.assertIn("截图写“雷雨”就必须写“雷雨", text)
        self.assertIn("中雨”时统一写“雨", text)
        self.assertIn("少云”时统一写“局部多云", text)

    # 验证管控模板区分移动巡查和夜间监测。
    def test_control_advice_template_separates_mobile_and_night_monitoring(self) -> None:
        text = forecast_system.CONTROL_ADVICE_PROMPT_TEMPLATE.read_text(encoding="utf-8")
        self.assertIn("移动源巡查只承接车辆和道路移动源管控", text)
        self.assertIn("不得仅凭夜间静稳提示", text)
        self.assertIn("多措并举，防范污染物短时累积，保障全市空气质量持续优良", text)
        self.assertIn("督促商户正常使用油烟净化设施", text)
        self.assertIn("不得强制要求出现“重点路段”", text)
        self.assertIn("{{前一日管控建议}}", text)
        self.assertIn("不得再次写成首次部署", text)

    # 验证管控建议失败转人工复核且不阻断核心预测。
    def test_control_advice_failure_is_a_manual_review_not_core_forecast_failure(self) -> None:
        source = Path(forecast_system.__file__).read_text(encoding="utf-8")
        self.assertIn("管控举措第二段属于人工审核材料", source)
        self.assertIn("manual_review_required", source)
        self.assertIn("核心预测已完成，管控建议需人工确认", source)

    # 验证天气卡片标签从同一页面状态读取。
    def test_weather_card_labels_are_read_in_one_dom_snapshot(self) -> None:
        source = Path(forecast_system.__file__).read_text(encoding="utf-8")
        self.assertIn("button_labels = buttons.evaluate_all", source)
        self.assertNotIn("label = (button.inner_text().splitlines()", source)

    # 验证建议开头按条件采用正式表述。
    def test_advice_intro_template_uses_final_official_style_conditionally(self) -> None:
        text = forecast_system.BRIEFING_PROMPT_TEMPLATE.read_text(encoding="utf-8")
        self.assertIn("天气事实→湿清除作用（有明确依据时）→扩散条件→夜间风险", text)
        self.assertIn("短时强降水有利于污染物湿清除", text)
        self.assertIn("普通雷雨、阵雨或仅有降水概率时不得自行添加", text)

    # 验证晚间结果保留污染数值和区间，排除天气文案。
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

    # 验证运行校正要求稳定的正式基础预测残差。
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

    # 验证气象历史保存修订证据和七日记录。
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

    # 验证台账保留修订并回填实测。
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

    # 验证已发布期次不可覆盖。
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

    # 验证新期次写入内部目录且旧期次仍可读取。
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

    # 验证优先读取每日归档，缺失时兼容旧位置。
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

    # 验证没有根目录副本时仍能找到最近运行记录。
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

    # 验证基础与发布期并存且回填不改预测。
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

    # 验证无实测时不产生核验结论。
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

    # 验证回填期次在台账中明确标识。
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

    # 验证日摘要同时输出 CSV 与文本。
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

    # 验证发布报告只含最终结果及校准信息。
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

    # 验证期次对照只采用唯一且数值有效的共同日期。
    def test_release_comparison_requires_unique_common_targets_and_valid_values(self):
        base = sample_predictions()[0]
        release = base | {"pm25_range": tuple(base["pm25_range"])}
        compare = forecast_system.compare_release_to_base
        self.assertEqual(compare([base], [release])["revision_level"], "none")
        self.assertEqual(compare([base], [release | {"pm25_range": (8, 19)}])["revision_level"], "numbers_only")
        for old, new, reason in (
            ([base], [release | {"date": "2026-07-23"}], "没有共同目标日"),
            ([base, base], [release], "目标日缺失或重复"),
            ([base], [release, release], "目标日缺失或重复"),
            ([base], [release | {"pm25_range": (19, 7)}], "预测数值或区间无效"),
            ([base], [release | {"o3": float("nan")}], "预测数值或区间无效"),
        ):
            with self.subTest(reason=reason):
                comparison = compare(old, new)
                self.assertEqual(comparison["revision_level"], "unavailable")
                self.assertIn(reason, forecast_system.release_revision_recommendation(comparison))
        self.assertEqual(
            forecast_system.release_revision_recommendation({"recommendation": "校核结论：需人工核对。"}),
            "校验结论：需人工核对。",
        )

    # 验证天气概述保留持续至末日的降雨。
    def test_weather_overview_keeps_rain_through_the_end(self):
        start = date(2026, 7, 22)
        rain = [
            forecast_system.WeatherDay(start + timedelta(days=index), "雨", 90, 24, 30, 10, "北")
            for index in range(7)
        ]
        report = forecast_system.meteorological_outlook(rain)
        self.assertIn("天气以降水为主", report)
        self.assertNotIn("转好", report)
        rain[0] = forecast_system.WeatherDay(start, "晴", 0, 27, 36, 10, "北")
        self.assertIn("后期有降水过程", forecast_system.meteorological_outlook(rain))

    # 验证残差不足时给出诊断。
    def test_residual_diagnostic_reports_insufficient_samples(self):
        diagnostic = forecast_system._stable_residual_correction(
            [2.0, 2.0], minimum_samples=5, window=10, cap=3,
        )
        self.assertFalse(diagnostic["stable"])
        self.assertEqual(diagnostic["correction"], 0)
        self.assertTrue(diagnostic["halves_same_sign"])
        self.assertEqual(diagnostic["reason"], "样本不足5个")

    # 验证实质变化触发人工复核且不覆盖原件。
    def test_material_change_requests_manual_review_without_overwrite(self) -> None:
        base = sample_predictions()[0]
        release = base | {"category": "良", "primary_pollutant": "O3"}
        comparison = forecast_system.compare_release_to_base([base], [release])
        self.assertEqual(comparison["revision_level"], "manual_review")
        self.assertIn("需要人工复核", comparison["recommendation"])
        self.assertIn("不自动覆盖昨晚预测或简报预览", comparison["recommendation"])
        self.assertIn("空气质量等级", comparison["material_change_reasons"])
        self.assertIn("首要污染物", comparison["material_change_reasons"])

    # 验证提示词采用天气截图。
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

    # 验证天气卡片按原尺寸拼接。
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


class ForecastPublicationReliabilityTests(unittest.TestCase):
    # 验证并发写入只能发布一个完整期次。
    def test_concurrent_writers_publish_only_one_complete_issue(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            output = root / "2026-07-22"
            barrier = Barrier(2, timeout=5)
            link = forecast_system.os.link

            # 让两个写入者同时到达创建链接的位置。
            def simultaneous_link(source, target):
                barrier.wait()
                return link(source, target)

            # 由并发任务尝试发布同一期次。
            def publish(writer):
                try:
                    return forecast_system.save_immutable_issue(output, {"issue_id": "shared", "writer": writer})
                except forecast_system.ForecastError:
                    return None

            with patch.object(forecast_system, "FORECAST_ISSUE_ROOT", root / "issues"), patch.object(
                forecast_system.os, "link", side_effect=simultaneous_link
            ), ThreadPoolExecutor(2) as executor:
                published = [path for path in executor.map(publish, [1, 2]) if path is not None]
            self.assertEqual(len(published), 1)
            self.assertIn(forecast_system.read_json(published[0])["writer"], [1, 2])
            self.assertEqual(list(published[0].parent.iterdir()), published)

    # 验证命令行按已保存期次恢复缺失材料，无需再次预测。
    def test_cli_retries_incomplete_release_from_saved_issue_without_predicting_again(self):
        reference = date(2026, 7, 22)
        args = SimpleNamespace(observation_cutoff_hour=10)
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            output_root = root / "archive"
            output = output_root / reference.isoformat()
            run_root = root / "runs"
            result_dir = output / forecast_system.DAILY_ARCHIVE_DIR
            issue_type = forecast_system.DAILY_RELEASE
            run_dir = run_root / reference.isoformat() / issue_type / "first"
            payload = {
                "publication_date": reference.isoformat(), "issue_type": issue_type,
                "issue_id": "original", "source_issue_id": "evening",
                "artifact_directory": str(run_dir), "predictions": sample_predictions(),
                "comparison_with_evening_base": {"mode": "none"},
                "observation_cutoff_time": "2026-07-22 09:00",
                "yesterday_verification": "昨日核验样例",
                "verification_ledger": "ledger.csv", "weather_changed": False,
                "weather_snapshot_id": "original-weather",
            }

            # 模拟首次发布中断，留下供恢复的期次。
            def first_run(*_args):
                forecast_system.write_json(run_dir / "forecast_result.json", payload)
                issue_path = forecast_system.save_immutable_issue(output, payload)
                return forecast_system._write_daily_release_materials(issue_path, payload, run_dir, result_dir, "原预测")

            with patch.multiple(
                forecast_system, FORECAST_ISSUE_ROOT=root / "issues", DAILY_ARCHIVE_ROOT=output_root,
                FORECAST_RUN_ROOT=run_root, _generate_daily_forecast=Mock(side_effect=first_run),
            ):
                with patch.object(forecast_system, "write_daily_release_report", side_effect=OSError("报告写入失败")):
                    with self.assertRaisesRegex(OSError, "报告写入失败"):
                        forecast_system.run_daily_release(args, reference)
                issue_path, _ = forecast_system.find_issues(output, issue_type)[0]
                original_issue = issue_path.read_bytes()
                report = forecast_system.run_daily_release(args, reference)
                self.assertIn("昨日核验样例", report.read_text(encoding="utf-8"))
                self.assertEqual(issue_path.read_bytes(), original_issue)
                self.assertEqual(forecast_system.read_json(run_dir / "归档清单.json")["issue_id"], "original")
                self.assertEqual(len(forecast_system.find_issues(output, issue_type)), 1)
                with self.assertRaisesRegex(forecast_system.ForecastError, "已经存在"):
                    forecast_system.run_daily_release(args, reference)
                forecast_system._generate_daily_forecast.assert_called_once()

    # 验证同日正式发布在计算前就互斥。
    def test_formal_release_serializes_the_same_date_before_calculation(self):
        reference = date(2026, 7, 22)
        args = SimpleNamespace(observation_cutoff_hour=10)
        entered = Event()
        release = Event()

        # 替换计算过程以观察并发进入次数。
        def calculate(*_args):
            entered.set()
            if not release.wait(5):
                raise TimeoutError("test did not release the forecast")
            return Path("report.txt")

        with tempfile.TemporaryDirectory() as folder, ThreadPoolExecutor(2) as executor:
            root = Path(folder)
            with patch.multiple(
                forecast_system, FORECAST_ISSUE_ROOT=root / "issues", DAILY_ARCHIVE_ROOT=root / "archive",
                _generate_daily_forecast=Mock(side_effect=calculate),
            ):
                first = executor.submit(forecast_system.run_daily_release, args, reference)
                try:
                    self.assertTrue(entered.wait(5))
                    with self.assertRaisesRegex(forecast_system.ForecastError, "正在生成或恢复"):
                        forecast_system.run_daily_release(args, reference)
                finally:
                    release.set()
                self.assertEqual(first.result(timeout=5), Path("report.txt"))
                forecast_system._generate_daily_forecast.assert_called_once()

    # 验证已有正式期次损坏时阻断重复发布。
    def test_damaged_existing_daily_issue_blocks_a_second_formal_release(self):
        reference = date(2026, 7, 22)
        args = SimpleNamespace(observation_cutoff_hour=10)
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            issue_root = root / "issues"
            existing = issue_root / reference.isoformat() / "daily_release_interrupted.json"
            existing.parent.mkdir(parents=True)
            original_bytes = b'{"issue_id":'
            existing.write_bytes(original_bytes)
            with patch.multiple(
                forecast_system, FORECAST_ISSUE_ROOT=issue_root, DAILY_ARCHIVE_ROOT=root / "archive",
                _generate_daily_forecast=Mock(),
            ):
                with self.assertRaisesRegex(forecast_system.ForecastError, "正式期次不可读"):
                    forecast_system.run_daily_release(args, reference)
                forecast_system._generate_daily_forecast.assert_not_called()
            self.assertEqual(existing.read_bytes(), original_bytes)

    # 验证未记录目录时草稿按日期查找归档。
    def test_draft_without_stored_directory_reads_the_dated_archive(self):
        reference = date(2026, 7, 22)
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            archive_root = root / "archive"
            dated = archive_root / reference.isoformat() / forecast_system.EVENING_ARCHIVE_DIR
            dated.mkdir(parents=True)
            name = forecast_system.HISTORICAL_CONTROL_ADVICE_FILE
            (root / name).write_text("不属于本期", encoding="utf-8")
            (dated / name).write_text("正式归档文案", encoding="utf-8")
            with chdir(root), patch.object(forecast_system, "DAILY_ARCHIVE_ROOT", archive_root):
                for stored in (None, "", str(root / "missing")):
                    with self.subTest(stored=stored):
                        _, advice = forecast_system._draft_advice_material(
                            reference, {"publication_material_directory": stored}
                        )
                        self.assertEqual(advice, "正式归档文案")

    # 验证预览日期和气温格式异常会触发重试。
    def test_preview_retries_malformed_days_and_temperature(self):
        reference = date(2026, 7, 22)
        weather = [forecast_system.WeatherDay(reference + timedelta(days=i), "多云", 10, 26, 34, 10, "北")
                   for i in range(3)]
        forecast_item = {"weather": "多云", "high_temp_c": 34}
        common = {"advice_intro": "大气扩散条件一般。", "outlook": "多云。", "consistency": "已核对"}
        outputs = [
            common | {"forecast": [None, forecast_item, forecast_item]},
            common | {"forecast": [forecast_item | {"high_temp_c": "NaN"}, forecast_item, forecast_item]},
            common | {"forecast": [forecast_item] * 3},
        ]
        responses = [Mock(status_code=200, **{
            "json.return_value": {"choices": [{"message": {"content": json.dumps(output)}}]}
        }) for output in outputs]
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            evidence = root / "input.png"
            evidence.write_bytes(b"synthetic")
            with patch.object(forecast_system, "load_bailian_csv", return_value=("test-key", "https://test.aliyuncs.com")), patch.object(
                forecast_system.requests, "post", side_effect=responses
            ) as post:
                preview, audit = forecast_system.generate_briefing_preview_with_llm(
                    prompt_path=evidence, three_day_image=evidence, seven_day_image=evidence,
                    output_dir=root, api_key_csv=root / "unused.csv", model="synthetic",
                    weather_days=weather, predictions=sample_predictions() * 3,
                )
            self.assertEqual(audit["accepted_attempt"], 3)
            self.assertIn("最高气温34℃", preview.read_text(encoding="utf-8"))
            self.assertIn("必须是对象", str(post.call_args_list[1]))
            self.assertIn("必须是有限数字", str(post.call_args_list[2]))

    # 验证错误响应结构耗尽三次机会后退出。
    def test_preview_exhausts_three_attempts_on_bad_response_envelope(self):
        reference = date(2026, 7, 22)
        weather = [forecast_system.WeatherDay(reference, "多云", 10, 26, 34, 10, "北")]
        response = Mock(status_code=200, **{"json.return_value": {"choices": []}})
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            evidence = root / "input.png"
            evidence.write_bytes(b"synthetic")
            with patch.object(forecast_system, "load_bailian_csv", return_value=("test-key", "https://test.aliyuncs.com")), patch.object(
                forecast_system.requests, "post", return_value=response
            ) as post:
                with self.assertRaisesRegex(forecast_system.ForecastError, "连续3次"):
                    forecast_system.generate_briefing_preview_with_llm(
                        prompt_path=evidence, three_day_image=evidence, seven_day_image=evidence,
                        output_dir=root, api_key_csv=root / "unused.csv", model="synthetic",
                        weather_days=weather, predictions=sample_predictions(),
                    )
            self.assertEqual(post.call_count, 3)
            self.assertFalse((root / forecast_system.BRIEFING_PREVIEW_FILE).exists())
            audit = forecast_system.read_json(root / "简报预览大模型拒绝记录.json")
            self.assertEqual(audit["attempt"], 3)

    # 验证可选模型文件缺失时核心期次仍保存。
    def test_evening_saves_core_issue_even_when_optional_model_files_are_absent(self):
        reference = date(2026, 7, 22)

        # 为晚间任务写入隔离测试材料。
        def write_fixture(path, filename):
            target = path / filename
            target.write_text("本次材料", encoding="utf-8")
            return target

        # 代替摘要写入并返回测试产物。
        def write_summary(path, **_kwargs):
            return write_fixture(path, "summary.csv"), write_fixture(path, "summary.txt")

        for preview_fails, disable_advice in ((False, False), (True, False), (False, True)):
            with self.subTest(preview_fails=preview_fails, disable_advice=disable_advice), tempfile.TemporaryDirectory() as folder:
                root = Path(folder)
                model = root / "model.json"
                forecast_system.write_json(model, {"status": "sample", "training_period": "",
                                                    "scope": "", "recent_bias": {}})
                image = write_fixture(root, "input.png")
                weather = [
                    forecast_system.WeatherDay(reference + timedelta(days=day), "多云", 10, 26, 34, 10, "北")
                    for day in range(7)
                ]
                args = SimpleNamespace(reference_date=reference, allow_early_run=True, state_path=None,
                                       show_browser=False, weather_image=image, disable_llm_advice=disable_advice)

                # 模拟可选预览调用以检查主期次是否独立。
                def preview(*, output_dir, **_kwargs):
                    if preview_fails:
                        raise forecast_system.ForecastError("预览已用完三次重试")
                    return write_fixture(output_dir, forecast_system.BRIEFING_PREVIEW_FILE), {}

                advice = Mock(side_effect=forecast_system.ForecastError("在生成提示词前失败"))
                with patch.multiple(
                    forecast_system, DAILY_ARCHIVE_ROOT=root / "archive", FORECAST_RUN_ROOT=root / "runs",
                    FORECAST_ISSUE_ROOT=root / "issues", HOURLY_WEATHER_OUTPUT_ROOT=root / "hourly",
                    DEFAULT_MODEL=model, load_settings=Mock(return_value={"api_key_csv": "test.csv", "vision_model": "test"}),
                    prepare_evening_pollution_context=Mock(return_value=(
                        [], {}, {"hourly_actual_cutoff": "17:00", "formal_daily_cutoff": "前日"},
                    )),
                    extract_weather_days_and_audit_from_image=Mock(return_value=(weather, {})),
                    apply_open_meteo_prediction_weather=Mock(return_value={}),
                    estimate_operational_bias_corrections=Mock(return_value={"corrections": {}}),
                    predict_days_from_evening_observations=Mock(return_value=(sample_predictions(), {})),
                    generate_hourly_weather_material=Mock(return_value=([], None, None)),
                    apply_hourly_wind_calibration=Mock(return_value={}),
                    previous_weather_is_similar=Mock(return_value=False),
                    update_forecast_verification_ledger=Mock(return_value=(1, [], root / "verification.csv")),
                    archive_weather_forecast=Mock(return_value=(root / "weather.csv", root / "evidence")),
                    write_readable_forecast_summary=write_summary,
                    write_briefing_ai_prompt=lambda path, *_args: write_fixture(path, "prompt.txt"),
                    copy_weather_publication_images=Mock(return_value=[]),
                    generate_briefing_preview_with_llm=preview,
                    generate_historical_control_advice_with_llm=advice,
                    write_briefing_draft=Mock(return_value=root / "draft.docx"),
                ):
                    result = forecast_system.run_evening(args)
                    _, issue = forecast_system.find_issues(
                        root / "archive" / reference.isoformat(), forecast_system.EVENING_BASE
                    )[0]
                self.assertTrue(result.is_file())
                self.assertEqual(issue["historical_control_advice_llm"]["status"], "manual_review_required")
                self.assertTrue(Path(issue["historical_control_advice"]).is_file())
                self.assertEqual(issue["briefing_preview"] is None, preview_fails)
                self.assertEqual(advice.call_count, int(not preview_fails and not disable_advice))


if __name__ == "__main__":
    unittest.main()
