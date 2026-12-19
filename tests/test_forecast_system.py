"""按预测任务的输入、计算和留档结果检查各阶段行为。"""

from __future__ import annotations

import tempfile
import unittest
import json
from datetime import date, datetime, timedelta
from hashlib import sha256
from pathlib import Path
from unittest.mock import Mock, patch
from zipfile import ZipFile

import numpy as np
from lxml import etree
from openpyxl import Workbook, load_workbook
import jingdezhen_forecast.system as forecast_system

from jingdezhen_forecast.system import (
    FEATURES,
    HourlyWeatherPoint,
    WeatherDay,
    accuweather_cardinal_to_chinese,
    aqi_from_pollutants,
    build_feature,
    briefing_city_daily_candidates,
    compose_sms,
    estimate_cloud_cover,
    estimate_daily_solar,
    format_forecast_sentence,
    generate_control_advice,
    generate_docx,
    extract_humidity_from_weather_detail,
    calculate_issue_numbers,
    interval_for,
    kz_filter,
    match_historical_advice,
    merge_weather_humidity,
    meteorological_outlook,
    parse_accuweather_hourly_winds,
    parse_weather_date,
    synchronize_pollutant_linked_aqi,
    trend_analysis,
    build_daypart_humidity_records,
    weather_rows_with_audit_from_vision_raw,
    wind_force_text,
    write_hourly_weather_workbook,
    write_sms_from_existing_recap,
)


class ForecastSystemTests(unittest.TestCase):
    # 验证城市日报优先从下载子目录查找。
    def test_briefing_city_daily_candidates_prefers_download_subfolder(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            nested = root / "下载数据"
            nested.mkdir()
            expected = nested / "city_daily_raw_2026-08-01_2026-08-14.xls"
            expected.write_bytes(b"xls")
            (root / "city_daily_raw_legacy.xls").write_bytes(b"legacy")
            self.assertEqual(briefing_city_daily_candidates(root), [expected])

    # 验证云量估算反映天气现象差异。
    def test_internal_cloud_estimate_follows_weather_condition(self):
        sunny = estimate_cloud_cover("晴", 10, 55)
        cloudy = estimate_cloud_cover("多云", 10, 55)
        rainy = estimate_cloud_cover("雷阵雨", 80, 90)
        self.assertLess(sunny, cloudy)
        self.assertLess(cloudy, rainy)

    # 验证降雨及湿度影响估计云量。
    def test_internal_cloud_estimate_responds_to_rain_and_humidity(self):
        dry = estimate_cloud_cover("多云", 10, 50)
        wetter = estimate_cloud_cover("多云", 60, 50)
        humid = estimate_cloud_cover("多云", 60, 90)
        self.assertLess(dry, wetter)
        self.assertLess(wetter, humid)

    # 验证晴天估算辐射较高。
    def test_internal_solar_estimate_is_higher_on_clear_day(self):
        day = date(2026, 8, 6)
        clear_solar = estimate_daily_solar(day, 15)
        rainy_solar = estimate_daily_solar(day, 90)
        self.assertGreater(clear_solar, rainy_solar)

    # 验证辐射特征置于末尾以兼容旧模型。
    def test_solar_feature_is_appended_for_old_model_compatibility(self):
        self.assertEqual(FEATURES[-2:], ("temp_max", "solar_transmittance"))

    # 验证相似日平滑不会过度扩宽 PM2.5 区间。
    def test_similar_day_smoothing_does_not_widen_pm25_beyond_about_ten(self):
        rows = [
            {
                "date": "2026-08-06", "condition": "晴", "high_c": 37,
                "wind_kmh": 10, "precipitation_probability": 10,
                "pm25": 18, "pm25_range": (14, 24),
                "o3": 95, "o3_range": (70, 118),
            },
            {
                "date": "2026-08-07", "condition": "晴", "high_c": 36,
                "wind_kmh": 11, "precipitation_probability": 10,
                "pm25": 15, "pm25_range": (11, 21),
                "o3": 94, "o3_range": (69, 117),
            },
        ]
        with patch.object(forecast_system, "apply_pollutant_linked_aqi"):
            forecast_system.smooth_similar_day_ranges(rows)
        self.assertEqual(rows[0]["pm25_range"], (14, 24))
        self.assertEqual(rows[1]["pm25_range"], (11, 21))
        # A common O3 band wider than the release target is no longer created.
        self.assertEqual(rows[0]["o3_range"], (70, 118))
        self.assertEqual(rows[1]["o3_range"], (69, 117))

    # 验证晚间递推前先加入当天代理值。
    def test_evening_prediction_inserts_same_day_proxy_before_tomorrow(self):
        history = [
            {
                "date": (date(2026, 7, 6) + forecast_system.timedelta(days=index)).isoformat(),
                "pm25": 20.0,
                "o3": 90.0,
                "aqi": 50.0,
            }
            for index in range(30)
        ]
        weather = [WeatherDay(date(2026, 8, 6), "多云", 20, 27, 36, 8, "南")]
        partial = {
            "pm25_partial_mean": 24.0,
            "o3_partial_max_8h": 130.0,
            "actual_latest_hour": 17,
        }
        with patch.object(
            forecast_system,
            "predict_days",
            return_value=[{"date": "2026-08-06"}],
        ) as predict:
            rows, proxy = forecast_system.predict_days_from_evening_observations(
                model={}, pollution=history, weather_days=weather,
                run_day=date(2026, 8, 5), partial=partial,
            )
        passed_history = predict.call_args.args[1]
        self.assertEqual(passed_history[-1]["date"], "2026-08-05")
        self.assertEqual(passed_history[-1]["pm25"], 24.0)
        self.assertEqual(passed_history[-1]["o3"], 130.0)
        self.assertEqual(proxy["status"], "17时临时代理值，不写入正式历史")
        self.assertEqual(rows[0]["pollution_information_cutoff"], "2026-08-05 17:00")

    # 验证日间预测插入当天状态后重新计算。
    def test_daily_prediction_inserts_current_day_state_and_reruns_model(self):
        history = [
            {
                "date": (date(2026, 7, 12) + forecast_system.timedelta(days=index)).isoformat(),
                "pm25": 20.0, "o3": 90.0, "aqi": 50.0,
            }
            for index in range(30)
        ]
        weather = [WeatherDay(date(2026, 8, 11), "晴", 10, 27, 36, 8, "南")]
        partial = {
            "pm25_partial_mean": 33.0,
            "o3_partial_max_8h": 121.0,
            "actual_latest_hour": 6,
        }
        with patch.object(
            forecast_system, "predict_days", return_value=[{"date": "2026-08-11"}]
        ) as predict:
            rows, proxy = forecast_system.predict_days_from_daily_observations(
                model={}, pollution=history, weather_days=weather,
                run_day=date(2026, 8, 11), partial=partial,
            )
        passed_history = predict.call_args.args[1]
        self.assertEqual(passed_history[-1]["date"], "2026-08-11")
        self.assertEqual(passed_history[-1]["pm25"], 33.0)
        self.assertEqual(passed_history[-1]["o3"], 121.0)
        self.assertTrue(predict.call_args.kwargs["replace_latest_same_day"])
        feature = build_feature(date(2026, 8, 11), passed_history, {
            "temp_mean": 31, "temp_min": 27, "temp_max": 36,
            "precip": 0, "wind_speed": 8, "wind_direction": "南", "rh": 70,
        })
        self.assertEqual(feature[FEATURES.index("lag1_pm25")], 33.0)
        self.assertEqual(feature[FEATURES.index("lag1_o3")], 121.0)
        self.assertEqual(proxy["status"], "当日上午临时代理值，不写入正式历史")
        self.assertEqual(rows[0]["pollution_information_cutoff"], "2026-08-11 06:00")

    # 验证代理缺失错误沿用调用方时段标识。
    def test_same_day_proxy_missing_error_uses_caller_period_label(self):
        history = [
            {
                "date": (date(2026, 7, 12) + forecast_system.timedelta(days=index)).isoformat(),
                "pm25": 20.0, "o3": 90.0, "aqi": 50.0,
            }
            for index in range(30)
        ]
        with self.assertRaisesRegex(forecast_system.ForecastError, "当日上午临近数据缺少"):
            forecast_system.predict_days_from_daily_observations(
                model={},
                pollution=history,
                weather_days=[WeatherDay(date(2026, 8, 11), "晴", 10, 27, 36, 8, "南")],
                run_day=date(2026, 8, 11),
                partial={"pm25_partial_mean": None, "o3_partial_max_8h": 120.0},
            )
        with self.assertRaisesRegex(forecast_system.ForecastError, "17时临近数据缺少"):
            forecast_system.predict_days_from_evening_observations(
                model={},
                pollution=history,
                weather_days=[WeatherDay(date(2026, 8, 12), "晴", 10, 27, 36, 8, "南")],
                run_day=date(2026, 8, 11),
                partial={"pm25_partial_mean": 25.0, "o3_partial_max_8h": None},
            )

    # 验证视觉结果拒绝旧式错位，接受对齐记录。
    def test_vision_weather_rows_rejects_legacy_shift_and_parses_valid_rows(self):
        reference = date(2026, 8, 1)

        # 构造不同列布局的单日识别结果供外层比较。
        def make_entry(day_value: date, label: str) -> dict:
            return {
                "date_label": label,
                "condition": "晴",
                "precipitation_probability": 10,
                "low_temperature": 77,
                "high_temperature": 95,
                "wind_speed": 10,
                "wind_direction": "南",
            }

        valid_raw = {
            "temperature_unit": "F",
            "wind_speed_unit": "mph",
            "forecast": [
                make_entry(
                    reference + forecast_system.timedelta(days=offset),
                    "今天" if offset == 0 else f"8月{1 + offset}日",
                )
                for offset in range(7)
            ],
        }
        rows, audit = forecast_system.weather_rows_with_audit_from_vision_raw(valid_raw, reference)
        self.assertEqual(len(rows), 7)
        self.assertEqual(rows[0].day, reference)
        self.assertEqual(audit["date_alignment_mode"], "date_labels")

        shifted_raw = {
            "temperature_unit": "C",
            "wind_speed_unit": "km/h",
            "forecast": [
                make_entry(
                    reference + forecast_system.timedelta(days=offset + 1),
                    f"8月{2 + offset}日",
                )
                for offset in range(10)
            ],
        }
        with self.assertRaisesRegex(forecast_system.ForecastError, "左右列错位"):
            forecast_system.weather_rows_with_audit_from_vision_raw(shifted_raw, reference)

    # 验证期次保留来源截止时间和时效。
    def test_issue_annotation_keeps_source_cutoff_and_horizon(self):
        rows = [{"date": "2026-08-11", "model_version": "m1"}]
        forecast_system.annotate_issue_predictions(
            rows,
            issue_id="release-1",
            issue_type=forecast_system.DAILY_RELEASE,
            issue_time="2026-08-11T07:00:00+08:00",
            source_issue_id="base-1",
            observation_cutoff_time="2026-08-11 06:00",
        )
        self.assertEqual(rows[0]["forecast_horizon"], 0)
        self.assertEqual(rows[0]["source_issue_id"], "base-1")
        self.assertEqual(rows[0]["observation_cutoff_time"], "2026-08-11 06:00")

    # 验证天气指纹稳定且随内容变化。
    def test_weather_snapshot_id_is_stable_and_content_sensitive(self):
        weather = [WeatherDay(date(2026, 8, 11), "晴", 10, 27, 36, 8, "南")]
        first = forecast_system.weather_snapshot_id(weather)
        self.assertEqual(first, forecast_system.weather_snapshot_id(weather))
        changed = [WeatherDay(date(2026, 8, 11), "多云", 10, 27, 36, 8, "南")]
        self.assertNotEqual(first, forecast_system.weather_snapshot_id(changed))

    # 验证常数序列滤波后保持不变。
    def test_kz_filter_preserves_constant_series(self):
        values = np.full(800, 17.5)
        result = kz_filter(values, 15, 3)
        self.assertTrue(np.allclose(result, values))

    # 验证滤波降低高频波动。
    def test_kz_filter_reduces_high_frequency_variation(self):
        values = np.asarray([10.0 + (5 if i % 2 else -5) for i in range(800)])
        result = kz_filter(values, 15, 3)
        self.assertLess(float(np.std(result[50:-50])), float(np.std(values)))

    # 验证天气日期正确跨月。
    def test_weather_day_label_rolls_into_next_month(self):
        self.assertEqual(parse_weather_date("周六 1", date(2026, 7, 30)), date(2026, 8, 1))

    # 验证今天标签采用参考日期。
    def test_today_label_uses_reference_date(self):
        self.assertEqual(parse_weather_date("今天白天", date(2026, 7, 20)), date(2026, 7, 20))

    # 验证英文方位转换为业务风向名。
    def test_accuweather_cardinal_to_chinese_uses_weather_direction_names(self):
        self.assertEqual(accuweather_cardinal_to_chinese("ENE"), "东北偏东")
        self.assertEqual(accuweather_cardinal_to_chinese("NNE 7 km/h"), "东北偏北")
        self.assertEqual(accuweather_cardinal_to_chinese("sw"), "西南")

    # 验证从对应小时块提取风场。
    def test_parse_accuweather_hourly_winds_reads_wind_line_in_hour_block(self):
        text = """
        12 AM
        27°
        RealFeel® 33°
        Wind
        NE 7 km/h

        1 AM
        28°
        Wind
        ENE 9 km/h
        Wind Gusts
        11 km/h
        """
        self.assertEqual(
            parse_accuweather_hourly_winds(text),
            {0: "东北", 1: "东北偏东"},
        )

    # 验证模板缺小时留空。
    def test_hourly_weather_workbook_fills_template_and_keeps_missing_hours_blank(self):
        points = [
            HourlyWeatherPoint(date(2026, 8, 22), 0, 27, 6, "东北风"),
            HourlyWeatherPoint(date(2026, 8, 22), 10, 32, 7, "东北偏北风"),
            HourlyWeatherPoint(date(2026, 8, 23), 12, 34, 9, "东风"),
            HourlyWeatherPoint(date(2026, 8, 24), 12, 33, 10, "东南偏东风"),
        ]
        with tempfile.TemporaryDirectory() as folder:
            template_workbook = load_workbook(forecast_system.HOURLY_WEATHER_TEMPLATE)
            template_layouts = forecast_system._hourly_weather_day_layouts(
                template_workbook.active
            )
            template_workbook.close()
            first_row = int(template_layouts[0]["top_row"])
            second_row = int(template_layouts[1]["top_row"])
            third_row = second_row + second_row - first_row
            output = Path(folder) / "未来两天气象详细小时.xlsx"
            write_hourly_weather_workbook(
                forecast_system.HOURLY_WEATHER_TEMPLATE,
                output,
                points,
                date(2026, 8, 22),
            )
            workbook = load_workbook(output)
            sheet = workbook.active
            self.assertEqual(sheet.cell(first_row, 3).value.date(), date(2026, 8, 22))
            self.assertEqual(sheet.cell(first_row, 4).value, "时间（时）")
            self.assertEqual(sheet.cell(first_row + 1, 4).value, "温度（℃）")
            self.assertEqual(sheet.cell(first_row + 1, 5).value, 27)
            self.assertEqual(sheet.cell(first_row + 2, 5).value, "东北风")
            self.assertEqual(sheet.cell(first_row + 3, 5).value, 6)
            self.assertEqual(sheet.cell(first_row + 1, 15).value, 32)
            self.assertEqual(sheet.cell(first_row + 2, 15).value, "东北偏北风")
            self.assertEqual(sheet.cell(first_row + 3, 15).value, 7)
            self.assertEqual(sheet.cell(second_row + 5, 5).value, 34)
            self.assertEqual(sheet.cell(second_row + 6, 5).value, "东风")
            self.assertEqual(sheet.cell(second_row + 7, 5).value, 9)
            self.assertEqual(sheet.cell(third_row, 3).value.date(), date(2026, 8, 24))
            self.assertEqual(sheet.cell(third_row, 4).value, "时间（时）")
            self.assertEqual(sheet.cell(third_row + 5, 5).value, 33)
            self.assertEqual(sheet.cell(third_row + 6, 5).value, "东南偏东风")
            self.assertEqual(sheet.cell(third_row + 7, 5).value, 10)
            self.assertIn(sheet.cell(first_row + 1, 6).value, (None, ""))
            self.assertIn(sheet.cell(second_row + 5, 16).value, (None, ""))
            workbook.close()

    # 验证模板行偏移仍能正确定位。
    def test_hourly_weather_workbook_detects_shifted_template_rows(self):
        with tempfile.TemporaryDirectory() as folder:
            template = Path(folder) / "shifted.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            for top_row in (7, 18):
                sheet.merge_cells(
                    start_row=top_row,
                    start_column=3,
                    end_row=top_row + 7,
                    end_column=3,
                )
                sheet.cell(top_row, 4).value = "时间（时）"
                sheet.cell(top_row + 4, 4).value = "时间（时）"
            workbook.save(template)
            workbook.close()

            output = Path(folder) / "output.xlsx"
            write_hourly_weather_workbook(
                template,
                output,
                [HourlyWeatherPoint(date(2026, 8, 25), 0, 28, 5, "东风")],
                date(2026, 8, 25),
            )
            generated = load_workbook(output)
            generated_sheet = generated.active
            self.assertEqual(generated_sheet["C7"].value.date(), date(2026, 8, 25))
            self.assertEqual(generated_sheet["C18"].value.date(), date(2026, 8, 26))
            self.assertEqual(generated_sheet["C29"].value.date(), date(2026, 8, 27))
            self.assertEqual(generated_sheet["E8"].value, 28)
            self.assertEqual(generated_sheet["E9"].value, "东风")
            self.assertEqual(generated_sheet["E10"].value, 5)
            generated.close()

    # 验证小时材料以十点作为业务分界。
    def test_hourly_material_date_uses_ten_am_operational_cutoff(self):
        self.assertEqual(
            forecast_system.hourly_weather_material_date(
                datetime(2026, 8, 22, 9, 59, tzinfo=forecast_system.SHANGHAI)
            ),
            date(2026, 8, 22),
        )
        self.assertEqual(
            forecast_system.hourly_weather_material_date(
                datetime(2026, 8, 22, 10, 0, tzinfo=forecast_system.SHANGHAI)
            ),
            date(2026, 8, 23),
        )

    # 验证详情分别提取白天与夜间湿度。
    def test_weather_detail_extracts_day_and_night_humidity(self):
        detail = "白天\n99°\n湿度\n60%\n夜间\n81°\n湿度\n80%"
        self.assertEqual(extract_humidity_from_weather_detail(detail), (60.0, 80.0))

    # 验证支持仅夜间湿度。
    def test_weather_detail_accepts_night_only_humidity(self):
        detail = "今天晚上\n夜间\n77°\n湿度\n88%"
        self.assertEqual(extract_humidity_from_weather_detail(detail), (None, 88.0))

    # 验证湿度按规范化日期合并。
    def test_weather_humidity_merges_by_normalized_date(self):
        rows = [WeatherDay(date(2026, 7, 22), "多云", 20, 25, 34, 10, "南")]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "humidity.json"
            path.write_text(json.dumps({"records": [{
                "date": "2026-07-22", "humidity_day": 60, "humidity_night": 80,
            }]}), encoding="utf-8")
            audit = merge_weather_humidity(rows, path)
        self.assertEqual(rows[0].humidity_mean, 70.0)
        self.assertEqual(audit["matched_days"], 1)

    # 验证夜间多变风不覆盖白天风向。
    def test_night_variable_wind_does_not_override_day_card_wind(self):
        rows = [WeatherDay(date(2026, 8, 21), "多云", 40, 25, 35, 11, "东北偏东")]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "humidity.json"
            path.write_text(json.dumps({"records": [{
                "date": "2026-08-21",
                "humidity_day": 65,
                "humidity_night": 83,
                "wind_description_day": "白天最高35℃，东北偏东风10到15 km/h。",
                "wind_description_night": "夜间最低27℃，微风且风向多变。",
                "variable_light_wind": True,
                "variable_light_wind_day": False,
                "variable_light_wind_night": True,
            }]}), encoding="utf-8")
            audit = merge_weather_humidity(rows, path)
        self.assertEqual(rows[0].wind_direction, "东北偏东")
        self.assertEqual(rows[0].wind_kmh, 15.0)
        self.assertIn("风力2—3级，大气扩散条件一般", forecast_system.format_forecast_sentence({
            "date": "2026-08-21", "condition": "多云", "high_c": 35,
            "wind_direction": rows[0].wind_direction, "wind_kmh": rows[0].wind_kmh,
            "category": "优", "primary_pollutant": "无",
        }))
        self.assertFalse(rows[0].weather_variable_wind_day)
        self.assertTrue(rows[0].weather_variable_wind_night)
        self.assertEqual(audit["weather_variable_wind_candidate_days"], [])

    # 验证白天多变风在校核前只作候选。
    def test_day_variable_wind_is_only_a_candidate_before_hourly_review(self):
        rows = [WeatherDay(date(2026, 8, 21), "多云", 40, 25, 35, 11, "东北偏东")]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "humidity.json"
            path.write_text(json.dumps({"records": [{
                "date": "2026-08-21",
                "humidity_day": 65,
                "humidity_night": 83,
                "wind_description_day": "白天最高35℃，微风且风向多变。",
                "wind_description_night": "夜间最低27℃，东北风9 km/h。",
                "variable_light_wind": True,
                "variable_light_wind_day": True,
                "variable_light_wind_night": False,
            }]}), encoding="utf-8")
            audit = merge_weather_humidity(rows, path)
        self.assertEqual(rows[0].wind_direction, "东北偏东")
        self.assertTrue(rows[0].weather_variable_wind_day)
        self.assertEqual(audit["weather_variable_wind_candidate_days"], ["2026-08-21"])

    # 验证日间风场确认需同时满足两个条件。
    def test_daytime_hourly_wind_calibration_requires_both_conditions(self):
        target = date(2026, 8, 23)
        points = [
            HourlyWeatherPoint(
                target,
                hour,
                wind_speed_kmh=5 if hour <= 14 else 7,
                wind_direction="北风" if hour <= 12 else "南风",
            )
            for hour in range(6, 19)
        ]
        review = forecast_system.hourly_wind_calibration(points)
        self.assertTrue(review["confirmed"])
        self.assertEqual(review["calibration_hours"], "06:00—18:00")
        self.assertGreater(review["direction_span_degrees"], 90)
        self.assertGreaterEqual(review["below_level_two_ratio"], 0.65)

        fixed_direction_points = [
            HourlyWeatherPoint(target, hour, wind_speed_kmh=5, wind_direction="东北风")
            for hour in range(6, 19)
        ]
        self.assertFalse(
            forecast_system.hourly_wind_calibration(fixed_direction_points)["confirmed"]
        )

    # 验证逐小时校核更新三个候选日。
    def test_hourly_calibration_changes_all_three_candidate_days(self):
        target = date(2026, 8, 23)
        weather = [
            WeatherDay(target + forecast_system.timedelta(days=offset), "多云", 10, 25, 35, 8, "东北")
            for offset in range(3)
        ]
        for item in weather:
            item.weather_variable_wind_day = True
        first_day_points = [
            HourlyWeatherPoint(
                target, hour,
                wind_speed_kmh=5 if hour <= 14 else 7,
                wind_direction="北风" if hour <= 12 else "南风",
            )
            for hour in range(6, 19)
        ]
        second_day_points = [
            HourlyWeatherPoint(target + forecast_system.timedelta(days=1), hour, 30, 5, "东北风")
            for hour in range(6, 19)
        ]
        third_day_points = [
            HourlyWeatherPoint(
                target + forecast_system.timedelta(days=2), hour,
                wind_speed_kmh=5 if hour <= 14 else 7,
                wind_direction="北风" if hour <= 12 else "南风",
            )
            for hour in range(6, 19)
        ]
        forecast_system.apply_hourly_wind_calibration(
            weather, target, first_day_points + second_day_points + third_day_points
        )
        self.assertEqual(weather[0].wind_direction, "微风且风向多变")
        self.assertEqual(weather[1].wind_direction, "东北")
        self.assertEqual(weather[2].wind_direction, "微风且风向多变")

    # 验证接口日夜字段归入对应日期。
    def test_weather_daypart_api_maps_day_and_night_to_dates(self):
        payload = {"daypart": [{
            "daypartName": [None, "今天晚上", "明天白天", "明天晚上", "星期五"],
            "dayOrNight": [None, "N", "D", "N", "D"],
            "relativeHumidity": [None, 83, 58, 75, 56],
            "narrative": [
                None, "微风且风向多变。", "东北风 10 到 15 每 km / h。",
                "东北风8 km/h。", "东风 12—19 km/h。",
            ],
        }]}
        rows = build_daypart_humidity_records(payload, date(2026, 8, 5))
        self.assertEqual(rows[0]["date"], "2026-08-05")
        self.assertIsNone(rows[0]["humidity_day"])
        self.assertEqual(rows[0]["humidity_night"], 83.0)
        self.assertEqual(rows[1]["date"], "2026-08-06")
        self.assertEqual(rows[1]["humidity_mean"], 66.5)
        self.assertEqual(rows[1]["wind_speed_day_min_kmh"], 10.0)
        self.assertEqual(rows[1]["wind_speed_day_max_kmh"], 15.0)
        self.assertEqual(rows[2]["humidity_day"], 56.0)

    # 验证运行湿度缺失保留 NaN。
    def test_missing_operational_humidity_is_explicit_nan_feature(self):
        history = [
            {"date": f"2026-06-{index + 1:02d}", "pm25": 20, "o3": 80, "aqi": 40}
            for index in range(30)
        ]
        feature = build_feature(date(2026, 7, 1), history, {
            "temp_mean": 30, "temp_min": 25, "temp_max": 35,
            "precip": 0, "wind_speed": 8, "wind_direction": "南", "rh": None,
        })
        self.assertTrue(np.isnan(feature[FEATURES.index("rh")]))
        self.assertEqual(feature[FEATURES.index("temp_max")], 35)

    # 验证视觉解析拒绝旧式拆列偏移。
    def test_weather_vision_rejects_legacy_split_column_shift(self):
        raw = {
            "temperature_unit": "F", "wind_speed_unit": "mph",
            "forecast": [
                {
                    "date_label": f"周X {day}", "condition": "局部多云",
                    "precipitation_probability": 20,
                    "low_temperature": 78 + index,
                    "high_temperature": (83 if index == 0 else 92 + index - 1),
                    "wind_speed": 6, "wind_direction": "南",
                }
                for index, day in enumerate(range(22, 32))
            ],
        }
        with self.assertRaisesRegex(Exception, "左右列错位"):
            weather_rows_with_audit_from_vision_raw(raw, date(2026, 7, 21))

    # 验证今天的视觉记录保持行对齐。
    def test_weather_vision_keeps_correct_today_row_alignment(self):
        raw = {
            "temperature_unit": "C", "wind_speed_unit": "km/h",
            "forecast": [
                {
                    "date_label": ("今天白天" if index == 0 else f"周X {21 + index}"),
                    "condition": "多云", "precipitation_probability": 20,
                    "low_temperature": 25, "high_temperature": 30 + index,
                    "wind_speed": 8, "wind_direction": "南",
                }
                for index in range(10)
            ],
        }
        rows, audit = weather_rows_with_audit_from_vision_raw(raw, date(2026, 7, 21))
        self.assertEqual(audit["date_alignment_mode"], "date_labels")
        self.assertEqual(rows[1].day, date(2026, 7, 22))
        self.assertEqual(rows[1].high_c, 31)

    # 验证预报句包含风力。
    def test_wind_force_is_included_in_forecast_sentence(self):
        row = {
            "date": "2026-07-20", "condition": "雷雨", "high_c": 29,
            "wind_direction": "西南偏南", "wind_kmh": 9.7,
            "precipitation_probability": 78, "category": "优", "primary_pollutant": "无",
        }
        text = format_forecast_sentence(row)
        self.assertIn("西南偏南风，风力2级", text)
        self.assertEqual(text.count("，"), 7)
        self.assertEqual(
            text.split("，"),
            [
                "7月20日", "雷雨", "最高气温29℃", "西南偏南风", "风力2级",
                "大气扩散条件一般", "预计空气质量优", "无首要污染物。",
            ],
        )
        self.assertEqual(wind_force_text(14.5), "2—3级")

    # 验证大风扩散字段不多插逗号。
    def test_high_wind_diffusion_field_does_not_add_template_comma(self):
        row = {
            "date": "2026-07-22", "condition": "局部多云", "high_c": 33.3,
            "wind_direction": "西南偏南", "wind_kmh": 16.1,
            "precipitation_probability": 24, "category": "优", "primary_pollutant": "无",
        }
        text = format_forecast_sentence(row)
        self.assertIn("大气扩散条件一般", text)
        self.assertEqual(text.count("，"), 7)

    # 验证三至四级风对应较好扩散。
    def test_three_to_four_level_wind_has_good_diffusion(self):
        row = {
            "date": "2026-07-22", "condition": "局部多云", "high_c": 33.3,
            "wind_direction": "东北", "wind_kmh": 20.0,
            "category": "优", "primary_pollutant": "无",
        }
        self.assertIn("风力3—4级，大气扩散条件较好", format_forecast_sentence(row))

    # 验证微风多变省略风力且扩散较差。
    def test_variable_wind_omits_force_and_is_poor_diffusion(self):
        row = {
            "date": "2026-08-13", "condition": "午后雷阵雨", "high_c": 32,
            "wind_direction": "微风且风向多变", "wind_kmh": 4.8,
            "precipitation_probability": 88, "category": "优", "primary_pollutant": "无",
        }
        text = format_forecast_sentence(row)
        self.assertEqual(
            text,
            "8月13日，午后雷阵雨，最高气温32℃，微风且风向多变，大气扩散条件较差，预计空气质量优，无首要污染物。",
        )
        self.assertNotIn("风力", text)
        self.assertNotIn("清除条件", text)

    # 验证小时确认多变风优先于日卡风力。
    def test_confirmed_variable_wind_is_poor_even_when_daily_card_is_two_to_three_level(self):
        row = {
            "date": "2026-08-21", "condition": "雷阵雨", "high_c": 35,
            "wind_direction": "微风且风向多变", "wind_kmh": 12.0,
            "precipitation_probability": 71, "category": "优", "primary_pollutant": "无",
        }
        self.assertIn("微风且风向多变，大气扩散条件较差", format_forecast_sentence(row))

    # 验证复合天气按模板压缩文字。
    def test_compound_daypart_weather_is_compacted_for_fixed_template(self):
        row = {
            "date": "2026-08-11", "condition": "上午多云，下午晴朗", "high_c": 31.1,
            "wind_direction": "南", "wind_kmh": 14.5,
            "precipitation_probability": 24, "category": "优", "primary_pollutant": "无",
        }
        text = format_forecast_sentence(row)
        self.assertIn("8月11日，多云转晴，最高气温31℃", text)
        self.assertEqual(text.count("，"), 7)

    # 验证按 2026 标准从污染物推导 AQI。
    def test_aqi_is_derived_from_pollutants_under_2026_standard(self):
        self.assertEqual(aqi_from_pollutants(60, 0, date(2026, 7, 22)), (100, "PM2.5"))
        self.assertEqual(aqi_from_pollutants(25, 109, date(2026, 7, 22)), (58, "O3"))
        self.assertEqual(aqi_from_pollutants(20, 98, date(2026, 7, 22)), (49, "无"))

    # 验证PM2.5 区间采用较窄模型残差带。
    def test_pm25_interval_uses_narrower_model_residual_band(self):
        model = {"residual_intervals": {
            "pm25": {"q10": -5.0, "q90": 6.6, "q15": -3.7, "q85": 5.9},
        }}
        self.assertEqual(interval_for(model, "pm25", 22.8), (19, 29))

    # 验证臭氧区间采用历史中心残差带。
    def test_o3_interval_uses_historical_central_residual_band(self):
        model = {"residual_intervals": {
            "o3": {"q10": -25.0, "q90": 23.8, "q15": -18.7, "q85": 18.7},
        }}
        self.assertEqual(interval_for(model, "o3", 62.4), (44, 81))

    # 验证最终浓度区间刷新旧 AQI 区间。
    def test_final_pollutant_ranges_refresh_stale_aqi_ranges(self):
        rows = [
            {"date": "2026-08-05", "pm25": 17, "pm25_range": (12, 22), "o3": 102, "o3_range": (70, 135)},
            {"date": "2026-08-06", "pm25": 20, "pm25_range": (15, 24), "o3": 108, "o3_range": (80, 135)},
            {"date": "2026-08-07", "pm25": 16, "pm25_range": (11, 20), "o3": 92, "o3_range": (65, 120)},
        ]
        for row in rows:
            row.update({"aqi": 0, "aqi_range": (0, 0), "category": "优", "primary_pollutant": "无"})
        synchronize_pollutant_linked_aqi(rows)
        self.assertEqual([row["aqi_range"] for row in rows], [(35, 80), (40, 80), (33, 67)])
        self.assertEqual([row["primary_pollutant"] for row in rows], ["O3", "O3", "O3"])

    # 验证气象展望覆盖七天。
    def test_meteorological_outlook_covers_seven_days(self):
        days = [
            WeatherDay(date(2026, 7, 20), "雷雨", 78, 25, 29, 9, "西南"),
            WeatherDay(date(2026, 7, 21), "雷雨", 65, 25, 29, 8, "东南"),
            WeatherDay(date(2026, 7, 22), "午后雷阵雨", 51, 26, 33, 14, "南"),
            WeatherDay(date(2026, 7, 23), "多云", 24, 27, 34, 14, "西南"),
            WeatherDay(date(2026, 7, 24), "局部多云", 14, 27, 37, 9, "西南"),
            WeatherDay(date(2026, 7, 25), "晴", 8, 28, 38, 8, "东南"),
            WeatherDay(date(2026, 7, 26), "晴", 10, 27, 36, 8, "东南"),
        ]
        text = meteorological_outlook(days)
        self.assertIn("前期受持续降水影响", text)
        self.assertIn("20—22日，多雷雨", text)
        self.assertIn("23日降水减弱转为多云", text)
        self.assertIn("24—26日晴热高温", text)
        self.assertIn("臭氧污染防范", text)

    # 验证期号按年内序号和累计偏移计算。
    def test_issue_number_uses_day_of_year_and_total_offset(self):
        self.assertEqual(calculate_issue_numbers(date(2026, 7, 20)), (201, 259))

    # 验证各期号字段统一采用发布日期。
    def test_publication_metadata_uses_publication_day_for_all_issue_fields(self):
        from jingdezhen_forecast.system import publication_metadata

        self.assertEqual(
            publication_metadata(date(2026, 8, 17)),
            {
                "publication_date": "2026-08-17",
                "publication_year": 2026,
                "annual_issue": 229,
                "total_issue": 287,
            },
        )

    # 验证建议保留本地重点行业。
    def test_control_advice_keeps_local_key_industries(self):
        weather = [
            WeatherDay(date(2026, 7, 20 + index), "晴", 10, 27, 37, 8, "南")
            for index in range(7)
        ]
        predictions = [{
            "date": "2026-07-20", "condition": "晴", "high_c": 37,
            "wind_direction": "南", "wind_kmh": 8, "precipitation_probability": 10,
            "category": "良", "primary_pollutant": "O3",
            "aqi_range": (55, 85), "pm25_range": (10, 25), "o3_range": (100, 150),
        }] * 3
        _intro, body, audit = generate_control_advice(date(2026, 7, 20), predictions, weather)
        self.assertIn("陶瓷、焦化、花纸", body)
        self.assertIn("涉VOCs工序和移动源管控", body)
        self.assertNotIn("水泥", body)
        self.assertTrue(audit["matched_history"])

    # 验证历史匹配优先当日天气。
    def test_historical_advice_matching_prioritizes_current_day_weather(self):
        weather = [
            WeatherDay(date(2026, 7, 20 + index), "雷雨", 80, 25, 30, 10, "南")
            for index in range(7)
        ]
        predictions = [{
            "date": "2026-07-20", "condition": "雷雨", "high_c": 30,
            "wind_direction": "南", "wind_kmh": 10, "precipitation_probability": 80,
            "category": "优", "primary_pollutant": "无",
            "aqi_range": (20, 40), "pm25_range": (5, 15), "o3_range": (40, 80),
        }] * 3
        records = []
        for source, forecast in (
            ("rain.docx", "7月20日，雷雨，最高气温30℃，南风2级，扩散条件较好，预计空气质量优。"),
            ("sunny.docx", "7月20日，晴，最高气温30℃，南风2级，扩散条件一般，预计空气质量优。"),
        ):
            records.append({
                "source_file": source, "publication_date": "2025-07-20", "annual_issue": 201,
                "forecast": [forecast], "meteorological_outlook": [],
                "advice": ["关注监测数据并加强陶瓷、焦化、花纸行业巡查。"],
                "tags": ["rain", "good_air"], "actions": ["monitoring", "industrial"],
            })
        with tempfile.TemporaryDirectory() as folder:
            library = Path(folder) / "advice.json"
            library.write_text(json.dumps({"records": records}, ensure_ascii=False), encoding="utf-8")
            _tags, matches = match_historical_advice(
                date(2026, 7, 20), predictions, weather, library_path=library
            )
        self.assertEqual(matches[0]["source_file"], "rain.docx")
        self.assertIn("same_weather_kind", matches[0]["score_components"])

    # 验证短信包含期号及区县段落。
    def test_sms_includes_issue_and_county_section(self):
        full = "一、空气质量回顾\n测试。\n\n二、昨日PM2.5县（市、区）排名\n1、浮梁县：4微克/立方米"
        text = compose_sms(date(2026, 7, 20), full)
        self.assertIn("2026年第201期", text)
        self.assertIn("优良率从1月1日起", text)
        self.assertIn("浮梁县", text)
        self.assertIn("\n一、空气质量回顾\n        测试。", text)
        self.assertIn("\n        备注：优良率", text)
        self.assertIn("\n\n二、昨日PM2.5县（市、区）排名", text)

    # 验证短信缩进与正式措辞。
    def test_sms_matches_official_indentation_and_wording(self):
        full = (
            "一、空气质量回顾\n"
            "昨天全市空气质量为优。PM2.5日均值8微克/立方米，全省排名第2，"
            "年均值21.5微克/立方米，全省排名第2；年优良天数比例99.5%，全省排名第1。\n\n"
            "二、昨日PM2.5县（市、区）排名\n"
            "1、浮梁县：4微克/立方米\n"
            "2、乐平市：5微克/立方米\n"
            "3、珠山区：7微克/立方米\n"
            "4、昌江区：8微克/立方米"
        )
        expected = (
            "今日发布《景德镇市环境空气质量简报（2026年第201期）》（详见图片）。\n\n"
            "一、空气质量回顾\n"
            "        昨天全市空气质量为优。PM2.5日均值8微克/立方米，全省排名第2，"
            "年均值21.5微克/立方米，全省排名第2；年优良天数比例为99.5%，全省排名第1。\n"
            "        备注：优良率从1月1日起按新国标统计，数据部分审核，非最终数据，仅供参考。\n\n"
            "二、昨日PM2.5县（市、区）排名\n"
            "1、浮梁县：4微克/立方米\n"
            "2、乐平市：5微克/立方米\n"
            "3、珠山区：7微克/立方米\n"
            "4、昌江区：8微克/立方米"
        )
        self.assertEqual(compose_sms(date(2026, 7, 20), full), expected)

    # 验证只凭已有回顾即可生成短报。
    def test_sms_can_be_generated_from_existing_recap_without_other_steps(self):
        full = (
            "一、空气质量回顾\n测试。\n\n"
            "二、昨日PM2.5县（市、区）排名\n1、浮梁县：4微克/立方米"
        )
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "briefing_outputs" / "2026-07-19"
            source.mkdir(parents=True)
            (source / "briefing_full_text.txt").write_text(full, encoding="utf-8")
            target = write_sms_from_existing_recap(
                date(2026, 7, 20),
                project_dir=root,
                archive_root=root / "archive",
            )
            self.assertTrue(target.is_file())
            self.assertIn("2026年第201期", target.read_text(encoding="utf-8"))

    # 验证下载件与短报输出分开归档。
    def test_sms_archive_separates_downloads_from_recap_outputs(self):
        full = (
            "一、空气质量回顾\n测试。\n\n"
            "二、昨日PM2.5县（市、区）排名\n1、浮梁县：4微克/立方米"
        )
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            recap = root / "briefing_outputs" / "2026-07-19"
            downloads = recap / "下载数据"
            downloads.mkdir(parents=True)
            (downloads / "city_daily_raw_2026-07-01_2026-07-19.xls").write_bytes(b"xls")
            (downloads / "national_stations.json").write_text("[]", encoding="utf-8")
            (recap / "briefing_full_text.txt").write_text(full, encoding="utf-8")
            (recap / "briefing_sentence.txt").write_text("测试。", encoding="utf-8")
            (recap / "calculation_details.json").write_text("{}", encoding="utf-8")
            (recap / "city_summary.csv").write_text("city\n景德镇", encoding="utf-8")

            target = write_sms_from_existing_recap(
                date(2026, 7, 20),
                project_dir=root,
                archive_root=root / "archive",
            )

            archive = target.parent
            self.assertTrue((archive / "下载数据" / "city_daily_raw_2026-07-01_2026-07-19.xls").is_file())
            self.assertTrue((archive / "下载数据" / "national_stations.json").is_file())
            self.assertTrue((archive / "briefing_full_text.txt").is_file())
            self.assertTrue((archive / "calculation_details.json").is_file())
            self.assertTrue((archive / "city_summary.csv").is_file())
            self.assertFalse((archive / "下载数据" / "calculation_details.json").exists())
            manifest = json.loads((archive / "下载数据清单.json").read_text(encoding="utf-8"))
            self.assertEqual(manifest["download_directory"], "下载数据")
            self.assertIn("briefing_full_text.txt", manifest["output_files"])

    # 验证修改正文时保留其他 Word 部件。
    def test_docx_patch_preserves_every_non_document_part(self):
        template = Path(__file__).resolve().parents[1] / "templates" / "简报模板" / "briefing_template.docx"
        weather = [
            WeatherDay(date(2026, 7, 20 + index), "多云", 20, 25, 35, 8, "南")
            for index in range(7)
        ]
        intervals = [
            ((5, 15), (40, 120)),
            ((5, 45), (40, 80)),
            ((5, 15), (40, 80)),
        ]
        predictions = [{
            "date": f"2026-07-{20 + index:02d}", "condition": "多云", "high_c": 35,
            "wind_direction": "南", "wind_kmh": 8, "precipitation_probability": 20,
            "pm25": sum(intervals[index][0]) / 2, "pm25_range": intervals[index][0],
            "o3": sum(intervals[index][1]) / 2, "o3_range": intervals[index][1],
            "category": "过期值", "primary_pollutant": "过期值", "aqi_range": (0, 0),
        } for index in range(3)]
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "brief.docx"
            generate_docx(
                template, output, predictions, weather, date(2026, 7, 20),
                "形势研判。", "陶瓷、焦化、花纸行业管控建议。", recap="昨日回顾。",
            )
            with ZipFile(template) as source, ZipFile(output) as result:
                source_hashes = {name: sha256(source.read(name)).digest() for name in source.namelist()}
                result_hashes = {name: sha256(result.read(name)).digest() for name in result.namelist()}
            self.assertEqual(set(source_hashes), set(result_hashes))
            changed = [name for name in source_hashes if source_hashes[name] != result_hashes[name]]
            self.assertEqual(changed, ["word/document.xml"])

            with ZipFile(output) as result:
                root = etree.fromstring(result.read("word/document.xml"))
            namespace = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
            paragraphs_text = [
                "".join(node.text or "" for node in paragraph.xpath(".//w:t", namespaces=namespace))
                for paragraph in root.xpath(".//w:p", namespaces=namespace)
            ]
            self.assertIn("2026年第201期", paragraphs_text[1])
            self.assertIn("总第259期", paragraphs_text[1])
            table = root.xpath(".//w:tbl", namespaces=namespace)[0]
            data_cells = table.xpath("./w:tr[position()=2]/w:tc", namespaces=namespace)
            data_values = [
                "".join(node.text or "" for node in cell.xpath(".//w:t", namespaces=namespace))
                for cell in data_cells
            ]
            self.assertEqual(data_values[1], "优-良")
            self.assertEqual(data_values[2], "20—67")
            self.assertEqual(data_values[4], "40—120")
            self.assertEqual(data_values[5], "5—15")
            for cell_index in (2, 4, 5):
                for node in data_cells[cell_index].xpath(".//w:t", namespaces=namespace):
                    fonts = node.getparent().find("w:rPr/w:rFonts", namespaces=namespace)
                    self.assertEqual(fonts.get(f"{{{namespace['w']}}}ascii"), "Times New Roman")
                    self.assertEqual(fonts.get(f"{{{namespace['w']}}}hAnsi"), "Times New Roman")
            degree_nodes = root.xpath(".//w:t[text()='℃']", namespaces=namespace)
            self.assertEqual(len(degree_nodes), 3)
            for node in degree_nodes:
                fonts = node.getparent().find("w:rPr/w:rFonts", namespaces=namespace)
                self.assertIsNotNone(fonts)
                for name in ("ascii", "hAnsi", "eastAsia", "cs"):
                    self.assertEqual(
                        fonts.get(f"{{{namespace['w']}}}{name}"), "Times New Roman"
                    )

            forecast_paragraphs = [
                paragraph for paragraph in root.xpath(".//w:p", namespaces=namespace)
                if "预计空气质量" in "".join(
                    node.text or "" for node in paragraph.xpath(".//w:t", namespaces=namespace)
                )
            ]
            self.assertEqual(len(forecast_paragraphs), 3)
            expected_bold = (
                "空气质量优-良，首要污染物为臭氧",
                "空气质量优-良，首要污染物为PM2.5",
                "空气质量优，无首要污染物",
            )
            for paragraph, expected in zip(forecast_paragraphs, expected_bold):
                bold_text = "".join(
                    "".join(node.text or "" for node in run.xpath(".//w:t", namespaces=namespace))
                    for run in paragraph.xpath("./w:r", namespaces=namespace)
                    if run.find("w:rPr/w:b", namespaces=namespace) is not None
                )
                self.assertEqual(bold_text, expected)

            body_children = root.xpath("/w:document/w:body/*", namespaces=namespace)
            labels = [
                "".join(node.text or "" for node in item.xpath(".//w:t", namespaces=namespace))
                if item.tag == f"{{{namespace['w']}}}p"
                else "<table>" if item.tag == f"{{{namespace['w']}}}tbl" else "<other>"
                for item in body_children
            ]
            heading_index = labels.index("空气质量预报")
            title_index = next(
                index for index, label in enumerate(labels)
                if "未来三天景德镇市空气质量预测情况" in label
            )
            table_index = labels.index("<table>")
            forecast_indices = [
                index for index, label in enumerate(labels)
                if "预计空气质量" in label
            ]
            self.assertEqual(len(forecast_indices), 3)
            self.assertTrue(heading_index < min(forecast_indices) <= max(forecast_indices) < title_index < table_index)

            pollutant_paragraphs = [
                paragraph for paragraph in root.xpath(".//w:p", namespaces=namespace)
                if any(token in "".join(
                    node.text or "" for node in paragraph.xpath(".//w:t", namespaces=namespace)
                ) for token in ("O3", "PM2.5"))
            ]
            for paragraph in pollutant_paragraphs:
                text = "".join(node.text or "" for node in paragraph.xpath(".//w:t", namespaces=namespace))
                runs = paragraph.xpath("./w:r", namespaces=namespace)
                if "O3" in text:
                    self.assertTrue(any(
                        "".join(node.text or "" for node in run.xpath(".//w:t", namespaces=namespace)) == "3"
                        and (run.find("w:rPr/w:vertAlign", namespaces=namespace) is not None)
                        and run.find("w:rPr/w:vertAlign", namespaces=namespace).get(f"{{{namespace['w']}}}val") == "subscript"
                        for run in runs
                    ))
                if "PM2.5" in text:
                    self.assertTrue(any(
                        "".join(node.text or "" for node in run.xpath(".//w:t", namespaces=namespace)) == "2.5"
                        and (run.find("w:rPr/w:vertAlign", namespaces=namespace) is not None)
                        and run.find("w:rPr/w:vertAlign", namespaces=namespace).get(f"{{{namespace['w']}}}val") == "subscript"
                        for run in runs
                    ))


class ForecastInputReliabilityTests(unittest.TestCase):
    # 验证年度导入保护旧表并保留缺口阈值。
    def test_yearly_import_protects_old_csv_and_keeps_existing_gap_threshold(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            exports = root / "exports"
            exports.mkdir()
            history = root / "history.csv"
            start = date(2024, 1, 1)
            forecast_system.save_pollution([
                {"date": (start + timedelta(days=offset)).isoformat(), "so2": 1, "no2": 2,
                 "co": 1, "o3": 70, "pm25": 15, "pm10": 25, "aqi": 35}
                for offset in range(370)
            ], history)
            original_bytes = history.read_bytes()
            for offset, accepted in ((381, False), (380, True)):
                with self.subTest(accepted=accepted), patch.object(forecast_system, "DATA_DIR", root):
                    workbook = Workbook()
                    workbook.active.append(["年度导出"])
                    workbook.active.append(["区域", "日期", "SO2", "NO2", "PM10", "CO", "O3", "PM2.5", "AQI"])
                    workbook.active.append([
                        "景德镇市", (start + timedelta(days=offset)).isoformat(), 1, 2, 25, 1, 70, 15, 35,
                    ])
                    workbook.save(exports / "year.xlsx")
                    if accepted:
                        rows = forecast_system.import_platform_exports(exports, history)
                        self.assertEqual(len(rows), 371)
                        self.assertEqual(forecast_system.load_pollution(history), rows)
                    else:
                        with self.assertRaisesRegex(forecast_system.ForecastError, "缺少 11 天"):
                            forecast_system.import_platform_exports(exports, history)
                        self.assertEqual(history.read_bytes(), original_bytes)
                    audit = forecast_system.read_json(root / "manual_import_audit.json")
                    self.assertEqual(audit["accepted"], accepted)

    # 验证完整响应才替换 ERA5 历史。
    def test_era5_only_replaces_history_with_complete_response(self):
        start, end = date(2026, 7, 1), date(2026, 7, 2)
        dates = [start.isoformat(), end.isoformat()]
        daily = dict.fromkeys((
            "temperature_2m_max", "temperature_2m_min", "temperature_2m_mean",
            "relative_humidity_2m_mean", "precipitation_sum", "wind_speed_10m_max",
            "wind_direction_10m_dominant", "shortwave_radiation_sum", "pressure_msl_mean",
        ), [10, 20])
        daily["time"] = dates
        bad_payloads = [
            {}, {"daily": {"time": []}}, {"daily": daily | {"time": dates[:1]}},
            {"daily": daily | {"time": [dates[0], dates[0]]}},
            {"daily": daily | {"time": [dates[0], "2026-07-03"]}},
            {"daily": {key: value for key, value in daily.items() if key != "shortwave_radiation_sum"}},
            {"daily": daily | {"shortwave_radiation_sum": [10, None]}},
            {"daily": daily | {"pressure_msl_mean": [10]}},
        ]
        with tempfile.TemporaryDirectory() as folder:
            history = Path(folder) / "weather.csv"
            history.write_bytes(b"original weather")
            for payload in bad_payloads:
                response = Mock(status_code=200)
                response.json.return_value = payload
                with self.subTest(payload=payload), patch.object(forecast_system.requests, "get", return_value=response):
                    with self.assertRaises(forecast_system.ForecastError):
                        forecast_system.download_era5(start, end, history)
                    self.assertEqual(history.read_bytes(), b"original weather")
            response.json.return_value = {"daily": daily}
            with patch.object(forecast_system.requests, "get", return_value=response):
                rows = forecast_system.download_era5(start, end, history)
            self.assertEqual([row["date"] for row in rows], dates)
            self.assertEqual(forecast_system.load_weather_history(history)[dates[1]]["solar"], 20)

    # 验证命令行记录未知异常堆栈并保留业务错误。
    def test_cli_records_unexpected_traceback_and_preserves_business_error(self):
        with tempfile.TemporaryDirectory() as folder:
            private = Path(folder)
            error_log = private / "last_forecast_error.txt"
            with patch.object(forecast_system, "PRIVATE_DIR", private), patch.object(
                forecast_system, "run_daily", side_effect=RuntimeError("unexpected failure")
            ):
                self.assertEqual(forecast_system.main(["daily"]), 1)
            log = error_log.read_text(encoding="utf-8")
            self.assertIn("Traceback (most recent call last)", log)
            self.assertIn("RuntimeError: unexpected failure", log)
            with patch.object(forecast_system, "PRIVATE_DIR", private), patch.object(
                forecast_system, "run_daily", side_effect=forecast_system.ForecastError("缺少资料")
            ):
                self.assertEqual(forecast_system.main(["daily"]), 1)
            self.assertEqual(error_log.read_text(encoding="utf-8").strip(), "ForecastError: 缺少资料")


class ForecastScientificFeatureTests(unittest.TestCase):
    # 构造受控训练输入供数值边界测试使用。
    def training_inputs(self):
        start = date(2024, 1, 1)
        random = np.random.default_rng(52)
        pollution, weather = [], {}
        for offset in range(390):
            day = start + timedelta(days=offset)
            solar = forecast_system.estimate_daily_solar(day, 0.0) * random.uniform(0.1, 0.9)
            pollution.append({
                "date": day.isoformat(), "pm25": 30 + offset % 4,
                "o3": 30 + 100 * forecast_system.solar_transmittance(day, solar), "aqi": 45 + offset % 6,
            })
            weather[day.isoformat()] = {
                "temp_min": 4 + offset % 12, "temp_mean": 8 + offset % 12, "temp_max": 12 + offset % 12,
                "wind_speed": 5, "wind_direction": 0, "precip": 0, "rh": 65, "solar": solar,
            }
        return pollution, weather

    # 验证辐射候选使用共同日期，其他目标仍为有限值。
    def test_radiation_candidate_uses_common_days_and_leaves_other_targets_finite(self):
        pollution, weather = self.training_inputs()
        weather[pollution[45]["date"]]["solar"] = None
        weather[pollution[360]["date"]]["solar"] = None
        no_radiation = {day: values | {"solar": None} for day, values in weather.items()}
        with tempfile.TemporaryDirectory() as folder, patch.multiple(
            forecast_system, load_pollution=Mock(return_value=pollution),
            load_weather_history=Mock(side_effect=[weather, no_radiation]),
        ):
            candidate_path = Path(folder) / "candidate.json"
            candidate = forecast_system.train_model(model_path=candidate_path)
            baseline = forecast_system.train_model(model_path=Path(folder) / "without-solar.json")
            self.assertNotIn("NaN", candidate_path.read_text(encoding="utf-8"))
        selection = candidate["feature_selection"]["solar_transmittance_for_o3"]
        self.assertTrue(selection["accepted"])
        self.assertEqual(selection["training_days_with_solar"], 269)
        self.assertEqual(selection["validation_days_with_solar"], 89)
        self.assertLess(selection["candidate_mae"], selection["baseline_mae"])
        self.assertNotIn("solar_transmittance", baseline["features"])
        self.assertEqual(candidate["training_days"], baseline["training_days"])
        for target in ("pm25", "aqi"):
            for metric in ("mae", "rmse", "bias"):
                self.assertAlmostEqual(candidate["metrics"][target][metric], baseline["metrics"][target][metric])
        missing_day = pollution[360]["date"]
        vector = build_feature(date.fromisoformat(missing_day), pollution[:360], weather[missing_day])
        self.assertTrue(np.isnan(vector[-1]))
        self.assertTrue(all(np.isfinite(value) for value in forecast_system.model_predict(candidate, vector).values()))

    # 验证非有限训练结果不覆盖已有模型。
    def test_nonfinite_training_result_does_not_replace_existing_model(self):
        pollution, weather = self.training_inputs()

        # 在求解阶段注入非有限系数。
        def nonfinite_coefficients(design, targets, weights, alpha):
            return np.full((design.shape[1], 1), np.nan)

        with tempfile.TemporaryDirectory() as folder, patch.multiple(
            forecast_system, load_pollution=Mock(return_value=pollution),
            load_weather_history=Mock(return_value=weather), weighted_ridge=nonfinite_coefficients,
        ):
            model_path = Path(folder) / "model.json"
            model_path.write_bytes(b"existing model")
            with self.assertRaisesRegex(forecast_system.ForecastError, "非有限"):
                forecast_system.train_model(model_path=model_path)
            self.assertEqual(model_path.read_bytes(), b"existing model")

    # 验证缺测保持缺失，真实零值保留。
    def test_missing_weather_features_stay_missing_and_known_zeros_are_retained(self):
        day = date(2026, 7, 1)
        history = [{"pm25": 20, "o3": 80, "aqi": 40}] * 30
        weather = {"temp_min": 0, "temp_mean": 5, "temp_max": 10, "wind_direction": "北风",
                   "precip": 0, "wind_speed": 0, "rh": 0, "solar": 0}
        complete = dict(zip(FEATURES, build_feature(day, history, weather)))
        self.assertEqual(complete["temp_range"], 5)  # 冻结模型原有温差编码
        self.assertEqual([complete[key] for key in ("precip", "wind_speed", "rh", "solar_transmittance")], [0] * 4)
        self.assertEqual([complete["wind_sin"], complete["wind_cos"]], [0, 1])
        missing = dict(zip(FEATURES, build_feature(day, history, weather | {
            "wind_direction": "未知", "temp_min": None, "precip": None, "wind_speed": None, "solar": None,
        })))
        for key in ("wind_sin", "wind_cos", "temp_range", "precip", "wind_speed", "solar_transmittance"):
            self.assertTrue(np.isnan(missing[key]), key)
        self.assertEqual(forecast_system.wind_direction_degrees("NNE"), 22.5)
        legacy = dict(zip(FEATURES, build_feature(day, history, weather | {"wind_direction": "NNE"})))
        self.assertAlmostEqual(legacy["wind_sin"], np.sin(np.pi / 4))

    # 验证无效模型参数不会产生伪零预测。
    def test_invalid_model_numbers_do_not_turn_into_zero_predictions(self):
        model = {"means": [0], "scales": [1], "coefficients": [[10, 20, 30], [1, 1, 1]],
                 "recent_bias": {}}
        self.assertEqual(forecast_system.model_predict(model, [0]), {"pm25": 10, "o3": 20, "aqi": 30})
        for invalid in ({"means": [float("nan")]}, {"scales": [0]},
                        {"recent_bias": {"o3": float("inf")}}, {"features": ["unrecognized"]}):
            with self.subTest(invalid=invalid), self.assertRaisesRegex(forecast_system.ForecastError, "模型"):
                forecast_system.model_predict(model | invalid, [0])

    # 验证风场按时间配对，标量风速独立统计。
    def test_hourly_wind_pairs_by_time_and_keeps_scalar_speed_independent(self):
        day = date(2026, 7, 1)
        hourly = {
            "time": [f"{day}T{hour:02d}:00" for hour in range(24)],
            "temperature_2m": [30] * 24, "relative_humidity_2m": [70] * 24,
            "precipitation_probability": [0] * 24, "precipitation": [0] * 24,
            "wind_speed_10m": [10, 30, None] + [None] * 21, "wind_gusts_10m": [None] * 24,
            "wind_direction_10m": [None, 0, 180] + [None] * 21,
            "shortwave_radiation": [0] * 24,
        }
        response = Mock(status_code=200, **{"json.return_value": {"hourly": hourly}})
        weather = WeatherDay(day, "多云", 20, 22, 30, 10, "东")
        with tempfile.TemporaryDirectory() as folder, patch.object(
            forecast_system.requests, "get", return_value=response
        ):
            matched = forecast_system.apply_open_meteo_prediction_weather([weather], day, Path(folder), 1)
            self.assertEqual(weather.model_weather["wind_direction"], "北")
            self.assertEqual(weather.model_weather["wind_speed"], 20)
            self.assertEqual(weather.model_weather["solar"], 0)
            self.assertEqual(matched["days"][0]["paired_wind_hours"], 1)
            self.assertEqual(matched["days"][0]["wind_direction_resultant"], 1)
            hourly["wind_direction_10m"][1] = None
            hourly["shortwave_radiation"][0] = None
            hourly["precipitation"][0] = None
            unmatched = forecast_system.apply_open_meteo_prediction_weather([weather], day, Path(folder), 1)
            self.assertEqual(weather.model_weather["wind_direction"], "未知")
            self.assertEqual(weather.model_weather["wind_speed"], 20)
            self.assertIsNone(weather.model_weather["solar"])
            self.assertIsNone(weather.model_weather["precip"])
            self.assertIsNone(unmatched["days"][0]["wind_direction_resultant"])
            self.assertEqual(weather.wind_direction, "东")

    # 验证湿度标签划清时段且零值有效。
    def test_humidity_labels_are_boundaries_and_zero_is_a_valid_value(self):
        day_humidity, night_humidity = extract_humidity_from_weather_detail("白天 多云 夜间\n湿度 90%")
        self.assertIsNone(day_humidity)
        self.assertEqual(night_humidity, 90)
        self.assertEqual(extract_humidity_from_weather_detail("夜间 多云 白天 湿度 0 %"), (0, None))
        self.assertEqual(extract_humidity_from_weather_detail("湿度60% 湿度90%"), (None, None))
        merged = forecast_system.combine_humidity_records(
            [{"date": "2026-07-01", "humidity_day": day_humidity, "humidity_night": night_humidity}],
            [{"date": "2026-07-01", "humidity_day": 50, "humidity_night": 95}],
        )
        self.assertEqual(merged[0]["humidity_mean"], 70)


if __name__ == "__main__":
    unittest.main()
