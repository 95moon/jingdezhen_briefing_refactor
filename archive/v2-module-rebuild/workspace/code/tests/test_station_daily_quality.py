import unittest
from datetime import date, timedelta
from pathlib import Path

from data_sources.air_pollutants.report_parsing import column_index, find_header_row
from data_sources.air_pollutants.value_parsing import parse_hourly_time
from business.air_quality.station_daily_quality import (
    STATION_HOURLY_QC_DAILY_TOLERANCE,
    STATION_HOURLY_QC_EXTREME_VALUE,
    STATION_HOURLY_QC_MIN_VALID_HOURS,
    STATION_HOURLY_QC_SPIKE_JUMP,
    STATION_HOURLY_QC_SPIKE_MINIMUM,
    STATION_HOURLY_QC_SPIKE_RATIO,
    _station_hourly_qc_spike,
    assess_city_daily_with_station_hours_from_matrix,
    select_all_national_stations,
    select_target_stations,
)


class DailyChartTestError(RuntimeError):
    pass


def _assess(daily, matrix, target, stations, cities):
    return assess_city_daily_with_station_hours_from_matrix(
        daily,
        matrix,
        source_file=Path(__file__),
        target_date=target,
        expected_station_names=stations,
        city_names=cities,
        city_set=set(cities),
        parse_hourly_time_value=parse_hourly_time,
        parse_hourly_number=lambda value: (
            float(value)
            if isinstance(value, (int, float)) and not isinstance(value, bool)
            else None
        ),
        find_header_row=lambda matrix, required: find_header_row(
            matrix, required, error_type=DailyChartTestError
        ),
        column_index=lambda headers, keys: column_index(
            headers, keys, error_type=DailyChartTestError
        ),
        minimum_valid_hours=STATION_HOURLY_QC_MIN_VALID_HOURS,
        daily_tolerance=STATION_HOURLY_QC_DAILY_TOLERANCE,
        spike_minimum=STATION_HOURLY_QC_SPIKE_MINIMUM,
        spike_jump=STATION_HOURLY_QC_SPIKE_JUMP,
        spike_ratio=STATION_HOURLY_QC_SPIKE_RATIO,
        extreme_value=STATION_HOURLY_QC_EXTREME_VALUE,
        error_type=DailyChartTestError,
    )


class StationDailyQualityTests(unittest.TestCase):
    def test_spike_is_review_evidence_and_does_not_change_direct_daily_value(self) -> None:
        target = date(2026, 8, 26)
        stations = ["赣县区卫计委", "地委", "气象台", "市图书馆", "华坚鞋城"]
        ordinary = {
            "赣县区卫计委": 6,
            "地委": 7,
            "气象台": 8,
            "市图书馆": 5,
            "华坚鞋城": 10,
        }
        matrix = [["说明"], ["城市", "区域", "站点", "时间", "PM2.5"]]
        for hour in [*range(1, 24), 0]:
            observation_date = target if hour else target + timedelta(days=1)
            for station in stations:
                value = ordinary[station]
                if station == "市图书馆" and hour == 19:
                    value = 1680
                if station == "市图书馆" and hour == 20:
                    value = 348
                matrix.append(
                    ["赣州市", "测试区", station, f"{observation_date} {hour:02d}:00", value]
                )
        daily = {
            "赣州市": {target: {"pm25": 25.0, "o3": 68.0, "aqi": 36.0}}
        }

        report = _assess(daily, matrix, target, stations, ["赣州市"])

        ganzhou = report["city_checks"][0]
        self.assertEqual(report["suspicious_numeric_hour_count"], 2)
        self.assertEqual(
            [item["value"] for item in report["suspicious_numeric_hours"]],
            [1680.0, 348.0],
        )
        self.assertAlmostEqual(ganzhou["recomputed_from_all_numeric_hours"], 24.0167, places=4)
        self.assertAlmostEqual(ganzhou["diagnostic_mean_after_suspect_exclusion"], 7.2, places=4)
        self.assertEqual(report["status"], "review_required_but_output_allowed")
        self.assertFalse(report["blocks_output"])
        self.assertEqual(daily["赣州市"][target]["pm25"], 25.0)

    def test_consistent_station_values_pass_the_cross_check(self) -> None:
        target = date(2026, 8, 25)
        stations = [f"测试站{index}" for index in range(3)]
        matrix = [["说明"], ["城市", "站点", "时间", "PM2.5"]]
        daily = {"赣州市": {target: {"pm25": 12.0, "o3": 70.0, "aqi": 40.0}}}
        for hour in [*range(1, 24), 0]:
            observation_date = target if hour else target + timedelta(days=1)
            for station in stations:
                matrix.append(["赣州市", station, f"{observation_date} {hour:02d}:00", 12.0])

        report = _assess(daily, matrix, target, stations, ["赣州市"])

        self.assertEqual(report["status"], "passed")
        self.assertEqual(report["alert_count"], 0)
        self.assertEqual(report["policy"]["window_start"], "2026-08-25T01:00:00")
        self.assertEqual(report["policy"]["window_end"], "2026-08-26T00:00:00")

    def test_target_station_order_is_fixed(self) -> None:
        stations = [
            {"code": "1155A", "name": "兽医站"},
            {"code": "1336A", "name": "青少年活动中心"},
            {"code": "1157A", "name": "老干部活动中心"},
            {"code": "1158A", "name": "部陶研所"},
        ]
        codes, names = select_target_stations(
            stations,
            target_stations=("部陶研所", "老干部活动中心", "青少年活动中心", "兽医站"),
            error_type=DailyChartTestError,
        )
        self.assertEqual(names, ["部陶研所", "老干部活动中心", "青少年活动中心", "兽医站"])
        self.assertEqual(codes, ["1158A", "1157A", "1336A", "1155A"])

    def test_station_list_rejects_duplicate_name(self) -> None:
        stations = [
            {"code": f"{1000 + index:04d}A", "name": f"站点{index}"}
            for index in range(49)
        ]
        stations[-1]["name"] = stations[0]["name"]
        with self.assertRaisesRegex(DailyChartTestError, "重复站名"):
            select_all_national_stations(
                stations,
                expected_station_count=49,
                error_type=DailyChartTestError,
            )

    def test_spike_requires_space_and_time_evidence_unless_extreme(self) -> None:
        normal_spike = _station_hourly_qc_spike(
            200.0,
            peer_values=[20.0, 22.0],
            neighbor_values=[110.0, 120.0],
        )
        extreme = _station_hourly_qc_spike(1001.0, peer_values=[], neighbor_values=[])
        self.assertFalse(normal_spike[0])
        self.assertTrue(extreme[0])


if __name__ == "__main__":
    unittest.main()
