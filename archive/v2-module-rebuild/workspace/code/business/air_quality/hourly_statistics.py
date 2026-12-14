"""当日临时小时状态计算，不调用模型、不训练、不读取或保存文件。

这些结果是预测输入的临时代理值，不是正式日均值。质量记录由旧入口
先保存，再调用最终汇总，保留输入不足时仍有诊断文件的原有行为。
"""
from __future__ import annotations

from datetime import date, datetime, time, timedelta
from statistics import fmean
from typing import Sequence


def validate_partial_options(
    *, cutoff_hour: int, minimum_valid_stations: int, minimum_valid_hours: int,
    allow_short_o3_window: bool, station_count: int, error_type: type[Exception],
) -> None:
    """在读取报表之前，按原顺序检查调用参数。"""
    minimum_cutoff_hour = 1 if allow_short_o3_window else 8
    if not minimum_cutoff_hour <= cutoff_hour <= 23:
        raise error_type(
            f"小时临近值截止时次必须在{minimum_cutoff_hour:02d}—23时之间。"
        )
    if not 1 <= minimum_valid_stations <= station_count:
        raise error_type("小时临近值的最少有效站点数设置无效。")
    if not 1 <= minimum_valid_hours <= cutoff_hour:
        raise error_type("小时临近值的最少有效小时数设置无效。")


def build_city_hourly_state(
    station_values: dict,
    rejected_flagged_values: list[dict[str, object]],
    *, observation_date: date, cutoff_hour: int, stations: Sequence[str],
    minimum_valid_stations: int, minimum_valid_hours: int,
) -> tuple[list[dict[str, object]], dict[str, object]]:
    """逐小时分别计算PM2.5和O3的城市均值与有效站点数，产生质控记录。"""
    expected = [
        datetime.combine(observation_date, time(hour=hour))
        for hour in range(1, cutoff_hour + 1)
    ]
    city_hourly: list[dict[str, object]] = []
    for observation_time in expected:
        row: dict[str, object] = {"time": observation_time.isoformat()}
        for pollutant in ("PM2.5", "O3"):
            values = [
                float(station_values[station][observation_time][pollutant])
                for station in stations
                if observation_time in station_values[station]
                and station_values[station][observation_time][pollutant] is not None
            ]
            row[pollutant] = fmean(values) if len(values) >= minimum_valid_stations else None
            row[f"{pollutant}_valid_stations"] = len(values)
        city_hourly.append(row)
    quality_control = {
        "numeric_policy": "PM2.5和O3只接受纯数值；带括号、字母、星号等标记值按无效剔除",
        "minimum_valid_stations_per_pollutant_hour": minimum_valid_stations,
        "minimum_valid_hours": minimum_valid_hours,
        "rejected_flagged_count": len(rejected_flagged_values),
        "rejected_flagged_values": rejected_flagged_values,
        "invalid_city_hours": [
            {
                "time": row["time"],
                "PM2.5_valid_stations": row["PM2.5_valid_stations"],
                "O3_valid_stations": row["O3_valid_stations"],
            }
            for row in city_hourly
            if row["PM2.5"] is None or row["O3"] is None
        ],
    }
    return city_hourly, quality_control


def summarize_partial_city_hours(
    city_hourly: list[dict[str, object]],
    quality_control: dict[str, object],
    *, observation_date: date, cutoff_hour: int, minimum_valid_stations: int,
    minimum_valid_hours: int, allow_short_o3_window: bool, error_type: type[Exception],
) -> dict[str, object]:
    """按原规则算PM2.5临时均值和最大连续O3窗口，缺条件时保留原报错。"""
    complete = [
        row for row in city_hourly
        if row["PM2.5"] is not None and row["O3"] is not None
    ]
    if not complete:
        raise error_type("当日小时报表没有形成PM2.5和O3共同有效的城市小时值。")
    latest_time = datetime.fromisoformat(str(complete[-1]["time"]))
    if latest_time.hour < cutoff_hour - 1:
        raise error_type(
            f"平台小时数据只更新到{latest_time.hour:02d}时，尚不足以进行{cutoff_hour:02d}时预测。"
        )
    usable = [
        row for row in city_hourly
        if datetime.fromisoformat(str(row["time"])) <= latest_time
    ]
    pm25_values = [float(row["PM2.5"]) for row in usable if row["PM2.5"] is not None]
    if len(pm25_values) < minimum_valid_hours:
        context = "上午临时状态" if allow_short_o3_window else "17时临近值"
        raise error_type(
            f"当日PM2.5有效城市小时值只有{len(pm25_values)}个，"
            f"少于{context}要求的{minimum_valid_hours}个。"
        )
    o3_by_time = {
        datetime.fromisoformat(str(row["time"])): float(row["O3"])
        for row in usable if row["O3"] is not None
    }
    o3_window_hours = 8
    if allow_short_o3_window:
        # 保留实际窗口长度，不把上午不足8小时的代理值当成完整8小时值。
        o3_window_hours = min(8, latest_time.hour)
    o3_windows: list[dict[str, object]] = []
    for end_time in sorted(o3_by_time):
        window_times = [
            end_time - timedelta(hours=offset)
            for offset in range(o3_window_hours - 1, -1, -1)
        ]
        if any(item not in o3_by_time for item in window_times):
            continue
        value = fmean(o3_by_time[item] for item in window_times)
        o3_windows.append({
            "start": window_times[0].isoformat(),
            "end": end_time.isoformat(),
            "hours": o3_window_hours,
            "value": value,
        })
    if not o3_windows:
        raise error_type(
            f"当日O3没有形成连续{o3_window_hours}小时城市均值，不能计算临时状态代理值。"
        )
    maximum_o3_window = max(o3_windows, key=lambda item: float(item["value"]))
    return {
        "observation_date": observation_date.isoformat(),
        "requested_cutoff_hour": cutoff_hour,
        "actual_latest_hour": latest_time.hour,
        "minimum_valid_stations": minimum_valid_stations,
        "pm25_partial_mean": round(fmean(pm25_values), 3),
        "pm25_valid_hours": len(pm25_values),
        "o3_partial_max_8h": round(float(maximum_o3_window["value"]), 3),
        "o3_proxy_window_hours": o3_window_hours,
        "o3_proxy_is_full_8h": o3_window_hours == 8,
        "o3_max_8h_window": maximum_o3_window,
        "city_hourly": usable,
        "quality_control": quality_control,
        "source": "站点监测数据查询／原始小时值／景德镇四个十五五国控站",
        "status": (
            "临时代理值，不是正式日均值，不写入历史训练数据"
            if o3_window_hours == 8 else
            f"上午临时代理值；O3使用连续{o3_window_hours}小时窗口，"
            "不是正式8小时值或日均值，不写入历史训练数据"
        ),
    }
