"""把站点小时报表转成数据，不读写文件、不调用平台或预测模型。

完整31小时表用于热力图；当日未完整小时表为预测提供站点记录和
带标记值的质控证据。城市均值和滑动窗口由业务计算模块负责。
"""
from __future__ import annotations

import re
from datetime import date, datetime, time, timedelta
from typing import Callable, Sequence


def parse_full_hourly_table(
    matrix: Sequence[Sequence[object]],
    *,
    start_date: date,
    end_date: date,
    stations: Sequence[str],
    pollutant_order: Sequence[str],
    find_header: Callable,
    find_column: Callable,
    parse_time: Callable[[object], datetime | None],
    parse_value: Callable[[object], float | None],
    error_type: type[Exception],
) -> dict[str, object]:
    """保留统计日01时至次日07时、四站和六污染物的原有输出结构。"""
    header_index, headers = find_header(
        matrix, ("站点", "时间", "PM2.5", "PM10", "SO2", "NO2", "CO", "O3")
    )
    station_index = find_column(headers, ("站点",))
    time_index = find_column(headers, ("时间",))
    pollutant_indexes = {
        "PM2.5": find_column(headers, ("PM2.5",)),
        "PM10": find_column(headers, ("PM10",)),
        "SO2": find_column(headers, ("SO2",)),
        "NO2": find_column(headers, ("NO2",)),
        "CO": find_column(headers, ("CO",)),
        "O3": find_column(headers, ("O3",)),
    }
    expected = [
        datetime.combine(start_date, time(hour=1)) + timedelta(hours=index)
        for index in range(31)
    ]
    if expected[-1] != datetime.combine(end_date, time(hour=7)):
        raise error_type("小时窗口必须为统计日01时至次日07时。")
    values = {
        pollutant: {station: {} for station in stations}
        for pollutant in pollutant_order
    }
    for row in matrix[header_index + 1 :]:
        if max(station_index, time_index, *pollutant_indexes.values()) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_time(row[time_index])
        if station not in stations or observation_time not in expected:
            continue
        for pollutant, column in pollutant_indexes.items():
            if observation_time in values[pollutant][station]:
                raise error_type(f"{station}/{pollutant}/{observation_time} 出现重复小时值。")
            # 由旧入口传入严格数字函数，带标记值保留空白。
            values[pollutant][station][observation_time] = parse_value(row[column])
    pollutants: dict[str, list[dict[str, object]]] = {}
    for pollutant in pollutant_order:
        records = []
        for station in stations:
            missing = [item for item in expected if item not in values[pollutant][station]]
            if missing:
                raise error_type(
                    f"{station}/{pollutant} 缺少 {len(missing)} 个小时，"
                    f"首个缺失为 {missing[0]:%Y-%m-%d %H}:00。"
                )
            records.append({
                "station": station,
                "values": [values[pollutant][station][item] for item in expected],
            })
        pollutants[pollutant] = records
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "stations": list(stations),
        "hours": [{"time": item.isoformat(), "label": f"{item:%H}时"} for item in expected],
        "pollutants": pollutants,
        "source": "站点监测数据查询／小时值／景德镇四个十五五国控站",
    }


def parse_partial_station_table(
    matrix: Sequence[Sequence[object]],
    *,
    observation_date: date,
    cutoff_hour: int,
    stations: Sequence[str],
    find_header: Callable,
    find_column: Callable,
    parse_time: Callable[[object], datetime | None],
    parse_value: Callable[[object], float | None],
    error_type: type[Exception],
) -> tuple[dict, list[dict[str, object]]]:
    """读取指定日截至目标小时的站点值，另外返回拒用数值的证据。"""
    header_index, headers = find_header(matrix, ("站点", "时间", "PM2.5", "O3"))
    station_index = find_column(headers, ("站点",))
    time_index = find_column(headers, ("时间",))
    pollutant_indexes = {
        "PM2.5": find_column(headers, ("PM2.5",)),
        "O3": find_column(headers, ("O3",)),
    }
    expected_set = {
        datetime.combine(observation_date, time(hour=hour))
        for hour in range(1, cutoff_hour + 1)
    }
    station_values = {station: {} for station in stations}
    rejected_flagged_values: list[dict[str, object]] = []
    for row in matrix[header_index + 1 :]:
        if max(station_index, time_index, *pollutant_indexes.values()) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_time(row[time_index])
        if station not in station_values or observation_time not in expected_set:
            continue
        if observation_time in station_values[station]:
            raise error_type(f"{station}/{observation_time} 出现重复小时记录。")
        parsed_values: dict[str, float | None] = {}
        for pollutant, column in pollutant_indexes.items():
            raw_value = row[column]
            parsed = parse_value(raw_value)
            parsed_values[pollutant] = parsed
            raw_text = str(raw_value or "").strip()
            if parsed is None and raw_text and re.search(r"\d", raw_text):
                rejected_flagged_values.append({
                    "date": observation_time.date().isoformat(),
                    "hour": observation_time.hour,
                    "time": observation_time.isoformat(),
                    "station": station,
                    "pollutant": pollutant,
                    "raw_value": raw_text,
                    "reason": "带字符或标记，预测输入仅接受纯数值",
                })
        station_values[station][observation_time] = parsed_values
    return station_values, rejected_flagged_values
