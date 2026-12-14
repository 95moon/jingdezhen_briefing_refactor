"""Rules for checking city daily PM2.5 against provincial station hours."""

from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path
from statistics import fmean, median
from typing import Callable, Iterable, Sequence


STATION_HOURLY_QC_MIN_VALID_HOURS = 20
STATION_HOURLY_QC_DAILY_TOLERANCE = 1.0
STATION_HOURLY_QC_SPIKE_MINIMUM = 150.0
STATION_HOURLY_QC_SPIKE_JUMP = 100.0
STATION_HOURLY_QC_SPIKE_RATIO = 4.0
STATION_HOURLY_QC_EXTREME_VALUE = 1000.0


def select_target_stations(
    national_stations: Sequence[dict[str, str]],
    *,
    target_stations: Sequence[str],
    error_type: type[Exception],
) -> tuple[list[str], list[str]]:
    by_name: dict[str, str] = {}
    for item in national_stations:
        name = str(item["name"]).strip()
        if name in target_stations:
            if name in by_name:
                raise error_type(f"全国国控清单中“{name}”重复。")
            by_name[name] = str(item["code"]).strip()
    missing = [name for name in target_stations if name not in by_name]
    if missing:
        raise error_type(f"全国国控清单缺少景德镇站点：{'、'.join(missing)}。")
    names = list(target_stations)
    return [by_name[name] for name in names], names


def select_all_national_stations(
    national_stations: Sequence[dict[str, str]],
    *,
    expected_station_count: int,
    error_type: type[Exception],
) -> tuple[list[str], list[str]]:
    """返回全省国控站清单，并阻止重复代码或重复站名进入小时质控。"""

    codes = [str(item["code"]).strip() for item in national_stations]
    names = [str(item["name"]).strip() for item in national_stations]
    if len(codes) != expected_station_count:
        raise error_type(
            f"国控站数量为{len(codes)}，应为{expected_station_count}，"
            "无法开展全省站点小时交叉质控。"
        )
    if len(set(codes)) != len(codes):
        raise error_type("全国国控站清单存在重复代码，已停止小时交叉质控。")
    if len(set(names)) != len(names):
        raise error_type("全国国控站清单存在重复站名，已停止小时交叉质控。")
    return codes, names


def _station_hourly_qc_spike(
    value: float,
    *,
    peer_values: Sequence[float],
    neighbor_values: Sequence[float],
    spike_minimum: float = 150.0,
    spike_jump: float = 100.0,
    spike_ratio: float = 4.0,
    extreme_value: float = 1000.0,
) -> tuple[bool, list[str], float | None, float | None]:
    """识别需复核的孤立数值尖峰，不把结果直接当作无效数据。"""

    peer_median = float(median(peer_values)) if len(peer_values) >= 2 else None
    neighbor_median = (
        float(median(neighbor_values)) if len(neighbor_values) >= 2 else None
    )

    def exceeds(reference: float | None) -> bool:
        return bool(
            reference is not None
            and value >= spike_minimum
            and value - reference >= spike_jump
            and value >= max(
                spike_minimum,
                reference * spike_ratio,
            )
        )

    spatial = exceeds(peer_median)
    temporal = exceeds(neighbor_median)
    reasons: list[str] = []
    if value >= extreme_value:
        reasons.append("超过极端量级阈值")
    if spatial:
        reasons.append("显著高于同城其他站")
    if temporal:
        reasons.append("显著高于本站相邻小时")
    # 普通尖峰同时要求空间和时间两方面均异常；超过1000的极端值单独报警。
    triggered = value >= extreme_value or (spatial and temporal)
    return triggered, reasons, peer_median, neighbor_median


def assess_city_daily_with_station_hours_from_matrix(
    daily: dict[str, dict[date, dict[str, float | None]]],
    matrix: Sequence[Sequence[object]],
    *,
    source_file: Path,
    target_date: date,
    expected_station_names: Sequence[str],
    city_names: Iterable[str],
    city_set: set[str],
    parse_hourly_time_value: Callable[[object], datetime | None],
    parse_hourly_number: Callable[[object], float | None],
    find_header_row: Callable[..., tuple[int, list[str]]],
    column_index: Callable[..., int],
    minimum_valid_hours: int = 20,
    daily_tolerance: float = 1.0,
    spike_minimum: float = 150.0,
    spike_jump: float = 100.0,
    spike_ratio: float = 4.0,
    extreme_value: float = 1000.0,
    error_type: type[Exception] = RuntimeError,
) -> dict[str, object]:
    """用全省国控站自然日01时至次日00时PM2.5交叉核对城市日值。

    平台小时时标表示前1小时的截止时刻；因此自然日使用当日01时
    至次日00时共24个时标。先计算各站有效小时均值，再取同城站均值。纯数字尖峰
    同时做空间和时间比对，但只列为复核项；程序绝不自动剔除或改写城市日值。
    """

    expected_names = list(expected_station_names)
    if len(set(expected_names)) != len(expected_names):
        raise error_type("小时质控的预期站点清单存在重复站名。")
    expected_set = set(expected_names)
    window_start = datetime.combine(target_date, time(hour=1))
    window_end = datetime.combine(target_date + timedelta(days=1), time(hour=0))
    expected_hours = [window_start + timedelta(hours=offset) for offset in range(24)]
    expected_hour_set = set(expected_hours)

    header_index, headers = find_header_row(
        matrix, ("城市", "站点", "时间", "PM2.5")
    )
    city_index = column_index(headers, ("城市",))
    station_index = column_index(headers, ("站点",))
    time_index = column_index(headers, ("时间",))
    pm25_index = column_index(headers, ("PM2.5",))

    station_values: dict[str, dict[datetime, float | None]] = {
        station: {} for station in expected_names
    }
    station_cities: dict[str, set[str]] = {
        station: set() for station in expected_names
    }
    rejected_flagged: list[dict[str, object]] = []
    structural_alerts: list[dict[str, object]] = []
    unexpected_stations: set[str] = set()

    for row in matrix[header_index + 1 :]:
        if max(city_index, station_index, time_index, pm25_index) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_hourly_time_value(row[time_index])
        if observation_time not in expected_hour_set:
            continue
        if station not in expected_set:
            if station:
                unexpected_stations.add(station)
            continue
        city = str(row[city_index]).strip()
        if city in city_set:
            station_cities[station].add(city)
        if observation_time in station_values[station]:
            structural_alerts.append(
                {
                    "city": city or "未识别",
                    "type": "duplicate_hour",
                    "message": f"{station} {observation_time:%Y-%m-%d %H}:00出现重复记录。",
                }
            )
            continue
        raw_value = row[pm25_index]
        value = parse_hourly_number(raw_value)
        station_values[station][observation_time] = value
        if value is None and str(raw_value or "").strip():
            rejected_flagged.append(
                {
                    "city": city,
                    "station": station,
                    "time": observation_time.isoformat(),
                    "raw_value": str(raw_value),
                    "reason": "平台带标值或非纯数值，不进入复算",
                }
            )

    if unexpected_stations:
        structural_alerts.append(
            {
                "city": "全省",
                "type": "unexpected_station",
                "message": "小时报表出现未选择站点：" + "、".join(sorted(unexpected_stations)),
            }
        )

    station_city: dict[str, str] = {}
    for station in expected_names:
        cities = station_cities[station]
        if len(cities) == 1:
            station_city[station] = next(iter(cities))
        elif not cities:
            structural_alerts.append(
                {
                    "city": "未识别",
                    "type": "missing_station",
                    "message": f"小时报表未找到国控站“{station}”。",
                }
            )
        else:
            structural_alerts.append(
                {
                    "city": "、".join(sorted(cities)),
                    "type": "station_city_conflict",
                    "message": f"国控站“{station}”在小时报表中对应多个城市。",
                }
            )

    city_stations: dict[str, list[str]] = defaultdict(list)
    for station, city in station_city.items():
        city_stations[city].append(station)

    suspicious_hours: list[dict[str, object]] = []
    suspicious_keys: set[tuple[str, datetime]] = set()
    for station, city in station_city.items():
        for observation_time, raw_value in station_values[station].items():
            if raw_value is None:
                continue
            peer_values = [
                float(peer_value)
                for peer in city_stations[city]
                if peer != station
                for peer_value in [station_values[peer].get(observation_time)]
                if peer_value is not None
            ]
            neighbor_values = [
                float(neighbor_value)
                for offset in (-2, -1, 1, 2)
                for neighbor_value in [
                    station_values[station].get(
                        observation_time + timedelta(hours=offset)
                    )
                ]
                if neighbor_value is not None
            ]
            triggered, reasons, peer_median, neighbor_median = _station_hourly_qc_spike(
                float(raw_value),
                peer_values=peer_values,
                neighbor_values=neighbor_values,
                spike_minimum=spike_minimum,
                spike_jump=spike_jump,
                spike_ratio=spike_ratio,
                extreme_value=extreme_value,
            )
            if not triggered:
                continue
            suspicious_keys.add((station, observation_time))
            suspicious_hours.append(
                {
                    "city": city,
                    "station": station,
                    "time": observation_time.isoformat(),
                    "value": float(raw_value),
                    "same_city_peer_median": peer_median,
                    "station_neighbor_median": neighbor_median,
                    "reasons": reasons,
                    "decision": "仅标记并提示复核，不影响出图，未自动剔除",
                }
            )

    station_summaries: list[dict[str, object]] = []
    raw_station_means: dict[str, float] = {}
    screened_station_means: dict[str, float] = {}
    for station in expected_names:
        city = station_city.get(station)
        rows = station_values[station]
        missing_hours = [item for item in expected_hours if item not in rows]
        raw_values = [float(value) for value in rows.values() if value is not None]
        screened_values = [
            float(value)
            for observation_time, value in rows.items()
            if value is not None and (station, observation_time) not in suspicious_keys
        ]
        if len(raw_values) >= minimum_valid_hours:
            raw_station_means[station] = fmean(raw_values)
        if len(screened_values) >= minimum_valid_hours:
            screened_station_means[station] = fmean(screened_values)
        if missing_hours:
            structural_alerts.append(
                {
                    "city": city or "未识别",
                    "type": "missing_hours",
                    "message": (
                        f"{station}缺少{len(missing_hours)}条小时记录，"
                        f"首个缺失为{missing_hours[0]:%H}:00。"
                    ),
                }
            )
        if len(raw_values) < minimum_valid_hours:
            structural_alerts.append(
                {
                    "city": city or "未识别",
                    "type": "insufficient_valid_hours",
                    "message": (
                        f"{station}只有{len(raw_values)}个有效PM2.5小时值，"
                        f"少于{minimum_valid_hours}个。"
                    ),
                }
            )
        station_summaries.append(
            {
                "city": city,
                "station": station,
                "row_count": len(rows),
                "valid_hour_count": len(raw_values),
                "screened_valid_hour_count": len(screened_values),
                "raw_station_mean": round(raw_station_means[station], 4)
                if station in raw_station_means
                else None,
                "screened_station_mean_for_diagnosis_only": round(
                    screened_station_means[station], 4
                )
                if station in screened_station_means
                else None,
            }
        )

    alerts = list(structural_alerts)
    city_checks: list[dict[str, object]] = []
    for city in city_names:
        stations = city_stations.get(city, [])
        raw_means = [raw_station_means[item] for item in stations if item in raw_station_means]
        screened_means = [
            screened_station_means[item]
            for item in stations
            if item in screened_station_means
        ]
        raw_city_mean = fmean(raw_means) if raw_means else None
        screened_city_mean = fmean(screened_means) if screened_means else None
        direct_value = daily.get(city, {}).get(target_date, {}).get("pm25")
        direct_number = float(direct_value) if direct_value is not None else None
        raw_difference = (
            raw_city_mean - direct_number
            if raw_city_mean is not None and direct_number is not None
            else None
        )
        city_suspicious = [item for item in suspicious_hours if item["city"] == city]
        city_structural = [item for item in structural_alerts if item["city"] == city]
        if direct_number is None:
            alerts.append(
                {
                    "city": city,
                    "type": "missing_direct_daily",
                    "message": f"平台城市日值缺少{city} {target_date} PM2.5。",
                }
            )
        elif raw_city_mean is None:
            alerts.append(
                {
                    "city": city,
                    "type": "cannot_recompute",
                    "message": f"{city}有效站点不足，无法从小时值复算城市日值。",
                }
            )
        elif abs(raw_difference) > daily_tolerance:
            alerts.append(
                {
                    "city": city,
                    "type": "daily_mismatch",
                    "message": (
                        f"{city}平台PM2.5日值{direct_number:g}，"
                        f"站点小时值复算{raw_city_mean:.2f}，"
                        f"差值{raw_difference:+.2f}超过容差。"
                    ),
                }
            )
        if city_suspicious:
            alerts.append(
                {
                    "city": city,
                    "type": "suspicious_numeric_hours",
                    "message": f"{city}发现{len(city_suspicious)}条孤立异常高小时数值。",
                }
            )
        has_city_alert = bool(
            city_structural
            or city_suspicious
            or direct_number is None
            or raw_city_mean is None
            or (
                raw_difference is not None
                and abs(raw_difference) > daily_tolerance
            )
        )
        city_checks.append(
            {
                "city": city,
                "station_count": len(stations),
                "valid_station_mean_count": len(raw_means),
                "direct_city_daily_pm25": direct_number,
                "recomputed_from_all_numeric_hours": round(raw_city_mean, 4)
                if raw_city_mean is not None
                else None,
                "difference_recomputed_minus_direct": round(raw_difference, 4)
                if raw_difference is not None
                else None,
                "diagnostic_mean_after_suspect_exclusion": round(screened_city_mean, 4)
                if screened_city_mean is not None
                else None,
                "suspicious_numeric_hour_count": len(city_suspicious),
                "credibility": "需复核" if has_city_alert else "可信",
            }
        )

    # 全省/未识别类结构问题也只记录为复核证据，不阻断出图。
    report = {
        "status": "review_required_but_output_allowed" if alerts else "passed",
        "blocks_output": False,
        "target_date": target_date.isoformat(),
        "source_file": str(source_file.resolve()),
        "policy": {
            "scope": "全省十五五国控站统计日01时至次日00时PM2.5",
            "window_start": window_start.isoformat(),
            "window_end": window_end.isoformat(),
            "hour_label_semantics": "整点时标为前1小时的截止时刻",
            "station_daily_method": "每站有效小时算术平均",
            "city_daily_method": "各有效站日均值的算术平均",
            "minimum_valid_hours_per_station": minimum_valid_hours,
            "daily_comparison_tolerance": daily_tolerance,
            "numeric_spike_method": "同城同小时空间中位数＋本站相邻小时中位数",
            "automatic_exclusion": False,
            "reviewed_value_priority": True,
        },
        "alert_count": len(alerts),
        "alerts": alerts,
        "suspicious_numeric_hour_count": len(suspicious_hours),
        "suspicious_numeric_hours": suspicious_hours,
        "rejected_flagged_count": len(rejected_flagged),
        "rejected_flagged_values": rejected_flagged,
        "city_checks": city_checks,
        "station_summaries": station_summaries,
    }
    return report
