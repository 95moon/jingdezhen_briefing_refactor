# 导读：每日五图复用的官方导出校验器，负责核验全省小时质控表与剔沙累计参考表的内容完整性。
"""Content validators for official exports reused by the daily chart flow.

Validates province hourly QC exports and cumulative dust reference exports.
"""

from __future__ import annotations

import re
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Callable, Sequence

import xlrd

from official_report_cache import is_official_xls


class DailyOfficialValidationError(ValueError):
    """Raised when an official-looking XLS does not match the requested scope."""


# ── 表头、列位置、小时格式等共用解析 ──
# 消除下标和全角符号写法差异，用于表头匹配。
def _normalize(value: object) -> str:
    return (
        str(value or "")
        .strip()
        .replace("₂", "2")
        .replace("₃", "3")
        .replace("₅", "5")
        .replace("（", "(")
        .replace("）", ")")
        .replace(" ", "")
        .replace("\n", "")
        .replace("\r", "")
        .upper()
    )


def _read_xls_matrix(path: Path) -> list[list[object]]:
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_index(0)
        return [sheet.row_values(index) for index in range(sheet.nrows)]
    finally:
        workbook.release_resources()


def _find_header(
    matrix: Sequence[Sequence[object]], required: Sequence[str]
) -> tuple[int, list[str]]:
    for index, row in enumerate(matrix[:20]):
        normalized = [_normalize(value) for value in row]
        if all(any(key in value for value in normalized) for key in required):
            return index, normalized
    raise DailyOfficialValidationError(
        "官方Excel缺少必要字段：" + "、".join(required)
    )


def _find_column_index(headers: Sequence[str], key: str) -> int:
    for index, header in enumerate(headers):
        if key == header or key in header:
            return index
    raise DailyOfficialValidationError(f"官方Excel找不到字段：{key}")


def _parse_hour(value: object) -> datetime | None:
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    if len(parts) < 4:
        return None
    try:
        return datetime(parts[0], parts[1], parts[2], parts[3])
    except ValueError:
        return None


# ── 分别核验全省小时质控表和扣沙参照表 ──
def validate_province_hourly_qc_export(
    path: Path,
    *,
    target_date: date,
    expected_station_names: Sequence[str],
) -> dict[str, object]:
    """Require every station for the natural-day 01:00--next-day 00:00 window."""
    if not is_official_xls(path):
        raise DailyOfficialValidationError(f"不是平台官方导出的BIFF8 Excel：{path}")
    expected_names = [str(item).strip() for item in expected_station_names]
    if not expected_names or len(set(expected_names)) != len(expected_names):
        raise DailyOfficialValidationError("全省小时质控预期站点清单为空或存在重复。")
    expected_set = set(expected_names)
    window_start = datetime.combine(target_date, time(hour=1))
    window_end = datetime.combine(target_date + timedelta(days=1), time(hour=0))
    expected_hours = {window_start + timedelta(hours=offset) for offset in range(24)}

    hourly_export_cells = _read_xls_matrix(path)
    header_index, headers = _find_header(hourly_export_cells, ("站点", "时间", "PM2.5"))
    station_index = _find_column_index(headers, "站点")
    time_index = _find_column_index(headers, "时间")
    pm25_index = _find_column_index(headers, "PM2.5")
    observed_stations: set[str] = set()
    observed_keys: set[tuple[str, datetime]] = set()
    unexpected_times: set[datetime] = set()
    for row in hourly_export_cells[header_index + 1 :]:
        if max(station_index, time_index, pm25_index) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = _parse_hour(row[time_index])
        if not station or observation_time is None:
            continue
        observed_stations.add(station)
        if station not in expected_set:
            continue
        if observation_time not in expected_hours:
            unexpected_times.add(observation_time)
            continue
        key = (station, observation_time)
        if key in observed_keys:
            raise DailyOfficialValidationError(
                f"全省小时质控文件存在重复记录：{station}/{observation_time.isoformat()}"
            )
        observed_keys.add(key)

    if observed_stations != expected_set:
        missing_station_names = sorted(expected_set - observed_stations)
        unexpected = sorted(observed_stations - expected_set)
        detail = []
        if missing_station_names:
            detail.append("缺少站点" + "、".join(missing_station_names[:5]))
        if unexpected:
            detail.append("包含非查询站点" + "、".join(unexpected[:5]))
        raise DailyOfficialValidationError("全省小时质控站点范围不符：" + "；".join(detail))

    if unexpected_times:
        first = min(unexpected_times)
        raise DailyOfficialValidationError(
            "全省小时质控时标范围不符："
            f"期望{window_start:%Y-%m-%d %H}:00至{window_end:%Y-%m-%d %H}:00，"
            f"发现范围外时标{first:%Y-%m-%d %H}:00。"
        )

    expected_count = len(expected_names) * 24
    if len(observed_keys) != expected_count:
        missing_count = expected_count - len(observed_keys)
        raise DailyOfficialValidationError(
            f"全省小时质控文件不完整：缺少{missing_count}条站点小时记录。"
        )
    return {
        "target_date": target_date.isoformat(),
        "window_start": window_start.isoformat(),
        "window_end": window_end.isoformat(),
        "hour_label_semantics": "整点时标为前1小时的截止时刻",
        "station_count": len(expected_names),
        "hour_count": 24,
        "record_count": len(observed_keys),
        "complete": True,
    }


def validate_dust_reference_export(
    path: Path,
    *,
    start_date: date,
    end_date: date,
    structure_parser: Callable[[Path], Sequence[object]],
) -> dict[str, object]:
    """Validate the exact period and business structure of a cumulative report."""
    if not is_official_xls(path):
        raise DailyOfficialValidationError(f"不是平台官方导出的BIFF8 Excel：{path}")
    dust_reference_cells = _read_xls_matrix(path)
    if not dust_reference_cells or not dust_reference_cells[0]:
        raise DailyOfficialValidationError("剔沙审核累计报表为空。")
    title = " ".join(str(value or "") for value in dust_reference_cells[0])
    dates = re.findall(r"\d{4}-\d{2}-\d{2}", title)
    expected = [start_date.isoformat(), end_date.isoformat()]
    if dates[:2] != expected:
        raise DailyOfficialValidationError(
            "剔沙审核累计报表统计区间不符："
            f"期望{expected[0]}至{expected[1]}，标题为{dates[:2] or '未识别'}。"
        )
    parsed_rows = list(structure_parser(path))
    if not parsed_rows:
        raise DailyOfficialValidationError("剔沙审核累计报表没有可用城市结果。")
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "row_count": len(parsed_rows),
        "complete": True,
    }
