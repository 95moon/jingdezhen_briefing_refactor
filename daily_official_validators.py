"""Content validators for official exports reused by the daily chart flow.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块负责"校验平台导出的官方报表内容是否符合预期"，供每日五图流程复用。
它不下载、不解析数据本身，只做"这份文件对不对"的检查，防止用错文件/错区间。

它被 generate_daily_charts.py 通过 acquire_official_report 的 validator 参数调用。

【两个主要校验函数】
  validate_province_hourly_qc_export  校验"全省小时质控"文件：站点齐全、时标齐全、无重复
  validate_dust_reference_export      校验"剔沙审核累计报表"：统计区间匹配、有可用城市结果
============================================================================
"""

from __future__ import annotations

import re
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Callable, Sequence

import xlrd

from official_report_cache import is_official_xls   # 来自 official_report_cache 模块：判断是否官方 BIFF8 Excel


# [BEGINNER-GUIDE] 类 DailyOfficialValidationError
# 作用：官方导出文件校验失败的专用异常，继承 ValueError。当文件不是官方格式、
#       站点/时标/区间不符合预期时抛出，让调用方能统一捕获并转成用户可见提示。
class DailyOfficialValidationError(ValueError):
    """Raised when an official-looking XLS does not match the requested scope."""


# [BEGINNER-GUIDE] 函数 _normalize()
# 作用：把文本规整成统一格式（下标/全角符号→半角、去空格换行、转大写），
#       供表头匹配时消除写法差异（如 "PM2.5" 和 "PM₂．５" 视为同一字段）。
# 返回结果：规整后的字符串。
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


# [BEGINNER-GUIDE] 函数 _read_xls_matrix()
# 作用：把 .xls 文件读成二维列表（外层行、内层单元格值），供后续定位表头/字段。
# 返回结果：list[list[object]]。
# 外部行为：读取 .xls 文件。
def _read_xls_matrix(path: Path) -> list[list[object]]:
    workbook = xlrd.open_workbook(path, on_demand=True)   # 按需打开，省内存
    try:
        sheet = workbook.sheet_by_index(0)                 # 取第一个工作表
        return [sheet.row_values(index) for index in range(sheet.nrows)]
    finally:
        workbook.release_resources()                       # 无论成败释放文件句柄


# [BEGINNER-GUIDE] 函数 _find_header()
# 作用：在前 20 行内定位"表头行"——同时包含所有必需字段名的那一行。
# 返回结果：元组 (表头行号, 规整后的表头列表)；找不到抛 DailyOfficialValidationError。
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


# [BEGINNER-GUIDE] 函数 _column()
# 作用：在表头里定位指定字段名的列号（支持"等于"或"包含"匹配）。
# 返回结果：列号（int）；找不到抛 DailyOfficialValidationError。
def _column(headers: Sequence[str], key: str) -> int:
    for index, header in enumerate(headers):
        if key == header or key in header:
            return index
    raise DailyOfficialValidationError(f"官方Excel找不到字段：{key}")


# [BEGINNER-GUIDE] 函数 _parse_hour()
# 作用：把小时报表的"时间"文本解析成 datetime（取前四个数字作为年月日时）。
# 返回结果：datetime；解析失败返回 None。
def _parse_hour(value: object) -> datetime | None:
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    if len(parts) < 4:
        return None
    try:
        return datetime(parts[0], parts[1], parts[2], parts[3])
    except ValueError:
        return None


# [BEGINNER-GUIDE] 函数 validate_province_hourly_qc_export()
# 作用：校验"全省小时质控"导出文件——要求覆盖所有预期站点、且每个站点都有
#       统计日01时至次日00时共24小时记录，无重复、无范围外时标。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段5，校验全省小时质控文件）。
# 输入：path 文件路径；target_date 统计日；expected_station_names 预期站点清单。
# 返回结果：校验结果 dict（含站点数/小时数/记录数/complete=True）；不符则抛 DailyOfficialValidationError。
def validate_province_hourly_qc_export(
    path: Path,                            # 待校验的小时质控文件路径。
    *,
    target_date: date,                     # 统计日，决定期望的 01:00~次日00:00 窗口。
    expected_station_names: Sequence[str], # 预期应覆盖的站点名清单。
) -> dict[str, object]:
    """Require every station for the natural-day 01:00--next-day 00:00 window."""
    # 步骤1：确认是官方 BIFF8 Excel，否则直接抛错。
    if not is_official_xls(path):
        raise DailyOfficialValidationError(f"不是平台官方导出的BIFF8 Excel：{path}")
    # 步骤2：整理预期站点名，校验非空且无重复。
    expected_names = [str(item).strip() for item in expected_station_names]
    if not expected_names or len(set(expected_names)) != len(expected_names):
        raise DailyOfficialValidationError("全省小时质控预期站点清单为空或存在重复。")
    expected_set = set(expected_names)
    # 步骤3：构造期望的 24 个小时时标（统计日01时 ~ 次日00时）。
    window_start = datetime.combine(target_date, time(hour=1))
    window_end = datetime.combine(target_date + timedelta(days=1), time(hour=0))
    expected_hours = {window_start + timedelta(hours=offset) for offset in range(24)}

    # 步骤4：读文件、定位 站点/时间/PM2.5 列。
    matrix = _read_xls_matrix(path)
    header_index, headers = _find_header(matrix, ("站点", "时间", "PM2.5"))
    station_index = _column(headers, "站点")
    time_index = _column(headers, "时间")
    pm25_index = _column(headers, "PM2.5")
    observed_stations: set[str] = set()
    observed_keys: set[tuple[str, datetime]] = set()
    unexpected_times: set[datetime] = set()
    # 步骤5：逐行读取，收集实际出现的站点、时刻，检测重复和范围外时标。
    for row in matrix[header_index + 1 :]:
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

    # 步骤6：校验站点范围一致（不多不少）。
    if observed_stations != expected_set:
        missing = sorted(expected_set - observed_stations)
        unexpected = sorted(observed_stations - expected_set)
        detail = []
        if missing:
            detail.append("缺少站点" + "、".join(missing[:5]))
        if unexpected:
            detail.append("包含非查询站点" + "、".join(unexpected[:5]))
        raise DailyOfficialValidationError("全省小时质控站点范围不符：" + "；".join(detail))

    # 步骤7：校验没有范围外的时标。
    if unexpected_times:
        first = min(unexpected_times)
        raise DailyOfficialValidationError(
            "全省小时质控时标范围不符："
            f"期望{window_start:%Y-%m-%d %H}:00至{window_end:%Y-%m-%d %H}:00，"
            f"发现范围外时标{first:%Y-%m-%d %H}:00。"
        )

    # 步骤8：校验记录总数 = 站点数 × 24 小时（无缺漏）。
    expected_count = len(expected_names) * 24
    if len(observed_keys) != expected_count:
        missing_count = expected_count - len(observed_keys)
        raise DailyOfficialValidationError(
            f"全省小时质控文件不完整：缺少{missing_count}条站点小时记录。"
        )
    # 步骤9：全部通过，返回校验结果摘要。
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


# [BEGINNER-GUIDE] 函数 validate_dust_reference_export()
# 作用：校验"剔沙审核累计报表"——统计区间标题匹配、且能解析出至少一条城市结果。
# 谁调用：generate_daily_charts.py 的 build_live_payload（阶段1/2，校验剔沙报表）。
# 输入：path 文件路径；start_date/end_date 期望区间；structure_parser 解析函数（用于验证结构）。
# 返回结果：校验结果 dict（区间/行数/complete=True）；不符则抛 DailyOfficialValidationError。
def validate_dust_reference_export(
    path: Path,                                          # 待校验的剔沙报表文件路径。
    *,
    start_date: date,                                    # 期望的统计起始日。
    end_date: date,                                      # 期望的统计截止日。
    structure_parser: Callable[[Path], Sequence[object]], # 结构解析器（验证报表能否解析出城市结果）。
) -> dict[str, object]:
    """Validate the exact period and business structure of a cumulative report."""
    # 步骤1：确认是官方 BIFF8 Excel。
    if not is_official_xls(path):
        raise DailyOfficialValidationError(f"不是平台官方导出的BIFF8 Excel：{path}")
    # 步骤2：读文件，空表直接抛错。
    matrix = _read_xls_matrix(path)
    if not matrix or not matrix[0]:
        raise DailyOfficialValidationError("剔沙审核累计报表为空。")
    # 步骤3：从首行标题里提取日期区间，校验与期望一致。
    title = " ".join(str(value or "") for value in matrix[0])
    dates = re.findall(r"\d{4}-\d{2}-\d{2}", title)
    expected = [start_date.isoformat(), end_date.isoformat()]
    if dates[:2] != expected:
        raise DailyOfficialValidationError(
            "剔沙审核累计报表统计区间不符："
            f"期望{expected[0]}至{expected[1]}，标题为{dates[:2] or '未识别'}。"
        )
    # 步骤4：用解析器验证结构——解析不出城市结果则抛错。
    parsed_rows = list(structure_parser(path))
    if not parsed_rows:
        raise DailyOfficialValidationError("剔沙审核累计报表没有可用城市结果。")
    # 步骤5：返回校验结果摘要。
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "row_count": len(parsed_rows),
        "complete": True,
    }
