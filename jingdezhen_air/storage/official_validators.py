# 导读：每日五图复用的官方导出校验器，负责核验全省小时质控表与剔沙累计参考表的内容完整性。
"""校验每日五图复用的两类官方导出表：全省小时质控表按站点与 24 小时窗口核对，剔沙审核累计表按标题日期与解析结果核对。

小时质控表要核对所需小时，剔沙累计表要核对统计期间。文件能打开只说明格式可读，仍需检查报表内容。
"""

from __future__ import annotations

# 标准库
import re
from datetime import date, datetime, time, timedelta
from pathlib import Path

from functools import partial
# common/excel_io.py 定位报表表头并读取单元格。
from jingdezhen_air.common.excel_io import find_excel_column_index, find_excel_header_row, parse_hourly_time, read_xls_matrix
from typing import Callable, Sequence

# storage/official_cache.py 查找可复用的官方报表。
from jingdezhen_air.storage.official_cache import is_official_xls


class DailyOfficialValidationError(ValueError):
    """官方导出表校验未通过时抛出：不是 BIFF8 .xls、站点范围不符、时标越界、存在重复记录或记录不完整。"""


# 把通用的表头/列查找异常绑定为本模块专用异常，报表格式或内容与查询条件不符时直接抛出
find_official_header = partial(find_excel_header_row, error_type=DailyOfficialValidationError)
find_official_column = partial(find_excel_column_index, error_type=DailyOfficialValidationError)


# ── 分别核验全省小时质控表和扣沙参照表 ──
def validate_province_hourly_qc_export(
    path: Path, *, target_date: date,
    expected_station_names: Sequence[str]) -> dict[str, object]:
    """检查全省小时质控表的官方格式、表头字段、站点集合与 24 小时时标覆盖，全部通过才返回完成摘要。

    参数说明：
    - path：下载或缓存到本地的全省小时质控 .xls 导出文件。
    - target_date：统计日（窗口为当天 01:00 至次日 00:00，共 24 个整点，每个站点每小时 1 条）。
    - expected_station_names：本次查询期望的全省站点名清单，不允许为空或重复。

    返回示例：
        {"target_date": "2026-08-27", "window_start": "2026-08-27T01:00:00",
         "window_end": "2026-08-28T00:00:00", "hour_label_semantics": "整点时标为前1小时的截止时刻",
         "station_count": 4, "hour_count": 24, "record_count": 96, "complete": True}
    """

    # ── 1/4 校验官方 BIFF8 格式与预期站点清单，并生成 24 个应有整点时标 ──
    if not is_official_xls(path):
        raise DailyOfficialValidationError(f"不是平台官方导出的BIFF8 Excel：{path}")
    expected_names = [str(item).strip() for item in expected_station_names]
    # 空清单或重复站名无法用于范围核对，直接拒绝，避免把空表当完整
    if not expected_names or len(set(expected_names)) != len(expected_names):
        raise DailyOfficialValidationError("全省小时质控预期站点清单为空或存在重复。")
    expected_set = set(expected_names)
    window_start = datetime.combine(target_date, time(hour=1))  # 统计日 01:00
    window_end = datetime.combine(target_date + timedelta(days=1), time(hour=0))  # 次日 00:00 截止时标
    expected_hours = {window_start + timedelta(hours=offset) for offset in range(24)}  # 共 24 个整点

    # ── 2/4 读出整张工作表，定位“站点/时间/PM2.5”三列下标；缺列会按专用异常报错 ──
    hourly_export_cells = read_xls_matrix(path)
    header_index, headers = find_official_header(hourly_export_cells, ("站点", "时间", "PM2.5"))
    station_index = find_official_column(headers, ("站点",))
    time_index = find_official_column(headers, ("时间",))
    pm25_index = find_official_column(headers, ("PM2.5",))

    # ── 3/4 逐行扫描表头以下的数据区，记录出现的站点/时标并拒绝同站同时刻重复行 ──
    observed_stations: set[str] = set()
    observed_keys: set[tuple[str, datetime]] = set()
    unexpected_times: set[datetime] = set()  # 目标站落在窗口外的时标，用于报出最早一个越界时间
    for row in hourly_export_cells[header_index + 1 :]:
        # Excel 末尾行可能缺少尾部空单元格，列下标不够的行直接跳过
        if max(station_index, time_index, pm25_index) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_hourly_time(row[time_index])
        # 空行、合计行或时间无法解析的行不参与统计
        if not station or observation_time is None:
            continue
        observed_stations.add(station)
        if station not in expected_set:
            continue
        if observation_time not in expected_hours:
            unexpected_times.add(observation_time)
            continue
        key = (station, observation_time)
        # 同一站同一小时只能计一次，否则条数看似足够也可能缺少其他时段。
        if key in observed_keys:
            raise DailyOfficialValidationError(f"全省小时质控文件存在重复记录：{station}/{observation_time.isoformat()}")
        observed_keys.add(key)

    # ── 4/4 依次核对站点集合、时标范围和站点×小时记录总条数，全部通过才返回结果 ──
    # 先核对站点集合，再检查观测时间和完整的站点小时组合。
    if observed_stations != expected_set:
        missing_station_names = sorted(expected_set - observed_stations)
        unexpected = sorted(observed_stations - expected_set)
        detail = []
        if missing_station_names:
            detail.append("缺少站点" + "、".join(missing_station_names[:5]))  # 最多列出前 5 个缺站
        if unexpected:
            detail.append("包含非查询站点" + "、".join(unexpected[:5]))
        raise DailyOfficialValidationError("全省小时质控站点范围不符：" + "；".join(detail))
    if unexpected_times:
        first = min(unexpected_times)  # 报最早的越界时标，便于定位是否查询日期错位
        raise DailyOfficialValidationError(
            "全省小时质控时标范围不符："
            f"期望{window_start:%Y-%m-%d %H}:00至{window_end:%Y-%m-%d %H}:00，"
            f"发现范围外时标{first:%Y-%m-%d %H}:00。"
        )
    expected_count = len(expected_names) * 24  # 每个期望站点应有 24 个整点记录
    if len(observed_keys) != expected_count:
        missing_count = expected_count - len(observed_keys)
        raise DailyOfficialValidationError(f"全省小时质控文件不完整：缺少{missing_count}条站点小时记录。")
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
    path: Path, *, start_date: date,
    end_date: date, structure_parser: Callable[[Path], Sequence[object]]) -> dict[str, object]:
    """检查剔沙审核累计表的官方格式、标题日期区间以及按调用方解析器得到的结果非空。

    参数说明：
    - path：剔沙审核累计报表 .xls 导出文件（上年同期或上年同月）。
    - start_date / end_date：本次查询要求的起止日期，须与报表首行标题中的前两个日期一致。
    - structure_parser：调用方注入的解析函数，输入 path 返回可迭代的城市结果行；为空视为无效表。

    返回示例：
        {"start_date": "2025-01-01", "end_date": "2025-08-27", "row_count": 11, "complete": True}
    """

    # ── 1/3 校验官方 BIFF8 格式，并读取首行标题核对起止日期 ──
    if not is_official_xls(path):
        raise DailyOfficialValidationError(f"不是平台官方导出的BIFF8 Excel：{path}")
    dust_reference_cells = read_xls_matrix(path)
    if not dust_reference_cells or not dust_reference_cells[0]:
        raise DailyOfficialValidationError("剔沙审核累计报表为空。")
    # 首行通常是“2025-01-01 至 2025-08-27 剔沙审核累计报表”，把整行拼成标题再提取日期
    title = " ".join(str(value or "") for value in dust_reference_cells[0])
    dates = re.findall(r"\d{4}-\d{2}-\d{2}", title)
    expected = [start_date.isoformat(), end_date.isoformat()]
    if dates[:2] != expected:
        raise DailyOfficialValidationError(
            "剔沙审核累计报表统计区间不符："
            f"期望{expected[0]}至{expected[1]}，标题为{dates[:2] or '未识别'}。"
        )

    # ── 2/3 用调用方传入的解析器解析城市行，至少要有 1 行可用结果 ──
    parsed_rows = list(structure_parser(path))
    if not parsed_rows:
        raise DailyOfficialValidationError("剔沙审核累计报表没有可用城市结果。")

    # ── 3/3 校验全部通过，返回本次表的审计摘要 ──
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "row_count": len(parsed_rows),
        "complete": True,
    }
