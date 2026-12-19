# 导读：平台导出报表解析集中层，负责城市日均、区县汇总、审核基线与剔沙累计表的读取与校验。
"""平台官方导出的城市日均、区县汇总、审核基线与剔沙累计表解析函数。

只依赖标准库、openpyxl 与 jingdezhen_air.common.excel_io，不导入上层业务模块，
供简报、每日五图、每周七图三条主流程共同使用。
"""

from __future__ import annotations

import math
import re
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from functools import partial
from pathlib import Path
from typing import Iterable, Sequence

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from jingdezhen_air.common.excel_io import (
    find_excel_column_index,
    find_excel_header_row,
    read_xls_matrix,
)


# ── 1/5 公共错误、数据类与平台城市区县常量 ──
class BriefingError(RuntimeError):
    """可直接展示给使用者的采集或计算错误。"""


class DailyChartError(RuntimeError):
    """可直接展示给非开发使用者的日图采集或解析错误。"""


@dataclass(frozen=True)
class Observation:
    """单日城市观测值：只保存一个统计日的 PM2.5 与 AQI，缺失记为 None。

    示例：Observation(date(2026, 8, 27), 28.0, 64.0) 表示 2026-08-27 的 PM2.5 为 28.0、AQI 为 64；
    AQI 缺失时为 Observation(date(2026, 1, 2), 9.3, None)。
    """

    observation_date: date
    pm25: float | None
    aqi: float | None


@dataclass
class CountySummary:
    """单个区县的 PM2.5 排名记录：排名、区县名和 PM2.5 浓度（微克/立方米）。

    示例：CountySummary(rank=1, county="昌江区", pm25=8.0)、CountySummary(rank=4, county="乐平市", pm25=12.0)。
    """

    rank: int
    county: str
    pm25: float


CITY_NAMES = {
    "360100": "南昌市",
    "360200": "景德镇市",
    "360300": "萍乡市",
    "360400": "九江市",
    "360500": "新余市",
    "360600": "鹰潭市",
    "360700": "赣州市",
    "360800": "吉安市",
    "360900": "宜春市",
    "361000": "抚州市",
    "361100": "上饶市",
}
TARGET_COUNTIES = ("昌江区", "珠山区", "浮梁县", "乐平市")
COUNTY_TIE_ORDER = {name: index for index, name in enumerate(TARGET_COUNTIES)}
CITY_SET = set(CITY_NAMES.values())
ALL_AREAS = CITY_SET | {"江西省"}


# ── 2/5 公共文本、数值与日期解析 ──
def parse_number(value: object) -> float | None:
    """把单元格内容转成有限浮点数，空文本、非数字文本和非有限值一律返回 None。

    参数说明：
    - value：平台导出的原始单元格值，可能是整数、浮点数或文本（如 28.0、" 28.0 "、"—"）。

    返回示例：
        parse_number(28) 返回 28.0；parse_number(" 28.0 ") 返回 28.0；
        parse_number("—") 与 float("nan") 均返回 None。
    """
    if isinstance(value, (int, float)) and math.isfinite(float(value)):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return number if math.isfinite(number) else None


def parse_exported_date(value: object) -> date | None:
    """从导出字段中提取年月日，数字不足 3 段或日期非法时返回 None。

    参数说明：
    - value：平台报表日期列或导出的日期字段，支持 "2026-08-27"、"2026/8/27 0:00" 或 date(2026, 8, 27)。

    返回示例：
        parse_exported_date("2026-08-27 0:00") 返回 date(2026, 8, 27)；
        parse_exported_date("合计") 返回 None。
    """
    parts = re.findall(r"\d+", str(value))
    if len(parts) < 3:
        return None
    try:
        return date(int(parts[0]), int(parts[1]), int(parts[2]))
    except ValueError:
        return None


def normalize_text(value: object) -> str:
    """统一报表文本与污染物下标：去空白、替换下标数字、统一全角括号与冒号并转大写。

    参数说明：
    - value：表头或单元格原始文本，可能带换行、空格、下标与全角符号（如 " PM₂.₅（浓度）\n"）。

    返回示例：
        normalize_text(" PM₂.₅（浓度）\n") 返回 "PM2.5(浓度)"。
    """
    text = str(value or "").strip()
    return (
        text.replace("₂", "2")
        .replace("₃", "3")
        .replace("₅", "5")
        .replace("₁₀", "10")
        .replace("．", ".")
        .replace("（", "(")
        .replace("）", ")")
        .replace("：", ":")
        .replace("\n", "")
        .replace("\r", "")
        .replace(" ", "")
        .upper()
    )


def parse_flagged_number(value: object) -> float | None:
    """解析带标记字段中的有限数值，无法得到有限数字时返回 None。

    参数说明：
    - value：可能带字母标记或括号的单元格值（如 "24(H)"、"0.7(B)"、"—"）。

    返回示例：
        parse_flagged_number("24(H)") 返回 24.0；parse_flagged_number("0.7(B)") 返回 0.7；
        parse_flagged_number("—") 返回 None。
    """
    direct = parse_number(value)
    if direct is not None:
        return direct
    matched = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", str(value or ""))
    if matched is None:
        return None
    number = float(matched.group(0))
    return number if math.isfinite(number) else None


# ── 3/5 报表表头与列定位 ──
# 保留平台宽字符表头的归一化方式和本层报错类型，供本文件与上层其余报表解析共用。
find_report_header_row = partial(find_excel_header_row, normalize=normalize_text, error_type=DailyChartError)
find_report_column_index = partial(find_excel_column_index, error_type=DailyChartError)


# ── 4/5 区县汇总与审核基线读取 ──
def read_baseline_records(
    workbook_path: Path,
    *,
    start_date: date,
    end_date: date,
) -> dict[str, list[Observation]]:
    """读取已复核工作簿的“数据源各地市”工作表，按固定列位置取出日期区间内的城市观测值。

    旧文件表头乱码也不影响解析；缺少工作表时抛出 BriefingError。

    参数说明：
    - workbook_path：人工复核过的工作簿路径（如 briefing_outputs/数据源_复核.xlsx）。
    - start_date / end_date：要保留的统计日闭区间（如 date(2026, 8, 1) 到 date(2026, 8, 27)）。

    返回示例：
        {"360200": [Observation(date(2026, 8, 27), 28.0, 64.0)]}。
    """
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        if "数据源各地市" not in workbook.sheetnames:
            raise BriefingError("历史基线工作簿中没有“数据源各地市”工作表。")
        sheet = workbook["数据源各地市"]
        records: dict[str, list[Observation]] = defaultdict(list)
        for row in sheet.iter_rows(min_row=2, values_only=True):
            code = str(row[1]).strip().removesuffix(".0") if len(row) > 1 else ""
            if code not in CITY_NAMES:
                continue
            value = row[3] if len(row) > 3 else None
            if isinstance(value, datetime):
                observation_date = value.date()
            elif isinstance(value, date):
                observation_date = value
            elif isinstance(value, (int, float)):
                observation_date = from_excel(value, workbook.epoch).date()
            else:
                observation_date = parse_exported_date(value)
            if observation_date is None or not start_date <= observation_date <= end_date:
                continue
            records[code].append(
                Observation(
                    observation_date=observation_date,
                    pm25=parse_number(row[8] if len(row) > 8 else None),
                    aqi=parse_number(row[10] if len(row) > 10 else None),
                )
            )
    finally:
        workbook.close()
    return records


def read_county_summaries(workbook_path: Path) -> list[CountySummary]:
    """读取区县导出日报，提取景德镇四个目标区县的 PM2.5，并按浓度升序给出并列排名。

    参数说明：
    - workbook_path：平台导出的区县报表 .xls 路径；第 3 行起为数据行，第 1 列城市、第 2 列区县、
      第 7 列 PM2.5。

    返回示例：
        [CountySummary(rank=1, county="昌江区", pm25=8.0), CountySummary(rank=4, county="乐平市", pm25=12.0)]；
        重复行、缺少区县或 PM2.5 非数值时抛出 BriefingError。
    """
    values: dict[str, float] = {}
    for row in read_xls_matrix(workbook_path)[2:]:
        city = str(row[0]).strip() if len(row) > 0 else ""
        county = str(row[1]).strip() if len(row) > 1 else ""
        if city != "景德镇市" or county not in TARGET_COUNTIES:
            continue
        if county in values:
            raise BriefingError(f"县区导出数据中“{county}”出现重复行。")
        pm25 = parse_number(row[6] if len(row) > 6 else None)
        if pm25 is None:
            raise BriefingError(f"县区导出数据中“{county}”的 PM2.5 不是有效数值。")
        values[county] = pm25
    missing = [name for name in TARGET_COUNTIES if name not in values]
    if missing:
        raise BriefingError(f"县区导出数据缺少：{','.join(missing)}。")
    ordered = sorted(values.items(), key=lambda item: (item[1], COUNTY_TIE_ORDER[item[0]]))
    return [
        CountySummary(
            rank=1 + sum(other < pm25 for other in values.values()),
            county=county,
            pm25=pm25,
        )
        for county, pm25 in ordered
    ]


# ── 5/5 剔沙累计表与城市日值解析 ──
def _filled_parent_headers(row: Sequence[object]) -> list[str]:
    """供 parse_dust_accumulation() 调用：把合并单元格省略的父表头向右补齐后返回。

    参数说明：
    - row：剔沙报表表头行原始单元格序列（如 ["PM2.5", "", "优良天数", ""]）。

    返回示例：
        ["PM2.5", "PM2.5", "优良天数", "优良天数"]。
    """
    result: list[str] = []
    last = ""
    for item in row:
        current = normalize_text(item)
        if current:
            last = current
        result.append(last)
    return result


def _find_dust_column(
    parent_headers: Sequence[str], child_headers: Sequence[str], parent_key: str, child_key: str
) -> int:
    """供 parse_dust_accumulation() 调用：读取累计表时结合外层父子表头定位指标列，缺列时报错。

    示例（上年同期剔沙表）：_find_dust_column(["PM2.5", "PM2.5"], ["基础值", "对比值"], "PM2.5", "对比值")
        返回 1；缺列时抛出 DailyChartError("剔沙报表字段“PM2.5/对比值”数量为 0，应为1。")。
    """
    matches = [
        index
        for index, (parent, child) in enumerate(zip(parent_headers, child_headers))
        if parent_key in parent and child_key == child
    ]
    # 父子表头组合必须唯一，匹配多列时不能任意选取第一列。
    if len(matches) != 1:
        raise DailyChartError(f"剔沙报表字段“{parent_key}/{child_key}”数量为 {len(matches)}，应为1。")
    return matches[0]


def parse_dust_accumulation(path: Path) -> list[dict[str, float | int | str]]:
    """读取剔沙同比报表，返回各地区 PM2.5 与优良率的基础值、对比值，并固定 pollution_days 为 0。

    参数说明：
    - path：平台导出的“全省各设区市浓度及同比变化情况(剔除沙尘保留1位小数)” .xls 路径。

    返回示例：
        [{"city": "景德镇市", "pm25_current": 28.0, "pm25_prior": 30.0,
          "good_current": 99.2, "good_prior": 98.5, "pollution_days": 0}]；
        表头识别失败、地区重复、缺少地区或数值无效时抛出 DailyChartError。
    """
    matrix = read_xls_matrix(path)
    header_index = None
    subheader_index = None
    for index in range(len(matrix) - 1):
        parent = [normalize_text(value) for value in matrix[index]]
        child = [normalize_text(value) for value in matrix[index + 1]]
        if (
            any("PM2.5" in value for value in parent)
            and any("优良天数" in value for value in parent)
            and "基础值" in child
            and "对比值" in child
        ):
            header_index = index
            subheader_index = index + 1
            break
    if header_index is None or subheader_index is None:
        raise DailyChartError(f"无法识别剔沙报表表头：{path.name}")
    parents = _filled_parent_headers(matrix[header_index])
    children = [normalize_text(value) for value in matrix[subheader_index]]
    pm25_current_index = _find_dust_column(parents, children, "PM2.5", "基础值")
    pm25_prior_index = _find_dust_column(parents, children, "PM2.5", "对比值")
    good_current_index = _find_dust_column(parents, children, "优良天数", "基础值")
    good_prior_index = _find_dust_column(parents, children, "优良天数", "对比值")
    rows: list[dict[str, float | int | str]] = []
    seen: set[str] = set()
    for row in matrix[subheader_index + 1 :]:
        city = str(row[0]).strip() if row else ""
        if city not in ALL_AREAS:
            continue
        if city in seen:
            raise DailyChartError(f"剔沙报表中“{city}”出现重复。")
        seen.add(city)
        required_values = [
            parse_flagged_number(row[pm25_current_index]),
            parse_flagged_number(row[pm25_prior_index]),
            parse_flagged_number(row[good_current_index]),
            parse_flagged_number(row[good_prior_index]),
        ]
        if any(value is None for value in required_values):
            raise DailyChartError(f"剔沙报表中“{city}”的 PM2.5 或优良率不是有效数值。")
        rows.append(
            {
                "city": city,
                "pm25_current": required_values[0],
                "pm25_prior": required_values[1],
                "good_current": required_values[2],
                "good_prior": required_values[3],
                "pollution_days": 0,
            }
        )
    missing = sorted(ALL_AREAS - seen)
    if missing:
        raise DailyChartError(f"剔沙报表缺少地区：{'、'.join(missing)}。")
    return rows


def parse_city_daily(
    paths: Iterable[Path],
) -> dict[str, dict[date, dict[str, float | None]]]:
    """合并城市日均导出文件，返回“城市 → 日期 → pm25/o3/aqi”的日值字典；同文件内同城同日数值冲突时报错，后出现的文件覆盖先前文件。

    参数说明：
    - paths：平台导出的城市日均报表 .xls 路径序列（如 [Path("city_daily_raw.xls"), Path("city_daily_reviewed.xls")]）。

    返回示例：
        {"景德镇市": {date(2026, 8, 27): {"pm25": 28.0, "o3": 70.0, "aqi": 64.0}}}；
        同一文件内同城同日出现不同数值时抛出 DailyChartError。
    """
    city_daily_pollutants: dict[str, dict[date, dict[str, float | None]]] = defaultdict(dict)
    for path in paths:
        city_report_cells = read_xls_matrix(path)
        header_index, headers = find_report_header_row(
            city_report_cells, ("日期", "PM2.5", "O3", "AQI")
        )
        city_index = find_report_column_index(headers, ("城市代码", "城市"))
        date_index = find_report_column_index(headers, ("日期",))
        pm25_index = find_report_column_index(headers, ("PM2.5",))
        o3_index = find_report_column_index(headers, ("O3", "O3_8H"))
        aqi_index = find_report_column_index(headers, ("AQI",))
        file_daily: dict[str, dict[date, dict[str, float | None]]] = defaultdict(dict)
        for row in city_report_cells[header_index + 1 :]:
            if max(city_index, date_index, pm25_index, o3_index, aqi_index) >= len(row):
                continue
            city_token = str(row[city_index]).strip().removesuffix(".0")
            if city_token in CITY_NAMES:
                city = CITY_NAMES[city_token]
            elif city_token in CITY_SET:
                city = city_token
            elif city_token in {"江西省", "全省合计"}:
                city = "江西省"
            else:
                # 某些导出同时有"城市代码"和"城市"两列，尝试全行识别。
                city = next(
                    (str(value).strip() for value in row[:4] if str(value).strip() in CITY_SET),
                    "",
                )
                if not city and any(
                    str(value).strip() in {"江西省", "全省合计"} for value in row[:4]
                ):
                    city = "江西省"
            observation_date = parse_exported_date(row[date_index])
            if not city or observation_date is None:
                continue
            values = {
                "pm25": parse_flagged_number(row[pm25_index]),
                "o3": parse_flagged_number(row[o3_index]),
                "aqi": parse_flagged_number(row[aqi_index]),
            }
            previous = file_daily[city].get(observation_date)
            if previous is not None and values != previous:
                raise DailyChartError(f"{path}包含冲突的城市日值：{city}/{observation_date}。")
            file_daily[city][observation_date] = values
        for city, file_rows in file_daily.items():
            city_daily_pollutants[city].update(file_rows)
    return city_daily_pollutants


__all__ = [
    "parse_city_daily",
    "read_county_summaries",
    "read_baseline_records",
    "parse_dust_accumulation",
]
