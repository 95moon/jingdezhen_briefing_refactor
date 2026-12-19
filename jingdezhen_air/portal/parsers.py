# 导读：平台导出报表解析集中层，负责城市日均、区县汇总、审核基线与剔沙累计表的读取与校验。
"""平台官方导出的城市日均、区县汇总、审核基线与剔沙累计表解析函数。

只依赖标准库、openpyxl 与 jingdezhen_air.common.excel_io，不导入上层业务模块，
供简报、每日五图、每周七图三条主流程共同使用。

功能区目录（与下方 # ── 1/5 ～ 5/5 ── 一一对应）：
- 1/5 基础模型与配置区：BriefingError/DailyChartError 异常、Observation/CountySummary 数据类
- 2/5 文本与数值解析区：parse_number()、parse_exported_date()、normalize_text() 等通用解析
- 3/5 表头与列定位区：find_report_header_row、find_report_column_index（供各表头定位共用）
- 4/5 基线与区县报表区：read_baseline_records()（审核基线）、read_county_summaries()（区县汇总）
- 5/5 剔沙与城市日报解析区：parse_dust_accumulation()（剔沙累计表）、parse_city_daily()（城市日均表）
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


# ── 1/5 基础模型与配置区（公共异常、数据类与城市区县常量） ──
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


# ── 2/5 文本与数值解析区（数字、日期与单元格文本清洗） ──
def parse_number(value: object) -> float | None:
    """把单元格内容转成有限浮点数，空文本、非数字文本和非有限值一律返回 None。

    参数说明：
    - value：平台导出的原始单元格值，可能是整数、浮点数或文本（如 28.0、" 28.0 "、"—"）。

    返回示例：
        parse_number(28) 返回 28.0；parse_number(" 28.0 ") 返回 28.0；
        parse_number("—") 与 float("nan") 均返回 None。
    """
    if isinstance(value, (int, float)) and math.isfinite(float(value)):  # 已是有限数值，直接转 float
        return float(value)
    text = str(value).strip()  # 其余按文本去掉首尾空格再试
    if not text:  # None、空串都当缺失处理
        return None
    try:
        number = float(text)  # 支持 "28.0" 这类数字文本
    except ValueError:  # “—”“合计”等非数字文本按缺失处理
        return None
    return number if math.isfinite(number) else None  # 拒绝 nan/inf，避免污染后续统计


def parse_exported_date(value: object) -> date | None:
    """从导出字段中提取年月日，数字不足 3 段或日期非法时返回 None。

    参数说明：
    - value：平台报表日期列或导出的日期字段，支持 "2026-08-27"、"2026/8/27 0:00" 或 date(2026, 8, 27)。

    返回示例：
        parse_exported_date("2026-08-27 0:00") 返回 date(2026, 8, 27)；
        parse_exported_date("合计") 返回 None。
    """
    parts = re.findall(r"\d+", str(value))  # 拆出文本里的全部连续数字段
    if len(parts) < 3:  # 不足 3 段（如“合计”）无法组成日期
        return None
    try:
        return date(int(parts[0]), int(parts[1]), int(parts[2]))  # 前三个数字就是年、月、日
    except ValueError:  # 月日越界（如 2026-13-40）也按缺失返回
        return None


def normalize_text(value: object) -> str:
    """统一报表文本与污染物下标：去空白、替换下标数字、统一全角括号与冒号并转大写。

    参数说明：
    - value：表头或单元格原始文本，可能带换行、空格、下标与全角符号（如 " PM₂.₅（浓度）\n"）。

    返回示例：
        normalize_text(" PM₂.₅（浓度）\n") 返回 "PM2.5(浓度)"。
    """
    # ── 1/2 去掉首尾空白，None 按空串处理 ──
    text = str(value or "").strip()  # value 为 None 时按空串处理

    # ── 2/2 依次替换下标数字和全角标点，再去掉换行空格并转大写 ──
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
    direct = parse_number(value)  # 先按纯数值解析，能取到就直接用
    if direct is not None:  # 纯数值或数字字符串走这一支
        return direct
    matched = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", str(value or ""))  # 否则取文本里第一个数字片段
    if matched is None:  # 完全没有数字（如“—”“无”）按缺失处理
        return None
    number = float(matched.group(0))  # 如 "24(H)" 会提取出 24
    return number if math.isfinite(number) else None  # 同样拒绝 nan/inf


# ── 3/5 表头与列定位区（查找 Excel 表头行与目标列序号） ──
# 保留平台宽字符表头的归一化方式和本层报错类型，供本文件与上层其余报表解析共用。
find_report_header_row = partial(find_excel_header_row, normalize=normalize_text, error_type=DailyChartError)
find_report_column_index = partial(find_excel_column_index, error_type=DailyChartError)


# ── 4/5 基线与区县报表区（审核基线与区县汇总读取） ──
def read_baseline_records(
    workbook_path: Path,
    *,
    start_date: date,
    end_date: date,
) -> dict[str, list[Observation]]:
    """读取已复核工作簿的“数据源各地市”工作表，按固定列位置取出日期区间内的城市观测值。

    旧文件表头乱码也不影响解析；缺少工作表时抛出 BriefingError。

    参数说明：
    - workbook_path：人工复核过的工作簿 .xlsx 文件路径。
    - start_date / end_date：要保留的统计日闭区间（如 date(2026, 8, 1) 到 date(2026, 8, 27)）。

    返回示例：
        {"360200": [Observation(date(2026, 8, 27), 28.0, 64.0)]}。
    """
    # ── 1/2 打开工作簿并确认“数据源各地市”工作表存在 ──
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)  # 只读并取公式结果，长表更省内存
    try:
        if "数据源各地市" not in workbook.sheetnames:  # 表名被改或被删就无法按固定列读取
            raise BriefingError("历史基线工作簿中没有“数据源各地市”工作表。")
        sheet = workbook["数据源各地市"]  # 固定按表名取，不看当前激活工作表
        records: dict[str, list[Observation]] = defaultdict(list)

        # ── 2/2 逐行按固定列取城市代码与日期，过滤区间后收集观测值 ──
        for row in sheet.iter_rows(min_row=2, values_only=True):  # 跳过第 1 行表头，只取单元格值
            code = str(row[1]).strip().removesuffix(".0") if len(row) > 1 else ""  # Excel 数字代码转文本常带 .0 尾巴，先去掉
            if code not in CITY_NAMES:  # 非 11 个设区市的行（合计、其他）跳过
                continue
            value = row[3] if len(row) > 3 else None  # 第 4 列是统计日期
            if isinstance(value, datetime):  # openpyxl 常读成 datetime，先只取日期部分
                observation_date = value.date()
            elif isinstance(value, date):  # 已经是纯日期就直接用
                observation_date = value
            elif isinstance(value, (int, float)):  # 也可能是 Excel 序列号日期
                observation_date = from_excel(value, workbook.epoch).date()  # 按工作簿纪元把序列号换算成日期
            else:  # 剩下按文本日期解析（如 "2026-08-27 0:00"）
                observation_date = parse_exported_date(value)
            if observation_date is None or not start_date <= observation_date <= end_date:  # 只保留闭区间内的观测
                continue
            records[code].append(
                Observation(
                    observation_date=observation_date,
                    pm25=parse_number(row[8] if len(row) > 8 else None),
                    aqi=parse_number(row[10] if len(row) > 10 else None),
                )
            )
    finally:
        workbook.close()  # 只读工作簿也要关闭，及时释放文件句柄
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
    # ── 1/3 逐行筛选景德镇市四个目标区县，并校验重复与数值 ──
    values: dict[str, float] = {}
    for row in read_xls_matrix(workbook_path)[2:]:  # [2:] 跳过前两行表头，第 3 行起才是数据
        city = str(row[0]).strip() if len(row) > 0 else ""
        county = str(row[1]).strip() if len(row) > 1 else ""
        if city != "景德镇市" or county not in TARGET_COUNTIES:  # 只看景德镇市下的四个目标区县
            continue
        if county in values:  # 同一区县出现两行，无法判断以哪行为准
            raise BriefingError(f"县区导出数据中“{county}”出现重复行。")
        pm25 = parse_number(row[6] if len(row) > 6 else None)  # 第 7 列是 PM2.5 浓度
        if pm25 is None:
            raise BriefingError(f"县区导出数据中“{county}”的 PM2.5 不是有效数值。")
        values[county] = pm25

    # ── 2/3 核对四个目标区县齐全，缺一个都不出排名 ──
    missing = [name for name in TARGET_COUNTIES if name not in values]
    if missing:  # 有缺失就列出缺少的区县名并停下
        raise BriefingError(f"县区导出数据缺少：{','.join(missing)}。")
    ordered = sorted(values.items(), key=lambda item: (item[1], COUNTY_TIE_ORDER[item[0]]))  # 先按浓度升序，同浓度按固定区县顺序

    # ── 3/3 按浓度计算并列名次并返回 CountySummary 列表 ──
    return [
        CountySummary(
            rank=1 + sum(other < pm25 for other in values.values()),  # 比它小的区县数加 1 就是名次
            county=county,
            pm25=pm25,
        )
        for county, pm25 in ordered
    ]


# ── 5/5 剔沙与城市日报解析区（剔沙累计表与城市日值报表） ──
def _filled_parent_headers(row: Sequence[object]) -> list[str]:
    """供 parse_dust_accumulation() 调用：把合并单元格省略的父表头向右补齐后返回。

    参数说明：
    - row：剔沙报表表头行原始单元格序列（如 ["PM2.5", "", "优良天数", ""]）。

    返回示例：
        ["PM2.5", "PM2.5", "优良天数", "优良天数"]。
    """
    result: list[str] = []
    last = ""
    # 合并单元格只有最左列有字，遇到空单元格就沿用上一个非空父表头。
    for item in row:
        current = normalize_text(item)
        if current:  # 非空文本说明换了一个新的父表头
            last = current
        result.append(last)  # 空单元格也补上当前有效的父表头
    return result


def _find_dust_column(
    parent_headers: Sequence[str], child_headers: Sequence[str], parent_key: str, child_key: str
) -> int:
    """供 parse_dust_accumulation() 调用：读取累计表时结合外层父子表头定位指标列，缺列时报错。

    示例（上年同期剔沙表）：_find_dust_column(["PM2.5", "PM2.5"], ["基础值", "对比值"], "PM2.5", "对比值")
        返回 1；缺列时抛出 DailyChartError("剔沙报表字段“PM2.5/对比值”数量为 0，应为1。")。
    """
    # 同时匹配外层父表头关键字与内层子表头文字，返回命中的列下标。
    matches = [
        index
        for index, (parent, child) in enumerate(zip(parent_headers, child_headers))
        if parent_key in parent and child_key == child  # 父表头含指标名且子表头完全相等才算命中
    ]
    # 父子表头组合必须唯一，匹配多列时不能任意选取第一列。
    if len(matches) != 1:  # 0 列说明缺列，多列说明表头歧义，两种都不能猜
        raise DailyChartError(f"剔沙报表字段“{parent_key}/{child_key}”数量为 {len(matches)}，应为1。")
    return matches[0]  # 唯一命中列就是指标列


def parse_dust_accumulation(path: Path) -> list[dict[str, float | int | str]]:
    """读取剔沙同比报表，返回各地区 PM2.5 与优良率的基础值、对比值，并固定 pollution_days 为 0。

    参数说明：
    - path：平台导出的“全省各设区市浓度及同比变化情况(剔除沙尘保留1位小数)” .xls 路径。

    返回示例：
        [{"city": "景德镇市", "pm25_current": 28.0, "pm25_prior": 30.0,
          "good_current": 99.2, "good_prior": 98.5, "pollution_days": 0}]；
        表头识别失败、地区重复、缺少地区或数值无效时抛出 DailyChartError。
    """
    # ── 1/3 扫描相邻两行，找到“PM2.5 + 优良天数 + 基础值/对比值”的父子表头 ──
    matrix = read_xls_matrix(path)  # 把整张 .xls 工作表读成二维列表
    header_index = None
    subheader_index = None
    for index in range(len(matrix) - 1):  # 每次比较第 index 行与它的下一行
        parent = [normalize_text(value) for value in matrix[index]]  # 上一行是合并后的外层父表头
        child = [normalize_text(value) for value in matrix[index + 1]]  # 下一行是基础值/对比值子表头
        # 四个关键字同时出现才认作表头，避免把普通数据行误判成表头。
        if (
            any("PM2.5" in value for value in parent)
            and any("优良天数" in value for value in parent)
            and "基础值" in child
            and "对比值" in child
        ):
            header_index = index
            subheader_index = index + 1
            break
    if header_index is None or subheader_index is None:  # 扫完整表都没找到匹配表头
        raise DailyChartError(f"无法识别剔沙报表表头：{path.name}")
    parents = _filled_parent_headers(matrix[header_index])  # 合并单元格右侧需补齐父表头
    children = [normalize_text(value) for value in matrix[subheader_index]]  # 子表头做同样归一化

    # ── 2/3 定位 PM2.5 与优良天数的本期、同期四列 ──
    pm25_current_index = _find_dust_column(parents, children, "PM2.5", "基础值")  # 外层 PM2.5 配内层基础值
    pm25_prior_index = _find_dust_column(parents, children, "PM2.5", "对比值")  # 外层 PM2.5 配内层对比值
    good_current_index = _find_dust_column(parents, children, "优良天数", "基础值")  # 外层优良天数配基础值
    good_prior_index = _find_dust_column(parents, children, "优良天数", "对比值")  # 外层优良天数配对比值
    rows: list[dict[str, float | int | str]] = []
    seen: set[str] = set()

    # ── 3/3 逐行读取各地区四项数值，核对重复、数值有效与地区齐全 ──
    for row in matrix[subheader_index + 1 :]:  # 子表头之后都是数据行
        city = str(row[0]).strip() if row else ""  # 第 1 列是地区名
        if city not in ALL_AREAS:  # 只保留 11 个设区市与江西省，其他汇总行跳过
            continue
        if city in seen:  # 同一地区出现两行说明报表重复
            raise DailyChartError(f"剔沙报表中“{city}”出现重复。")
        seen.add(city)
        # 四项指标必须都能解析出有限数值，任何一项带标也无法参与计算。
        required_values = [
            parse_flagged_number(row[pm25_current_index]),
            parse_flagged_number(row[pm25_prior_index]),
            parse_flagged_number(row[good_current_index]),
            parse_flagged_number(row[good_prior_index]),
        ]
        if any(value is None for value in required_values):  # 任一项缺失或非数字就停止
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
    missing = sorted(ALL_AREAS - seen)  # 找出整张表里没出现的地区
    if missing:  # 缺地区时列出缺少的地区名并停下
        raise DailyChartError(f"剔沙报表缺少地区：{'、'.join(missing)}。")
    return rows


def parse_city_daily(
    paths: Iterable[Path],
) -> dict[str, dict[date, dict[str, float | None]]]:
    """合并城市日均导出文件，返回“城市 → 日期 → pm25/o3/aqi”的日值字典；同文件内同城同日数值冲突时报错，后出现的文件覆盖先前文件。

    参数说明：
    - paths：平台导出的城市日均报表 .xls 路径序列，可以是一个或多个文件。

    返回示例：
        {"景德镇市": {date(2026, 8, 27): {"pm25": 28.0, "o3": 70.0, "aqi": 64.0}}}；
        同一文件内同城同日出现不同数值时抛出 DailyChartError。
    """
    # ── 1/3 逐文件读取矩阵，定位表头行与城市、日期、三项指标列 ──
    city_daily_pollutants: dict[str, dict[date, dict[str, float | None]]] = defaultdict(dict)  # 城市 → 日期 → 三项指标
    for path in paths:
        city_report_cells = read_xls_matrix(path)  # 把当前导出文件读成二维列表
        # 报表前几行可能是标题或空行，按四个必需列名找到真正的表头。
        header_index, headers = find_report_header_row(
            city_report_cells, ("日期", "PM2.5", "O3", "AQI")
        )
        city_index = find_report_column_index(headers, ("城市代码", "城市"))  # 新表叫城市代码，旧表可能只写城市
        date_index = find_report_column_index(headers, ("日期",))  # 日期列
        pm25_index = find_report_column_index(headers, ("PM2.5",))  # PM2.5 列
        o3_index = find_report_column_index(headers, ("O3", "O3_8H"))  # O3 列名可能带 _8H 后缀
        aqi_index = find_report_column_index(headers, ("AQI",))  # AQI 列
        file_daily: dict[str, dict[date, dict[str, float | None]]] = defaultdict(dict)  # 本文件内先单独汇总，便于发现文件内冲突

        # ── 2/3 逐行识别城市和日期，把三项浓度收进本文件的 file_daily ──
        for row in city_report_cells[header_index + 1 :]:  # 表头之后都是数据行
            if max(city_index, date_index, pm25_index, o3_index, aqi_index) >= len(row):  # 短行缺列，读下去会越界
                continue
            city_token = str(row[city_index]).strip().removesuffix(".0")  # 数值型城市代码转文本常带 .0 尾巴
            if city_token in CITY_NAMES:  # 6 位城市代码优先映射成标准城市名
                city = CITY_NAMES[city_token]
            elif city_token in CITY_SET:  # 有些导出直接写城市名（如“景德镇市”）
                city = city_token
            elif city_token in {"江西省", "全省合计"}:  # 全省汇总行统一记作“江西省”
                city = "江西省"
            else:
                # 某些导出同时有"城市代码"和"城市"两列，尝试全行识别。
                city = next(
                    (str(value).strip() for value in row[:4] if str(value).strip() in CITY_SET),
                    "",
                )
                # 前四列里如果出现“江西省”或“全省合计”，同样归到江西省。
                if not city and any(
                    str(value).strip() in {"江西省", "全省合计"} for value in row[:4]
                ):
                    city = "江西省"
            observation_date = parse_exported_date(row[date_index])
            if not city or observation_date is None:  # 城市或日期识别失败的行不参与统计
                continue
            # 三项指标都按带标数值提取（如 24(H) 取 24），缺失记 None。
            values = {
                "pm25": parse_flagged_number(row[pm25_index]),
                "o3": parse_flagged_number(row[o3_index]),
                "aqi": parse_flagged_number(row[aqi_index]),
            }
            previous = file_daily[city].get(observation_date)  # 同一文件里同城同日之前是否已经有值
            if previous is not None and values != previous:  # 同文件重复且数值不同，说明导出冲突
                raise DailyChartError(f"{path}包含冲突的城市日值：{city}/{observation_date}。")
            file_daily[city][observation_date] = values

        # ── 3/3 一个文件读完后才并入总结果，后读文件覆盖同城同日 ──
        for city, file_rows in file_daily.items():  # 逐城市把本文件日值合并进总字典
            city_daily_pollutants[city].update(file_rows)  # 后出现文件覆盖先出现文件的同日值
    return city_daily_pollutants


__all__ = [
    "parse_city_daily",
    "read_county_summaries",
    "read_baseline_records",
    "parse_dust_accumulation",
]
