"""读懂大气污染物报表内容，不负责登录、下载或打开Excel程序。

调用者先把文件读成“每行包含多个单元格”的列表，再交给本模块。
城市日表转成按城市、日期保存的PM2.5、O3和AQI；剔沙同期表转成
各地区的基础值、对比值列表，供后续统计使用。这里不改变评价标准。
"""
from __future__ import annotations

from collections import defaultdict
from datetime import date
from typing import Callable, Iterable, Mapping, Sequence


def normalize_text(value: object) -> str:
    """把同一种表头的空格、上下标和全角符号统一，保持原识别规则。"""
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


def find_header_row(
    matrix: Sequence[Sequence[object]],
    required: Sequence[str],
    *,
    error_type: type[Exception],
) -> tuple[int, list[str]]:
    """只在前20行寻找同时包含所需字段的表头，返回行号和统一后的文字。"""
    for index, row in enumerate(matrix[:20]):
        normalized = [normalize_text(value) for value in row]
        if all(any(key in value for value in normalized) for key in required):
            return index, normalized
    raise error_type(f"Excel 表头缺少字段：{'、'.join(required)}。")


def column_index(
    headers: Sequence[str],
    keys: Sequence[str],
    *,
    error_type: type[Exception],
) -> int:
    """返回第一个匹配列的位置；不在搬迁时改成精确匹配或重复列报错。"""
    matches = [
        index
        for index, header in enumerate(headers)
        if any(key == header or key in header for key in keys)
    ]
    if not matches:
        raise error_type(f"Excel 中找不到字段：{'/'.join(keys)}。")
    return matches[0]


def parse_city_daily_tables(
    tables: Iterable[Sequence[Sequence[object]]],
    *,
    city_names: Mapping[str, str],
    city_set: set[str],
    parse_date: Callable[[object], date | None],
    parse_number: Callable[[object], float | None],
    error_type: type[Exception],
) -> dict[str, dict[date, dict[str, float | None]]]:
    """按传入顺序合并城市日值表，后表覆盖前表的同城同日整条记录。

    tables是文件内容的逐表输入，不是文件路径；本模块没有打开文件的权限逻辑。
    城市映射、日期及带标记数字的解析方法由旧入口传入，保留原来的规则。
    结果不叠加人工修正、不决定审核/原始来源，也不自动补缺失数据。
    """
    result: dict[str, dict[date, dict[str, float | None]]] = defaultdict(dict)
    for matrix in tables:
        header_index, headers = find_header_row(
            matrix, ("日期", "PM2.5", "O3", "AQI"), error_type=error_type
        )
        city_index = column_index(headers, ("城市代码", "城市"), error_type=error_type)
        date_index = column_index(headers, ("日期",), error_type=error_type)
        pm25_index = column_index(headers, ("PM2.5",), error_type=error_type)
        o3_index = column_index(headers, ("O3", "O3_8H"), error_type=error_type)
        aqi_index = column_index(headers, ("AQI",), error_type=error_type)

        for row in matrix[header_index + 1 :]:
            if max(city_index, date_index, pm25_index, o3_index, aqi_index) >= len(row):
                continue
            # Excel有时把城市代码读成360100.0，原程序会去掉末尾的.0。
            city_token = str(row[city_index]).strip().removesuffix(".0")
            if city_token in city_names:
                city = city_names[city_token]
            elif city_token in city_set:
                city = city_token
            elif city_token in {"江西省", "全省合计"}:
                city = "江西省"
            else:
                # 一些导出把代码和名称分开存，保留原来的前四格回查行为。
                city = next(
                    (str(value).strip() for value in row[:4] if str(value).strip() in city_set),
                    "",
                )
                if not city and any(
                    str(value).strip() in {"江西省", "全省合计"} for value in row[:4]
                ):
                    city = "江西省"
            observation_date = parse_date(row[date_index])
            if not city or observation_date is None:
                continue
            result[city][observation_date] = {
                "pm25": parse_number(row[pm25_index]),
                "o3": parse_number(row[o3_index]),
                "aqi": parse_number(row[aqi_index]),
            }
    return result


def filled_parent_headers(row: Sequence[object]) -> list[str]:
    """补齐合并表头的文字：空格沿用左侧最近的非空表头。

    例如["PM2.5", "", "优良天数", ""]对应两组各两列。
    这里只补用于识别的列表，不修改原表格，也不填补业务数值。
    """
    result: list[str] = []
    last = ""
    for item in row:
        current = normalize_text(item)
        if current:
            last = current
        result.append(last)
    return result


def parse_dust_accumulation_table(
    matrix: Sequence[Sequence[object]],
    *,
    source_name: str,
    expected_areas: set[str],
    parse_number: Callable[[object], float | None],
    error_type: type[Exception],
) -> list[dict[str, float | int | str]]:
    """读取剔沙同比报表的PM2.5、优良率基础值和对比值。

    matrix是已经读入内存的单元格列表，source_name只用于错误提示。
    基础值写入current字段，对比值写入prior字段；它们在报表内部的
    含义与旧代码一致。上层使用上年同期报表的基础值作为本年同比参考，
    这项业务选择仍由调用者负责，不在解析时调换两列。
    """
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
        raise error_type(f"无法识别剔沙报表表头：{source_name}")

    parents = filled_parent_headers(matrix[header_index])
    children = [normalize_text(value) for value in matrix[subheader_index]]

    def find_column(parent_key: str, child_key: str) -> int:
        matches = [
            index
            for index, (parent, child) in enumerate(zip(parents, children))
            if parent_key in parent and child_key == child
        ]
        if len(matches) != 1:
            raise error_type(
                f"剔沙报表字段“{parent_key}/{child_key}”数量为 {len(matches)}，应为1。"
            )
        return matches[0]

    pm25_current_index = find_column("PM2.5", "基础值")
    pm25_prior_index = find_column("PM2.5", "对比值")
    good_current_index = find_column("优良天数", "基础值")
    good_prior_index = find_column("优良天数", "对比值")

    rows: list[dict[str, float | int | str]] = []
    seen: set[str] = set()
    for row in matrix[subheader_index + 1 :]:
        city = str(row[0]).strip() if row else ""
        if city not in expected_areas:
            continue
        if city in seen:
            raise error_type(f"剔沙报表中“{city}”出现重复。")
        seen.add(city)
        required_values = [
            parse_number(row[pm25_current_index]),
            parse_number(row[pm25_prior_index]),
            parse_number(row[good_current_index]),
            parse_number(row[good_prior_index]),
        ]
        if any(value is None for value in required_values):
            raise error_type(f"剔沙报表中“{city}”的 PM2.5 或优良率不是有效数值。")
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
    missing = sorted(expected_areas - seen)
    if missing:
        raise error_type(f"剔沙报表缺少地区：{'、'.join(missing)}。")
    return rows
