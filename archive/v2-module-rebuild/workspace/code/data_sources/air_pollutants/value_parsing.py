"""污染物报表中的数字、日期和小时文字读取规则。

纯数值和带标记数字必须分开：城市日表允许原有的带标记解析，
小时热力图和预测输入只调用parse_number，不剥掉标记冒充有效数值。
"""
from __future__ import annotations

import math
import re
from datetime import date, datetime
from typing import Callable


def parse_number(value: object) -> float | None:
    """只接受能直接转成有限浮点数的内容，无法读取则返回None。"""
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


def parse_flagged_number(
    value: object,
    *,
    parse_plain_number: Callable[[object], float | None],
) -> float | None:
    """保留旧日表规则：先读纯数值，再尝试取带标记文字里的数字。

    调用者传入原纯数字函数，避免改变原入口的依赖替换方式。
    不要把这个函数用于要求严格纯数值的小时或预测输入。
    """
    direct = parse_plain_number(value)
    if direct is not None:
        return direct
    matched = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", str(value or ""))
    if matched is None:
        return None
    number = float(matched.group(0))
    return number if math.isfinite(number) else None


def parse_exported_date(value: object) -> date | None:
    """读取原报表文字中的年月日；不新增Excel日期序号解释规则。"""
    parts = re.findall(r"\d+", str(value))
    if len(parts) < 3:
        return None
    try:
        return date(int(parts[0]), int(parts[1]), int(parts[2]))
    except ValueError:
        return None


def parse_hourly_time(value: object) -> datetime | None:
    """按原规则读取年月日和小时，分钟、秒不参与小时定位。"""
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    if len(parts) < 4:
        return None
    try:
        return datetime(parts[0], parts[1], parts[2], parts[3])
    except ValueError:
        return None
