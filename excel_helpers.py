# 导读：平台 Excel 首表读取、表头定位与小时字段解析。
"""Small shared readers for platform Excel exports."""

import re
from datetime import datetime
from pathlib import Path
from typing import Callable, Sequence

import xlrd


def read_xls_matrix(path: Path) -> list[list[object]]:
    """读出首张 BIFF8 工作表，再释放原文件。"""
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_index(0)
        return [sheet.row_values(index) for index in range(sheet.nrows)]
    finally:
        workbook.release_resources()


def normalize_official_header(value: object) -> str:
    return (
        str(value or "").strip()
        .replace("₂", "2").replace("₃", "3").replace("₅", "5")
        .replace("（", "(").replace("）", ")")
        .replace(" ", "").replace("\n", "").replace("\r", "").upper()
    )


def find_excel_header_row(
    matrix: Sequence[Sequence[object]],
    required: Sequence[str],
    *,
    normalize: Callable[[object], str] = normalize_official_header,
    error_type: type[Exception] = ValueError,
) -> tuple[int, list[str]]:
    """在前 20 行中找首个包含全部必需字段的表头。"""
    for index, row in enumerate(matrix[:20]):
        headers = [normalize(value) for value in row]
        if all(any(key in header for header in headers) for key in required):
            return index, headers
    raise error_type(f"Excel 表头缺少字段：{'、'.join(required)}。")


def find_excel_column_index(
    headers: Sequence[str],
    keys: Sequence[str],
    *,
    error_type: type[Exception] = ValueError,
) -> int:
    """沿原表头从左到右取首个包含任一候选词的列。"""
    for index, header in enumerate(headers):
        if any(key in header for key in keys):
            return index
    raise error_type(f"Excel 中找不到字段：{'/'.join(keys)}。")


def parse_hourly_time(value: object) -> datetime | None:
    """按平台报表的年月日时解析小时，保持分钟、秒不参与统计。"""
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    if len(parts) < 4:
        return None
    try:
        return datetime(*parts[:4])
    except ValueError:
        return None
