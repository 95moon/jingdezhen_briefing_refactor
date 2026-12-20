# 导读：平台 Excel 首表读取、表头定位与小时字段解析。
"""平台官方导出 Excel（BIFF8 .xls）首表读取、表头定位与小时时标解析工具。

平台导出表的标题可能占多行。先找列名所在行，再确定各列位置，最后把小时字段换成可比较的时间。
"""

# 标准库
import re
from datetime import datetime
from pathlib import Path
from typing import Callable, Sequence

# 第三方库
import xlrd


def read_xls_matrix(path: Path) -> list[list[object]]:
    """读取平台导出的 BIFF8 .xls 第一张工作表，返回按行排列的单元格矩阵。

    参数说明：
    - path：官方平台导出的 .xls 报表路径（如 下载数据/全省国控站小时质控_2026-08-27_01至2026-08-28_00.xls）。

    返回示例：
        [["2026-08-27 全省国控站小时质控数据"], ["站点", "时间", "PM2.5", "PM10"],
         ["部陶研所", "2026-08-27 01:00", 12.0, 26.0]]
    """

    # on_demand=True 只按需加载用到的表；这里只取第 0 张，读完在 finally 释放文件句柄
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_index(0)
        # row_values 按行返回整行单元格值（数值为 float、空单元为空字符串）
        return [sheet.row_values(index) for index in range(sheet.nrows)]
    finally:
        workbook.release_resources()


def normalize_official_header(value: object) -> str:
    """归一化单元格文本作为表头比对键：去首尾空白、统一下标数字与全角括号、去空白并转大写。

    参数说明：
    - value：原始表头单元格内容（可能夹带换行、空格、下标或全角括号，如 " pm₂.₅（浓度）"）。

    返回示例：
        normalize_official_header(" pm₂.₅（浓度）") == "PM2.5(浓度)"
    """
    # 下标数字 ₂/₃/₅ 与全角括号统一成 ASCII，再去掉空格、换行并转大写，避免不同导出格式对不上
    return (
        str(value or "").strip()
        .replace("₂", "2").replace("₃", "3").replace("₅", "5")
        .replace("（", "(").replace("）", ")")
        .replace(" ", "").replace("\n", "").replace("\r", "").upper()
    )


def find_excel_header_row(
    matrix: Sequence[Sequence[object]], required: Sequence[str], *,
    normalize: Callable[[object], str] = normalize_official_header,
    error_type: type[Exception] = ValueError) -> tuple[int, list[str]]:
    """在前 20 行内查找同时包含全部必需字段的首行表头，返回 (行下标, 归一化表头列表)。

    参数说明：
    - matrix：read_xls_matrix() 读出的整表行列表。
    - required：必需字段候选词（如 ("站点", "时间", "PM2.5")），每个词只需命中某一列。
    - normalize：表头归一化函数，默认 normalize_official_header。
    - error_type：找不到表头时抛出的异常类型（由调用模块传入自家异常类）。

    返回示例：
        表头位于第 2 行（下标 1）时返回 (1, ["站点", "时间", "PM2.5", "PM10"])。
    """

    # 只扫描前 20 行：平台报表顶部可能有标题和说明，超过 20 行的“表头”不再视为有效位置
    for index, row in enumerate(matrix[:20]):
        headers = [normalize(value) for value in row]
        # 每个必需字段都在某列中出现才认作表头
        if all(any(key in header for header in headers) for key in required):
            return index, headers
    # 遍历完仍无命中，按调用方指定的异常类型报出缺哪些字段
    raise error_type(f"Excel 表头缺少字段：{'、'.join(required)}。")


def find_excel_column_index(
    headers: Sequence[str], keys: Sequence[str], *,
    error_type: type[Exception] = ValueError) -> int:
    """在已归一化的表头中从左到右查找，返回首个包含任一候选词的列下标。

    参数说明：
    - headers：normalize_official_header 处理后的表头列表。
    - keys：候选列名（如 ("站点", "站点名称")），命中任一词即返回该列。
    - error_type：找不到列时抛出的异常类型。

    返回示例：
        find_excel_column_index(["站点", "时间", "PM2.5"], ("PM2.5", "PM25")) == 2
    """

    # 从左往右先遇到先返回，避免“PM2.5”被更靠后的同前缀列覆盖
    for index, header in enumerate(headers):
        if any(key in header for key in keys):
            return index
    raise error_type(f"Excel 中找不到字段：{'/'.join(keys)}。")


def parse_hourly_time(value: object) -> datetime | None:
    """从时间单元格取前 4 个整数作为年、月、日、时并构造 datetime；不足 4 段或日期非法返回 None。

    参数说明：
    - value：报表时间列单元格内容（如 "2026-08-27 01:00"、"2026/8/27 1时" 或 datetime 对象）。
      分钟、秒即使存在也不参与统计；时标 01:00～07:00 原样解析为整点。

    返回示例：
        parse_hourly_time("2026-08-27 01:00") == datetime(2026, 8, 27, 1, 0)
        parse_hourly_time("合计") is None
    """

    # 用正则提取所有连续数字，兼容横线、斜杠、“时”等不同分隔写法
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    # 至少要有年、月、日、时四段才可构造时间，像“合计”这类文本直接返回 None 供调用方跳过
    if len(parts) < 4:
        return None
    try:
        # 2 月 30 日等非法日期由 datetime 校验；不合法同样返回 None
        return datetime(*parts[:4])
    except ValueError:
        return None
