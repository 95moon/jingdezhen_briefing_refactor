"""汇报当天平台可能还没有最新日报。先确定能用到的最后一天，再按考核周期计算查询范围，日报与周图共用这些日期规则。"""

# 导读：噪声日报与周图共用的报表日期和数值规则。
from datetime import date, timedelta
import math
import re


# ── 上年同日按日历对照，闰日在平年取二月末 ──
def previous_noise_cutoff(cutoff: date) -> date:
    """推算上年截止日并处理闰日。

    例如 2024 年 2 月 29 日在上年没有同月同日，对照日期取 2023 年 2 月 28 日。
    """
    if cutoff.month == 2 and cutoff.day == 29:
        return date(cutoff.year - 1, 2, 28)
    return cutoff.replace(year=cutoff.year - 1)


# ── 12 月 31 日以后没有上年后续天数，不下载也不要求对应文件 ──
def previous_noise_assessment_range(cutoff: date) -> tuple[date, date] | None:
    """确定上年考核区间，无有效日期时返回 None。"""
    previous_start = previous_noise_cutoff(cutoff) + timedelta(days=1)
    previous_end = date(cutoff.year - 1, 12, 31)
    return (previous_start, previous_end) if previous_start <= previous_end else None


# ── 只识别完整数值及历史报表已确认的 R 标记 ──
def parse_noise_level(value: object) -> float | None:
    """识别带允许标记的有限声级值。"""
    if isinstance(value, str):
        matched = re.fullmatch(r"([+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+))(?:\s*[(（]R[)）])?", value.strip())
        if matched is None:
            return None
        value = matched.group(1)
    elif not isinstance(value, (int, float)) or isinstance(value, bool):
        return None
    try:
        level = float(value)
    except OverflowError:
        return None
    return level if math.isfinite(level) else None



# ── 下载验证与日报读取使用相同的站点和夜间达标字段 ──
def find_station_daily_header(rows: list[tuple]) -> tuple[int, list[str]] | None:
    """按必需字段定位站点日报表头并检查重名。"""
    aliases = {"站点名称": "站点", "时间": "数据时间", "日期": "数据时间"}
    required = {"站点", "数据时间", "夜间等效声级是否达标"}
    for index, row in enumerate(rows[:20]):
        headers = [str(value or "").strip() for value in row]
        headers = [aliases.get(header, header) for header in headers]
        if required.issubset(headers) and all(headers.count(header) == 1 for header in required):
            return index, headers
    return None
