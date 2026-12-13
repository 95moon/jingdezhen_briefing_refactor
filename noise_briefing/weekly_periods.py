# 导读：每周噪声达标率表的日期区间与正式材料文件名。
from datetime import date, timedelta


def weekly_noise_segments(cutoff: date) -> list[tuple[str, str, date, date]]:
    year_start = date(cutoff.year, 1, 1)
    reviewed_end = cutoff - timedelta(days=2)
    raw_start = max(year_start, cutoff - timedelta(days=1))
    segments = []
    # 年初前两天只有原始段，不生成空的审核段。
    if reviewed_end >= year_start:
        segments.append((
            "审核",
            f"噪声日均值_审核_本年截至末两日前_{year_start}至{reviewed_end}.xlsx",
            year_start,
            reviewed_end,
        ))
    segments.append((
        "原始",
        f"噪声日均值_原始_本年末两日_{raw_start}至{cutoff}.xlsx",
        raw_start,
        cutoff,
    ))
    return segments
