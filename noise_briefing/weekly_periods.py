"""一份周报可能需要多段噪声报表。这里根据日期划分查询区间并确定文件名，让下载和离线查找使用相同的日期。"""

# 导读：每周噪声达标率表的日期区间与正式材料文件名。
from datetime import date, timedelta


# ── 审核段先行，末两天用原始段。年初可能只有一段。周图和噪声下载共同依赖 ──
# [周图导航·噪声日期] 周图和噪声下载共用：为审核段及末两日原始段生成日期和归档文件名。
def build_weekly_noise_report_segments(cutoff: date) -> list[tuple[str, str, date, date]]:
    """按截止日切分周图噪声的审核段和原始段。"""

    year_start = date(cutoff.year, 1, 1)
    reviewed_end = cutoff - timedelta(days=2)
    raw_start = max(year_start, cutoff - timedelta(days=1))
    noise_report_segments = []
    # 年初前两天只有原始段，不生成空的审核段。
    if reviewed_end >= year_start:
        noise_report_segments.append((
            "审核",
            f"噪声日均值_审核_本年截至末两日前_{year_start}至{reviewed_end}.xlsx",
            year_start,
            reviewed_end,
        ))
    noise_report_segments.append((
        "原始",
        f"噪声日均值_原始_本年末两日_{raw_start}至{cutoff}.xlsx",
        raw_start,
        cutoff,
    ))
    return noise_report_segments
