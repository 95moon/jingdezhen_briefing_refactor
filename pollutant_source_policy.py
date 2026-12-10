"""Shared reviewed/raw source policy for pollutant statistics.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块集中定义"污染物统计用原始值(raw)还是审核值(reviewed)"的口径规则，
供 generate_daily_charts.py 等模块复用，保证各脚本对同一业务规则判断一致。

核心规则（每月跨月口径）：
  - 截止月（本月）恒用原始值；
  - 每月 1—9 日，上月整月也用原始值；
  - 每月 10 日起，上月及更早用审核值。
============================================================================
"""

from __future__ import annotations

from datetime import date, timedelta


PREVIOUS_MONTH_RAW_THROUGH_DAY = 9  # 上月原始值用到几号（每月9日；10日起上月改用审核）
Period = tuple[date, date]          # 类型别名：一个时间段 = (起始日, 结束日)


# [BEGINNER-GUIDE] 函数 split_reviewed_and_raw_periods()
# 作用：把一个统计区间拆成两段——前面的"审核段"(reviewed) 和后面的"原始段"(raw)，
#       拆分依据就是上面说的跨月口径规则。
# 谁调用：generate_daily_charts.py / generate_weekly_charts.py（计算台账完整性检查区间）。
# 输入：start_date 统计起始日；cutoff 统计截止日（通常=统计日）。
# 返回结果：元组 (reviewed段 或 None, raw段)；reviewed 段可能为 None（如1月本年内无审核段）。
def split_reviewed_and_raw_periods(
    start_date: date,   # 统计区间的起始日。
    cutoff: date,       # 统计区间的截止日（决定原始/审核的切换边界）。
) -> tuple[Period | None, Period]:
    """Split a range into reviewed history followed by raw recent data.

    The cutoff month always uses raw data.  On days 1-9, the whole previous
    month also remains raw; from day 10 onward, the previous month and older
    history use reviewed data.
    """
    # 步骤1：校验截止日不早于起始日。
    if cutoff < start_date:
        raise ValueError("统计截止日不能早于统计起始日。")

    # 步骤2：确定"原始段"的起始边界 raw_boundary——
    #        截止日在 1—9 日 → 上月整月也算原始（raw_boundary 回退到上月初）；
    #        截止日在 10 日及以后 → 只本月算原始（raw_boundary = 本月初）。
    month_start = cutoff.replace(day=1)
    if cutoff.day <= PREVIOUS_MONTH_RAW_THROUGH_DAY:
        raw_boundary = (month_start - timedelta(days=1)).replace(day=1)
    else:
        raw_boundary = month_start

    # 步骤3：原始段起点 = max(统计起始日, raw_boundary)（不早于 start_date）；
    #        审核段截止 = 原始段起点前一天。
    raw_start = max(start_date, raw_boundary)
    reviewed_end = raw_start - timedelta(days=1)
    # 步骤4：若审核段截止日早于统计起始日，说明本区间内没有审核段（返回 None）。
    reviewed = (
        (start_date, reviewed_end) if reviewed_end >= start_date else None
    )
    # 步骤5：返回 (审核段, 原始段)。
    return reviewed, (raw_start, cutoff)
