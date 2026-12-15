# 导读：污染物统计口径规则模块，统一按“本月原始、每月10日起上月切审核”切分日期区间。
"""Shared reviewed/raw source policy for pollutant statistics."""

from __future__ import annotations

from datetime import date, timedelta


PREVIOUS_MONTH_RAW_THROUGH_DAY = 9
Period = tuple[date, date]


# ── 调用者给出区间，返回审核与原始区间。明确月初与可空审核段 ──
# [周图导航·日期口径] 周图传入日历日期范围；本函数划分应该读取的审核段和原始段。
def split_reviewed_and_raw_periods(
    start_date: date,
    cutoff: date,
    *,
    policy_date: date | None = None,
) -> tuple[Period | None, Period]:
    """Split a range into reviewed history followed by raw recent data.

    The cutoff month always uses raw data.  On days 1-9, the whole previous
    month also remains raw; from day 10 onward, the previous month and older
    history use reviewed data.
    """
    if cutoff < start_date:
        raise ValueError("统计截止日不能早于统计起始日。")

    month_start = cutoff.replace(day=1)
    decision_date = policy_date or cutoff
    # 月末数据次日发布时，仍按统计截止日所在月确定本次累计范围。
    if (
        decision_date.replace(day=1) == month_start
        and decision_date.day > PREVIOUS_MONTH_RAW_THROUGH_DAY
    ):
        raw_boundary = month_start
    else:
        raw_boundary = (month_start - timedelta(days=1)).replace(day=1)

    raw_start = max(start_date, raw_boundary)
    reviewed_end = raw_start - timedelta(days=1)
    reviewed_date_range = (
        (start_date, reviewed_end) if reviewed_end >= start_date else None
    )
    return reviewed_date_range, (raw_start, cutoff)
