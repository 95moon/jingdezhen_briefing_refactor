"""污染物统计口径规则：统一按“本月用原始数据、每月10日起上月切为审核数据”切分日期区间。

统计截止日决定最后算哪一天，汇报日决定上月数据是否已到审核更新时间。例如同一份历史简报重做时应沿用原汇报日。
"""

from __future__ import annotations

# 标准库
from datetime import date, timedelta

# 每月 1～9 日发布时，上个月仍未完成平台终审，继续用原始数据；10 日及以后上个月切换为审核数据
PREVIOUS_MONTH_RAW_THROUGH_DAY = 9
Period = tuple[date, date]  # 一段闭区间日期：(起始日, 结束日)


def split_reviewed_and_raw_periods(
    start_date: date, cutoff: date, *, policy_date: date | None = None) -> tuple[Period | None, Period]:
    """把 [start_date, cutoff] 统计区间切成 (审核段, 原始段) 两段，供简报、日图、周图共用。

    - policy_date（发布日）：用来判断发报当天是否已满 10 号（通常为 cutoff + 1 天）；不传则默认按 cutoff 判断。
    - 审核段可能为 None（例如 1 月份整月都还在用原始数据时，没有更早的审核段）。

    示例 1（8月9日发布 8月8日数据，未到10号，7月仍归原始段）：
        split_reviewed_and_raw_periods(date(2026, 1, 1), date(2026, 8, 8), policy_date=date(2026, 8, 9))
        -> ((date(2026, 1, 1), date(2026, 6, 30)), (date(2026, 7, 1), date(2026, 8, 8)))
    示例 2（8月10日发布 8月9日数据，已到10号，7月切入审核段）：
        split_reviewed_and_raw_periods(date(2026, 1, 1), date(2026, 8, 9), policy_date=date(2026, 8, 10))
        -> ((date(2026, 1, 1), date(2026, 7, 31)), (date(2026, 8, 1), date(2026, 8, 9)))
    """

    if cutoff < start_date:
        raise ValueError("统计截止日不能早于统计起始日。")

    # ── 1/2 判断原始数据从哪个月 1 号开始（10号及以后从本月1号起算，9号及以前退到上月1号） ──
    month_start = cutoff.replace(day=1)
    decision_date = policy_date or cutoff
    # 若月底最后一天的数据在次月1日发布（decision_date 跨月），仍按 cutoff 所在月按“未过10号”处理
    if decision_date.replace(day=1) == month_start and decision_date.day > PREVIOUS_MONTH_RAW_THROUGH_DAY:
        raw_boundary = month_start
    else:
        raw_boundary = (month_start - timedelta(days=1)).replace(day=1)

    # ── 2/2 切出原始段 [raw_start, cutoff] 与前面的审核段 [start_date, reviewed_end] ──
    raw_start = max(start_date, raw_boundary)
    reviewed_end = raw_start - timedelta(days=1)
    reviewed_date_range = (start_date, reviewed_end) if reviewed_end >= start_date else None
    return reviewed_date_range, (raw_start, cutoff)
