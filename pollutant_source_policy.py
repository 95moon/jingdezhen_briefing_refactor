"""兼容转发入口：污染物统计口径规则已迁移到 jingdezhen_air.config.policy。"""

from jingdezhen_air.config.policy import (
    PREVIOUS_MONTH_RAW_THROUGH_DAY,
    Period,
    split_reviewed_and_raw_periods,
)

__all__ = [
    "PREVIOUS_MONTH_RAW_THROUGH_DAY",
    "Period",
    "split_reviewed_and_raw_periods",
]
