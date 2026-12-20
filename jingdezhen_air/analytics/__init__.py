"""简报纯计算子包：重导出城市统计、排名、修约与简报文案拼装。

简报已经取得城市日值后，从这里导入计算和排名函数。修改修约规则时请看 briefing_metrics.py。
"""

# analytics/briefing_metrics.py 计算城市指标、排名并生成回顾文字。
from jingdezhen_air.analytics.briefing_metrics import (
    CitySummary,
    aqi_category,
    build_recap_and_county_text,
    calculate_summaries,
    current_year_source_periods,
    format_city_recap_sentence,
    format_concentration,
    make_county_section,
    rank_eq,
    round_excel_one,
    round_pm25_mean,
)

__all__ = [
    "CitySummary",
    "aqi_category",
    "build_recap_and_county_text",
    "calculate_summaries",
    "current_year_source_periods",
    "format_city_recap_sentence",
    "format_concentration",
    "make_county_section",
    "rank_eq",
    "round_excel_one",
    "round_pm25_mean",
]
