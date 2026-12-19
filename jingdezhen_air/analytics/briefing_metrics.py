# 导读：简报纯计算模块，负责城市年度统计、省内排名、数值修约与回顾/区县文案拼装。
"""简报纯计算：城市年度统计、省内排名、数值修约与回顾/区县文案拼装。

只依赖标准库、jingdezhen_air.config.policy 与 jingdezhen_air.portal.parsers 的纯数据结构和异常，
不读写文件、不访问网络，供简报主流程和测试共同调用。

功能区目录（与下方 # ── 1/4 ～ 4/4 ── 一一对应）：
- 1/4 统计模型与修约工具区：CitySummary 数据类、rank_eq()、均值修约与空气等级判定
- 2/4 数据来源区间区：current_year_source_periods()（拆分审核段与原始段日期范围）
- 3/4 城市指标汇总区：calculate_summaries()（算全市与各设区市指标及省内排名）
- 4/4 简报文案拼装区：format_concentration()、城市回顾与区县段成稿函数
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, ROUND_HALF_EVEN, ROUND_HALF_UP
from typing import Iterable

from jingdezhen_air.config.policy import split_reviewed_and_raw_periods
from jingdezhen_air.portal.parsers import (
    CITY_NAMES,
    BriefingError,
    CountySummary,
    Observation,
)

# ── 1/4 统计模型与修约工具区（CitySummary、排名与空气等级） ──
@dataclass
class CitySummary:
    """单个设区市的简报统计结果：当日与年累计指标、有效天数、优良天数和三项全省排名。

    - 标识：city_code 为 6 位城市代码（如 "360200"），city 为城市名（如 "景德镇市"）。
    - 覆盖：row_count 为原始观测行数，first_date / last_date 为首末日期字符串（如 "2026-01-01"）。
    - 计数：pm25_valid_days / aqi_valid_days 为正值有效天数，good_days 为 AQI 在 1～100 的天数。
    - 指标：target_pm25 / target_aqi 为截止日日均值，annual_pm25_mean 为年均值（保留一位），
      good_rate 为优良天数比例百分数（保留一位）。
    - 排名：target_pm25_rank、annual_pm25_rank 按数值升序，good_rate_rank 按数值降序，默认 0 待填。

    示例：CitySummary(city_code="360200", city="景德镇市", row_count=239, first_date="2026-01-01",
    last_date="2026-08-27", pm25_valid_days=239, aqi_valid_days=239, good_days=238, target_pm25=28.0,
    target_aqi=64.0, annual_pm25_mean=24.6, good_rate=99.6, target_pm25_rank=2, annual_pm25_rank=2,
    good_rate_rank=1)。
    """

    city_code: str
    city: str
    row_count: int
    first_date: str
    last_date: str
    pm25_valid_days: int
    aqi_valid_days: int
    good_days: int
    target_pm25: float
    target_aqi: float
    annual_pm25_mean: float
    good_rate: float
    target_pm25_rank: int = 0
    annual_pm25_rank: int = 0
    good_rate_rank: int = 0


def rank_eq(value: float, peers: Iterable[float], *, ascending: bool = True) -> int:
    """实现 Excel RANK.EQ：并列值名次相同，后续名次留空档。

    - value：待排名数值，例如景德镇市 PM2.5 日均值 28.0。
    - peers：同组全部参评数值（含 value 本身），例如 [28.0, 21.0, 35.0]。
    - ascending：True 表示数值越小名次越靠前（PM2.5 用），False 表示越大越靠前（优良率用）。
    返回：1 开始的整数名次。
    示例：rank_eq(21.0, [28.0, 21.0, 35.0]) 返回 1；
    rank_eq(99.5, [98.0, 99.5, 99.5], ascending=False) 返回 1。
    """
    if ascending:  # 浓度类指标数值越小越好：比它小的个数就是排在它前面的数量
        return 1 + sum(peer < value for peer in peers)
    # 优良率类指标数值越大越好：改成统计比它大的个数。
    return 1 + sum(peer > value for peer in peers)


def round_pm25_mean(values: list[float]) -> float:
    """按原 Excel 模板的“五成双”规则把 PM2.5 均值修约到一位小数。

    - values：有效 PM2.5 正日值列表，例如 [24.6, 21.3, 28.0]。
    返回：保留一位小数的 float；空列表抛出 ValueError("PM2.5 有效值不能为空。")。
    示例：round_pm25_mean([0.25, 0.25]) 返回 0.2（0.25 的中间值向偶数位修约）；
    round_pm25_mean([23.0, 24.0]) 返回 23.5。
    """
    if not values:  # 没有有效值不能硬算均值，直接报错更清楚
        raise ValueError("PM2.5 有效值不能为空。")
    decimals = [Decimal(str(value)) for value in values]  # 用字符串构造 Decimal，避免二进制浮点误差
    pm25_mean = sum(decimals, Decimal("0")) / Decimal(len(decimals))
    return float(pm25_mean.quantize(Decimal("0.1"), rounding=ROUND_HALF_EVEN))  # 遇 0.05 这类中间值向偶数位靠


def round_excel_one(value: Decimal) -> float:
    """复现 Excel ROUND(value, 1)，用于优良率等普通四舍五入到一位小数。

    - value：Decimal 数值，例如 Decimal("98.85")。
    返回：四舍五入到一位小数的 float。
    示例：round_excel_one(Decimal("98.85")) 返回 98.9；round_excel_one(Decimal("94.35")) 返回 94.4。
    """
    # ROUND_HALF_UP 就是常见的四舍五入，和 Excel ROUND(value,1) 保持一致。
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def aqi_category(aqi: float) -> str:
    """把 AQI 数值映射为空气质量等级文字。

    - aqi：空气质量指数，例如 64。
    返回：0～50 为“优”，51～100 为“良”，101～150 为“轻度污染”，151～200 为“中度污染”，
    201～300 为“重度污染”，300 以上为“严重污染”。
    示例：aqi_category(50) 返回 "优"；aqi_category(64) 返回 "良"；aqi_category(101) 返回 "轻度污染"。
    """
    if aqi <= 50:  # 0～50 为优
        return "优"
    if aqi <= 100:  # 51～100 为良
        return "良"
    if aqi <= 150:  # 101～150 为轻度污染
        return "轻度污染"
    if aqi <= 200:  # 151～200 为中度污染
        return "中度污染"
    if aqi <= 300:  # 201～300 为重度污染
        return "重度污染"
    return "严重污染"  # 超过 300 一律按最高等级处理


# ── 2/4 数据来源区间区（拆分审核段与原始段日期） ──
def current_year_source_periods(
    end_date: date,
    *,
    policy_date: date | None = None,
) -> tuple[tuple[date, date] | None, tuple[date, date]]:
    """返回简报累计值的（审核段, 原始段）日期区间。

    - end_date：统计截止日，例如 date(2026, 8, 9)。
    - policy_date：发布日，用来判断是否已满每月 10 日，例如 date(2026, 8, 10)；不传则按 end_date 判断。
    返回：(审核段或 None, 原始段)；本月始终使用原始，每月 1—9 日上月整月也使用原始，
    每月 10 日起上月及更早使用审核。
    示例：current_year_source_periods(date(2026, 8, 9), policy_date=date(2026, 8, 10))
    返回 ((date(2026, 1, 1), date(2026, 7, 31)), (date(2026, 8, 1), date(2026, 8, 9)))。
    """
    # 本年累计固定从 1 月 1 日算起，再按发布日切出审核段和原始段。
    return split_reviewed_and_raw_periods(
        date(end_date.year, 1, 1), end_date, policy_date=policy_date,
    )


# ── 3/4 城市指标汇总区（算各市指标与省内排名） ──
def calculate_summaries(
    records: dict[str, list[Observation]],
    *,
    start_date: date,
    end_date: date,
) -> list[CitySummary]:
    """核对城市和日期覆盖，算出各市指标后再做省内排名。

    - records：城市代码到观测列表的映射，例如 {"360200": [Observation(date(2026, 8, 27), 28.0, 64.0)]}。
    - start_date / end_date：统计起止日，例如 date(2026, 1, 1) / date(2026, 8, 27)。
    返回：按 CITY_NAMES 顺序排列的 CitySummary 列表；缺少设区市、日期重复或缺失、
    截止日 PM2.5 或 AQI 缺失或非正值时抛出 BriefingError。
    示例：11 个设区市 239 天齐全、景德镇市 2026-08-27 日均值 28.0 与 64.0 时，
    对应 CitySummary 的 target_pm25=28.0、target_aqi=64.0、good_rate=99.6，名次随后填入。
    """
    # ── 1/3 核对 11 个设区市齐全，并确定应有自然天数 ──
    if set(records) != set(CITY_NAMES):  # 少一个市就无法做全省 11 市排名，必须停下
        missing = [CITY_NAMES[code] for code in CITY_NAMES if code not in records]
        raise BriefingError(f"导出数据缺少设区市：{','.join(missing)}。")
    expected_days = (end_date - start_date).days + 1  # 起止两天都算，所以差值加 1
    summaries: list[CitySummary] = []

    # ── 2/3 逐市核对日期覆盖，计算日均、年均与优良率 ──
    for code, name in CITY_NAMES.items():
        city_records = records[code]
        date_counts: dict[date, int] = defaultdict(int)
        for observation in city_records:
            date_counts[observation.observation_date] += 1
        duplicate_dates = [day for day, count in date_counts.items() if count != 1]  # 同一天多条记录说明导出重复
        if duplicate_dates:
            raise BriefingError(f"{name}存在重复日期，已停止计算。")
        if len(date_counts) != expected_days:  # 天数对不上多是当天汇总未完成或某天漏数
            raise BriefingError(
                f"{name}应有 {expected_days} 个日期，实际只有 {len(date_counts)} 个；"
                "可能尚未完成当日汇总。"
            )
        # 年均 PM2.5 只统计大于 0 的日值，0 与空值都按缺失处理。
        pm25_values = [
            item.pm25
            for item in city_records
            if item.pm25 is not None and item.pm25 > 0
        ]
        # 优良天数同样只看大于 0 的 AQI，避免把缺失日算进分母以外。
        aqi_values = [
            item.aqi
            for item in city_records
            if item.aqi is not None and item.aqi > 0
        ]
        # 截止日必须恰好一条记录，多一条或少一条都不能确定当日值。
        target_rows = [item for item in city_records if item.observation_date == end_date]
        if len(target_rows) != 1:
            raise BriefingError(f"{name}缺少截止日 {end_date} 的唯一日均值。")
        target = target_rows[0]
        # 截止日 PM2.5 或 AQI 缺失、为 0 或负值，都说明当天数据还没形成。
        if (
            target.pm25 is None
            or target.aqi is None
            or target.pm25 <= 0
            or target.aqi <= 0
        ):
            raise BriefingError(f"{name}在 {end_date} 的 PM2.5 或 AQI 尚未形成有效值。")
        # 截止日已有正值，所以同样筛正值的两个年度列表一定非空。
        good_days = sum(aqi <= 100 for aqi in aqi_values)  # AQI 在 1～100 之间记一个优良天
        # 单市指标算完先存列表，全省名次要等 11 个市都算完再填。
        summaries.append(
            CitySummary(
                city_code=code,
                city=name,
                row_count=len(city_records),
                first_date=min(item.observation_date for item in city_records).isoformat(),
                last_date=max(item.observation_date for item in city_records).isoformat(),
                pm25_valid_days=len(pm25_values),
                aqi_valid_days=len(aqi_values),
                good_days=good_days,
                target_pm25=target.pm25,
                target_aqi=target.aqi,
                annual_pm25_mean=round_pm25_mean(pm25_values),
                good_rate=round_excel_one(
                    Decimal(good_days) * Decimal("100") / Decimal(expected_days)
                ),
            )
        )

    # ── 3/3 汇总全部城市结果后计算三项全省排名 ──
    # 三项排名都在同一批修约后数值之间比较。
    daily_peers = [item.target_pm25 for item in summaries]
    annual_peers = [item.annual_pm25_mean for item in summaries]
    good_rate_peers = [item.good_rate for item in summaries]
    for item in summaries:
        item.target_pm25_rank = rank_eq(item.target_pm25, daily_peers, ascending=True)  # PM2.5 越小排名越靠前
        item.annual_pm25_rank = rank_eq(item.annual_pm25_mean, annual_peers, ascending=True)  # 年均值同样升序
        item.good_rate_rank = rank_eq(item.good_rate, good_rate_peers, ascending=False)  # 优良率越大排名越靠前
    return summaries


# ── 4/4 简报文案拼装区（浓度文字、城市回顾与区县段落） ──
def format_concentration(value: float) -> str:
    """按数值是否含小数格式化浓度。

    - value：浓度数值（微克/立方米），例如 28.0 或 24.6。
    返回：整数时不含小数点，含小数时去掉多余尾零。
    示例：format_concentration(28.0) 返回 "28"；format_concentration(24.6) 返回 "24.6"。
    """
    # 整数值转 int 去掉 .0；含小数时用 :g 去掉多余尾零（如 24.60 变 24.6）。
    return str(int(value)) if value.is_integer() else f"{value:g}"


def format_city_recap_sentence(target: CitySummary) -> str:
    """将浓度、排名和空气等级组织成“空气质量回顾”的城市整句。

    - target：景德镇市的 CitySummary，例如 target_pm25=8.0、target_aqi=42.0、target_pm25_rank=2、
      annual_pm25_mean=21.6、annual_pm25_rank=2、good_rate=98.7、good_rate_rank=1。
    返回：以“昨天全市空气质量为…”开头的中文句子，含日均值、年均值和优良率三项全省排名。
    示例：上述 target 返回“昨天全市空气质量为优。PM2.5日均值8微克/立方米，全省排名第2，
    年均值21.6微克/立方米，全省排名第2；年优良天数比例98.7%，全省排名第1。”。
    """
    pm25_text = format_concentration(target.target_pm25)
    return (
        f"昨天全市空气质量为{aqi_category(target.target_aqi)}。"
        f"PM2.5日均值{pm25_text}微克/立方米，全省排名第{target.target_pm25_rank}，"
        f"年均值{target.annual_pm25_mean:.1f}微克/立方米，"
        f"全省排名第{target.annual_pm25_rank}；"
        f"年优良天数比例{target.good_rate:.1f}%，全省排名第{target.good_rate_rank}。"
    )


def make_county_section(counties: list[CountySummary]) -> str:
    """把区县统计排列为简报“县（市、区）排名”段落。

    - counties：按排名升序排列的 CountySummary 列表，例如
      [CountySummary(rank=1, county="昌江区", pm25=8.0), CountySummary(rank=2, county="浮梁县", pm25=9.0)]。
    返回：首行标题加逐行“名次、区县：浓度微克/立方米”的换行文本。
    示例：单条 CountySummary(rank=1, county="昌江区", pm25=8.0) 时返回
    "二、昨日PM2.5县（市、区）排名\n1、昌江区：8微克/立方米"。
    """
    lines = ["二、昨日PM2.5县（市、区）排名"]
    lines.extend(
        f"{item.rank}、{item.county}：{format_concentration(item.pm25)}微克/立方米"
        for item in counties
    )
    return "\n".join(lines)


def build_recap_and_county_text(sentence: str, counties: list[CountySummary]) -> str:
    """合并城市回顾整句与区县段落为完整简报正文。

    - sentence：format_city_recap_sentence 的返回值，例如 "昨天全市空气质量为优。"。
    - counties：按排名升序排列的 CountySummary 列表，例如 [CountySummary(rank=1, county="昌江区", pm25=8.0)]。
    返回："一、空气质量回顾" 标题、回顾句、空行、区县段落依次拼接的字符串。
    示例：build_recap_and_county_text("昨天全市空气质量为优。", counties) 返回
    "一、空气质量回顾\n昨天全市空气质量为优。\n\n二、昨日PM2.5县（市、区）排名\n1、昌江区：8微克/立方米"。
    """
    return f"一、空气质量回顾\n{sentence}\n\n{make_county_section(counties)}"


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
