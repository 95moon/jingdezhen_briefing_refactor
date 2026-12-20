# 导读：每日五图纯计算模块，复现模板修约、同比差值、累计排名与当日城市日值行组装。
"""每日五图纯计算：修约、同比差值、累计排名与当日城市日值行组装。

从 _round_one_half_up() 看模板如何按 Excel 规则保留一位小数，再看 build_accumulation_rows_from_daily() 怎样汇总累计指标。
核对结果时要同时检查统计起止日期、参与修约的数值精度和上年同期基准行。

示例：build_daily_rows({"景德镇市": {date(2026, 8, 27): {"pm25": 28.0, "o3": 118.0, "aqi": 64.0}}}, target_date=date(2026, 8, 27))
→ 返回 [{"city": "景德镇市", "pm25": 28.0, "o3": 118.0, "aqi": 64.0}, ...]（其余 10 个设区市各一行）。
只依赖标准库与 jingdezhen_air.portal.parsers 的城市对照表、数值解析和异常，不读写文件、不访问网络。

功能区目录（与下方 # ── 1/2 ～ 2/2 ── 一一对应）：
- 1/2 修约、累计与差值区：四个修约/同比/差值工具、累计指标汇总 build_accumulation_rows_from_daily()、整数化 _decimal_to_number() 与景德镇-赣州累计差值 build_jingdezhen_ganzhou_pm25_difference()
- 2/2 当日城市日值行区：build_daily_rows()（按 CITY_NAMES 顺序取目标日 PM2.5、O3、AQI）
"""

from __future__ import annotations

from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_EVEN, ROUND_HALF_UP

# portal/parsers.py 提供 11 个设区市对照表、带标数值解析和日报异常类型。
from jingdezhen_air.portal.parsers import CITY_NAMES, DailyChartError, parse_flagged_number

# ── 1/2 修约、累计与差值区（模板公式复现） ──
def _round_one_half_up(value: Decimal) -> float:
    """按 Excel 保留1位小数的五入规则把 Decimal 换成 float。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def _round_pm25_mean(value: Decimal) -> float:
    """复现原模板 PM2.5 均值的“五成双”修约公式。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_EVEN))


def _percentage_change_one(current: float, prior: float) -> float:
    """使用已显示的一位小数计算同比，并按 Excel 规则保留1位。"""
    current_decimal = Decimal(str(current))
    prior_decimal = Decimal(str(prior))
    if prior_decimal == 0:
        raise DailyChartError("同比对比值不能为0。")
    value = (current_decimal / prior_decimal - Decimal("1")) * Decimal("100")
    return _round_one_half_up(value)


def _difference_one(current: float, prior: float) -> float:
    """计算两项一位小数指标的差值，并按 Excel 规则保留1位。"""
    return _round_one_half_up(Decimal(str(current)) - Decimal(str(prior)))


def build_accumulation_rows_from_daily(
    daily: dict[str, dict[date, dict[str, float | None]]],
    prior_new_standard_rows: list[dict[str, float | int | str]], *, start_date: date, end_date: date
) -> list[dict[str, float | int | str]]:
    """复现原 Excel 的累计表计算链。

    当前期：
    - PM2.5 为城市日均有效值（>0）的算术平均，按五成双修约至1位；
    - 优良率为 AQI<=100 的天数除以区间日历天数；
    - 污染天数为 AQI>100 的天数。

    上年同期：
    - 使用新标准剔沙审核报表的“基础值”，与本年保持同一评价标准。

    “daily”应已经由长期台账按审核段和原始段生成；每月1—9日原始段
    从上月1日开始，每月10日起从本月1日开始。
    """
    if end_date < start_date:
        raise DailyChartError("累计统计结束日期不能早于开始日期。")
    prior_by_city = {
        str(row["city"]): row for row in prior_new_standard_rows
    }
    missing_prior = sorted(set(CITY_NAMES.values()) - set(prior_by_city))
    if missing_prior:
        raise DailyChartError(
            f"上年同期新标准剔沙报表缺少地区：{'、'.join(missing_prior)}。"
        )
    day_count = (end_date - start_date).days + 1
    expected_dates = [
        start_date + timedelta(days=offset) for offset in range(day_count)
    ]
    rows: list[dict[str, float | int | str]] = []
    for city in CITY_NAMES.values():
        city_daily = daily.get(city, {})
        missing_dates = [day for day in expected_dates if day not in city_daily]
        if missing_dates:
            sample = "、".join(day.isoformat() for day in missing_dates[:3])
            suffix = "等" if len(missing_dates) > 3 else ""
            raise DailyChartError(
                f"{city}在累计区间缺少城市日均数据：{sample}{suffix}。"
            )
        pm25_values: list[Decimal] = []
        good_days = 0
        pollution_days = 0
        for day in expected_dates:
            record = city_daily[day]
            pm25 = record.get("pm25")
            aqi = record.get("aqi")
            if pm25 is not None and float(pm25) > 0:
                pm25_values.append(Decimal(str(pm25)))
            if aqi is not None and float(aqi) > 0:
                if float(aqi) <= 100:
                    good_days += 1
                else:
                    pollution_days += 1
        if not pm25_values:
            raise DailyChartError(
                f"{city}在 {start_date} 至 {end_date} 没有有效 PM2.5 日均值。"
            )
        pm25_mean = sum(pm25_values, Decimal("0")) / Decimal(len(pm25_values))
        good_rate = Decimal(good_days) * Decimal("100") / Decimal(day_count)
        prior = prior_by_city[city]
        prior_pm25 = parse_flagged_number(prior.get("pm25_current"))
        prior_good = parse_flagged_number(prior.get("good_current"))
        if prior_pm25 is None or prior_good is None:
            raise DailyChartError(
                f"上年同期新标准剔沙报表中“{city}”的数据无效。"
            )
        current_pm25 = _round_pm25_mean(pm25_mean)
        prior_pm25_value = float(prior_pm25)
        current_good = _round_one_half_up(good_rate)
        prior_good_value = float(prior_good)
        rows.append(
            {
                "city": city,
                "pm25_current": current_pm25,
                "pm25_prior": prior_pm25_value,
                "pm25_growth": _percentage_change_one(
                    current_pm25, prior_pm25_value
                ),
                "good_current": current_good,
                "good_prior": prior_good_value,
                "good_change": _difference_one(current_good, prior_good_value),
                "pollution_days": pollution_days,
            }
        )
    # 原模板江西省行不是直接取报表，而是对11个设区市结果求平均；
    # 污染天数则为11市污染天数之和。
    city_count = Decimal(len(rows))
    province = {
        "city": "江西省",
        "pm25_current": _round_one_half_up(
            sum(Decimal(str(row["pm25_current"])) for row in rows) / city_count
        ),
        "pm25_prior": _round_one_half_up(
            sum(Decimal(str(row["pm25_prior"])) for row in rows) / city_count
        ),
        "good_current": _round_one_half_up(
            sum(Decimal(str(row["good_current"])) for row in rows) / city_count
        ),
        "good_prior": _round_one_half_up(
            sum(Decimal(str(row["good_prior"])) for row in rows) / city_count
        ),
        "pollution_days": sum(int(row["pollution_days"]) for row in rows),
    }
    province["pm25_growth"] = _percentage_change_one(
        float(province["pm25_current"]), float(province["pm25_prior"])
    )
    province["good_change"] = _difference_one(
        float(province["good_current"]), float(province["good_prior"])
    )
    rows.append(province)
    return rows


def _decimal_to_number(value: Decimal) -> int | float:
    """组装比较结果时把整值转成整数，非整值保留小数。

    示例：_decimal_to_number(Decimal("12.0")) 返回 12（int）；
    _decimal_to_number(Decimal("12.5")) 返回 12.5（float）。
    """
    integral = value.to_integral_value()
    return int(integral) if value == integral else float(value)


def build_jingdezhen_ganzhou_pm25_difference(
    daily: dict[str, dict[date, dict[str, float | None]]], *, start_date: date, end_date: date
) -> dict[str, object]:
    """复现模板 Q4：景德镇年累计 PM2.5 总量减赣州累计总量。"""
    totals: dict[str, Decimal] = {}
    for city in ("景德镇市", "赣州市"):
        city_daily = daily.get(city, {})
        values: list[Decimal] = []
        for offset in range((end_date - start_date).days + 1):
            day = start_date + timedelta(days=offset)
            record = city_daily.get(day)
            if record is None:
                raise DailyChartError(
                    f"{city}缺少{day.isoformat()}城市日均数据，无法计算累计差值。"
                )
            pm25 = record.get("pm25")
            if pm25 is not None and float(pm25) > 0:
                values.append(Decimal(str(pm25)))
        if not values:
            raise DailyChartError(f"{city}没有有效PM2.5日均值，无法计算累计差值。")
        totals[city] = sum(values, Decimal("0"))
    difference = totals["景德镇市"] - totals["赣州市"]
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "formula": "景德镇市PM2.5年累计总量-赣州市PM2.5年累计总量",
        "jingdezhen_total": _decimal_to_number(totals["景德镇市"]),
        "ganzhou_total": _decimal_to_number(totals["赣州市"]),
        "difference": _decimal_to_number(difference),
    }

# ── 2/2 当日城市日值行区（按目标日组装城市指标行） ──
def build_daily_rows(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
) -> list[dict[str, float | str]]:
    """组装目标日城市指标行。"""
    rows: list[dict[str, float | str]] = []
    for city in CITY_NAMES.values():
        record = daily.get(city, {}).get(target_date)
        if (
            record is None
            or record["pm25"] is None
            or record["o3"] is None
            or record["aqi"] is None
        ):
            raise DailyChartError(f"{city}缺少 {target_date} 的 PM2.5、O3 或 AQI 日均值。")
        rows.append(
            {
                "city": city,
                "pm25": float(record["pm25"]),
                "o3": float(record["o3"]),
                "aqi": float(record["aqi"]),
            }
        )
    return rows
