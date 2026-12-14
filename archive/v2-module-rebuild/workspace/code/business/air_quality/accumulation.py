"""城市累计统计：年累计和月累计使用同一套计算，只传入不同起止日。

这里接收已经选好来源、完成必要人工修正的日数据，以及上年同期报表值。
这里不登录、不读取文件、不改台账、不写Excel，也不决定审核/原始口径。
"""
from __future__ import annotations

from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_EVEN, ROUND_HALF_UP
from typing import Callable, Iterable


def round_one_half_up(value: Decimal) -> float:
    """保留一位小数，恰好处在中间时向远离零的方向修约。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def round_pm25_mean(value: Decimal) -> float:
    """保留原模板的“五成双”：9.25变9.2，9.35变9.4。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_EVEN))


def percentage_change_one(
    current: float, prior: float, *, error_type: type[Exception]
) -> float:
    """用已经显示的一位小数算同比；对比值为零时保留旧程序的报错。"""
    current_decimal = Decimal(str(current))
    prior_decimal = Decimal(str(prior))
    if prior_decimal == 0:
        raise error_type("同比对比值不能为0。")
    value = (current_decimal / prior_decimal - Decimal("1")) * Decimal("100")
    return round_one_half_up(value)


def difference_one(current: float, prior: float) -> float:
    """优良率变化算的是相减，结果单位是百分点。"""
    return round_one_half_up(Decimal(str(current)) - Decimal(str(prior)))


def build_accumulation_statistics(
    daily: dict[str, dict[date, dict[str, float | None]]],
    prior_new_standard_rows: list[dict[str, float | int | str]],
    *,
    start_date: date,
    end_date: date,
    city_order: Iterable[str],
    parse_reference_number: Callable[[object], float | None],
    error_type: type[Exception],
) -> list[dict[str, float | int | str]]:
    """返回每个城市和江西省各一行的累计结果，不修改传入的数据。

    daily[城市][日期]保存pm25、aqi等日值。
    city_order由调用者传入，保持旧表里的城市顺序。
    parse_reference_number是调用者原有的数字读取函数：这里调用它解析
    上年同期报表值，保持旧程序对带标记数字的处理方式。
    error_type是调用者原来的错误类型，让外层仍能按原方式处理错误。
    """
    if end_date < start_date:
        raise error_type("累计统计结束日期不能早于开始日期。")
    cities = tuple(city_order)
    prior_by_city = {str(row["city"]): row for row in prior_new_standard_rows}
    missing_prior = sorted(set(cities) - set(prior_by_city))
    if missing_prior:
        raise error_type(f"上年同期新标准剔沙报表缺少地区：{'、'.join(missing_prior)}。")

    # 两端日期都计入天数。优良率继续使用这个日历天数作分母。
    day_count = (end_date - start_date).days + 1
    expected_dates = [
        start_date + timedelta(days=offset) for offset in range(day_count)
    ]
    rows: list[dict[str, float | int | str]] = []
    for city in cities:
        city_daily = daily.get(city, {})
        missing_dates = [day for day in expected_dates if day not in city_daily]
        if missing_dates:
            sample = "、".join(day.isoformat() for day in missing_dates[:3])
            suffix = "等" if len(missing_dates) > 3 else ""
            raise error_type(f"{city}在累计区间缺少城市日均数据：{sample}{suffix}。")

        pm25_values: list[Decimal] = []
        good_days = 0
        pollution_days = 0
        for day in expected_dates:
            record = city_daily[day]
            pm25 = record.get("pm25")
            aqi = record.get("aqi")
            # 保持原行为：PM2.5只取大于0的值；AQI大于0才参与天数判定。
            if pm25 is not None and float(pm25) > 0:
                pm25_values.append(Decimal(str(pm25)))
            if aqi is not None and float(aqi) > 0:
                if float(aqi) <= 100:
                    good_days += 1
                else:
                    pollution_days += 1
        if not pm25_values:
            raise error_type(f"{city}在 {start_date} 至 {end_date} 没有有效 PM2.5 日均值。")

        pm25_mean = sum(pm25_values, Decimal("0")) / Decimal(len(pm25_values))
        good_rate = Decimal(good_days) * Decimal("100") / Decimal(day_count)
        prior = prior_by_city[city]
        prior_pm25 = parse_reference_number(prior.get("pm25_current"))
        prior_good = parse_reference_number(prior.get("good_current"))
        if prior_pm25 is None or prior_good is None:
            raise error_type(f"上年同期新标准剔沙报表中“{city}”的数据无效。")

        current_pm25 = round_pm25_mean(pm25_mean)
        prior_pm25_value = float(prior_pm25)
        current_good = round_one_half_up(good_rate)
        prior_good_value = float(prior_good)
        rows.append(
            {
                "city": city,
                "pm25_current": current_pm25,
                "pm25_prior": prior_pm25_value,
                "pm25_growth": percentage_change_one(
                    current_pm25, prior_pm25_value, error_type=error_type
                ),
                "good_current": current_good,
                "good_prior": prior_good_value,
                "good_change": difference_one(current_good, prior_good_value),
                "pollution_days": pollution_days,
            }
        )

    # 江西省行保持原模板规则：先修约各城市结果，再求城市平均；
    # 污染天数是各市污染天数相加，不是全省日历天数。
    city_count = Decimal(len(rows))
    province = {
        "city": "江西省",
        "pm25_current": round_one_half_up(
            sum(Decimal(str(row["pm25_current"])) for row in rows) / city_count
        ),
        "pm25_prior": round_one_half_up(
            sum(Decimal(str(row["pm25_prior"])) for row in rows) / city_count
        ),
        "good_current": round_one_half_up(
            sum(Decimal(str(row["good_current"])) for row in rows) / city_count
        ),
        "good_prior": round_one_half_up(
            sum(Decimal(str(row["good_prior"])) for row in rows) / city_count
        ),
        "pollution_days": sum(int(row["pollution_days"]) for row in rows),
    }
    province["pm25_growth"] = percentage_change_one(
        float(province["pm25_current"]),
        float(province["pm25_prior"]),
        error_type=error_type,
    )
    province["good_change"] = difference_one(
        float(province["good_current"]), float(province["good_prior"])
    )
    rows.append(province)
    return rows
