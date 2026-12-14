"""计算城市之间的PM2.5对比，不负责登录、读取台账或生成图片。

输入：调用者已经选好并应用人工修改的城市日数据。
输出：指定单日的城市对比数据，或连续七天的数值、目标城市排名及均值。
此处保留旧程序的计算、排序和缺值行为，不在搬迁时修改统计规则。
"""

from __future__ import annotations

from datetime import date, timedelta
from statistics import fmean
from typing import Any, Iterable


def rank_eq(value: float, values: Iterable[float], *, ascending: bool = True) -> int:
    """返回并列名次。例如数值1、2、2、4按小到大排为第1、2、2、4名。"""
    # ascending=True表示数值越小名次越靠前；False则数值越大越靠前。
    if ascending:
        return 1 + sum(item < value for item in values)
    return 1 + sum(item > value for item in values)


def build_city_week_statistics(
    daily: dict[str, dict[date, dict[str, float | None]]],
    week_start: date,
    *,
    city_order: Iterable[str],
    target_city: str,
    error_type: type[Exception],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """从起始日算连续七天；返回“每天的对比”和“七天的均值”两份列表。

    daily的样子是：daily[城市名][日期]["pm25"]。
    city_order规定要比较哪些城市及其读取顺序，target_city规定关心的城市。
    error_type由旧入口传入，使缺数据时仍然报原来的错误类型和文字。
    """
    # 保存城市顺序，后面读取每日数据和求均值时会各使用一次。
    cities = tuple(city_order)
    dates = [week_start + timedelta(days=index) for index in range(7)]
    weekly: list[dict[str, Any]] = []
    by_day: list[dict[str, Any]] = []
    for day in dates:
        values: dict[str, float] = {}
        for city in cities:
            value = daily.get(city, {}).get(day, {}).get("pm25")
            # 与旧程序一致：缺少记录或值为None就报错；这里不增加剔除规则。
            if value is None:
                raise error_type(f"{city}缺少{day}的PM2.5日均值。")
            values[city] = float(value)
        target = values[target_city]
        by_day.append(
            {
                "date": day.isoformat(),
                "weekday": day.isoweekday(),
                "values": values,
                "target": target,
                "target_rank": rank_eq(target, values.values()),
            }
        )
    for city in cities:
        city_values = [item["values"][city] for item in by_day]
        weekly.append({"city": city, "mean": fmean(city_values)})
    # 全省行按所有城市七天的值求平均；不在这里提前做显示用的四舍五入。
    province_values = [value for item in by_day for value in item["values"].values()]
    weekly.append({"city": "全省", "mean": fmean(province_values)})
    # 保留旧结果的展示顺序：均值由高到低，相同均值再按城市名称排序。
    weekly.sort(key=lambda item: (-item["mean"], item["city"]))
    return by_day, weekly


def build_daily_city_rows(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
    city_order: Iterable[str],
    error_type: type[Exception],
) -> list[dict[str, float | str]]:
    """从已准备好的日数据中，取出指定日期各城市的PM2.5、O3和AQI。

    这里按调用者给定的城市顺序整理数据，不在这里排序或计算排名。
    仍保留旧行为：记录/数值为None时报业务错误；字段不存在时保留KeyError。
    不在搬迁时增加数值过滤或自动补数，也不修改传入的daily。
    """
    rows: list[dict[str, float | str]] = []
    for city in city_order:
        record = daily.get(city, {}).get(target_date)
        if (
            record is None
            or record["pm25"] is None
            or record["o3"] is None
            or record["aqi"] is None
        ):
            raise error_type(f"{city}缺少 {target_date} 的 PM2.5、O3 或 AQI 日均值。")
        rows.append(
            {
                "city": city,
                "pm25": float(record["pm25"]),
                "o3": float(record["o3"]),
                "aqi": float(record["aqi"]),
            }
        )
    return rows
