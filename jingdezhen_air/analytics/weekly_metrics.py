# 导读：每周七图纯计算模块，负责城市周排名与周均、月历污染物取值、四站周值组装与噪声达标率。
"""每周七图纯计算：城市周排名与周均、月历污染物取值、四站周值组装与噪声达标率。

先看 calculate_city_daily_ranks_and_weekly_means() 怎样按日排名并算周均，再看 build_station_week_payload() 和 calculate_noise_rates() 输出四站周值与区县达标率。
核对结果时先确认七天日期、城市与站点取值范围，再比较修约后的数值和百分比。

示例：calculate_noise_rates(rows, cutoff=date(2026, 8, 23))
→ ({"珠山区": 80.85106382978724, "昌江区": 80.42553191489361, "高新区": 99.14893617021276, "昌南新区": 88.51063829787233},
   {"昌江区西郊街道": {"累计日历天数": 235, "记录天数": 235, "缺测天数": 0, "缺测日期": [], ...}})
只依赖标准库、jingdezhen_air.analytics.briefing_metrics、jingdezhen_air.portal.parsers 与 noise_briefing.report_rules，
不读写文件、不访问网络。

功能区目录（与下方 # ── 1/3 ～ 3/3 ── 一一对应）：
- 1/3 城市周排名与月历区：validate_city_daily_week_pm25() 前置核对，calculate_city_daily_ranks_and_weekly_means() 日排名与周均，extract_calendar_pollutant_values() 月历取值
- 2/3 四站周值区：validate_station_week_has_daily_pm25() 前置核对与 build_station_week_payload() 七天站点值与缺测记录
- 3/3 噪声达标率区：validate_noise_coverage() 全年覆盖核对与 calculate_noise_rates() 区县达标率与站点明细
"""

from __future__ import annotations

import calendar
from datetime import date, timedelta
from statistics import fmean
from typing import Any, Sequence

# analytics/briefing_metrics.py 按并列同名次规则算目标城市排名。
from jingdezhen_air.analytics.briefing_metrics import rank_eq
# portal/parsers.py 提供 11 个设区市对照表与报表日期解析。
from jingdezhen_air.portal.parsers import CITY_NAMES, parse_exported_date
# noise_briefing/report_rules.py 把带标记的噪声分贝文本转成数值。
from noise_briefing.report_rules import parse_noise_level

# 原 weekly_charts.py 顶部与导入处的纯数据常量随计算函数迁入。
# 四站名与 daily_charts.TARGET_STATIONS 取值相同，因 analytics 不依赖上层工作流模块，这里按原样保留独立元组。
CITY_ORDER = tuple(CITY_NAMES.values())
TARGET_CITY = "景德镇市"
TARGET_STATIONS = ("部陶研所", "老干部活动中心", "青少年活动中心", "兽医站")
JDZ_NOISE_SITES = (
    "昌江区高新区",
    "昌江区西郊街道",
    "昌江区新枫街道",
    "景兴大道",
    "珠山区里村街道",
    "珠山区新厂街道",
    "珠山区新村街道",
)


class WeeklyChartError(RuntimeError):
    """每周七图流程中的可预期业务异常（缺材料、坏文件、缺模板等），由 main() 统一记录诊断并返回退出码 3。"""


# ── 1/3 城市周排名与月历区（日排名、周均与按日排入月历） ──
# [周图导航·城市周值] 排名与周均的共同前置条件：本周七天、全部城市都要有 PM2.5 日均值。
def validate_city_daily_week_pm25(
    daily: dict[str, dict[date, dict[str, float | None]]], week_start: date) -> None:
    """核对本周七天、全部城市都有 PM2.5 日均值；缺一个就报出城市与日期。"""
    for index in range(7):
        day = week_start + timedelta(days=index)
        for city in CITY_ORDER:
            if daily.get(city, {}).get(day, {}).get("pm25") is None:
                raise WeeklyChartError(f"{city}缺少{day}的PM2.5日均值。")


def calculate_city_daily_ranks_and_weekly_means(
    daily: dict[str, dict[date, dict[str, float | None]]], week_start: date) -> tuple[
    list[dict[str, Any]], list[dict[str, Any]]]:
    """按日计算城市排名，再按周均 PM2.5 排列城市。

    输入示例：{"景德镇市": {date(2026, 8, 17): {"pm25": 7.0, "o3": 72.0}, ...}, ...}
    输出示例：([{"date": "2026-08-17", "weekday": 1, "values": {"景德镇市": 7.0, ...},
               "target": 7.0, "target_rank": 1}, ...], [{"city": "景德镇市", "mean": 8.43}, ...])
    """
    # 排名前置条件：七天 × 全部城市都有 PM2.5；缺值在入口一次说清，循环内不再重复判断。
    validate_city_daily_week_pm25(daily, week_start)
    dates = [week_start + timedelta(days=index) for index in range(7)]
    weekly_pm25_mean_rows: list[dict[str, Any]] = []
    daily_pm25_rank_rows: list[dict[str, Any]] = []
    for day in dates:
        pm25_by_city = {city: float(daily[city][day]["pm25"]) for city in CITY_ORDER}
        target_city_pm25 = pm25_by_city[TARGET_CITY]
        daily_pm25_rank_rows.append(
            {
                "date": day.isoformat(),
                "weekday": day.isoweekday(),
                "values": pm25_by_city,
                "target": target_city_pm25,
                "target_rank": rank_eq(target_city_pm25, pm25_by_city.values()),
            }
        )
    for city in CITY_ORDER:
        city_week_pm25_values = [item["values"][city] for item in daily_pm25_rank_rows]
        weekly_pm25_mean_rows.append({"city": city, "mean": fmean(city_week_pm25_values)})
    all_city_day_pm25_values = [value for item in daily_pm25_rank_rows for value in item["values"].values()]
    weekly_pm25_mean_rows.append({"city": "全省", "mean": fmean(all_city_day_pm25_values)})
    weekly_pm25_mean_rows.sort(
        key=lambda item: (
            -item["mean"],
            item["city"],
        )
    )
    return daily_pm25_rank_rows, weekly_pm25_mean_rows


def extract_calendar_pollutant_values(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    year: int,
    month: int,
    pollutant: str,
    include_leading_days: bool = False,
) -> dict[str, float]:
    """把污染物日值排入对应的月历位置。"""
    month_start = date(year, month, 1)
    range_start = (
        month_start - timedelta(days=month_start.weekday())
        if include_leading_days
        else month_start
    )
    range_end = date(year, month, calendar.monthrange(year, month)[1])
    calendar_values_by_date: dict[str, float] = {}
    for day, record in daily.get(TARGET_CITY, {}).items():
        if range_start <= day <= range_end and record.get(pollutant) is not None:
            calendar_values_by_date[day.isoformat()] = float(record[pollutant])  # type: ignore[arg-type]
    return calendar_values_by_date

# ── 2/3 四站周值区（七天站点浓度与缺测记录） ──
# [周图导航·四站周值] 四站周统计的共同前提：本周七天每天至少一个国控站有 PM2.5 日均值。
def validate_station_week_has_daily_pm25(
    station_daily_rows: dict[str, dict[date, float | None]], week_start: date) -> None:
    """核对本周七天每天至少一个国控站有 PM2.5 日均值；每天四站全为空时报错。"""
    for index in range(7):
        day = week_start + timedelta(days=index)
        if all(station_daily_rows.get(station, {}).get(day) is None for station in TARGET_STATIONS):
            raise WeeklyChartError(f"{day}四个国控站均无有效PM2.5日均值，无法计算距平。")


def build_station_week_payload(
    station_daily_rows: dict[str, dict[date, float | None]], week_start: date) -> tuple[
    list[dict[str, Any]], list[dict[str, str]]]:
    """构建七天的站点浓度和距平，区分缺测与缺记录。

    返回示例（固定样本 2026-08-17 当周齐全）：
        ([{"date": "2026-08-17", "values": {"部陶研所": 6.0, "老干部活动中心": 7.0,
           "青少年活动中心": 8.0, "兽医站": 7.0}}, ...], [])
    """
    validate_station_week_has_daily_pm25(station_daily_rows, week_start)
    station_days: list[dict[str, Any]] = []
    missing_records: list[dict[str, str]] = []
    for index in range(7):
        day = week_start + timedelta(days=index)
        values: dict[str, float | None] = {}
        for station in TARGET_STATIONS:
            value = station_daily_rows.get(station, {}).get(day)
            values[station] = value
            if value is None:
                missing_records.append({"station": station, "date": day.isoformat()})
        station_days.append({"date": day.isoformat(), "values": values})
    return station_days, missing_records

# ── 3/3 噪声达标率区（全年覆盖核对与区县达标率） ──
def validate_noise_coverage(
    rows: Sequence[dict[str, Any]],
    *,
    start: date,
    end: date,
) -> dict[date, list[str]]:
    """核对每天的站点覆盖，允许缺一站，超限时报错。"""
    expected_days = {
        start + timedelta(days=offset)
        for offset in range((end - start).days + 1)
    }
    observed: set[tuple[str, date]] = set()
    for row in rows:
        day = parse_exported_date(row.get("时间"))
        site = str(row.get("站点") or "").strip()
        if site in JDZ_NOISE_SITES and day in expected_days:
            observed.add((site, day))
    missing_by_day: dict[date, list[str]] = {}
    for day in sorted(expected_days):
        missing = [site for site in JDZ_NOISE_SITES if (site, day) not in observed]
        if missing:
            missing_by_day[day] = missing
    if not missing_by_day:
        return {}
    blocking = {
        day: sites for day, sites in missing_by_day.items() if len(sites) >= 2
    }
    if not blocking:
        return missing_by_day
    details = []
    for day, sites in list(blocking.items())[:5]:
        details.append(f"{day.isoformat()} 缺少{len(sites)}站（{'、'.join(sites)}）")
    if len(blocking) > 5:
        details.append(f"另有{len(blocking) - 5}个日期不完整")
    raise WeeklyChartError(
        "噪声周表数据不完整，已停止生成：" + "；".join(details)
    )


# [周图导航·噪声达标率] 全年覆盖校验 → 按固定站点顺序逐站统计 → 区县求均值；缺测站日从该站分母剔除。
def calculate_noise_rates(
    rows: list[dict[str, Any]],
    *,
    cutoff: date,
) -> tuple[dict[str, float], dict[str, dict[str, Any]]]:
    """按站点核算有效样本和达标率，再汇总到区县；站点明细按固定业务顺序输出。

    示例（2026-08-23 截止的固定样本）：
        rates = {"珠山区": 80.85106382978724, "昌江区": 80.42553191489361,
                 "高新区": 99.14893617021276, "昌南新区": 88.51063829787233}
        checks["昌江区西郊街道"] = {"累计日历天数": 235, "记录天数": 235, "缺测天数": 0, "缺测日期": [],
            "计算分母天数": 235, "有效天数": 220, "无效值天数": 15, "不达标天数": 51,
            "按缺测剔除口径达标天数": 184, "达标率": 78.29787234042553}
    """
    sites = {
        "珠山区": ("珠山区新厂街道", "珠山区里村街道", "珠山区新村街道"),
        "昌江区": ("昌江区西郊街道", "昌江区新枫街道"),
        "高新区": ("昌江区高新区",),
        "昌南新区": ("景兴大道",),
    }
    thresholds = {4: 45.0, 5: 50.0, 6: 55.0, 7: 55.0}

    # ── 步骤 1/3：全年覆盖校验，确定各站缺测日期（单日缺 1 站容许并剔除，缺 2 站报错）──
    year_start = date(cutoff.year, 1, 1)
    missing_by_day = validate_noise_coverage(rows, start=year_start, end=cutoff)
    calendar_days = (cutoff - year_start).days + 1
    site_rates: dict[str, float] = {}
    checks: dict[str, dict[str, Any]] = {}

    # ── 步骤 2/3：按区县配置展开固定站点顺序（不用无序集合，键序不随 PYTHONHASHSEED 变化）──
    ordered_noise_sites = tuple(site for group in sites.values() for site in group)
    for site in ordered_noise_sites:
        valid = 0
        invalid = 0
        exceedances = 0
        for row in rows:
            day = parse_exported_date(row.get("时间"))
            if row.get("站点") != site or day is None or not year_start <= day <= cutoff:
                continue
            try:
                station_type = int(float(row["站点类型"]))
            except (TypeError, ValueError):
                raise WeeklyChartError(f"噪声站点类型无法识别：{site} {day}。")
            threshold = thresholds.get(station_type)
            if threshold is None:
                raise WeeklyChartError(f"噪声站点类型无法识别：{site} {day}。")
            ln_value = parse_noise_level(row.get("Ln(dB)"))
            if ln_value is None:
                invalid += 1
                continue
            valid += 1
            exceedances += int(ln_value > threshold)
        # 已出现的记录仍沿用原Excel口径；平台完全缺少的站点日按断网缺测，
        # 不补值，也不进入该站点累计达标率的分母。
        missing_dates = sorted(
            day.isoformat() for day, missing_sites in missing_by_day.items() if site in missing_sites)
        calculation_days = calendar_days - len(missing_dates)
        if calculation_days <= 0:
            raise WeeklyChartError(f"噪声站点没有可计算日期：{site}。")
        compliant_day_count = calculation_days - exceedances
        site_rates[site] = compliant_day_count / calculation_days * 100
        checks[site] = {
            "累计日历天数": calendar_days, "记录天数": valid + invalid, "缺测天数": len(missing_dates),
            "缺测日期": missing_dates, "计算分母天数": calculation_days, "有效天数": valid,
            "无效值天数": invalid, "不达标天数": exceedances,
            "按缺测剔除口径达标天数": compliant_day_count, "达标率": site_rates[site],
        }

    # ── 步骤 3/3：区县达标率取下属站点均值，返回区县达标率与站点核对明细 ──
    district_rates = {
        district: fmean(site_rates[site] for site in members) for district, members in sites.items()
    }
    return district_rates, checks
