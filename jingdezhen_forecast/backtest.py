# 导读：空气质量预测回测与正式发布核对模块，评估历史期次 MAE/命中率并与留存发布记录比对。
"""近月空气质量预测回测与正式预测核对。"""

from __future__ import annotations

import argparse
import csv
import json
import shutil
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from statistics import fmean

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from jingdezhen_forecast.system import (
    DAILY_ARCHIVE_ROOT,
    DAILY_PREVIEW,
    DEFAULT_HISTORY,
    DEFAULT_MODEL,
    FORECAST_LEDGER_ROOT,
    FORECAST_RUN_ROOT,
    FORECAST_VERIFICATION_LEDGER_FILE,
    PROJECT_DIR,
    WeatherDay,
    append_latest_portal_days,
    briefing_city_daily_candidates,
    daily_release_result_path,
    degrees_to_wind_direction,
    forecast_comparison_interval,
    parse_finite_number as _number,
    predict_days,
    read_json,
    verification_interval_hit,
    write_json,
)


HISTORICAL_FORECAST_URL = "https://historical-forecast-api.open-meteo.com/v1/forecast"
LATITUDE = 29.27
LONGITUDE = 117.18
SUMMARY_FIELDS = (
    "数据组", "提前天数", "样本数",
    "PM2.5平均绝对误差", "PM2.5平均偏差", "PM2.5区间命中率(%)",
    "O3平均绝对误差", "O3平均偏差", "O3区间命中率(%)",
    "AQI平均绝对误差", "AQI平均偏差", "AQI区间命中率(%)",
    *(f"{label}{metric}" for label in ("PM2.5", "O3", "AQI") for metric in ("误差有效数", "区间可判数")),
    "有效配对数", "未配对发布记录数", "重复期次目标键数",
    "提高次数", "降低次数", "持平次数", "平均绝对误差改善",
)
DETAIL_FIELDS = (
    "数据组", "区间性质", "预测批次ID", "预测类型", "来源预测批次ID",
    "发布日", "目标日", "提前天数", "天气来源", "天气现象",
    "降水概率(%)", "最低气温(℃)", "最高气温(℃)", "风向", "风速(km/h)",
    "平均湿度(%)", "PM2.5预测", "PM2.5下限", "PM2.5上限", "PM2.5真实值",
    "PM2.5误差(预测-真实)", "PM2.5区间命中", "O3预测", "O3下限", "O3上限",
    "O3真实值", "O3误差(预测-真实)", "O3区间命中", "AQI预测", "AQI下限",
    "AQI上限", "AQI真实值", "AQI误差(预测-真实)", "AQI区间命中",
    "PM2.5五年基线(模板)", "PM2.5三年基线(项目历史)",
    "O3三年基线(项目历史)", "AQI三年基线(项目历史)",
    "PM2.5真实-五年基线", "PM2.5真实-三年基线",
    "O3真实-三年基线", "AQI真实-三年基线",
)
BASELINE_FIELDS = (
    "日期", "PM2.5五年基线(模板)", "模板2025年PM2.5", "模板2025年O3",
    "模板2025年PM10", "模板2025年AQI", "PM2.5五年基线(项目历史)",
    "PM2.5三年基线(项目历史)", "O3三年基线(项目历史)",
    "AQI三年基线(项目历史)",
)


# ── 数值、命中判定和气象编码转换 ──
def _error(predicted: object, actual: float | None) -> float | None:
    """两值均有效才计算预测误差。"""
    prediction = _number(predicted)
    if prediction is None or actual is None:
        return None
    return round(prediction - actual, 1)


# ── 真实天气码 0 是晴天；未提供天气码则标为未知 ──
def wmo_condition(code: object, precipitation: object = None) -> str:
    """按有效整数天气码查找天气现象。"""
    value = _number(code)
    if value is None or not value.is_integer():
        return "未知"
    if value == 0:
        return "晴"
    if value in (1, 2):
        return "局部多云"
    if value == 3:
        return "多云"
    if value in (45, 48):
        return "雾"
    if value in (51, 53, 55, 56, 57):
        return "毛毛雨"
    if value in (61, 63, 65, 66, 67):
        return "雨"
    if value in (71, 73, 75, 77):
        return "雪"
    if value in (80, 81, 82):
        return "阵雨"
    if value in (85, 86):
        return "阵雪"
    if value in (95, 96, 99):
        return "雷阵雨"
    precipitation_mm = _number(precipitation)
    if precipitation_mm is None:
        return "未知"
    return "雨" if precipitation_mm >= 1 else "多云"


# ── 历史代理采用与正式输入一致的 8 方位转换 ──
def wind_direction(value: object) -> str:
    """把有效角度转成风向名称。"""
    return degrees_to_wind_direction(_number(value))


# ── 实况快照、模板和历史基准 ──
def load_actual_snapshot(reference: date, output_dir: Path) -> tuple[list[dict], Path, str]:
    """建立实测副本并补充近期观测。"""
    actuals_snapshot_csv_path = output_dir / "污染物真实值快照.csv"
    shutil.copy2(DEFAULT_HISTORY, actuals_snapshot_csv_path)
    rows = append_latest_portal_days(reference, history_path=actuals_snapshot_csv_path)
    latest = rows[-1]["date"]
    source_folder = PROJECT_DIR / "briefing_outputs" / (reference - timedelta(days=1)).isoformat()
    candidates = briefing_city_daily_candidates(source_folder)
    source = candidates[-1].name if candidates else DEFAULT_HISTORY.name
    return rows, actuals_snapshot_csv_path, source


def load_template_baseline(path: Path | None) -> dict[date, dict]:
    """读取模板工作表中的对照基准。"""
    if path is None or not path.is_file():
        return {}
    baseline_workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    if "大气管控建议" not in baseline_workbook.sheetnames:
        baseline_workbook.close()
        raise RuntimeError(f"基线模板缺少“大气管控建议”工作表：{path}")
    guidance_sheet = baseline_workbook["大气管控建议"]
    result: dict[date, dict] = {}
    for values in guidance_sheet.iter_rows(min_row=2, max_col=30, values_only=True):
        raw_day = values[1]
        if isinstance(raw_day, datetime):
            day = raw_day.date()
        elif isinstance(raw_day, date):
            day = raw_day
        elif isinstance(raw_day, (int, float)):
            day = from_excel(raw_day, baseline_workbook.epoch).date()
        else:
            continue
        result[day] = {
            "PM2.5五年基线(模板)": _number(values[25]),
            "模板2025年PM2.5": _number(values[26]),
            "模板2025年O3": _number(values[27]),
            "模板2025年PM10": _number(values[28]),
            "模板2025年AQI": _number(values[29]),
        }
    baseline_workbook.close()
    return result


def build_history_baseline(actuals: list[dict], target_days: list[date]) -> dict[date, dict]:
    """按日历日期归集历史观测并建立基准。"""
    by_month_day: dict[str, list[dict]] = defaultdict(list)
    for row in actuals:
        day = date.fromisoformat(row["date"])
        if 2021 <= day.year <= 2025:
            by_month_day[day.strftime("%m-%d")].append(row)
    result = {}
    for target in target_days:
        candidates = by_month_day.get(target.strftime("%m-%d"), [])
        three_year = [row for row in candidates if 2023 <= date.fromisoformat(row["date"]).year <= 2025]
        five_year = [row for row in candidates if 2021 <= date.fromisoformat(row["date"]).year <= 2025]

        def average(rows: list[dict], key: str) -> float | None:
            """构建历史基准时只平均指定样本中的有效值。"""
            values = [_number(row.get(key)) for row in rows]
            values = [value for value in values if value is not None]
            return round(fmean(values), 1) if values else None

        result[target] = {
            "PM2.5五年基线(项目历史)": average(five_year, "pm25"),
            "PM2.5三年基线(项目历史)": average(three_year, "pm25"),
            "O3三年基线(项目历史)": average(three_year, "o3"),
            "AQI三年基线(项目历史)": average(three_year, "aqi"),
        }
    return result


def build_baselines(
    actuals: list[dict], target_days: list[date], template_path: Path | None
) -> tuple[dict[date, dict], list[dict]]:
    """组合模板及历史观测基准。"""
    template = load_template_baseline(template_path)
    history = build_history_baseline(actuals, target_days)
    combined: dict[date, dict] = {}
    rows = []
    for day in sorted(set(target_days)):
        values = {**template.get(day, {}), **history.get(day, {})}
        combined[day] = values
        rows.append({"日期": day.isoformat(), **values})
    return combined, rows


def apply_baselines(rows: list[dict], baseline_by_day: dict[date, dict]) -> None:
    """将对照值和比较结果填入回测行。"""
    for row in rows:
        baseline = baseline_by_day.get(date.fromisoformat(row["目标日"]), {})
        for key in (
            "PM2.5五年基线(模板)", "PM2.5三年基线(项目历史)",
            "O3三年基线(项目历史)", "AQI三年基线(项目历史)",
        ):
            row[key] = baseline.get(key)
        for pollutant, baseline_key in (
            ("PM2.5", "PM2.5五年基线(模板)"),
            ("PM2.5", "PM2.5三年基线(项目历史)"),
            ("O3", "O3三年基线(项目历史)"),
            ("AQI", "AQI三年基线(项目历史)"),
        ):
            actual = _number(row.get(f"{pollutant}真实值"))
            reference = _number(baseline.get(baseline_key))
            suffix = "五年基线" if "五年" in baseline_key else "三年基线"
            row[f"{pollutant}真实-{suffix}"] = (
                round(actual - reference, 1) if actual is not None and reference is not None else None
            )


# ── 留存天气转换及固定模型回放 ──
def restore_weather_day_from_archive(row: dict) -> WeatherDay:
    """从归档字段重建单日天气对象。"""
    return WeatherDay(
        day=date.fromisoformat(row["date"]),
        condition=str(row.get("condition") or ""),
        precipitation_probability=float(_number(row.get("precipitation_probability")) or 0),
        low_c=float(row["low_c"]),
        high_c=float(row["high_c"]),
        wind_kmh=float(row["wind_kmh"]),
        wind_direction=str(row.get("wind_direction") or ""),
        humidity_day=_number(row.get("humidity_day")),
        humidity_night=_number(row.get("humidity_night")),
    )


def detail_row(
    group: str,
    publication: date,
    lead: int,
    prediction: dict,
    actual: dict | None,
    weather_source: str,
    issue_id: str = "",
    issue_type: str = "",
    source_issue_id: str = "",
) -> dict:
    """按发布日和目标日构造核验明细。"""
    actual = actual or {}
    pm25_actual = _number(actual.get("pm25"))
    o3_actual = _number(actual.get("o3"))
    aqi_actual = _number(actual.get("aqi"))
    # 归档可能缺区间或带坏端点，明细保留该行但不能进入命中率分母。
    pm25_interval, o3_interval, aqi_interval = (
        forecast_comparison_interval(prediction.get(f"{key}_range")) or (None, None)
        for key in ("pm25", "o3", "aqi")
    )
    return {
        "数据组": group,
        "预测批次ID": issue_id,
        "预测类型": issue_type,
        "来源预测批次ID": source_issue_id,
        "发布日": publication.isoformat(),
        "目标日": prediction["date"],
        "提前天数": lead,
        "天气来源": weather_source,
        "天气现象": prediction.get("condition"),
        "降水概率(%)": prediction.get("precipitation_probability"),
        "最低气温(℃)": prediction.get("low_c"),
        "最高气温(℃)": prediction.get("high_c"),
        "风向": prediction.get("wind_direction"),
        "风速(km/h)": prediction.get("wind_kmh"),
        "平均湿度(%)": prediction.get("humidity_mean"),
        "PM2.5预测": prediction.get("pm25"),
        "PM2.5下限": pm25_interval[0],
        "PM2.5上限": pm25_interval[1],
        "PM2.5真实值": pm25_actual,
        "PM2.5误差(预测-真实)": _error(prediction.get("pm25"), pm25_actual),
        "PM2.5区间命中": verification_interval_hit(
            pm25_actual, pm25_interval[0],
            pm25_interval[1],
        ),
        "O3预测": prediction.get("o3"),
        "O3下限": o3_interval[0],
        "O3上限": o3_interval[1],
        "O3真实值": o3_actual,
        "O3误差(预测-真实)": _error(prediction.get("o3"), o3_actual),
        "O3区间命中": verification_interval_hit(
            o3_actual, o3_interval[0],
            o3_interval[1],
        ),
        "AQI预测": prediction.get("aqi"),
        "AQI下限": aqi_interval[0],
        "AQI上限": aqi_interval[1],
        "AQI真实值": aqi_actual,
        "AQI误差(预测-真实)": _error(prediction.get("aqi"), aqi_actual),
        "AQI区间命中": verification_interval_hit(
            aqi_actual, aqi_interval[0],
            aqi_interval[1],
        ),
    }


def replay_archived_weather(actuals: list[dict], model: dict) -> list[dict]:
    """扫描归档并用历史天气重放预测。"""
    actual_by_day = {row["date"]: row for row in actuals}
    result_rows = []
    for day_dir in sorted(DAILY_ARCHIVE_ROOT.glob("????-??-??")):
        if not day_dir.is_dir():
            continue
        publication = date.fromisoformat(day_dir.name)
        result_path = daily_release_result_path(
            publication, DAILY_ARCHIVE_ROOT, FORECAST_RUN_ROOT
        )
        if not result_path.is_file():
            continue
        payload = read_json(result_path)
        weather = [restore_weather_day_from_archive(row) for row in payload.get("seven_day_weather", [])]
        if len(weather) < 3:
            continue
        context = [row for row in actuals if date.fromisoformat(row["date"]) < publication]
        predictions = predict_days(model, context, weather, count=3)
        for lead, prediction in enumerate(predictions):
            result_rows.append(detail_row(
                "本地Weather.com留证重演", publication, lead, prediction,
                actual_by_day.get(prediction["date"]),
                f"{publication.isoformat()}归档截图",
            ))
    return result_rows


# ── 正式发布结果与改进指标 ──
def compare_published_forecasts(actuals: list[dict]) -> list[dict]:
    """按期次和目标日配对正式预报及实测。"""
    ledger = FORECAST_LEDGER_ROOT / FORECAST_VERIFICATION_LEDGER_FILE
    if not ledger.is_file():
        ledger = DAILY_ARCHIVE_ROOT / FORECAST_VERIFICATION_LEDGER_FILE
    actual_by_day = {row["date"]: row for row in actuals}
    if not ledger.is_file():
        return []
    with ledger.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    output = []
    for row in rows:
        issue_type = str(row.get("预测类型") or "")
        if issue_type == DAILY_PREVIEW:
            continue
        if issue_type == "evening_base" and str(row.get("是否补建") or "") == "是":
            continue
        if issue_type not in {"evening_base", "daily_release"} and row.get("是否首次正式预测") != "是":
            continue
        publication = date.fromisoformat(row["发布日"])
        prediction = {
            "date": row["目标日"],
            "condition": row["天气现象"],
            "precipitation_probability": _number(row["降水概率(%)"]),
            "low_c": _number(row["最低气温(℃)"]),
            "high_c": _number(row["最高气温(℃)"]),
            "wind_direction": row["风向"],
            "wind_kmh": _number(row["风速(km/h)"]),
            "humidity_mean": _number(row["平均湿度(%)"]),
            "pm25": _number(row["PM2.5预测"]),
            "pm25_range": [_number(row["PM2.5下限"]), _number(row["PM2.5上限"])],
            "o3": _number(row["O3预测"]),
            "o3_range": [_number(row["O3下限"]), _number(row["O3上限"])],
            "aqi": _number(row["AQI预测"]),
            "aqi_range": [_number(row["AQI下限"]), _number(row["AQI上限"])],
        }
        group = issue_type if issue_type in {"evening_base", "daily_release"} else "legacy首次正式发布预测"
        lead_value = row.get("预测时效(天)") if issue_type else row.get("提前天数")
        output.append(detail_row(
            group, publication, int(str(lead_value or "0")), prediction,
            actual_by_day.get(row["目标日"]), "正式归档原记录",
            issue_id=str(row.get("预测批次ID") or ""),
            issue_type=issue_type,
            source_issue_id=str(row.get("来源预测批次ID") or ""),
        ))
    return output


def release_improvement_summaries(rows: list[dict]) -> list[dict]:
    # 先找重复期次，所有歧义记录均不进入配对。
    """对照同一目标日不同期次的有效误差并汇总改善情况。"""
    issued = defaultdict(list)
    releases = []
    for row in rows:
        kind = row.get("预测类型")
        if kind not in {"evening_base", "daily_release"}:
            continue
        issue_id = str(row.get("预测批次ID") or "").strip()
        target = str(row.get("目标日") or "").strip()
        if issue_id and target:
            issued[(kind, issue_id, target)].append(row)
        if kind == "daily_release":
            releases.append((row, issue_id, target))
    duplicate_keys = sum(len(matches) > 1 for matches in issued.values())
    deltas: dict[str, list[float]] = {"PM2.5": [], "O3": []}
    paired = 0
    for release, issue_id, target in releases:
        source_id = str(release.get("来源预测批次ID") or "").strip()
        if not (issue_id and source_id and target):
            continue
        bases = issued.get(("evening_base", source_id, target), [])
        if len(bases) != 1 or len(issued[("daily_release", issue_id, target)]) != 1:
            continue
        paired += 1
        for pollutant in deltas:
            error_key = f"{pollutant}误差(预测-真实)"
            base_error = _number(bases[0].get(error_key))
            release_error = _number(release.get(error_key))
            if base_error is not None and release_error is not None:
                deltas[pollutant].append(abs(base_error) - abs(release_error))
    summaries = []
    for pollutant, values in deltas.items():
        summaries.append({
            "数据组": f"daily_release相对evening_base-{pollutant}",
            "提前天数": "全部",
            "样本数": len(values),
            "有效配对数": paired,
            "未配对发布记录数": len(releases) - paired,
            "重复期次目标键数": duplicate_keys,
            "提高次数": sum(value > 1e-9 for value in values),
            "降低次数": sum(value < -1e-9 for value in values),
            "持平次数": sum(abs(value) <= 1e-9 for value in values),
            "平均绝对误差改善": round(fmean(values), 2) if values else None,
        })
    return summaries


# ── 近月代理所用历史预报和回放。标明样本起点适用范围 ──
def fetch_historical_forecast(start: date, end: date) -> tuple[dict[date, WeatherDay], dict]:
    """请求历史预报接口并按日期整理气象字段。"""
    response = requests.get(
        HISTORICAL_FORECAST_URL,
        params={
            "latitude": LATITUDE,
            "longitude": LONGITUDE,
            "start_date": start.isoformat(),
            "end_date": end.isoformat(),
            "daily": (
                "weather_code,temperature_2m_max,temperature_2m_min,"
                "precipitation_sum,precipitation_probability_max,"
                "wind_speed_10m_max,wind_direction_10m_dominant,"
                "relative_humidity_2m_mean"
            ),
            "timezone": "Asia/Shanghai",
        },
        timeout=120,
    )
    if response.status_code != 200:
        raise RuntimeError(
            f"Open-Meteo历史预报下载失败：HTTP {response.status_code} {response.text[:300]}"
        )
    payload = response.json()
    daily = payload.get("daily") or {}
    days = daily.get("time") or []
    weather_codes = daily.get("weather_code") or []
    wind_bearings = daily.get("wind_direction_10m_dominant") or []
    result: dict[date, WeatherDay] = {}
    for index, day_text in enumerate(days):
        day = date.fromisoformat(day_text)
        precipitation = _number(daily["precipitation_sum"][index])
        probability = _number(daily["precipitation_probability_max"][index])
        low_c = _number(daily["temperature_2m_min"][index])
        high_c = _number(daily["temperature_2m_max"][index])
        wind_kmh = _number(daily["wind_speed_10m_max"][index])
        # 无法构建天气记录的日期不虚构数值，回放会跳过缺日的三日窗口。
        if None in (low_c, high_c, wind_kmh) or (probability is None and precipitation is None):
            continue
        if probability is None:
            probability = 90.0 if precipitation >= 8 else 65.0 if precipitation >= 1 else 10.0
        humidity = _number(daily["relative_humidity_2m_mean"][index])
        # 接口可能缺少整列或尾部记录。按日期索引读取，缺项保留为未知。
        weather_code = weather_codes[index] if index < len(weather_codes) else None
        wind_bearing = wind_bearings[index] if index < len(wind_bearings) else None
        condition = wmo_condition(weather_code, precipitation)
        model_weather = {}
        if precipitation is None:
            model_weather["precip"] = None
        if condition == "未知":
            # 缺天气码时不把经验估算辐射当成有来源的气象输入。
            model_weather["solar"] = None
        result[day] = WeatherDay(
            day=day,
            condition=condition,
            precipitation_probability=probability,
            low_c=low_c,
            high_c=high_c,
            wind_kmh=wind_kmh,
            wind_direction=wind_direction(wind_bearing),
            humidity_day=humidity,
            humidity_night=humidity,
            model_weather=model_weather,
        )
    return result, payload


def replay_recent_weather_proxy(
    actuals: list[dict],
    model: dict,
    weather_by_day: dict[date, WeatherDay],
    start: date,
    end: date,
) -> list[dict]:
    """用近期代理天气运行模型并单列重放结果。"""
    actual_by_day = {row["date"]: row for row in actuals}
    rows = []
    publication = start
    while publication + timedelta(days=2) <= end:
        weather = [weather_by_day.get(publication + timedelta(days=lead)) for lead in range(3)]
        if any(item is None for item in weather):
            publication += timedelta(days=1)
            continue
        context = [row for row in actuals if date.fromisoformat(row["date"]) < publication]
        predictions = predict_days(model, context, weather, count=3)
        for lead, prediction in enumerate(predictions):
            rows.append(detail_row(
                "近月历史预报代理回测", publication, lead, prediction,
                actual_by_day.get(prediction["date"]),
                "Open-Meteo Historical Forecast API",
            ))
        publication += timedelta(days=1)
    return rows


# ── 汇总和工作簿输出 ──
def summarize(rows: list[dict]) -> list[dict]:
    """按组统计有效误差和命中情况。"""
    groups: dict[tuple[str, object], list[dict]] = defaultdict(list)
    # 正式台账中的重复期次不进入普通误差统计，原始明细仍保留供排查。
    issue_keys = [
        (row.get("预测类型"), str(row.get("预测批次ID") or "").strip(), str(row.get("目标日") or "").strip())
        for row in rows
    ]
    issued_counts = Counter(key for key in issue_keys if key[1] and key[2])
    for row, issue_key in zip(rows, issue_keys):
        kind, issue_id, target = issue_key
        if (kind in {"evening_base", "daily_release"} and not (issue_id and target)) or issued_counts[issue_key] > 1:
            continue
        groups[(row["数据组"], "全部")].append(row)
        groups[(row["数据组"], row["提前天数"])].append(row)
    result = []
    for (group, lead), items in sorted(groups.items(), key=lambda pair: (pair[0][0], str(pair[0][1]))):
        summary = {"数据组": group, "提前天数": lead, "样本数": len(items)}
        for prefix in ("PM2.5", "O3", "AQI"):
            errors = [
                value for item in items
                if (value := _number(item.get(f"{prefix}误差(预测-真实)"))) is not None
            ]
            hits = [item[f"{prefix}区间命中"] for item in items if item.get(f"{prefix}区间命中") in ("是", "否")]
            summary[f"{prefix}误差有效数"] = len(errors)
            summary[f"{prefix}区间可判数"] = len(hits)
            summary[f"{prefix}平均绝对误差"] = round(fmean(abs(value) for value in errors), 2) if errors else None
            summary[f"{prefix}平均偏差"] = round(fmean(errors), 2) if errors else None
            summary[f"{prefix}区间命中率(%)"] = (
                round(sum(value == "是" for value in hits) / len(hits) * 100, 1) if hits else None
            )
        result.append(summary)
    return result


def _write_sheet(workbook: Workbook, title: str, rows: list[dict], fields: tuple[str, ...]) -> None:
    """在指定工作簿内新增工作表并设置格式。"""
    sheet = workbook.create_sheet(title)
    sheet.append(list(fields))
    for row in rows:
        sheet.append([row.get(field) for field in fields])
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for column in sheet.columns:
        values = [str(cell.value or "") for cell in column[:100]]
        width = min(36, max(10, max(len(value) for value in values) + 2))
        sheet.column_dimensions[column[0].column_letter].width = width
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, float):
                cell.number_format = "0.0"


def write_workbook(
    path: Path,
    summaries: list[dict],
    published: list[dict],
    archived: list[dict],
    proxy: list[dict],
    baselines: list[dict],
    notes: list[str],
) -> None:
    """分表写入回测明细与统计并保存工作簿。"""
    workbook = Workbook()
    workbook.remove(workbook.active)
    _write_sheet(workbook, "摘要", summaries, SUMMARY_FIELDS)
    _write_sheet(workbook, "正式预测核对", published, DETAIL_FIELDS)
    _write_sheet(workbook, "留证天气重演", archived, DETAIL_FIELDS)
    _write_sheet(workbook, "近月代理回测", proxy, DETAIL_FIELDS)
    _write_sheet(workbook, "历史基线参考", baselines, BASELINE_FIELDS)
    sheet = workbook.create_sheet("数据说明")
    sheet.append(["项目", "说明"])
    for index, note in enumerate(notes, start=1):
        sheet.append([index, note])
    sheet.column_dimensions["A"].width = 10
    sheet.column_dimensions["B"].width = 120
    for cell in sheet[1]:
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for row in sheet.iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].alignment = Alignment(wrap_text=True, vertical="top")
    workbook.save(path)


def _summary_text(summaries: list[dict], group: str, lead: object = "全部") -> str:
    """提取供使用者阅读的回测摘要。"""
    row = next((item for item in summaries if item["数据组"] == group and item["提前天数"] == lead), None)
    if not row:
        return f"{group}：无可用样本。"
    metrics = []
    for pollutant in ("PM2.5", "O3", "AQI"):
        mae = row[f"{pollutant}平均绝对误差"]
        rate = row[f"{pollutant}区间命中率(%)"]
        rate_text = f"{rate}%" if rate is not None else "无可判样本"
        mae_text = str(mae) if mae is not None else "无有效误差"
        metrics.append(f"{pollutant} MAE {mae_text}，区间命中率 {rate_text}")
    return f"{group}（{row['样本数']}条）：{'；'.join(metrics)}。"


# ── 执行回测及构建参数入口 ──
def run(
    reference: date | None = None,
    start: date | None = None,
    baseline_xlsx: Path | None = None,
) -> Path:
    """组织实测、基准和各类对照并输出回测报告。"""
    reference = reference or date.today()
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_dir = PROJECT_DIR / "调试预览" / "近月预测回测" / stamp
    output_dir.mkdir(parents=True, exist_ok=True)
    actuals, snapshot, actual_source = load_actual_snapshot(reference, output_dir)
    actual_end = date.fromisoformat(actuals[-1]["date"])
    model = read_json(DEFAULT_MODEL)
    training_end = date.fromisoformat(model["training_period"]["end"])
    requested_start = start or (reference - timedelta(days=30))
    effective_start = max(requested_start, training_end + timedelta(days=1))
    published = compare_published_forecasts(actuals)
    archived = replay_archived_weather(actuals, model)
    # 当前模型重演单列训练截止前后的目标日；正式发布保留当时期次各自的模型。
    for row in archived:
        kind = "诊断（截至训练截止日）" if date.fromisoformat(row["目标日"]) <= training_end else "样本外评价"
        row["区间性质"] = kind
        row["数据组"] += f"·{kind}"
    proxy = []
    if effective_start <= actual_end:
        weather_by_day, weather_payload = fetch_historical_forecast(effective_start, actual_end)
        write_json(output_dir / "Open-Meteo近月历史预报原始响应.json", weather_payload)
        proxy = replay_recent_weather_proxy(actuals, model, weather_by_day, effective_start, actual_end)
        for row in proxy:
            row["区间性质"] = "样本外评价"
    target_days = []
    for row in [*published, *archived, *proxy]:
        try:
            target_days.append(date.fromisoformat(row["目标日"]))
        except (ValueError, TypeError):
            # 无有效目标日的正式记录留在明细，用于诊断未配对原因。
            continue
    baseline_by_day, baseline_rows = build_baselines(actuals, target_days, baseline_xlsx)
    apply_baselines(published, baseline_by_day)
    apply_baselines(archived, baseline_by_day)
    apply_baselines(proxy, baseline_by_day)
    all_rows = [*published, *archived, *proxy]
    summaries = summarize(all_rows) + release_improvement_summaries(published)
    notes = [
        f"回测生成时间：{datetime.now().isoformat(timespec='seconds')}。",
        f"污染物真实值采用平台城市日均原始（实况）序列；最新文件：{actual_source}，截至{actual_end.isoformat()}。本次只写副本{snapshot.name}，未修改模型训练底表。",
        f"固定模型版本：{model.get('trained_at')}；训练数据截止{training_end.isoformat()}。近月代理请求起点{requested_start.isoformat()}收紧为{effective_start.isoformat()}。留证重演按目标日分开统计；正式发布按原期次独立核对。",
        "正式预测核对：分别核对evening_base与daily_release；旧台账仍按首次正式发布记录兼容读取。",
        "留证天气重演：使用本地每日简报归档中当时保存的Weather.com七天预报，交给当前固定模型重新计算；它用于区分天气输入与模型版本造成的差异。",
        "近月代理回测：使用Open-Meteo Historical Forecast API逐日历史预报格点。该数据不是本地某一发布时间的Weather.com截图，同一目标日对不同提前期共用归档天气，故只作为近月稳定性代理，不与严格留证回测混算。",
        "两类固定模型重演只读取模拟发布日期以前的污染物真实值，三日预测沿用正式程序的递归。正式核对直接使用已归档预测值，不重算。误差为预测减真实，正值表示高估。",
        (
            f"历史基线模板：{baseline_xlsx}。模板中明确字段为PM2.5五年均值和2025年PM2.5/O3/PM10/AQI；"
            "未发现名为三年均值的字段，因此三年基线由项目历史序列2023—2025年同月同日值计算。"
            if baseline_xlsx else
            "未提供外部历史基线模板；三年基线由项目历史序列2023—2025年同月同日值计算。"
        ),
    ]
    workbook_path = output_dir / f"近月污染物预测回测_{reference.isoformat()}.xlsx"
    write_workbook(workbook_path, summaries, published, archived, proxy, baseline_rows, notes)
    write_json(output_dir / "回测明细.json", {
        "reference_date": reference.isoformat(),
        "requested_start": requested_start.isoformat(),
        "effective_start": effective_start.isoformat(),
        "actual_end": actual_end.isoformat(),
        "model_version": model.get("trained_at"),
        "summaries": summaries,
        "published_forecast": published,
        "archived_weather_replay": archived,
        "near_month_proxy_replay": proxy,
        "historical_baselines": baseline_rows,
        "notes": notes,
    })
    report_lines = [
        "景德镇PM2.5、O3、AQI近月预测回测",
        f"真实值截止：{actual_end.isoformat()}",
        (f"有效近月区间：{effective_start.isoformat()}至{actual_end.isoformat()}"
         if effective_start <= actual_end else "近月代理：无训练截止日后的实况。"),
        "",
        _summary_text(summaries, "evening_base"),
        _summary_text(summaries, "daily_release"),
        _summary_text(summaries, "本地Weather.com留证重演·诊断（截至训练截止日）"),
        _summary_text(summaries, "本地Weather.com留证重演·样本外评价"),
        _summary_text(summaries, "近月历史预报代理回测"),
        "",
        "说明：严格留证与近月代理的天气来源不同，不能把两组样本合并解释。",
        f"Excel：{workbook_path.name}",
    ]
    (output_dir / "回测结论.txt").write_text("\n".join(report_lines) + "\n", encoding="utf-8")
    print("\n".join(report_lines))
    print(f"输出目录：{output_dir}")
    return workbook_path


def build_argument_parser() -> argparse.ArgumentParser:
    """声明回测参数并返回解析器。"""
    root = argparse.ArgumentParser(description="近月空气质量预测回测")
    root.add_argument("--reference-date", type=date.fromisoformat)
    root.add_argument("--start-date", type=date.fromisoformat)
    root.add_argument("--baseline-xlsx", type=Path)
    return root


if __name__ == "__main__":
    arguments = build_argument_parser().parse_args()
    run(arguments.reference_date, arguments.start_date, arguments.baseline_xlsx)
