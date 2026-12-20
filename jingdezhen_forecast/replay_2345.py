# 导读：基于 2345 历史实况天气的预测模型事后回放验证脚本（离线对比理想天气下的预测误差）。
"""历史实验：以 2345 已发生天气回放固定模型，区别于业务预报或样本外实时验证。

把预测时使用的天气换成后来观测到的天气，再计算同一批日期的误差。这样可以研究天气输入对预测的影响。
"""

from __future__ import annotations

# 标准库
import json
import math
import re
import shutil
from datetime import date, datetime
from pathlib import Path
from statistics import fmean

# 第三方库
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# config/paths.py 让多个任务找到同一份台账和缓存。
from jingdezhen_air.config.paths import PROJECT_ROOT
from jingdezhen_forecast.system import (
    DEFAULT_HISTORY,
    DEFAULT_MODEL,
    WeatherDay,
    append_latest_portal_days,
    parse_finite_number,
    predict_days,
    read_json,
    verification_interval_hit,
)


PROJECT = PROJECT_ROOT
WEATHER_INPUT = PROJECT / "forecast_data" / "2345_history_2026-07-01_2026-08-05.json"
OUTPUT_ROOT = PROJECT / "调试预览" / "2345历史天气实况回放"
REFERENCE_DATE = date(2026, 8, 6)

DETAIL_FIELDS = (
    "区间性质", "日期", "天气现象", "最低气温(℃)", "最高气温(℃)",
    "风向风级", "风速代理(km/h)", "降水代理概率(%)", "湿度处理",
    "估算云覆盖率(%)", "估算太阳辐射(MJ/m²)",
    "PM2.5预测", "PM2.5下限", "PM2.5上限", "PM2.5真实值",
    "PM2.5误差(预测-真实)", "PM2.5区间命中",
    "O3预测", "O3下限", "O3上限", "O3真实值", "O3误差(预测-真实)",
    "O3区间命中", "AQI预测", "AQI下限", "AQI上限", "AQI真实值",
    "AQI误差(预测-真实)", "AQI区间命中", "2345页面AQI(仅留证)",
)


# ── 风力换算、带方向误差和区间命中口径 ──
def estimate_wind_from_level(raw: str) -> tuple[str, float]:
    """根据风力等级及方向估算风场。"""
    match = re.search(r"(.+风)(\d+)级", raw)
    if not match:
        return raw, 0.0
    direction, level = match.group(1), int(match.group(2))
    midpoint = {0: 0.9, 1: 3.5, 2: 8.5, 3: 15.5, 4: 24.0, 5: 33.5}
    return direction.removesuffix("风"), midpoint.get(level, 42.0)


def calculate_signed_error(predicted: float, actual: float) -> float:
    """计算带方向的预测误差。"""
    return round(predicted - actual, 1)


# ── 逐日回放、汇总和导出 ──
def build_weather_replay_rows(model: dict, actuals: list[dict], weather_payload: dict) -> list[dict]:
    """将历史天气转换为模型输入并逐日重放。"""

    actual_by_day = {row["date"]: row for row in actuals}
    training_end = date.fromisoformat(model["training_period"]["end"])
    rows = []
    for source in weather_payload["rows"]:
        forecast_date = date.fromisoformat(source["date"])
        actual = actual_by_day.get(source["date"])
        if not actual:
            continue
        history = [row for row in actuals if date.fromisoformat(row["date"]) < forecast_date]
        direction, wind_kmh = estimate_wind_from_level(source["wind"])
        precipitation = 100.0 if "雨" in source["condition"] else 0.0
        proxy_weather_day = WeatherDay(
            day=forecast_date, condition=source["condition"],
            precipitation_probability=precipitation, low_c=float(source["low_c"]),
            high_c=float(source["high_c"]), wind_kmh=wind_kmh, wind_direction=direction)
        predicted = predict_days(model, history, [proxy_weather_day], count=1)[0]
        row = {
            "区间性质": "训练期内参考" if forecast_date <= training_end else "样本外回放",
            "日期": source["date"],
            "天气现象": source["condition"],
            "最低气温(℃)": source["low_c"],
            "最高气温(℃)": source["high_c"],
            "风向风级": source["wind"],
            "风速代理(km/h)": wind_kmh,
            "降水代理概率(%)": precipitation,
            "湿度处理": "2345未提供，按模型训练均值",
            "估算云覆盖率(%)": round(proxy_weather_day.estimated_cloud_cover, 1),
            "估算太阳辐射(MJ/m²)": round(proxy_weather_day.estimated_solar, 2),
            "2345页面AQI(仅留证)": source["page_aqi"],
        }
        for key, label in (("pm25", "PM2.5"), ("o3", "O3"), ("aqi", "AQI")):
            center = float(predicted[key])
            interval = predicted[f"{key}_range"]
            observed = float(actual[key])
            row.update({
                f"{label}预测": center,
                f"{label}下限": interval[0],
                f"{label}上限": interval[1],
                f"{label}真实值": observed,
                f"{label}误差(预测-真实)": calculate_signed_error(center, observed),
                f"{label}区间命中": verification_interval_hit(observed, *interval),
            })
        rows.append(row)
    return rows


def summarize(rows: list[dict], kind: str) -> dict:
    """汇总有效样本的预测误差。"""

    selected = [row for row in rows if row["区间性质"] == kind]
    replay_metrics = {"区间": kind, "样本数": len(selected)}
    for label in ("PM2.5", "O3", "AQI"):
        errors = [
            value for row in selected
            if (value := parse_finite_number(row.get(f"{label}误差(预测-真实)"))) is not None
        ]
        hits = [row[f"{label}区间命中"] for row in selected if row.get(f"{label}区间命中") in ("是", "否")]
        replay_metrics.update({
            f"{label}误差有效数": len(errors),
            f"{label}区间可判数": len(hits),
            f"{label}平均绝对误差": round(fmean(abs(value) for value in errors), 2) if errors else None,
            f"{label}平均偏差": round(fmean(errors), 2) if errors else None,
            f"{label}均方根误差": round(math.sqrt(fmean(value * value for value in errors)), 2) if errors else None,
            f"{label}区间命中率(%)": round(hits.count("是") / len(hits) * 100, 1) if hits else None,
        })
    return replay_metrics


def write_workbook(path: Path, summaries: list[dict], rows: list[dict], notes: list[str]) -> None:
    """分表保存重放明细与汇总。"""

    replay_workbook = Workbook()
    summary_sheet = replay_workbook.active
    summary_sheet.title = "摘要"
    summary_headers = list(summaries[0])
    summary_sheet.append(summary_headers)
    for item in summaries:
        summary_sheet.append([item.get(header) for header in summary_headers])

    detail = replay_workbook.create_sheet("逐日回放")
    detail.append(list(DETAIL_FIELDS))
    for item in rows:
        detail.append([item.get(header) for header in DETAIL_FIELDS])

    explanation = replay_workbook.create_sheet("数据说明")
    explanation.append(["序号", "说明"])
    for index, note in enumerate(notes, 1):
        explanation.append([index, note])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for sheet in replay_workbook.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for column in sheet.columns:
            values = [str(cell.value or "") for cell in column]
            width = min(max(max(map(len, values)) + 2, 10), 42)
            sheet.column_dimensions[column[0].column_letter].width = width
    replay_workbook.save(path)


def main() -> Path:
    """建立输出目录并组织天气重放与结果保存。"""

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_dir = OUTPUT_ROOT / stamp
    output_dir.mkdir(parents=True)
    snapshot = output_dir / "污染物真实值快照.csv"
    shutil.copy2(DEFAULT_HISTORY, snapshot)
    actuals = append_latest_portal_days(REFERENCE_DATE, history_path=snapshot)
    model = read_json(DEFAULT_MODEL)
    weather_payload = read_json(WEATHER_INPUT)
    rows = build_weather_replay_rows(model, actuals, weather_payload)
    summaries = [
        summarize(rows, "训练期内参考"),
        summarize(rows, "样本外回放"),
    ]
    notes = [
        "2345页面为事后历史天气实况，不是当时发布的历史预报；本结果是完美天气条件下的模型回放。",
        "每天只使用目标日前的污染物真实值，避免把当天污染物真实值作为模型输入。",
        f"当前模型训练数据截至{model['training_period']['end']}；截至该日的目标只作诊断，之后的目标单独作样本外回放。",
        "2345未提供湿度，程序按模型训练均值代入；雨天按100%降水概率代理、无雨按0%；风级按蒲福风级速度区间中值转换。",
        "平台城市日均原始数据作为PM2.5、O3、AQI真实值；2345页面AQI仅留证，不参与误差计算。",
        f"固定模型版本：{model.get('trained_at')}；天气来源：{weather_payload.get('source_url')}",
    ]
    workbook = output_dir / "2345历史天气实况模型回放_2026-07-01至2026-08-05.xlsx"
    write_workbook(workbook, summaries, rows, notes)
    result = {
        "source": weather_payload,
        "model_version": model.get("trained_at"),
        "training_period": model.get("training_period"),
        "summaries": summaries,
        "rows": rows,
        "notes": notes,
    }
    (output_dir / "回放明细.json").write_text(
        json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    conclusion = ["2345历史天气实况模型回放", ""]
    for item in summaries:
        if not item["样本数"]:
            conclusion.append(f"{item['区间']}：无可用样本。")
            continue
        conclusion.append(
            f"{item['区间']}（{item['样本数']}天）：PM2.5 MAE {item['PM2.5平均绝对误差']}，"
            f"O3 MAE {item['O3平均绝对误差']}，AQI MAE {item['AQI平均绝对误差']}；"
            f"区间命中率分别为{item['PM2.5区间命中率(%)']}%、"
            f"{item['O3区间命中率(%)']}%、{item['AQI区间命中率(%)']}%。"
        )
    conclusion.extend(["", *notes, "", f"Excel：{workbook.name}"])
    (output_dir / "回放结论.txt").write_text("\n".join(conclusion) + "\n", encoding="utf-8")
    print("\n".join(conclusion))
    print(f"输出目录：{output_dir}")
    return workbook


if __name__ == "__main__":
    main()
