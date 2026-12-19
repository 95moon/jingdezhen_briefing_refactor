# 导读：景德镇空气质量预测核心系统，负责气象抓取、特征建模、三日预报、版本化台账与简报材料输出。
# 业务目录（搜带方括号的正文标记）
# F01 气象量
# F02 留档与核验
# F03 污染实况
# F04 训练与诊断
# F05 天气取证
# F06 逐小时材料
# F07 模型预测
# F08 会商和建议
# F09 文档和短信
# F10 调试预览
# F11 晚间预报
# F12 日间发布
# F13 初稿
# F14 命令入口

"""景德镇空气质量预测、KZ 趋势诊断与 Word 简报生成。

先从 main() 找本次命令。预览、晚间预报和日间发布分别处理不同时间可取得的数据。核对结果时同时看生成时间和预报对应的日期。

设计原则：
1. 城市预测口径是景德镇四个国控站形成的城市日均值，不对四站分别预测后再相加。
2. 首次训练后保存模型；运行期只在正式预报残差样本充足且稳定时作偏差校正，不自动重训核心模型。
3. KZ/气象归一化结果是“长期非气象变化估计”，不得单独解释为严格的人为因果效应。
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import math
import os
import re
import shutil
import sys
import tempfile
import traceback
from contextlib import contextmanager
from copy import copy, deepcopy
from io import BytesIO
from zipfile import ZipFile
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from statistics import fmean

import numpy as np
import requests
import xlrd
from lxml import etree
from openpyxl import Workbook, load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.datetime import from_excel
from PIL import Image
from playwright.sync_api import sync_playwright

# config/paths.py 让多个任务找到同一份台账和缓存。
from jingdezhen_air.config.paths import PROJECT_ROOT
from jingdezhen_air.workflows.briefing import aqi_category
# portal/access_lock.py 让使用同一平台的任务依次操作网页。
from jingdezhen_air.portal.access_lock import _try_lock
from jingdezhen_forecast.vision import (
    extract_weather_forecast_from_image, build_image_data_url, load_bailian_csv, parse_json_response,
)


PROJECT_DIR = PROJECT_ROOT
DATA_DIR = PROJECT_DIR / "forecast_data"
MODEL_DIR = PROJECT_DIR / "forecast_models"
PRIVATE_DIR = PROJECT_DIR / "private"
DEFAULT_SETTINGS = PRIVATE_DIR / "forecast_settings.json"
DEFAULT_TEMPLATE = PROJECT_DIR / "templates" / "简报模板" / "briefing_template.docx"
DEFAULT_HISTORY = DATA_DIR / "jingdezhen_city_daily.csv"
DEFAULT_ERA5 = DATA_DIR / "era5_daily.csv"
DEFAULT_MODEL = MODEL_DIR / "city_forecast_model.json"
DEFAULT_ADVICE_LIBRARY = DATA_DIR / "advice_library.json"
HISTORICAL_ADVICE_MATCH_FILE = "历史管控建议匹配记录.json"
CONTROL_ADVICE_REFERENCE_FILE = "管控建议人工参考.txt"
HISTORICAL_CONTROL_ADVICE_FILE = "历史匹配管控建议.txt"
ADOPTED_CONTROL_ADVICE_FILE = "人工最终采用管控建议.txt"
CONTROL_ADVICE_REVIEW_FILE = "管控建议待人工确认.txt"
HISTORICAL_CONTROL_ADVICE_AUDIT_FILE = "历史匹配管控建议大模型调用记录.json"
HISTORICAL_CONTROL_ADVICE_PROMPT_FILE = "历史匹配管控建议提示词.txt"
BRIEFING_PREVIEW_FILE = "简报预览内容.txt"
BRIEFING_PREVIEW_AUDIT_FILE = "简报预览大模型调用记录.json"
BRIEFING_PROMPT_ACTUAL_FILE = "简报AI实际输入提示词.txt"
BRIEFING_PROMPT_VERSION_DIR = "提示词历史版本"
PROMPT_TEMPLATE_DIR = PROJECT_DIR / "templates" / "提示词模板"
BRIEFING_PROMPT_TEMPLATE = PROMPT_TEMPLATE_DIR / "基础简报提示词模板.txt"
CONTROL_ADVICE_PROMPT_TEMPLATE = PROMPT_TEMPLATE_DIR / "历史匹配管控建议提示词模板.txt"
PROVINCIAL_GUIDANCE_FILE = PROJECT_DIR / "templates" / "省厅意见" / "省厅意见_可选.txt"
MANUAL_IMPORT_DIR = DATA_DIR / "manual_import"
DAILY_ARCHIVE_ROOT = PROJECT_DIR / "每日简报归档"
SHANGHAI = timezone(timedelta(hours=8))
EVENING_CUTOFF_HOUR = 17
EVENING_RECENT_DAYS = 30
EVENING_RESULT_FILE = "前一日17时预测结果.json"
FORECAST_ISSUE_DIR = "预测版本"
FORECAST_ISSUE_ROOT = DATA_DIR / "issue_archive"
FORECAST_LEDGER_ROOT = DATA_DIR / "ledgers"
FORECAST_RUN_ROOT = DATA_DIR / "运行记录"
FORECAST_VERIFICATION_LEDGER_FILE = "预测验证总表.csv"
WEATHER_FORECAST_LEDGER_FILE = "气象预报历史总表.csv"
EVENING_ARCHIVE_DIR = "前一日17时预测"
DAILY_ARCHIVE_DIR = "次日上午预测校验"
DAILY_RELEASE_REPORT_FILE = "次日上午预测校验.txt"
USER_DATA_ATTACHMENT_DIR = "数据附件"
USER_GENERATION_EVIDENCE_DIR = "生成留证"
USER_BRIEFING_MATERIAL_DIR = "简报材料"
EVENING_POLLUTION_RESULT_FILE = "未来三天空气质量预测结果.txt"
EVENING_BRIEFING_SENTENCE_FILE = "逐日预报参考.txt"
EVENING_BASE = "evening_base"
DAILY_PREVIEW = "daily_preview"
DAILY_RELEASE = "daily_release"
DAILY_RELEASE_HOUR = 7
# 每日汇报材料在次日上午10时前仍服务当天；10时后转入次日材料。
HOURLY_MATERIAL_ROLLOVER_HOUR = 10
WEATHER_URL = (
    "https://weather.com/zh-CN/cn/jiangxi/jingdezhen/locality/"
    "changjiang-district/tenday"
)
WEATHER_METRIC_URL = f"{WEATHER_URL}?unit=m"
WEATHER_DAILY_API_URL = "https://api.weather.com/v3/wx/forecast/daily/15day"
WEATHER_DAILY_API_KEY = "e1f10a1e78da46f5b10a1e78da96f525"
WEATHER_HOURLY_API_URL = "https://api.weather.com/v3/wx/forecast/hourly/15day"
WEATHER_HOURLY_METRIC_URL = WEATHER_METRIC_URL.replace("/tenday", "/hourbyhour")
ACCUWEATHER_HOURLY_URL = (
    "https://www.accuweather.com/en/cn/jingdezhen/59703/"
    "hourly-weather-forecast/59703?day={day_index}"
)
HOURLY_WEATHER_TEMPLATE = PROJECT_DIR / "templates" / "图表模板" / "未来两天气象详细小时模板.xlsx"
HOURLY_WEATHER_OUTPUT_ROOT = PROJECT_DIR / "每日图表归档"
HOURLY_WEATHER_TABLE_DAYS = 3
WEATHER_HOURLY_PAGE_SCREENSHOT_FILE = "Weather.com逐小时天气截图.png"
WEATHER_HOURLY_API_RAW_FILE = "Weather.com逐小时接口原始.json"
HOURLY_WEATHER_TABLE_JSON_FILE = "未来三天气象详细小时数据.json"
OPEN_METEO_FORECAST_URL = "https://api.open-meteo.com/v1/forecast"
OPEN_METEO_RAW_FILE = "Open-Meteo近三天逐小时原始响应.json"
OPEN_METEO_SUMMARY_FILE = "Open-Meteo近三天模型输入汇总.json"
WEATHER_HUMIDITY_FILE = "Weather.com湿度明细.json"
WEATHER_HUMIDITY_API_RAW_FILE = "Weather.com日夜湿度接口原始.json"
WEATHER_HUMIDITY_SCREENSHOT_DIR = "Weather.com湿度详情截图"
WEATHER_THREE_DAY_DETAIL_FILE = "未来三天天气详情.png"
WEATHER_SEVEN_DAY_OVERVIEW_FILE = "未来七天天气概览.png"
# “2级以下”按风速低于6 km/h执行；6—11 km/h属于2级，不能算微风。
WIND_LEVEL_TWO_MIN_KMH = 6.0
WEAK_WIND_RATIO_THRESHOLD = 0.65
WIND_DIRECTION_VARIATION_THRESHOLD_DEGREES = 90.0
# 逐日文字采用Weather.com的白天卡片，小时校核也只看白天。
WIND_CALIBRATION_DAY_START_HOUR = 6
WIND_CALIBRATION_DAY_END_HOUR = 18
# 06—18时共13个小时；少于10个有效小时不能自动确认全天白天风况。
WIND_CALIBRATION_MIN_HOURS = 10
LATITUDE = 29.27
LONGITUDE = 117.18
TARGET_CODE = "360200"
POLLUTANTS = ("pm25", "o3", "aqi")
AQI_BREAKPOINTS = (0, 50, 100, 150, 200, 300, 400, 500)
PM25_BREAKPOINTS_OLD = (0, 35, 75, 115, 150, 250, 350, 500)
PM25_BREAKPOINTS_2026 = (0, 35, 60, 115, 150, 250, 350, 500)
O3_8H_BREAKPOINTS = (0, 100, 160, 215, 265, 800)
HJ633_2026_EFFECTIVE_DATE = date(2026, 3, 1)
FEATURES = (
    "lag1_pm25", "lag2_pm25", "lag3_pm25", "lag7_pm25",
    "roll7_pm25", "roll30_pm25",
    "lag1_o3", "lag2_o3", "lag3_o3", "lag7_o3", "roll7_o3",
    "lag1_aqi", "lag2_aqi", "lag3_aqi", "lag7_aqi", "roll7_aqi",
    "temp_mean", "temp_range", "precip", "wind_speed",
    "wind_sin", "wind_cos", "doy_sin", "doy_cos", "trend_years", "rh",
    # 追加在末尾以保持旧模型特征位置兼容；O3新模型直接使用日最高气温。
    "temp_max",
    # 预测期由内部估算辐射换算；历史训练由ERA5辐射换算，消除季节日长差异。
    "solar_transmittance",
)


class ForecastError(RuntimeError):
    """预测所需数据或运行条件不满足时，向调用方说明失败原因。"""

    pass


@dataclass
class WeatherDay:
    """保存一天的天气情况。同一天的天气描述、降水概率和气温共同用于准备预测输入。"""

    day: date
    condition: str
    precipitation_probability: float
    low_c: float
    high_c: float
    wind_kmh: float
    wind_direction: str
    humidity_day: float | None = None
    humidity_night: float | None = None
    solar_mj_m2: float | None = None
    # Weather.com详情页识别到的风况候选。简报前三天均须经AccuWeather
    # 逐小时风向与Weather.com逐小时风速校核后才会写入wind_direction。
    weather_variable_wind_day: bool = False
    weather_variable_wind_night: bool = False
    wind_calibration: dict[str, object] = field(default_factory=dict)
    # Open-Meteo数值只存放在模型专用命名空间，绝不覆盖上述简报字段。
    model_weather: dict[str, float | str | None] = field(default_factory=dict)

    @property
    def temp_mean(self) -> float:
        """计算最高和最低气温的平均值。"""
        return (self.low_c + self.high_c) / 2

    @property
    def humidity_mean(self) -> float | None:
        """对可用的日夜湿度取平均。"""
        available_humidity_values = [
            float(value) for value in (self.humidity_day, self.humidity_night)
            if value is not None
        ]
        return fmean(available_humidity_values) if available_humidity_values else None

    @property
    def estimated_cloud_cover(self) -> float:
        """按天气现象、降水概率与湿度估计云量。"""
        return estimate_cloud_cover(
            self.condition, self.precipitation_probability, self.humidity_mean
        )

    @property
    def estimated_solar(self) -> float:
        """用日期和估计云量推算日辐射。"""
        return estimate_daily_solar(self.day, self.estimated_cloud_cover)

    @property
    def solar_for_model(self) -> float:
        """优先使用给定辐射，缺失时才采用估计值。"""
        return (
            float(self.solar_mj_m2)
            if self.solar_mj_m2 is not None
            else self.estimated_solar
        )


@dataclass
class HourlyWeatherPoint:
    """记录某天某个小时的天气。例如 temperature_c 为 None 表示缺少气温，0 表示实测或预报为零摄氏度。"""

    day: date
    hour: int
    temperature_c: int | None = None
    wind_speed_kmh: int | None = None
    wind_direction: str | None = None


FORECAST_LEDGER_FIELDS = (
    "记录ID", "生成时间", "发布日", "修订次数", "是否首次正式预测",
    "预测批次ID", "预测类型", "预测发布时间", "来源预测批次ID", "观测截止时间",
    "是否补建", "实际运行时间", "天气快照时间",
    "模型版本",
    "目标日", "提前天数", "预测时效(天)", "天气现象", "降水概率(%)", "最低气温(℃)",
    "最高气温(℃)", "风向", "风速(km/h)",
    "白天湿度(%)", "夜间湿度(%)", "平均湿度(%)",
    "估算云覆盖率(%)", "模型使用太阳辐射(MJ/m²)",
    "PM2.5校正前预测", "PM2.5运行期校正",
    "PM2.5预测", "PM2.5下限", "PM2.5上限", "PM2.5实测",
    "PM2.5误差(预测-实测)", "PM2.5区间命中",
    "O3校正前预测", "O3运行期校正",
    "O3预测", "O3下限", "O3上限", "O3实测",
    "O3误差(预测-实测)", "O3区间命中",
    "AQI预测", "AQI下限", "AQI上限", "AQI实测",
    "AQI误差(预测-实测)", "AQI区间命中", "空气质量等级", "首要污染物",
    "实测空气质量等级", "实测首要污染物", "空气质量等级命中", "首要污染物命中",
    "PM2.5相对基准改善", "O3相对基准改善",
)

WEATHER_LEDGER_FIELDS = (
    "记录ID", "生成时间", "发布日", "修订次数", "目标日", "提前天数",
    "数据源", "天气现象", "降水概率(%)", "最低气温(℃)", "最高气温(℃)",
    "风向", "风速(km/h)", "白天湿度(%)", "夜间湿度(%)", "平均湿度(%)",
    "估算云覆盖率(%)", "估算太阳辐射(MJ/m²)",
    "原始资料目录", "天气截图", "识别结果",
)


ACCUWEATHER_COMPASS_ZH = {
    "N": "北",
    "NNE": "东北偏北",
    "NE": "东北",
    "ENE": "东北偏东",
    "E": "东",
    "ESE": "东南偏东",
    "SE": "东南",
    "SSE": "东南偏南",
    "S": "南",
    "SSW": "西南偏南",
    "SW": "西南",
    "WSW": "西南偏西",
    "W": "西",
    "WNW": "西北偏西",
    "NW": "西北",
    "NNW": "西北偏北",
}
ACCUWEATHER_COMPASS_RE = re.compile(
    r"\b(NNE|ENE|ESE|SSE|SSW|WSW|WNW|NNW|NE|SE|SW|NW|N|E|S|W)\b",
    re.IGNORECASE,
)
ACCUWEATHER_HOUR_RE = re.compile(r"^(1[0-2]|[1-9])\s*(AM|PM)$", re.IGNORECASE)


WIND_DIRECTION_DEGREES = {
    "北": 0.0,
    "东北偏北": 22.5,
    "东北": 45.0,
    "东北偏东": 67.5,
    "东": 90.0,
    "东南偏东": 112.5,
    "东南": 135.0,
    "东南偏南": 157.5,
    "南": 180.0,
    "西南偏南": 202.5,
    "西南": 225.0,
    "西南偏西": 247.5,
    "西": 270.0,
    "西北偏西": 292.5,
    "西北": 315.0,
    "西北偏北": 337.5,
}


ACTION_TEXT = {
    "monitoring": "密切跟踪小时浓度和气象变化，发现异常抬升时及时核查处置",
    "industrial": "把陶瓷、焦化、花纸行业作为巡查重点，确保涉气工序治理设施稳定运行并达标排放",
    "vocs": "在晴热时段强化涉VOCs工序管理，督促错峰作业并规范活性炭等治理设施维护",
    "dust": "压实施工工地、物料堆场和渣土运输扬尘措施，减少地面起尘",
    "road_cleaning": "结合路面干湿状况安排机械化清扫和保洁，及时处理积尘积泥路段",
    "catering": "抽查餐饮门店和露天烧烤点位，防止油烟净化设施闲置或非正常运行",
    "mobile": "强化重点路段和高峰时段移动源管理，降低局地污染累积",
    "burning": "持续排查露天焚烧等面源污染，发现问题立即制止并闭环处理",
    "transport_response": "关注上风向污染变化，提前做好区域传输过程的本地削峰准备",
    "rain_inspection": "结合降水过程保持常态化巡查，重点关注降雨间歇期污染物短时抬升，避免因空气质量较好而放松源头管控",
}


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = {"w": W_NS}


DAILY_RECAP_OUTPUT_FILES = (
    "briefing_sentence.txt",
    "briefing_full_text.txt",
    "calculation_details.json",
    "city_summary.csv",
    "county_summary.csv",
)


# ── [F01] 气象量 ──
# 把不同来源的气温、降水和风等信息整理成模型能使用的数值。
def estimate_cloud_cover(
    condition: str,
    precipitation_probability: float,
    humidity_mean: float | None,
) -> float:
    """用可获得的日预报字段稳定估算平均云覆盖率，返回0—100%。"""
    text = str(condition or "").strip()
    parts = [part for part in re.split(r"转|~|～|/|至", text) if part]

    def condition_cloud(part: str) -> float:
        """分解天气现象后逐项匹配云量，供外层组合日预报。"""
        if any(word in part for word in ("雷", "暴雨", "大雨", "中雨", "雨夹雪", "雪")):
            return 92.0
        if any(word in part for word in ("阵雨", "小雨", "雨")):
            return 82.0
        if any(word in part for word in ("阴", "雾", "霾")):
            return 88.0
        if any(word in part for word in ("少云", "局部多云", "大部晴朗")):
            return 35.0
        if "多云" in part:
            return 65.0
        if "晴" in part:
            return 12.0
        return 55.0

    base = fmean(condition_cloud(part) for part in parts) if parts else 55.0
    probability = min(100.0, max(0.0, float(precipitation_probability or 0.0)))
    humidity = 65.0 if humidity_mean is None else min(100.0, max(0.0, float(humidity_mean)))
    estimated = 0.72 * base + 0.18 * probability + 0.10 * humidity
    return round(min(98.0, max(2.0, estimated)), 1)


def estimate_daily_solar(
    day: date,
    cloud_cover: float,
) -> float:
    """按FAO-56天文辐射与估算云量换算日短波辐射（MJ/m²）。"""
    latitude = math.radians(LATITUDE)
    day_of_year = day.timetuple().tm_yday
    inverse_distance = 1.0 + 0.033 * math.cos(2.0 * math.pi * day_of_year / 365.0)
    declination = 0.409 * math.sin(2.0 * math.pi * day_of_year / 365.0 - 1.39)
    sunset_angle = math.acos(
        min(1.0, max(-1.0, -math.tan(latitude) * math.tan(declination)))
    )
    extraterrestrial = (
        24.0 * 60.0 / math.pi * 0.0820 * inverse_distance
        * (
            sunset_angle * math.sin(latitude) * math.sin(declination)
            + math.cos(latitude) * math.cos(declination) * math.sin(sunset_angle)
        )
    )
    clear_sky = 0.75 * extraterrestrial
    cloud_fraction = min(1.0, max(0.0, float(cloud_cover) / 100.0))
    attenuation = 1.0 - 0.75 * cloud_fraction ** 3.4
    return round(max(0.0, clear_sky * attenuation), 2)


def solar_transmittance(day: date, solar_mj_m2: float | None) -> float:
    """将日辐射归一为晴空可达辐射比例，避免与温度、季节特征重复计入。"""
    if solar_mj_m2 is None:
        return math.nan
    clear_sky = estimate_daily_solar(day, 0.0)
    if clear_sky <= 0:
        return math.nan
    return min(1.2, max(0.0, float(solar_mj_m2) / clear_sky))


# ── [F02] 留档与核验 ──
# 每次预报都要能追溯到当时的输入。复查时先核对期次，再看归档内容。
def write_json(path: Path, value: object) -> None:
    """建立父目录并直接写入 JSON。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")


def read_json(path: Path) -> object:
    """读取并解析 JSON，读写异常交给调用方。"""
    return json.loads(path.read_text(encoding="utf-8"))


# ── 先写完同目录临时文件，再提交训练输入或永久期次 ──
@contextmanager
def _write_forecast_file_atomically(
    path: Path, *, encoding: str, newline: str | None = None, overwrite: bool = True
):
    """先让调用方写临时文件，成功后替换正式预测资料。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w", dir=path.parent, encoding=encoding, newline=newline, delete=False
        ) as stream:
            temporary_path = Path(stream.name)
            yield stream
        # 普通数据替换旧件；永久期次只允许一次创建，读者只会看到完整内容。
        if overwrite:
            temporary_path.replace(path)
        else:
            os.link(temporary_path, path)
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def forecast_ledger_path(filename: str) -> Path:
    """内部台账写入forecast_data；首次使用时兼容迁移旧总根目录台账。"""
    target_ledger_path = FORECAST_LEDGER_ROOT / filename
    legacy = DAILY_ARCHIVE_ROOT / filename
    if not target_ledger_path.is_file() and legacy.is_file():
        target_ledger_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(legacy, target_ledger_path)
    return target_ledger_path


def project_archive_path(path: Path) -> str:
    """归档元数据优先保存项目相对路径，项目外路径才保存绝对路径。"""
    resolved = path.resolve()
    try:
        return resolved.relative_to(PROJECT_DIR.resolve()).as_posix()
    except ValueError:
        return str(resolved)


def forecast_run_directory(publication: date, issue_type: str, stamp: str) -> Path:
    """按发布日期定位预测运行目录。"""
    return FORECAST_RUN_ROOT / publication.isoformat() / issue_type / stamp


def load_settings(path: Path = DEFAULT_SETTINGS) -> dict:
    """载入本机预测设置，缺少必要配置时报错。"""
    if not path.is_file():
        raise ForecastError("尚未配置预测项目。请先在主菜单进入“空气简报与预测 → 初始化或配置预测设置”；从源码部署还需准备模型及历史数据，参见 tools/README.md。")
    return read_json(path)


# ── 期次标识、正式留证和基期查找 ──
def make_issue_id(issue_type: str, issue_time: datetime) -> str:
    """按发布时间等信息构建期次标识。"""
    return f"{issue_type}_{issue_time.strftime('%Y%m%dT%H%M%S%f')}"


def annotate_issue_predictions(
    predictions: list[dict],
    *,
    issue_id: str,
    issue_type: str,
    issue_time: str,
    source_issue_id: str | None,
    observation_cutoff_time: str,
    backfilled: bool = False,
    actual_run_time: str | None = None,
    weather_snapshot_time: str | None = None,
) -> None:
    """为各目标日预测补入期次和时效字段。"""
    issue_day = date.fromisoformat(issue_time[:10])
    for prediction in predictions:
        target = date.fromisoformat(str(prediction["date"]))
        prediction.update({
            "issue_id": issue_id,
            "issue_type": issue_type,
            "issue_time": issue_time,
            "target_date": target.isoformat(),
            "forecast_horizon": (target - issue_day).days,
            "source_issue_id": source_issue_id,
            "observation_cutoff_time": observation_cutoff_time,
            "backfilled": backfilled,
            "actual_run_time": actual_run_time or issue_time,
            "weather_snapshot_time": weather_snapshot_time or issue_time,
        })


def issue_directories(output_dir: Path) -> list[Path]:
    """返回新内部台账和旧日级台账目录；新记录只写前者。"""
    publication = str(output_dir.name)
    directories = [FORECAST_ISSUE_ROOT / publication, output_dir / FORECAST_ISSUE_DIR]
    result: list[Path] = []
    for directory in directories:
        if directory not in result:
            result.append(directory)
    return result


# ── 永久期次只新增，兼查旧归档；并发同名也不能覆盖 ──
def save_immutable_issue(output_dir: Path, payload: dict) -> Path:
    """检查新旧目录的同名期次并独占创建新记录，拒绝覆盖。"""
    issue_id = str(payload.get("issue_id") or "").strip()
    if not issue_id:
        raise ForecastError("预测结果缺少issue_id，不能写入永久历史。")
    issue_dirs = issue_directories(output_dir)
    for directory in issue_dirs:
        existing = directory / f"{issue_id}.json"
        if existing.exists():
            raise ForecastError(f"预测历史已经存在，禁止覆盖：{existing}")
    target = issue_dirs[0] / f"{issue_id}.json"
    try:
        with _write_forecast_file_atomically(target, encoding="utf-8", overwrite=False) as stream:
            json.dump(payload, stream, ensure_ascii=False, indent=2)
    except FileExistsError as error:
        raise ForecastError(f"预测历史已经存在，禁止覆盖：{target}") from error
    return target


def load_evening_base_issue(reference: date) -> tuple[dict, Path]:
    """查找日间复核所需的晚间底稿，兼容历史存放位置。"""
    output_dir = DAILY_ARCHIVE_ROOT / reference.isoformat()
    candidates: list[tuple[str, Path, dict]] = []
    for issue_dir in issue_directories(output_dir):
        if not issue_dir.is_dir():
            continue
        for path in issue_dir.glob("*.json"):
            try:
                payload = read_json(path)
            except (OSError, ValueError, json.JSONDecodeError):
                continue
            if (
                payload.get("issue_type") == EVENING_BASE
                and payload.get("publication_date") == reference.isoformat()
            ):
                candidates.append((str(payload.get("issue_time") or ""), path, payload))
    if candidates:
        _issue_time, path, payload = sorted(candidates, key=lambda item: item[0])[0]
        return payload, path

    legacy_paths = (
        output_dir / EVENING_ARCHIVE_DIR / EVENING_RESULT_FILE,
        output_dir / EVENING_RESULT_FILE,
    )
    legacy_path = next((path for path in legacy_paths if path.is_file()), None)
    if legacy_path is None:
        raise ForecastError(
            f"没有找到{reference.isoformat()}的前一日17时evening_base。"
            "请先运行 forecast_system.py evening。"
        )
    payload = read_json(legacy_path)
    expected_run_day = reference - timedelta(days=1)
    if (
        payload.get("mode") != "formal_previous_day_17h_forecast"
        or payload.get("publication_date") != reference.isoformat()
        or payload.get("forecast_run_day") != expected_run_day.isoformat()
    ):
        raise ForecastError("前一日17时预测归档的日期或模式与本次正式简报不一致。")
    return payload, legacy_path


# ── 查找新旧正式期次；损坏的日间正式记录必须人工核对 ──
def find_issues(output_dir: Path, issue_type: str) -> list[tuple[Path, dict]]:
    """遍历新旧目录并筛选指定类型的期次。"""
    matches: list[tuple[Path, dict]] = []
    seen: set[str] = set()
    for issue_dir in issue_directories(output_dir):
        if not issue_dir.is_dir():
            continue
        for path in sorted(issue_dir.glob("*.json")):
            try:
                payload = read_json(path)
                if not isinstance(payload, dict):
                    raise ValueError("期次内容必须是对象")
            except (OSError, ValueError) as error:
                # 旧版可能留下半份 JSON。不能把疑似已有正式期次当成从未发布。
                if issue_type == DAILY_RELEASE and path.name.startswith(f"{DAILY_RELEASE}_"):
                    raise ForecastError(f"日间正式期次不可读，无法重复发布或自动恢复：{path}") from error
                continue
            issue_id = str(payload.get("issue_id") or path.stem)
            if payload.get("issue_type") == issue_type and issue_id not in seen:
                matches.append((path, payload))
                seen.add(issue_id)
    return matches


def daily_release_result_path(
    publication: date,
    archive_root: Path | None = None,
    run_root: Path | None = None,
) -> Path:
    """返回新运行记录中的正式结果，兼容整理前的两种快捷文件。"""
    output_dir = (archive_root or DAILY_ARCHIVE_ROOT) / publication.isoformat()
    current = output_dir / DAILY_ARCHIVE_DIR / "forecast_result.json"
    effective_run_root = run_root or (
        FORECAST_RUN_ROOT if archive_root is None else archive_root / "__无内部运行记录__"
    )
    internal_root = effective_run_root / publication.isoformat() / DAILY_RELEASE
    internal = sorted(internal_root.glob("*/forecast_result.json"), reverse=True)
    legacy_runs = sorted(
        (output_dir / DAILY_ARCHIVE_DIR).glob("*/forecast_result.json"), reverse=True
    )
    legacy = output_dir / "forecast_result.json"
    if current.is_file():
        return current
    if internal:
        return internal[0]
    if legacy_runs:
        return legacy_runs[0]
    return legacy


def weather_snapshot_id(weather: list[WeatherDay]) -> str:
    """对序列化天气输入计算指纹供归档比对。"""
    canonical = json.dumps(serialize_weather_days(weather[:7]), ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()[:16]


# ── 实况映射、各类命中口径、核验行与 CSV ──
def _forecast_actual_map(pollution: list[dict]) -> dict[str, dict]:
    """按日期索引实测记录。"""
    return {str(row["date"]): row for row in pollution if row.get("date")}


def _verification_value(value: object, digits: int = 1) -> float | str:
    """按核验精度整理可用数值，缺失时留空。"""
    parsed = parse_finite_number(value)
    return "" if parsed is None else round(parsed, digits)


def verification_interval_hit(actual: object, low: object, high: object) -> str:
    """仅在边界和实测值有效时判断区间命中。"""
    actual_value, low_value, high_value = parse_finite_number(actual), parse_finite_number(low), parse_finite_number(high)
    if actual_value is None or low_value is None or high_value is None or low_value > high_value:
        return ""
    return "是" if low_value <= actual_value <= high_value else "否"


def _verification_error(predicted: object, actual: object) -> float | str:
    """预测与实测均有效才计算有符号误差。"""
    predicted_value, actual_value = parse_finite_number(predicted), parse_finite_number(actual)
    if predicted_value is None or actual_value is None:
        return ""
    return round(predicted_value - actual_value, 1)


def _verification_improvement(release_error: object, base_error: object) -> str:
    """对比两期有效绝对误差判断是否改善。"""
    release_value, base_value = parse_finite_number(release_error), parse_finite_number(base_error)
    if release_value is None or base_value is None:
        return ""
    difference = abs(base_value) - abs(release_value)
    if abs(difference) < 1e-9:
        return "持平"
    return "是" if difference > 0 else "否"


def _normalize_primary_pollutants(value: object) -> set[str]:
    """统一首要污染物名称后构造集合。"""
    text = display_primary_pollutant(str(value or "无"))
    return {part.strip() for part in re.split(r"[、,，]", text) if part.strip()}


def _category_verification_hit(predicted: object, actual: object) -> str:
    """检查实测等级是否落在预报等级范围内。"""
    predicted_text, actual_text = str(predicted or ""), str(actual or "")
    if not predicted_text or not actual_text:
        return ""
    categories = {part.strip() for part in predicted_text.split("—") if part.strip()}
    return "是" if actual_text in categories else "否"


def _primary_verification_hit(predicted: object, actual: object) -> str:
    """比较预报和实测的首要污染物集合。"""
    if not str(actual or "").strip():
        return ""
    predicted_values = _normalize_primary_pollutants(predicted)
    actual_values = _normalize_primary_pollutants(actual)
    return "是" if predicted_values == actual_values else "否"


def _actual_classification(actual: dict, target: date) -> tuple[str, str]:
    """依据实测指标确定等级与首要污染物。"""
    actual_aqi = parse_finite_number(actual.get("aqi"))
    actual_pm25 = parse_finite_number(actual.get("pm25"))
    actual_o3 = parse_finite_number(actual.get("o3"))
    category = aqi_category(actual_aqi) if actual_aqi is not None else ""
    primary = ""
    if actual_pm25 is not None and actual_o3 is not None:
        _component_aqi, primary = aqi_from_pollutants(actual_pm25, actual_o3, target)
        primary = display_primary_pollutant(primary)
    return category, primary


def _forecast_ledger_row(
    *,
    reference: date,
    generated_at: str,
    revision: int,
    predicted: dict,
    actual: dict | None,
    issue_id: str | None = None,
    issue_type: str = "legacy_formal",
    issue_time: str | None = None,
    source_issue_id: str | None = None,
    observation_cutoff_time: str | None = None,
    backfilled: bool = False,
    actual_run_time: str | None = None,
    weather_snapshot_time: str | None = None,
) -> dict[str, object]:
    """按目标日组装含期次及核验字段的台账行。"""
    target = date.fromisoformat(str(predicted["date"]))
    pm25_range = predicted.get("pm25_range") or (None, None)
    o3_range = predicted.get("o3_range") or (None, None)
    aqi_range = predicted.get("aqi_range") or (None, None)
    actual = actual or {}
    actual_pm25 = _verification_value(actual.get("pm25"))
    actual_o3 = _verification_value(actual.get("o3"))
    actual_aqi = _verification_value(actual.get("aqi"), digits=0)
    issue_time = issue_time or generated_at
    issue_id = issue_id or f"legacy_formal_{reference.isoformat()}_R{revision}"
    # 旧记录的时间文本可能无法还原日期，解析失败时用参考日计算时效。
    try:
        issue_day = date.fromisoformat(str(issue_time)[:10])
    except ValueError:
        issue_day = reference
    actual_category, actual_primary = _actual_classification(actual, target) if actual else ("", "")
    return {
        "记录ID": f"{issue_id}-{target.isoformat()}",
        "生成时间": generated_at,
        "发布日": reference.isoformat(),
        "修订次数": revision,
        "是否首次正式预测": "是" if revision == 1 else "否",
        "预测批次ID": issue_id,
        "预测类型": issue_type,
        "预测发布时间": issue_time,
        "来源预测批次ID": source_issue_id or "",
        "观测截止时间": observation_cutoff_time or "",
        "是否补建": "是" if backfilled else "否",
        "实际运行时间": actual_run_time or generated_at,
        "天气快照时间": weather_snapshot_time or generated_at,
        "模型版本": predicted.get("model_version", ""),
        "目标日": target.isoformat(),
        "提前天数": (target - reference).days,
        "预测时效(天)": (target - issue_day).days,
        "天气现象": predicted.get("condition", ""),
        "降水概率(%)": _verification_value(predicted.get("precipitation_probability")),
        "最低气温(℃)": _verification_value(predicted.get("low_c")),
        "最高气温(℃)": _verification_value(predicted.get("high_c")),
        "风向": predicted.get("wind_direction", ""),
        "风速(km/h)": _verification_value(predicted.get("wind_kmh")),
        "白天湿度(%)": _verification_value(predicted.get("humidity_day")),
        "夜间湿度(%)": _verification_value(predicted.get("humidity_night")),
        "平均湿度(%)": _verification_value(predicted.get("humidity_mean")),
        "估算云覆盖率(%)": _verification_value(predicted.get("estimated_cloud_cover")),
        "模型使用太阳辐射(MJ/m²)": _verification_value(predicted.get("solar_mj_m2"), digits=2),
        "PM2.5校正前预测": _verification_value(predicted.get("base_pm25", predicted.get("pm25"))),
        "PM2.5运行期校正": _verification_value(predicted.get("pm25_operational_correction", 0)),
        "PM2.5预测": _verification_value(predicted.get("pm25")),
        "PM2.5下限": _verification_value(pm25_range[0]),
        "PM2.5上限": _verification_value(pm25_range[1]),
        "PM2.5实测": actual_pm25,
        "PM2.5误差(预测-实测)": _verification_error(predicted.get("pm25"), actual_pm25),
        "PM2.5区间命中": verification_interval_hit(actual_pm25, pm25_range[0], pm25_range[1]),
        "O3校正前预测": _verification_value(predicted.get("base_o3", predicted.get("o3"))),
        "O3运行期校正": _verification_value(predicted.get("o3_operational_correction", 0)),
        "O3预测": _verification_value(predicted.get("o3")),
        "O3下限": _verification_value(o3_range[0]),
        "O3上限": _verification_value(o3_range[1]),
        "O3实测": actual_o3,
        "O3误差(预测-实测)": _verification_error(predicted.get("o3"), actual_o3),
        "O3区间命中": verification_interval_hit(actual_o3, o3_range[0], o3_range[1]),
        "AQI预测": _verification_value(predicted.get("aqi"), digits=0),
        "AQI下限": _verification_value(aqi_range[0], digits=0),
        "AQI上限": _verification_value(aqi_range[1], digits=0),
        "AQI实测": actual_aqi,
        "AQI误差(预测-实测)": _verification_error(predicted.get("aqi"), actual_aqi),
        "AQI区间命中": verification_interval_hit(actual_aqi, aqi_range[0], aqi_range[1]),
        "空气质量等级": predicted.get("category", ""),
        "首要污染物": display_primary_pollutant(str(predicted.get("primary_pollutant") or "无")),
        "实测空气质量等级": actual_category,
        "实测首要污染物": actual_primary,
        "空气质量等级命中": _category_verification_hit(predicted.get("category"), actual_category),
        "首要污染物命中": _primary_verification_hit(predicted.get("primary_pollutant"), actual_primary),
        "PM2.5相对基准改善": "",
        "O3相对基准改善": "",
    }


def _write_forecast_csv(path: Path, rows: list[dict[str, object]]) -> None:
    """先写临时 CSV 再替换目标台账。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + ".tmp")
    with temporary.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(FORECAST_LEDGER_FIELDS))
        writer.writeheader()
        writer.writerows(rows)
    temporary.replace(path)


# ── 天气留档与核验台账回填 ──
def archive_weather_forecast(
    *,
    reference: date,
    generated_at: str,
    revision: int,
    weather: list[WeatherDay],
    evidence_dir: Path,
) -> tuple[Path, Path]:
    """保存正式运行时实际使用的天气文字与数值气象输入。"""
    archive_dir = evidence_dir / "预测气象输入历史留证" / f"R{revision}"
    archive_dir.mkdir(parents=True, exist_ok=True)
    screenshot_name = "Weather.com未来天气截图.png"
    recognition_name = "weather_recognition.json"
    for name in (
        screenshot_name, recognition_name, WEATHER_HUMIDITY_FILE,
        WEATHER_HUMIDITY_API_RAW_FILE, WEATHER_THREE_DAY_DETAIL_FILE,
        WEATHER_SEVEN_DAY_OVERVIEW_FILE, OPEN_METEO_RAW_FILE,
        OPEN_METEO_SUMMARY_FILE,
    ):
        source = evidence_dir / name
        if source.is_file():
            shutil.copy2(source, archive_dir / name)
    humidity_screens = evidence_dir / WEATHER_HUMIDITY_SCREENSHOT_DIR
    if humidity_screens.is_dir():
        shutil.copytree(
            humidity_screens,
            archive_dir / WEATHER_HUMIDITY_SCREENSHOT_DIR,
            dirs_exist_ok=True,
        )

    ledger_path = forecast_ledger_path(WEATHER_FORECAST_LEDGER_FILE)
    existing: list[dict[str, object]] = []
    # 同一归档可能已有天气历史，写入前先读取旧记录以保留修订依据。
    if ledger_path.is_file():
        with ledger_path.open("r", encoding="utf-8-sig", newline="") as handle:
            existing = list(csv.DictReader(handle))
    rows: list[dict[str, object]] = []
    relative_dir = project_archive_path(archive_dir)
    open_meteo_days: set[str] = set()
    open_meteo_summary = archive_dir / OPEN_METEO_SUMMARY_FILE
    if open_meteo_summary.is_file():
        summary_payload = read_json(open_meteo_summary)
        open_meteo_days = {
            str(item.get("date"))
            for item in summary_payload.get("days", [])
            if isinstance(item, dict) and item.get("date")
        }
    for item in weather:
        lead = (item.day - reference).days
        numeric_source = (
            "Open-Meteo逐小时数值预报；Weather.com天气文字"
            if item.day.isoformat() in open_meteo_days
            else "Weather.com截图+视觉识别"
        )
        rows.append({
            "记录ID": f"{reference.isoformat()}-R{revision}-{item.day.isoformat()}",
            "生成时间": generated_at,
            "发布日": reference.isoformat(),
            "修订次数": revision,
            "目标日": item.day.isoformat(),
            "提前天数": lead,
            "数据源": numeric_source,
            "天气现象": item.condition,
            "降水概率(%)": round(float(item.precipitation_probability), 1),
            "最低气温(℃)": round(float(item.low_c), 1),
            "最高气温(℃)": round(float(item.high_c), 1),
            "风向": item.wind_direction,
            "风速(km/h)": round(float(item.wind_kmh), 1),
            "白天湿度(%)": _verification_value(item.humidity_day),
            "夜间湿度(%)": _verification_value(item.humidity_night),
            "平均湿度(%)": _verification_value(item.humidity_mean),
            "估算云覆盖率(%)": round(item.estimated_cloud_cover, 1),
            "估算太阳辐射(MJ/m²)": round(item.estimated_solar, 2),
            "原始资料目录": relative_dir,
            "天气截图": screenshot_name if (archive_dir / screenshot_name).is_file() else "",
            "识别结果": recognition_name if (archive_dir / recognition_name).is_file() else "",
        })
    ledger_path.parent.mkdir(parents=True, exist_ok=True)
    temporary = ledger_path.with_suffix(ledger_path.suffix + ".tmp")
    with temporary.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(WEATHER_LEDGER_FIELDS))
        writer.writeheader()
        writer.writerows(existing + rows)
    temporary.replace(ledger_path)
    return ledger_path, archive_dir


def _refresh_verification_rows(
    rows: list[dict[str, object]], pollution: list[dict]
) -> list[dict[str, object]]:
    """只更新实况、误差与比较字段，历史预测字段保持原值。"""
    actual_by_day = _forecast_actual_map(pollution)
    for row in rows:
        target_text = str(row.get("目标日") or "")
        actual = actual_by_day.get(target_text)
        if not actual:
            continue
        try:
            target = date.fromisoformat(target_text)
        except ValueError:
            continue
        for pollutant, label, digits in (
            ("pm25", "PM2.5", 1), ("o3", "O3", 1), ("aqi", "AQI", 0)
        ):
            actual_value = _verification_value(actual.get(pollutant), digits=digits)
            row[f"{label}实测"] = actual_value
            row[f"{label}误差(预测-实测)"] = _verification_error(
                row.get(f"{label}预测"), actual_value
            )
            row[f"{label}区间命中"] = verification_interval_hit(
                actual_value, row.get(f"{label}下限"), row.get(f"{label}上限")
            )
        actual_category, actual_primary = _actual_classification(actual, target)
        row["实测空气质量等级"] = actual_category
        row["实测首要污染物"] = actual_primary
        row["空气质量等级命中"] = _category_verification_hit(
            row.get("空气质量等级"), actual_category
        )
        row["首要污染物命中"] = _primary_verification_hit(
            row.get("首要污染物"), actual_primary
        )

    base_by_issue_target = {
        (str(row.get("预测批次ID") or ""), str(row.get("目标日") or "")): row
        for row in rows
        if row.get("预测类型") == EVENING_BASE and row.get("预测批次ID")
    }
    for row in rows:
        if row.get("预测类型") != DAILY_RELEASE:
            continue
        base = base_by_issue_target.get((
            str(row.get("来源预测批次ID") or ""), str(row.get("目标日") or "")
        ))
        if not base:
            continue
        row["PM2.5相对基准改善"] = _verification_improvement(
            row.get("PM2.5误差(预测-实测)"), base.get("PM2.5误差(预测-实测)")
        )
        row["O3相对基准改善"] = _verification_improvement(
            row.get("O3误差(预测-实测)"), base.get("O3误差(预测-实测)")
        )
    return rows


def refresh_forecast_verification_ledger(
    pollution: list[dict], ledger_path: Path | None = None
) -> tuple[list[dict[str, object]], Path]:
    """取得新实况后核验既有预测；没有实况的目标日保持空白。"""
    ledger_path = ledger_path or forecast_ledger_path(FORECAST_VERIFICATION_LEDGER_FILE)
    rows: list[dict[str, object]] = []
    if ledger_path.is_file():
        with ledger_path.open("r", encoding="utf-8-sig", newline="") as handle:
            rows = list(csv.DictReader(handle))
    refreshed = _refresh_verification_rows(rows, pollution)
    if rows:
        _write_forecast_csv(ledger_path, refreshed)
    return refreshed, ledger_path


def update_forecast_verification_ledger(
    *,
    reference: date,
    generated_at: str,
    predictions: list[dict],
    pollution: list[dict],
    issue_id: str | None = None,
    issue_type: str = "legacy_formal",
    issue_time: str | None = None,
    source_issue_id: str | None = None,
    observation_cutoff_time: str | None = None,
    backfilled: bool = False,
    actual_run_time: str | None = None,
    weather_snapshot_time: str | None = None,
) -> tuple[int, list[dict[str, object]], Path]:
    """追加不可变预测字段，并用已形成城市日均回填验证字段。"""
    ledger_path = forecast_ledger_path(FORECAST_VERIFICATION_LEDGER_FILE)
    existing: list[dict[str, object]] = []
    if ledger_path.is_file():
        with ledger_path.open("r", encoding="utf-8-sig", newline="") as handle:
            existing = list(csv.DictReader(handle))
    revisions = [
        int(str(row.get("修订次数") or "0"))
        for row in existing if row.get("发布日") == reference.isoformat()
    ]
    revision = max(revisions, default=0) + 1
    issue_time = issue_time or generated_at
    issue_id = issue_id or f"legacy_formal_{reference.isoformat()}_R{revision}"
    if any(str(row.get("预测批次ID") or "") == issue_id for row in existing):
        raise ForecastError(f"预测批次已经存在，不能覆盖：{issue_id}")
    actual_by_day = _forecast_actual_map(pollution)
    current_rows = [
        _forecast_ledger_row(
            reference=reference,
            generated_at=generated_at,
            revision=revision,
            predicted=predicted,
            actual=actual_by_day.get(str(predicted["date"])),
            issue_id=issue_id,
            issue_type=issue_type,
            issue_time=issue_time,
            source_issue_id=source_issue_id,
            observation_cutoff_time=observation_cutoff_time,
            backfilled=backfilled,
            actual_run_time=actual_run_time,
            weather_snapshot_time=weather_snapshot_time,
        )
        for predicted in predictions
    ]
    combined = _refresh_verification_rows(existing + current_rows, pollution)
    _write_forecast_csv(ledger_path, combined)
    current_ids = {str(row["记录ID"]) for row in current_rows}
    current_rows = [row for row in combined if str(row.get("记录ID")) in current_ids]
    return revision, current_rows, ledger_path


# ── 只用预报起点之前的正式残差估算订正 ──
def _stable_residual_correction(
    values: list[float], *, minimum_samples: int, window: int, cap: float
) -> dict[str, object]:
    """判断「实测-校正前预测」是否形成稳定偏差。

    显著性只是运行期启用门槛，不是排放变化的因果证明。为避免短期污染
    过程触发校正，还要求前、后半段残差均值与总均值同号。
    """
    sample = np.asarray(values[-window:], dtype=float)
    n = int(len(sample))
    result: dict[str, object] = {
        "sample_count": n,
        "window": window,
        "minimum_samples": minimum_samples,
        "mean_actual_minus_base_forecast": None,
        "ci95": None,
        "lag1_autocorrelation": None,
        "effective_sample_size": None,
        "halves_same_sign": False,
        "stable": False,
        "correction": 0.0,
        "reason": f"样本不足{minimum_samples}个" if n < minimum_samples else "待检验",
    }
    if n == 0:
        return result

    residual_mean = float(np.mean(sample))
    result["mean_actual_minus_base_forecast"] = residual_mean
    # 用相邻残差估计自相关。样本不足或某段没有波动时，采用零相关估计。
    if n > 2 and float(np.std(sample[:-1])) > 1e-12 and float(np.std(sample[1:])) > 1e-12:
        rho = float(np.corrcoef(sample[:-1], sample[1:])[0, 1])
        if not math.isfinite(rho):
            rho = 0.0
    else:
        rho = 0.0
    rho = float(np.clip(rho, -0.90, 0.90))
    effective_n = float(np.clip(n * (1.0 - rho) / (1.0 + rho), 3.0, float(n)))
    standard_error = (
        float(np.std(sample, ddof=1)) / math.sqrt(effective_n) if n > 1 else 0.0
    )
    ci_low, ci_high = residual_mean - 1.96 * standard_error, residual_mean + 1.96 * standard_error
    split = n // 2
    first_mean = float(np.mean(sample[:split])) if split else residual_mean
    second_mean = float(np.mean(sample[split:])) if split else residual_mean
    same_sign = (
        residual_mean != 0
        and first_mean * residual_mean > 0
        and second_mean * residual_mean > 0
    )
    significant = ci_low > 0 or ci_high < 0
    # 样本数达标、置信区间不跨零且前后半段方向一致时才启用限幅校正。
    stable = n >= minimum_samples and significant and same_sign
    correction = float(np.clip(residual_mean, -cap, cap)) if stable else 0.0
    result.update({
        "ci95": [ci_low, ci_high],
        "lag1_autocorrelation": rho,
        "effective_sample_size": effective_n,
        "first_half_mean": first_mean,
        "second_half_mean": second_mean,
        "halves_same_sign": same_sign,
        "stable": stable,
        "correction": correction,
        "reason": (
            f"样本不足{minimum_samples}个" if n < minimum_samples
            else "稳定残差，启用校正" if stable
            else "95%置信区间包含0" if not significant
            else "前后半段残差方向不一致"
        ),
    })
    return result


def estimate_operational_bias_corrections(
    *,
    reference: date,
    pollution: list[dict],
    model: dict,
    ledger_path: Path | None = None,
    leads: tuple[int, ...] = (0, 1, 2),
    minimum_samples: int = 30,
    window: int = 60,
) -> dict[str, object]:
    """仅使用预测起点之前已可获得的正式预报残差计算运行期校正。

    使用首次正式预测、相同模型版本和相同预报时效。残差定义为
    actual - base_forecast，其中 base_forecast 是未加运行期校正的固定模型包输出。
    """
    ledger_path = ledger_path or forecast_ledger_path(FORECAST_VERIFICATION_LEDGER_FILE)
    model_version = str(model.get("trained_at") or "")
    corrections = {str(lead): {"pm25": 0.0, "o3": 0.0} for lead in leads}
    audit: dict[str, object] = {
        "method": "formal_base_forecast_residual_v1",
        "residual_definition": "实测值-运行期校正前预测值",
        "forecast_information_cutoff": (reference - timedelta(days=1)).isoformat(),
        "model_version": model_version,
        "first_formal_forecast_only": True,
        "minimum_samples_per_lead": minimum_samples,
        "maximum_recent_samples_per_lead": window,
        "corrections": corrections,
        "diagnostics": {},
        "causal_warning": "稳定残差表示模型存在系统性失配，不能单独证明排放发生变化。",
    }
    if not ledger_path.is_file():
        audit["status"] = "尚无正式预测验证台账，未启用运行期校正"
        return audit

    with ledger_path.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    actual_by_day = _forecast_actual_map(pollution)
    labels = {"pm25": "PM2.5", "o3": "O3"}
    # 每个预报时效独立筛选，排除补建、模型不符和预测起点之后才可知的记录。
    for lead in leads:
        lead_rows = []
        for row in rows:
            if str(row.get("是否首次正式预测") or "") != "是":
                continue
            if str(row.get("是否补建") or "") == "是":
                continue
            if str(row.get("模型版本") or "") != model_version:
                continue
            try:
                target = date.fromisoformat(str(row.get("目标日") or ""))
                row_lead = int(str(row.get("提前天数") or ""))
            except (TypeError, ValueError):
                continue
            if row_lead != lead or target >= reference or target.isoformat() not in actual_by_day:
                continue
            lead_rows.append((target, row, actual_by_day[target.isoformat()]))
        lead_rows.sort(key=lambda item: item[0])
        for key, label in labels.items():
            residual_values: list[float] = []
            for _target, row, actual in lead_rows:
                base = parse_finite_number(row.get(f"{label}校正前预测"))
                observed = parse_finite_number(actual.get(key))
                if base is not None and observed is not None:
                    residual_values.append(float(observed - base))
            cap = max(2.0, float(model.get("metrics", {}).get(key, {}).get("mae", 0.0)))
            diagnostic = _stable_residual_correction(
                residual_values, minimum_samples=minimum_samples, window=window, cap=cap
            )
            corrections[str(lead)][key] = float(diagnostic["correction"])
            audit["diagnostics"][f"lead_{lead}_{key}"] = diagnostic
    enabled = any(
        abs(float(value)) > 1e-12
        for by_pollutant in corrections.values()
        for value in by_pollutant.values()
    )
    audit["status"] = "已启用稳定残差校正" if enabled else "样本或稳定性不足，运行期校正为0"
    return audit


# ── [F03] 污染实况 ──
# 实况是已经观测到的污染物浓度。用于预测前，先确定当时能取得哪些小时的数据。
def parse_excel_date(value: object, epoch: datetime) -> date | None:
    """解析 Excel 序号、日期对象或文本中的日期。"""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        return from_excel(value, epoch).date()
    parts = re.findall(r"\d+", str(value))
    if len(parts) >= 3:
        try:
            return date(int(parts[0]), int(parts[1]), int(parts[2]))
        except ValueError:
            return None
    return None


def parse_finite_number(value: object) -> float | None:
    """将输入转换为有限数值，排除无效值。"""
    try:
        result = float(value)
    except (TypeError, ValueError, OverflowError):
        return None
    return result if math.isfinite(result) else None


def import_pollution_xlsx(source: Path, output: Path = DEFAULT_HISTORY) -> list[dict]:
    """从历史总表导入景德镇城市日均；按城市代码定位，避免乱码表头影响。"""
    if not source.is_file():
        raise ForecastError(f"找不到历史污染物工作簿：{source}")
    workbook = load_workbook(source, read_only=True, data_only=True)
    if "数据源各地市" not in workbook.sheetnames:
        raise ForecastError("工作簿中没有“数据源各地市”工作表。")
    sheet = workbook["数据源各地市"]
    rows: list[dict] = []
    for values in sheet.iter_rows(min_row=2, values_only=True):
        code = str(values[1]).strip().removesuffix(".0") if len(values) > 1 else ""
        if code != TARGET_CODE:
            continue
        day = parse_excel_date(values[3], workbook.epoch)
        so2, no2, co, o3, pm25, pm10, aqi = (
            parse_finite_number(values[i]) if len(values) > i else None for i in range(4, 11)
        )
        if day and pm25 is not None and o3 is not None and aqi is not None:
            rows.append({
                "date": day.isoformat(), "so2": so2, "no2": no2, "co": co,
                "o3": o3, "pm25": pm25, "pm10": pm10, "aqi": aqi,
            })
    workbook.close()
    by_date = {row["date"]: row for row in rows}
    rows = [by_date[key] for key in sorted(by_date)]
    if len(rows) < 365:
        raise ForecastError(f"有效景德镇日数据只有 {len(rows)} 天，不足一年。")
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(rows[0]))
        writer.writeheader(); writer.writerows(rows)
    return rows


def load_pollution(path: Path = DEFAULT_HISTORY) -> list[dict]:
    """按列读取污染物历史 CSV。"""
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    result = []
    for row in rows:
        converted = {"date": row["date"]}
        for key in row:
            if key != "date":
                converted[key] = parse_finite_number(row[key])
        result.append(converted)
    return result


# ── 保存已经校验的污染历史，写入失败时保留原 CSV ──
def save_pollution(rows: list[dict], path: Path = DEFAULT_HISTORY) -> None:
    """核对历史记录后通过临时文件写回序列。"""
    if not rows:
        raise ForecastError("污染物历史数据为空，不能保存。")
    with _write_forecast_file_atomically(path, encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)


def read_portal_city_daily_rows(path: Path) -> list[dict]:
    """读取城市日均平台导出中的景德镇行。"""
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_index(0)
        rows: list[dict] = []
        for index in range(sheet.nrows):
            values = sheet.row_values(index)
            if len(values) < 11:
                continue
            code = str(values[1]).strip().removesuffix(".0")
            if code != TARGET_CODE:
                continue
            day = parse_excel_date(values[3], datetime(1899, 12, 30))
            if day is None:
                continue
            so2, no2, co, o3, pm25, pm10, aqi = (
                parse_finite_number(values[i]) for i in range(4, 11)
            )
            if pm25 is None or o3 is None or aqi is None:
                continue
            rows.append({
                "date": day.isoformat(), "so2": so2, "no2": no2, "co": co,
                "o3": o3, "pm25": pm25, "pm10": pm10, "aqi": aqi,
            })
    finally:
        workbook.release_resources()
    by_date = {row["date"]: row for row in rows}
    return [by_date[key] for key in sorted(by_date)]


def append_latest_portal_days(reference: date, history_path: Path = DEFAULT_HISTORY) -> list[dict]:
    """把昨日回顾下载的新城市日均追加到模型历史；既有基线日期绝不覆盖。"""
    rows = load_pollution(history_path)
    latest = date.fromisoformat(rows[-1]["date"])
    folder = PROJECT_DIR / "briefing_outputs" / (reference - timedelta(days=1)).isoformat()
    candidates = briefing_city_daily_candidates(folder)
    if not candidates:
        return rows
    additions = [
        row for row in read_portal_city_daily_rows(candidates[-1])
        if date.fromisoformat(row["date"]) > latest
    ]
    if additions:
        merged = {row["date"]: row for row in [*rows, *additions]}
        rows = [merged[key] for key in sorted(merged)]
        save_pollution(rows, history_path)
    return rows


def briefing_city_daily_candidates(folder: Path) -> list[Path]:
    """在新“下载数据”目录或旧版外层目录中定位城市日均实况文件。"""
    search_dirs = (folder / "下载数据", folder)
    for source_dir in search_dirs:
        candidates = sorted(source_dir.glob("city_daily_raw_*.xls"))
        if candidates:
            return candidates
    for source_dir in search_dirs:
        # 兼容更早期未区分raw/reviewed的归档命名。
        candidates = sorted(source_dir.glob("city_daily_*.xls"))
        if candidates:
            return candidates
    return []


def prepare_evening_pollution_context(
    *,
    run_day: date,
    output_dir: Path,
    state_path: Path,
    show_browser: bool = False,
    history_path: Path = DEFAULT_HISTORY,
    cutoff_hour: int = EVENING_CUTOFF_HOUR,
    context_mode: str = EVENING_BASE,
) -> tuple[list[dict], dict, dict]:
    """刷新近期完整日均，并形成运行日截至指定小时的临近代理值。"""
    from jingdezhen_air.workflows.briefing import EXPECTED_NATIONAL_STATION_COUNT, download_city_daily_data
    from jingdezhen_air.workflows.daily_charts import (
        HOURLY_CHILD_LABELS,
        HOURLY_PARENT_LABELS,
        HOURLY_REPORT_LABELS,
        download_text_report,
        parse_partial_hourly_for_forecast,
        select_target_stations,
    )

    if not state_path.is_file():
        raise ForecastError("尚未找到省空气质量平台登录会话，请先在主菜单进入“登录数据平台”完成登录。")
    history = load_pollution(history_path)
    if not history:
        raise ForecastError("预测历史数据为空。")
    latest_complete_day = run_day - timedelta(days=1)
    saved_latest = date.fromisoformat(history[-1]["date"])
    refresh_start = min(
        run_day - timedelta(days=EVENING_RECENT_DAYS),
        saved_latest + timedelta(days=1),
    )
    refresh_start = max(refresh_start, date.fromisoformat(history[0]["date"]))
    raw_dir = output_dir / "污染物输入"
    raw_dir.mkdir(parents=True, exist_ok=True)
    context_name = "前一日17时预测" if context_mode == EVENING_BASE else "当日正式预测"
    try:
        recent_path, stations = download_city_daily_data(
            state_path=state_path,
            output_dir=raw_dir,
            start_date=refresh_start,
            end_date=latest_complete_day,
            expected_stations=EXPECTED_NATIONAL_STATION_COUNT,
            show_browser=show_browser,
            verity_state="0",
            file_tag="forecast_recent_raw",
            ns_type="2",
        )
    except Exception as error:
        raise ForecastError(f"{context_name}刷新近期城市日均失败：{error}") from error

    recent_rows = read_portal_city_daily_rows(recent_path)
    recent_by_date = {row["date"]: row for row in recent_rows}
    if latest_complete_day.isoformat() not in recent_by_date:
        raise ForecastError(
            f"平台导出的近期城市日均尚未包含{latest_complete_day.isoformat()}，不能进行{context_name}。"
        )
    saved_by_date = {row["date"]: row for row in history}
    differences = [
        {
            "date": key,
            "saved": saved_by_date[key],
            "latest_export": recent_by_date[key],
        }
        for key in sorted(set(saved_by_date) & set(recent_by_date))
        if saved_by_date[key] != recent_by_date[key]
    ]

    runtime_by_date = dict(saved_by_date)
    runtime_by_date.update(recent_by_date)
    runtime_history = [
        runtime_by_date[key] for key in sorted(runtime_by_date)
        if date.fromisoformat(key) <= latest_complete_day
    ]
    persistent_by_date = dict(saved_by_date)
    # 对已存日期保留原值，新观测只填空缺。当天小时代理值不追加为正式日均。
    for key, row in recent_by_date.items():
        persistent_by_date.setdefault(key, row)
    if len(persistent_by_date) != len(saved_by_date):
        save_pollution(
            [persistent_by_date[key] for key in sorted(persistent_by_date)],
            history_path,
        )

    recent_dates = [
        latest_complete_day - timedelta(days=offset)
        for offset in range(EVENING_RECENT_DAYS - 1, -1, -1)
    ]
    missing_recent = [day.isoformat() for day in recent_dates if day.isoformat() not in runtime_by_date]
    if missing_recent:
        raise ForecastError(
            f"预测所需最近{EVENING_RECENT_DAYS}天日均数据不连续，首个缺失日期为{missing_recent[0]}。"
        )

    station_codes, station_names = select_target_stations(stations)
    hourly_path = raw_dir / f"四国控站小时值_{run_day}_01至{cutoff_hour:02d}.xls"
    try:
        download_text_report(
            state_path=state_path,
            output_path=hourly_path,
            parent_labels=HOURLY_PARENT_LABELS,
            intermediate_labels=HOURLY_CHILD_LABELS,
            report_labels=HOURLY_REPORT_LABELS,
            start_date=run_day,
            end_date=run_day,
            verity_state="0",
            show_browser=show_browser,
            station_codes=station_codes,
            station_names=station_names,
            ns_type="1",
            select_hourly=True,
            hourly_window=True,
            hourly_start_hour=1,
            hourly_end_hour=cutoff_hour,
            direct_report_path="/Page/StationSearchHourQuery",
        )
        partial = parse_partial_hourly(
            hourly_path,
            observation_date=run_day,
            cutoff_hour=cutoff_hour,
            minimum_valid_hours=(
                12 if context_mode == EVENING_BASE else min(3, cutoff_hour)
            ),
            allow_short_o3_window=context_mode != EVENING_BASE,
            quality_control_path=raw_dir / "小时预测输入质控记录.json",
        )
    except Exception as error:
        raise ForecastError(f"{context_name}下载或计算当天小时浓度失败：{error}") from error

    audit = {
        "mode": context_mode,
        "run_day": run_day.isoformat(),
        "forecast_start": (
            run_day + timedelta(days=1) if context_mode == EVENING_BASE else run_day
        ).isoformat(),
        "formal_daily_cutoff": latest_complete_day.isoformat(),
        "recent_daily_period": [refresh_start.isoformat(), latest_complete_day.isoformat()],
        "recent_daily_source": str(recent_path.resolve()),
        "hourly_source": str(hourly_path.resolve()),
        "hourly_requested_cutoff": f"{run_day.isoformat()} {cutoff_hour:02d}:00",
        "hourly_actual_cutoff": (
            f"{run_day.isoformat()} {int(partial['actual_latest_hour']):02d}:00"
        ),
        "runtime_recent_values_overrode_saved_count": len(differences),
        "runtime_recent_value_differences": differences,
        "persistent_history_policy": "只追加缺失日期；平台同日后续变化只用于本次运行并留痕，不覆盖历史基线",
        "same_day_proxy_policy": (
            "PM2.5取01时至实际最新小时的城市小时均值之均值；"
            + (
                "O3取同一时段城市小时均值的最大连续8小时滑动均值；"
                if bool(partial.get("o3_proxy_is_full_8h")) else
                f"O3因上午尚不足8小时，取连续{partial.get('o3_proxy_window_hours')}"
                "小时城市均值窗口作为临时状态；"
            )
            + "二者仅作为当日临时特征，不写入历史训练数据"
        ),
        "hourly_quality_control": partial.get("quality_control") or {},
    }
    audit_name = "17时预测输入审计.json" if context_mode == EVENING_BASE else "当日预测输入审计.json"
    partial_name = "17时当日临时浓度.json" if context_mode == EVENING_BASE else "当日上午临时浓度.json"
    write_json(output_dir / audit_name, audit)
    write_json(output_dir / partial_name, partial)
    return runtime_history, partial, audit


# ── 逐年导入城市日值，先留覆盖与缺日证据，再提交历史 CSV ──
def import_platform_exports(folder: Path = MANUAL_IMPORT_DIR, output: Path = DEFAULT_HISTORY) -> list[dict]:
    """合并平台逐年导出的城市日均 .xls/.xlsx，并进行日期完整性审计。"""
    files = sorted([*folder.glob("*.xls"), *folder.glob("*.xlsx")])
    if not files:
        raise ForecastError(f"{folder} 中没有找到年度 Excel 文件。")
    # 预测与趋势必须保持平台原始序列一致：导出文件优先；现有数据仅补导出未覆盖的日期。
    existing = load_pollution(output) if output.is_file() else []
    merged: dict[str, dict] = {row["date"]: row for row in existing}
    sources: dict[str, str] = {row["date"]: "现有复核基线" for row in existing}
    overridden_existing: list[dict] = []

    def accept(values: tuple | list, epoch: datetime, source: Path, compact: bool) -> None:
        """两种读表循环按行调用，核验城市与日期后更新外层合并记录及来源表。"""
        if compact:
            if len(values) < 9 or str(values[0]).strip() != "景德镇市":
                return
            day = parse_excel_date(values[1], epoch)
            so2, no2, pm10, co, o3, pm25, aqi = (parse_finite_number(values[i]) for i in range(2, 9))
        else:
            if len(values) < 11:
                return
            code = str(values[1]).strip().removesuffix(".0")
            if code != TARGET_CODE:
                return
            day = parse_excel_date(values[3], epoch)
            so2, no2, co, o3, pm25, pm10, aqi = (parse_finite_number(values[i]) for i in range(4, 11))
        if day is None:
            return
        if pm25 is None or o3 is None or aqi is None:
            return
        row = {
            "date": day.isoformat(), "so2": so2, "no2": no2, "co": co,
            "o3": o3, "pm25": pm25, "pm10": pm10, "aqi": aqi,
        }
        if row["date"] in merged and merged[row["date"]] != row:
            if sources[row["date"]] != "现有复核基线":
                raise ForecastError(
                    f"{row['date']} 在 {sources[row['date']]} 与 {source.name} 中存在平台导出冲突。"
                )
            overridden_existing.append({
                "date": row["date"], "replaced_source": sources[row["date"]],
                "platform_source": source.name, "replaced": merged[row["date"]], "platform": row,
            })
        merged[row["date"]] = row
        sources[row["date"]] = source.name

    # 两种文件格式共用 accept，逐行登记在内存中，先不覆盖历史文件。
    for source in files:
        if source.suffix.lower() == ".xls":
            workbook = xlrd.open_workbook(source, on_demand=True)
            try:
                sheet = workbook.sheet_by_index(0)
                epoch = datetime(1899, 12, 30)
                headers = [str(item).strip() for item in sheet.row_values(1)] if sheet.nrows > 1 else []
                compact = headers[:2] == ["区域", "日期"]
                for index in range(sheet.nrows):
                    accept(sheet.row_values(index), epoch, source, compact)
            finally:
                # 即使发现重复日期冲突，也释放报表，便于更正后立即重试。
                workbook.release_resources()
        else:
            workbook = load_workbook(source, read_only=True, data_only=True)
            try:
                sheet = workbook[workbook.sheetnames[0]]
                header_rows = list(sheet.iter_rows(min_row=2, max_row=2, values_only=True))
                headers = [str(item).strip() for item in header_rows[0]] if header_rows else []
                compact = headers[:2] == ["区域", "日期"]
                for values in sheet.iter_rows(values_only=True):
                    accept(values, workbook.epoch, source, compact)
            finally:
                workbook.close()
    rows = [merged[key] for key in sorted(merged)]
    missing = []
    if rows:
        present = {date.fromisoformat(row["date"]) for row in rows}
        first, last = min(present), max(present)
        missing = [
            (first + timedelta(days=i)).isoformat()
            for i in range((last - first).days + 1)
            if first + timedelta(days=i) not in present
        ]
    # 根据来源和日期连续性决定能否写入，拒绝原因随本次审计保留。
    rejection_reason = None
    if all(source == "现有复核基线" for source in sources.values()):
        rejection_reason = "年度文件未提供有效的景德镇市日值"
    elif len(rows) < 365:
        rejection_reason = f"年度文件合并后只有 {len(rows)} 个有效日"
    elif len(missing) > max(10, len(rows) * 0.02):
        rejection_reason = f"历史序列缺少 {len(missing)} 天，超过容许范围"
    # 无论是否接受，都保留缺日清单。只有校验通过才替换历史数据。
    write_json(DATA_DIR / "manual_import_audit.json", {
        "source_files": [item.name for item in files], "rows": len(rows),
        "period": {"start": rows[0]["date"], "end": rows[-1]["date"]} if rows else None,
        "missing_dates": missing, "missing_count": len(missing),
        "accepted": rejection_reason is None, "rejection_reason": rejection_reason,
        "platform_values_overrode_existing_count": len(overridden_existing),
        "override_examples": overridden_existing[:20],
        "policy": "预测/KZ使用平台原始序列；人工复核总表只用于正式简报回顾，不混入模型。",
    })
    if rejection_reason is not None:
        raise ForecastError(f"{rejection_reason}；请查看 manual_import_audit.json。")
    save_pollution(rows, output)
    return rows


# ── [F04] 训练与诊断 ──
# 用历史样本建立预测模型，再检查误差。看训练结果时留意输入日期和要预测的日期。
# ── 校验 ERA5 日期与气象序列齐全后替换本地历史 ──
def download_era5(start: date, end: date, output: Path = DEFAULT_ERA5) -> list[dict]:
    """经 Open-Meteo Archive API 获取 ERA5 日数据，无需 CDS 账号。"""
    variables = (
        "temperature_2m_max,temperature_2m_min,temperature_2m_mean,"
        "relative_humidity_2m_mean,precipitation_sum,wind_speed_10m_max,"
        "wind_direction_10m_dominant,shortwave_radiation_sum,pressure_msl_mean"
    )
    response = requests.get(
        "https://archive-api.open-meteo.com/v1/archive",
        params={
            "latitude": LATITUDE, "longitude": LONGITUDE,
            "start_date": start.isoformat(), "end_date": end.isoformat(),
            "daily": variables, "models": "era5", "timezone": "Asia/Shanghai",
        }, timeout=120,
    )
    if response.status_code != 200:
        raise ForecastError(f"ERA5 下载失败：HTTP {response.status_code} {response.text[:300]}")
    try:
        response_payload = response.json()
    except ValueError as error:
        raise ForecastError("ERA5 未返回有效 JSON，原气象历史保留。") from error
    daily = response_payload.get("daily") if isinstance(response_payload, dict) else None
    dates = daily.get("time") if isinstance(daily, dict) else None
    expected_dates = [
        (start + timedelta(days=offset)).isoformat()
        for offset in range((end - start).days + 1)
    ]
    # 日期与各列一一对应，漏日、重日或超出范围均不能替换已有历史。
    if not dates or not isinstance(dates, list) or not all(isinstance(day, str) for day in dates):
        raise ForecastError("ERA5 缺少有效日期序列，原气象历史保留。")
    if len(dates) != len(expected_dates) or sorted(dates) != expected_dates:
        raise ForecastError("ERA5 日期与请求范围不一致（漏日、重日或越界），原气象历史保留。")
    rows = []
    mapping = {
        "temperature_2m_max": "temp_max", "temperature_2m_min": "temp_min",
        "temperature_2m_mean": "temp_mean", "relative_humidity_2m_mean": "rh",
        "precipitation_sum": "precip", "wind_speed_10m_max": "wind_speed",
        "wind_direction_10m_dominant": "wind_direction", "shortwave_radiation_sum": "solar",
        "pressure_msl_mean": "pressure",
    }
    for day in dates:
        rows.append({"date": day})
    for source, target in mapping.items():
        values = daily.get(source)
        if not isinstance(values, list) or len(values) != len(dates):
            raise ForecastError(f"ERA5 的 {source} 列缺失或长度不符，原气象历史保留。")
        for row, raw_value in zip(rows, values):
            value = parse_finite_number(raw_value)
            if isinstance(raw_value, bool) or value is None:
                raise ForecastError(f"ERA5 的 {source} 在 {row['date']} 缺少有效数值，原气象历史保留。")
            row[target] = value
    rows.sort(key=lambda row: row["date"])
    # 日期序列与所需字段都校验完毕才打开临时输出，避免空响应覆盖已有气象记录。
    with _write_forecast_file_atomically(output, encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)
    return rows


def load_weather_history(path: Path = DEFAULT_ERA5) -> dict[str, dict]:
    """按日期整理历史气象 CSV。"""
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    return {
        row["date"]: {key: parse_finite_number(value) for key, value in row.items() if key != "date"}
        for row in rows
    }


# ── 缺测风向留空，实际 0° 仍是北风 ──
def circular_direction(value: float | None) -> tuple[float, float]:
    """把风向角转成周期连续的正弦和余弦分量。"""
    if value is None:
        return math.nan, math.nan
    radians = math.radians(value)
    return math.sin(radians), math.cos(radians)


# ── 使用统一方位识别，保留已部署模型对有效方位和明确多变风的编码 ──
def _legacy_model_wind_bearing(text: str) -> float | None:
    """按现役模型沿用的风向编码还原角度。"""
    if text.strip() == "微风且风向多变":
        # 旧模型把明确的多变风类别编码为 0°。未知、空值无需沿用该编码。
        return 0.0
    bearing = wind_direction_degrees(text)
    if bearing is None or bearing % 45 == 0:
        return bearing
    # 旧模型把 16 方位中的斜向细分归到相邻对角方向，例如东北偏北归到东北。
    return 45.0 + 90.0 * (bearing // 90.0)


# ── 生成训练与预测共用的特征向量，保留缺测与真实零值的区别 ──
def build_feature(day: date, history: list[dict], weather: dict) -> list[float]:
    """按模型约定顺序组合污染历史和当日气象特征。"""
    if len(history) < 30:
        raise ForecastError("至少需要30天连续污染物数据才能预测。")
    def lag(key: str, n: int) -> float:
        """组装特征时从外层历史末尾回取第 n 条指标，缺值返回 NaN。"""
        value = parse_finite_number(history[-n].get(key))
        return value if value is not None else math.nan
    def rolling(key: str, n: int) -> float:
        """组装特征时仅平均最近 n 条中的有效指标，无样本返回 NaN。"""
        values = [
            value for item in history[-n:]
            if (value := parse_finite_number(item.get(key))) is not None
        ]
        return fmean(values) if values else math.nan
    direction = weather.get("wind_direction")
    if isinstance(direction, str):
        direction = _legacy_model_wind_bearing(direction)
    wind_sin, wind_cos = circular_direction(parse_finite_number(direction))
    doy_angle = 2 * math.pi * day.timetuple().tm_yday / 365.25
    temp_mean = parse_finite_number(weather.get("temp_mean"))
    low = parse_finite_number(weather.get("temp_min"))
    high = parse_finite_number(weather.get("temp_max"))
    if temp_mean is None and low is not None and high is not None:
        temp_mean = (low + high) / 2
    temp_range = math.nan
    if low is not None and high is not None:
        # 现役模型按旧温差拟合，零度端点沿用原编码，待独立候选模型评估后再切换。
        temp_range = (temp_mean if high == 0 else high) - (temp_mean if low == 0 else low)
    precipitation = parse_finite_number(weather.get("precip"))
    wind_speed = parse_finite_number(weather.get("wind_speed"))
    humidity = parse_finite_number(weather.get("rh"))
    # 训练和预测按位置解释特征，返回顺序必须与 FEATURES 对齐。
    return [
        lag("pm25", 1), lag("pm25", 2), lag("pm25", 3), lag("pm25", 7),
        rolling("pm25", 7), rolling("pm25", 30),
        lag("o3", 1), lag("o3", 2), lag("o3", 3), lag("o3", 7), rolling("o3", 7),
        lag("aqi", 1), lag("aqi", 2), lag("aqi", 3), lag("aqi", 7), rolling("aqi", 7),
        temp_mean if temp_mean is not None else math.nan, temp_range,
        precipitation if precipitation is not None else math.nan,
        wind_speed if wind_speed is not None else math.nan,
        wind_sin, wind_cos, math.sin(doy_angle), math.cos(doy_angle),
        (day - date(2021, 1, 1)).days / 365.25,
        humidity if humidity is not None else math.nan,
        high if high is not None else math.nan,
        solar_transmittance(day, parse_finite_number(weather.get("solar"))),
    ]


def weighted_ridge(x: np.ndarray, y: np.ndarray, weights: np.ndarray, alpha: float) -> np.ndarray:
    """求解带样本权重与岭惩罚的回归系数。"""
    root_w = np.sqrt(weights)[:, None]
    xw, yw = x * root_w, y * root_w
    penalty = np.eye(x.shape[1]) * alpha
    penalty[0, 0] = 0.0
    return np.linalg.solve(xw.T @ xw + penalty, xw.T @ yw)


# ── 保留核心数据齐全的样本；辐射单独交给 O3 的候选验证 ──
def prepare_matrix(pollution: list[dict], weather_by_date: dict[str, dict]):
    """按日期配对污染和气象资料，返回特征矩阵、目标矩阵与日期。"""
    x_rows, y_rows, days = [], [], []
    for index in range(30, len(pollution)):
        row = pollution[index]
        weather = weather_by_date.get(row["date"])
        if not weather:
            continue
        day = date.fromisoformat(row["date"])
        features = build_feature(day, pollution[:index], weather)
        targets = [parse_finite_number(row.get(key)) for key in POLLUTANTS]
        if not np.isfinite(features[:-1]).all() or any(value is None for value in targets):
            continue
        x_rows.append(features)
        y_rows.append(targets)
        days.append(day)
    if len(x_rows) < 300:
        raise ForecastError(f"污染物与ERA5对齐后只有 {len(x_rows)} 天，无法可靠训练。")
    return np.asarray(x_rows), np.asarray(y_rows), days


# ── 拟合各污染物并用同日留出样本筛选 O3 辐射特征 ──
def train_model(
    pollution_path: Path = DEFAULT_HISTORY,
    weather_path: Path = DEFAULT_ERA5,
    model_path: Path = DEFAULT_MODEL,
) -> dict:
    """按时间划分训练和验证样本，估计模型参数并保存训练结果。"""
    pollution = load_pollution(pollution_path)
    weather = load_weather_history(weather_path)
    feature_matrix, target_matrix, sample_dates = prepare_matrix(pollution, weather)
    # 用时间分界隔开训练与验证，是否启用辐射特征只取决于训练段。
    validation_start_index = max(240, len(feature_matrix) - 90)
    solar_column = FEATURES.index("solar_transmittance")
    solar_training_mask = np.isfinite(feature_matrix[:validation_start_index, solar_column])
    solar_validation_mask = np.isfinite(feature_matrix[validation_start_index:, solar_column])
    solar_training_days = int(solar_training_mask.sum())
    solar_validation_days = int(solar_validation_mask.sum())
    # 完全无可用训练辐射时省略最后一个可选特征，保留旧模型识别的特征前缀。
    model_features = FEATURES if solar_training_days else FEATURES[:-1]
    feature_matrix = feature_matrix[:, :len(model_features)]
    x_train, y_train = feature_matrix[:validation_start_index], target_matrix[:validation_start_index]
    if solar_training_days:
        training_solar = x_train[solar_training_mask, solar_column]
        feature_means = np.r_[x_train[:, :solar_column].mean(axis=0), training_solar.mean()]
        feature_scales = np.r_[x_train[:, :solar_column].std(axis=0), training_solar.std()]
    else:
        feature_means, feature_scales = x_train.mean(axis=0), x_train.std(axis=0)
    feature_scales[feature_scales < 1e-9] = 1.0
    design = np.column_stack([np.ones(len(x_train)), (x_train - feature_means) / feature_scales])
    # 半衰期约两年：近期基准变化权重更大，老数据主要学习气象响应与极端范围。
    ages = np.asarray([(sample_dates[validation_start_index - 1] - item).days for item in sample_dates[:validation_start_index]])
    weights = np.exp(-math.log(2) * ages / 730.0)
    # PM2.5维持已验证口径；太阳辐射只进入O3，避免给其他目标引入无效波动。
    excluded_features = {
        "pm25": {"rh", "temp_max", "solar_transmittance"},
        # O3 先拟合无辐射基线；只有可公平对照时才试加辐射。
        "o3": {"temp_mean", "solar_transmittance"},
        # AQI只用于递推历史；正式AQI仍由PM2.5和O3预测浓度反算。
        "aqi": {"temp_max", "solar_transmittance"},
    }
    coefficient_columns = []
    solar_selection = {
        "accepted": False,
        "rule": "留出集MAE至少改善0.10且RMSE不得恶化",
        "training_days_with_solar": solar_training_days,
        "validation_days_with_solar": solar_validation_days,
        "baseline_mae": None,
        "candidate_mae": None,
        "baseline_rmse": None,
        "candidate_rmse": None,
    }
    validation_features = feature_matrix[validation_start_index:]
    validation_design = np.column_stack([
        np.ones(len(validation_features)), (validation_features - feature_means) / feature_scales
    ])
    validation_targets = target_matrix[validation_start_index:]
    for target_index, key in enumerate(POLLUTANTS):
        selected_column_indices = [0] + [
            index + 1 for index, name in enumerate(model_features)
            if name not in excluded_features[key]
        ]
        # 基线始终使用其本身所需的列，太阳辐射缺失不会污染其他目标。
        fitted = weighted_ridge(
            design[:, selected_column_indices], y_train[:, [target_index]], weights, alpha=8.0
        )[:, 0]
        if key == "o3":
            # 严格复用原来至少 240 天训练、60 天验证的最低样本尺度。
            if solar_training_days >= 240 and solar_validation_days >= 60:
                candidate_columns = [*selected_column_indices, solar_column + 1]
                paired_train = design[solar_training_mask]
                paired_targets = y_train[solar_training_mask, target_index, None]
                paired_weights = weights[solar_training_mask]
                paired_validation = validation_design[solar_validation_mask]
                actual = validation_targets[solar_validation_mask, target_index]
                candidate_fit = weighted_ridge(
                    paired_train[:, candidate_columns], paired_targets, paired_weights, alpha=8.0
                )[:, 0]
                paired_baseline_fit = weighted_ridge(
                    paired_train[:, selected_column_indices], paired_targets, paired_weights, alpha=8.0
                )[:, 0]
                candidate_errors = actual - paired_validation[:, candidate_columns] @ candidate_fit
                baseline_errors = actual - paired_validation[:, selected_column_indices] @ paired_baseline_fit
                candidate_mae = float(np.mean(np.abs(candidate_errors)))
                baseline_mae = float(np.mean(np.abs(baseline_errors)))
                candidate_rmse = float(np.sqrt(np.mean(candidate_errors ** 2)))
                baseline_rmse = float(np.sqrt(np.mean(baseline_errors ** 2)))
                accepted = candidate_mae <= baseline_mae - 0.10 and candidate_rmse <= baseline_rmse
                solar_selection.update(
                    accepted=accepted, baseline_mae=baseline_mae, candidate_mae=candidate_mae,
                    baseline_rmse=baseline_rmse, candidate_rmse=candidate_rmse,
                )
                if accepted:
                    selected_column_indices, fitted = candidate_columns, candidate_fit
            else:
                solar_selection["reason"] = "辐射有效样本不足，保留不含辐射的 O3 基线"
        full = np.zeros(design.shape[1], dtype=float)
        full[selected_column_indices] = fitted
        coefficient_columns.append(full)
    coefficients = np.column_stack(coefficient_columns)

    # 发布预测一直使用训练均值中和暂缺输入；全样本误差与近期偏差用同一规则。
    evaluation_features = np.where(np.isfinite(feature_matrix), feature_matrix, feature_means)
    all_pred = np.column_stack([
        np.ones(len(feature_matrix)), (evaluation_features - feature_means) / feature_scales
    ]) @ coefficients
    all_resid = target_matrix - all_pred
    residuals = all_resid[validation_start_index:]
    metrics = {}
    intervals = {}
    for i, key in enumerate(POLLUTANTS):
        errors = residuals[:, i]
        metrics[key] = {
            "mae": float(np.mean(np.abs(errors))),
            "rmse": float(np.sqrt(np.mean(errors ** 2))),
            "bias": float(np.mean(errors)),
        }
        intervals[key] = {
            "q10": float(np.quantile(errors, 0.10)),
            "q90": float(np.quantile(errors, 0.90)),
            "q15": float(np.quantile(errors, 0.15)),
            "q85": float(np.quantile(errors, 0.85)),
            "q05": float(np.quantile(errors, 0.05)),
            "q95": float(np.quantile(errors, 0.95)),
        }

    recent_bias = {}
    for i, key in enumerate(POLLUTANTS):
        def mean_tail(n: int) -> float:
            """在当前指标的残差序列末尾分别取 7、30、90 条均值供组合校正。"""
            return float(np.mean(all_resid[-min(n, len(all_resid)):, i]))
        raw = 0.50 * mean_tail(7) + 0.30 * mean_tail(30) + 0.20 * mean_tail(90)
        cap = max(2.0, 1.5 * metrics[key]["mae"])
        recent_bias[key] = float(np.clip(raw, -cap, cap))

    years = sorted({item.year for item in sample_dates})
    payload = {
        "schema_version": 5,
        "trained_at": datetime.now().isoformat(timespec="seconds"),
        "training_period": {"start": sample_dates[0].isoformat(), "end": sample_dates[-1].isoformat()},
        "training_days": len(feature_matrix), "history_years": years,
        "status": "五年数据试运行版" if len(years) >= 5 else "初始版（历史不足五年）",
        "scope": "景德镇市四个国控站形成的城市日均值",
        "features": list(model_features), "targets": list(POLLUTANTS),
        "feature_target_policy": {
            "pm25": "保持原模型特征，不使用湿度、最高气温和太阳辐射",
            "o3": (
                "日照透过率通过留出集筛选后启用；未来辐射由天气预报内部估算"
                if solar_selection["accepted"]
                else "日照透过率未纳入本次O3模型；继续保存内部云量和辐射估算供复核"
            ),
            "aqi": "使用湿度但不使用太阳辐射；正式AQI仍由PM2.5和O3预测浓度按HJ 633反算",
        },
        "means": feature_means.tolist(), "scales": feature_scales.tolist(),
        "coefficients": coefficients.tolist(), "metrics": metrics,
        "residual_intervals": intervals, "recent_bias": recent_bias,
        "interval_policy": {
            "pm25": "留出误差q15—q85并取最近整数，目标总宽度约10 μg/m³",
            "o3": "留出误差q15—q85并取最近整数，目标总宽度约38 μg/m³",
        },
        "recency_weighting": {"half_life_days": 730, "purpose": "适应年度基准漂移"},
        "feature_selection": {"solar_transmittance_for_o3": solar_selection},
        "retraining_policy": "首次训练；补齐五年数据或监测口径发生变化时人工重训",
    }
    # 先拒绝 NaN/Infinity，再一次性替换模型包；失败不会覆盖旧版。
    try:
        model_json = json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False)
    except ValueError as error:
        raise ForecastError("训练结果包含非有限数值，原模型保留。") from error
    with _write_forecast_file_atomically(model_path, encoding="utf-8") as stream:
        stream.write(model_json)
    return payload


def kz_filter(values: np.ndarray, window: int, iterations: int) -> np.ndarray:
    """边缘采用有效样本归一化的 KZ(m,k) 反复移动平均。"""
    result = np.asarray(values, dtype=float)
    kernel = np.ones(window, dtype=float)
    for _ in range(iterations):
        valid = np.isfinite(result).astype(float)
        filled = np.nan_to_num(result, nan=0.0)
        numerator = np.convolve(filled, kernel, mode="same")
        denominator = np.convolve(valid, kernel, mode="same")
        result = np.divide(numerator, denominator, out=np.full_like(numerator, np.nan), where=denominator > 0)
    return result


def trend_analysis(
    pollution_path: Path = DEFAULT_HISTORY,
    weather_path: Path = DEFAULT_ERA5,
    output_dir: Path = DATA_DIR / "trend",
) -> dict:
    """分解历史序列并保存趋势诊断。"""
    pollution = load_pollution(pollution_path)
    weather = load_weather_history(weather_path)
    rows = [row for row in pollution if row["date"] in weather and row.get("pm25") is not None]
    dates = [date.fromisoformat(row["date"]) for row in rows]
    values = np.asarray([row["pm25"] for row in rows], dtype=float)
    kz_short = kz_filter(values, 15, 3)
    kz_long = kz_filter(values, 365, 3) if len(values) >= 3 * 365 else np.full_like(values, np.nan)

    # 气象归一化：回归气温、湿度、降水、风、辐射、气压和季节项；
    # 以各月多年平均气象构建反事实，剥离年际气象差异。
    met_names = ("temp_mean", "rh", "precip", "wind_speed", "solar", "pressure")
    met_rows, valid_indices = [], []
    for i, row in enumerate(rows):
        met = weather[row["date"]]
        if all(met.get(key) is not None for key in met_names):
            day = dates[i]
            angle = 2 * math.pi * day.timetuple().tm_yday / 365.25
            met_rows.append([
                float(met[key]) for key in met_names
            ] + [math.sin(angle), math.cos(angle), (day - dates[0]).days / 365.25])
            valid_indices.append(i)
    normalized = np.full_like(values, np.nan)
    if len(met_rows) >= 300:
        mx = np.asarray(met_rows)
        my = values[valid_indices]
        mean, scale = mx.mean(axis=0), mx.std(axis=0)
        scale[scale < 1e-9] = 1.0
        design = np.column_stack([np.ones(len(mx)), (mx - mean) / scale])
        coef = weighted_ridge(design, my[:, None], np.ones(len(mx)), alpha=5.0)[:, 0]
        actual_fit = design @ coef
        climatology: dict[int, np.ndarray] = {}
        for month in range(1, 13):
            month_rows = [mx[j, :6] for j, idx in enumerate(valid_indices) if dates[idx].month == month]
            climatology[month] = np.mean(month_rows, axis=0)
        counter = mx.copy()
        for j, idx in enumerate(valid_indices):
            counter[j, :6] = climatology[dates[idx].month]
        counter_fit = np.column_stack([np.ones(len(counter)), (counter - mean) / scale]) @ coef
        # 观测值减去“实际气象相对月气候态”的模型效应。
        normalized[np.asarray(valid_indices)] = my - (actual_fit - counter_fit)

    annual = []
    for year in sorted({item.year for item in dates}):
        indices = [i for i, item in enumerate(dates) if item.year == year]
        annual.append({
            "year": year,
            "days": len(indices),
            "complete_year": len(indices) >= 350,
            "observed_mean": float(np.mean(values[indices])),
            "kz15_3_mean": float(np.nanmean(kz_short[indices])),
            "kz365_3_mean": None if np.all(np.isnan(kz_long[indices])) else float(np.nanmean(kz_long[indices])),
            "meteorology_normalized_mean": None if np.all(np.isnan(normalized[indices])) else float(np.nanmean(normalized[indices])),
        })
    status = "可进行五年趋势解释" if len(annual) >= 5 else "数据不足五年；仅输出诊断，不解释人为贡献"
    attribution = None
    comparable = [item for item in annual if item["complete_year"]]
    if len(comparable) >= 2:
        first, last = comparable[0], comparable[-1]
        observed_change = last["observed_mean"] - first["observed_mean"]
        observed_percent = observed_change / first["observed_mean"] * 100
        if first["meteorology_normalized_mean"] is not None and last["meteorology_normalized_mean"] is not None:
            non_met = last["meteorology_normalized_mean"] - first["meteorology_normalized_mean"]
            attribution = {
                "non_meteorological_change": non_met,
                "meteorological_contribution": observed_change - non_met,
                "interpretation": "非气象项包含排放变化、政策、人类活动及模型未解释因素；不是纯人为因果量。",
                "comparison_years": [first["year"], last["year"]],
            }
    elif len(annual) >= 2:
        first, last = annual[0], annual[-1]
        observed_change = last["observed_mean"] - first["observed_mean"]
        observed_percent = observed_change / first["observed_mean"] * 100
    else:
        observed_change = observed_percent = None
    payload = {
        "status": status,
        "warning": "KZ长期分量和气象归一化残差可估计非气象变化，但不能单独证明人为因果。",
        "parameters": {"short": "KZ(15,3)", "long": "KZ(365,3)；至少约3年数据才启用"},
        "period": {"start": dates[0].isoformat(), "end": dates[-1].isoformat()},
        "annual": annual,
        "observed_change_first_to_last": observed_change,
        "observed_percent_first_to_last": observed_percent,
        "attribution": attribution,
    }
    output_dir.mkdir(parents=True, exist_ok=True)
    write_json(output_dir / "trend_analysis.json", payload)
    with (output_dir / "kz_daily.csv").open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["date", "pm25_observed", "kz15_3", "kz365_3", "meteorology_normalized"])
        for i, day in enumerate(dates):
            writer.writerow([
                day.isoformat(), round(float(values[i]), 3), round(float(kz_short[i]), 3),
                "" if math.isnan(kz_long[i]) else round(float(kz_long[i]), 3),
                "" if math.isnan(normalized[i]) else round(float(normalized[i]), 3),
            ])
    workbook = Workbook()
    annual_sheet = workbook.active
    annual_sheet.title = "年度趋势"
    annual_sheet.append(["景德镇市 PM2.5 KZ 与气象归一化趋势分析"])
    annual_sheet.append(["说明", "非气象项包含排放、政策、人类活动及模型未解释因素，不等同于严格的人为因果量。"])
    headers = ["年份", "有效天数", "完整年度", "原始年均", "KZ(15,3)年均", "KZ(365,3)年均", "气象归一化年均"]
    annual_sheet.append(headers)
    for item in annual:
        annual_sheet.append([
            item["year"], item["days"], "是" if item["complete_year"] else "否",
            item["observed_mean"], item["kz15_3_mean"], item["kz365_3_mean"],
            item["meteorology_normalized_mean"],
        ])
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in annual_sheet[3]:
        cell.font = Font(bold=True); cell.fill = header_fill; cell.alignment = Alignment(horizontal="center")
    for row in annual_sheet.iter_rows(min_row=4, min_col=4, max_col=7):
        for cell in row:
            cell.number_format = "0.00"
    annual_sheet.freeze_panes = "A4"
    widths = {"A": 12, "B": 12, "C": 12, "D": 14, "E": 18, "F": 20, "G": 20}
    for column, width in widths.items():
        annual_sheet.column_dimensions[column].width = width
    chart = LineChart()
    chart.title = "PM2.5 年度变化（仅完整年度适合同比）"
    chart.y_axis.title = "μg/m³"; chart.x_axis.title = "年份"
    chart.add_data(Reference(annual_sheet, min_col=4, max_col=7, min_row=3, max_row=3 + len(annual)), titles_from_data=True)
    chart.set_categories(Reference(annual_sheet, min_col=1, min_row=4, max_row=3 + len(annual)))
    chart.height = 9; chart.width = 17
    annual_sheet.add_chart(chart, "I3")

    daily_sheet = workbook.create_sheet("逐日KZ")
    daily_sheet.append(["日期", "PM2.5观测", "KZ(15,3)", "KZ(365,3)", "气象归一化"])
    for i, day in enumerate(dates):
        daily_sheet.append([
            day, float(values[i]), float(kz_short[i]),
            None if math.isnan(kz_long[i]) else float(kz_long[i]),
            None if math.isnan(normalized[i]) else float(normalized[i]),
        ])
    for cell in daily_sheet[1]:
        cell.font = Font(bold=True); cell.fill = header_fill; cell.alignment = Alignment(horizontal="center")
    daily_sheet.freeze_panes = "A2"; daily_sheet.auto_filter.ref = daily_sheet.dimensions
    daily_sheet.column_dimensions["A"].width = 13
    for column in ("B", "C", "D", "E"):
        daily_sheet.column_dimensions[column].width = 18
    for row in daily_sheet.iter_rows(min_row=2, min_col=1, max_col=1):
        row[0].number_format = "yyyy-mm-dd"
    for row in daily_sheet.iter_rows(min_row=2, min_col=2, max_col=5):
        for cell in row:
            cell.number_format = "0.00"
    workbook.save(output_dir / "PM2.5_KZ趋势分析.xlsx")
    return payload


# ── 首次初始化。说明保留已有模型与训练的条件 ──
def initialize_forecast_data_and_model(args) -> None:
    """导入历史资料并初始化模型与趋势分析结果。"""
    source = args.pollution_xlsx.resolve()
    template = args.template.resolve()
    api_csv = args.api_key_csv.resolve()
    if not api_csv.is_file():
        raise ForecastError(f"找不到百炼 API Key CSV：{api_csv}")
    DEFAULT_TEMPLATE.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template, DEFAULT_TEMPLATE)
    preserved = False
    if DEFAULT_HISTORY.is_file() and DEFAULT_MODEL.is_file() and DEFAULT_ERA5.is_file():
        candidate = read_json(DEFAULT_MODEL)
        candidate_rows = load_pollution()
        candidate_features = list(candidate.get("features") or [])
        if (
            candidate.get("status") == "五年数据试运行版"
            and int(candidate.get("schema_version") or 0) >= 4
            and candidate_features == list(FEATURES[:len(candidate_features)])
            and len(candidate_rows) >= 5 * 365
        ):
            model, rows, preserved = candidate, candidate_rows, True
    if not preserved:
        rows = import_pollution_xlsx(source)
        start, end = date.fromisoformat(rows[0]["date"]), date.fromisoformat(rows[-1]["date"])
        download_era5(start, end)
        model = train_model()
    trend = trend_analysis()
    write_json(DEFAULT_SETTINGS, {
        "api_key_csv": str(api_csv), "vision_model": args.vision_model,
        "advice_model": args.advice_model or args.vision_model,
        "llm_advice_enabled": not args.disable_llm_advice,
        "template": str(DEFAULT_TEMPLATE), "weather_url": WEATHER_URL,
        "pollution_xlsx": str(source),
    })
    action = "已保留压缩包内的五年数据试运行模型" if preserved else "已完成首次训练"
    print(f"初始化完成：{len(rows)} 天污染物数据，{action}；模型状态：{model['status']}")
    print(f"趋势诊断：{trend['status']}")


# ── [F05] 天气取证 ──
# 保存天气来源和获取时的材料，便于事后核对当时使用的预报。
def local_chromium_executable() -> Path | None:
    """查找本机浏览器可执行文件。"""
    candidates = [
        Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
        Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
        Path.home() / r"AppData\Local\Google\Chrome\Application\chrome.exe",
        Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
        Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
        Path.home() / r"AppData\Local\Microsoft\Edge\Application\msedge.exe",
    ]
    return next((path for path in candidates if path.is_file()), None)


def launch_chromium(playwright, *, headless: bool, args: list[str] | None = None):
    """通过 Playwright 启动选定浏览器。"""
    kwargs: dict[str, object] = {"headless": headless}
    executable = local_chromium_executable()
    if executable is not None:
        kwargs["executable_path"] = str(executable)
    if args:
        kwargs["args"] = args
    return playwright.chromium.launch(**kwargs)


def _dismiss_weather_overlays(page) -> None:
    """尝试关闭遮挡天气内容的弹窗。"""
    try:
        page.keyboard.press("Escape")
    except Exception:
        return
    for selector in (
        "button[aria-label*='Close']", "button[aria-label*='close']",
        "button[aria-label*='关闭']", "button[data-testid*='close']",
        "button:has-text('Accept')", "button:has-text('I Understand')",
    ):
        try:
            button = page.locator(selector).first
            if button.is_visible(timeout=500):
                button.click(timeout=1_000)
        except Exception:
            pass


def _stack_png_cards(cards: list[bytes | Path], target: Path) -> Path | None:
    """按顺序拼接并保存预报卡片。"""
    images: list[Image.Image] = []
    try:
        for card in cards:
            source = BytesIO(card) if isinstance(card, bytes) else card
            with Image.open(source) as image:
                images.append(image.convert("RGB"))
        if not images:
            return None
        width = max(image.width for image in images)
        height = sum(image.height for image in images)
        canvas = Image.new("RGB", (width, height), "white")
        top = 0
        for image in images:
            canvas.paste(image, (0, top))
            top += image.height
        target.parent.mkdir(parents=True, exist_ok=True)
        canvas.save(target, format="PNG")
        return target
    finally:
        for image in images:
            image.close()


def capture_weather(
    output: Path,
    show_browser: bool = False,
    forecast_reference: date | None = None,
) -> Path:
    """打开天气页面，保存预报截图及提取资料。"""
    output.parent.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as p:
        browser = launch_chromium(p, headless=not show_browser)
        page = browser.new_page(locale="zh-CN", timezone_id="Asia/Shanghai", viewport={"width": 2200, "height": 1200})
        page.goto(WEATHER_METRIC_URL, wait_until="domcontentloaded", timeout=90_000)
        region = page.get_by_role("region", name="每日预报")
        region.wait_for(state="visible", timeout=60_000)
        page.wait_for_timeout(2_000)
        _dismiss_weather_overlays(page)
        # 区域外壳会先于实际预报行出现。必须等温度文字形成，不能截取灰色骨架屏。
        for _attempt in range(45):
            if len(re.findall(r"\d+\s*°", region.inner_text())) >= 7:
                break
            page.wait_for_timeout(1_000)
        else:
            raise ForecastError("Weather.com每日预报等待45秒后仍只有加载骨架，没有形成有效天气行。")
        page.wait_for_timeout(800)
        region.screenshot(path=str(output))
        humidity_records = []
        humidity_api_error = None
        publication_screenshot_errors: list[str] = []
        evidence_dir = output.parent / WEATHER_HUMIDITY_SCREENSHOT_DIR
        evidence_dir.mkdir(parents=True, exist_ok=True)
        buttons = region.locator("button[aria-expanded]")
        capture_reference = date.today()
        publication_reference = forecast_reference or capture_reference
        button_entries: list[tuple[int, object, object, str, date | None]] = []
        # Weather.com会在加载完成后再次替换每日卡片DOM。逐个调用nth().inner_text()
        # 容易在替换瞬间等待一个已经失效的节点；一次性读取全部标签可避免该竞态。
        try:
            button_labels = buttons.evaluate_all(
                "elements => elements.map((element, index) => "
                "(element.innerText || element.textContent || `第${index + 1}行`).split('\\n')[0].trim())"
            )
        except Exception as error:
            button_labels = []
            publication_screenshot_errors.append(f"每日卡片标签批量读取失败：{error}")
        for index, label in enumerate(button_labels):
            button = buttons.nth(index)
            label = str(label or f"第{index + 1}行").strip()
            try:
                row_date = parse_weather_date(label, capture_reference)
            except ForecastError:
                row_date = None
            button_entries.append((index, button, button.locator("xpath=../.."), label, row_date))
        # “今天晚上”和后一行明确日期可能映射为同一天；与天气标准化一致，
        # 按日期保留页面中靠后的明确日期行，避免发布图重复一天并漏掉第7天。
        entries_by_date = {
            entry[4]: entry for entry in button_entries
            if entry[4] is not None
            and publication_reference <= entry[4] <= publication_reference + timedelta(days=6)
        }
        target_entries = [entries_by_date[key] for key in sorted(entries_by_date)]
        try:
            overview_cards = [entry[2].screenshot() for entry in target_entries[:7]]
            if len(overview_cards) >= 7:
                _stack_png_cards(
                    overview_cards,
                    output.parent / WEATHER_SEVEN_DAY_OVERVIEW_FILE,
                )
            else:
                publication_screenshot_errors.append(
                    f"未来七天概览只找到{len(overview_cards)}个目标日期卡片"
                )
        except Exception as error:
            publication_screenshot_errors.append(f"未来七天概览生成失败：{error}")
        # 第一行可能只是“今天晚上”；保留8行可覆盖从明天起的连续7天预览。
        for index, button, _daily_item, label, _row_date in button_entries[:8]:
            record: dict[str, object] = {
                "source_row_number": index + 1,
                "date_label": label,
                "date": None,
                "humidity_day": None,
                "humidity_night": None,
                "humidity_mean": None,
                "evidence_screenshot": None,
            }
            try:
                record["date"] = parse_weather_date(label, date.today()).isoformat()
                if button.get_attribute("aria-expanded") != "true":
                    button.click(timeout=10_000)
                page.wait_for_timeout(500)
                daily_item = button.locator("xpath=../..")
                detail_text = daily_item.inner_text()
                humidity_day, humidity_night = extract_humidity_from_weather_detail(detail_text)
                values = [value for value in (humidity_day, humidity_night) if value is not None]
                record["humidity_day"] = humidity_day
                record["humidity_night"] = humidity_night
                record["humidity_mean"] = round(fmean(values), 1) if values else None
                safe_label = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff_-]+", "_", label).strip("_")
                screenshot = evidence_dir / f"{index + 1:02d}_{safe_label or '天气详情'}.png"
                daily_item.screenshot(path=str(screenshot))
                record["evidence_screenshot"] = str(
                    Path(WEATHER_HUMIDITY_SCREENSHOT_DIR) / screenshot.name
                )
                if not values:
                    record["error"] = "展开内容中没有读取到湿度"
            except Exception as error:
                record["error"] = str(error)
            humidity_records.append(record)
        try:
            details_by_date: dict[date, Path] = {}
            for record in humidity_records:
                record_date = str(record.get("date") or "")
                if not record_date:
                    continue
                parsed_date = date.fromisoformat(record_date)
                if not publication_reference <= parsed_date <= publication_reference + timedelta(days=2):
                    continue
                relative = record.get("evidence_screenshot")
                if relative:
                    details_by_date[parsed_date] = output.parent / str(relative)
            detail_sources = [details_by_date[key] for key in sorted(details_by_date)]
            if len(detail_sources) >= 3:
                _stack_png_cards(
                    detail_sources[:3],
                    output.parent / WEATHER_THREE_DAY_DETAIL_FILE,
                )
            else:
                publication_screenshot_errors.append(
                    f"未来三天详情只找到{len(detail_sources)}个目标日期卡片"
                )
        except Exception as error:
            publication_screenshot_errors.append(f"未来三天详情生成失败：{error}")
        try:
            api_records, api_payload = fetch_weather_daypart_humidity(date.today())
            humidity_records = combine_humidity_records(humidity_records, api_records)
            write_json(output.parent / WEATHER_HUMIDITY_API_RAW_FILE, api_payload)
            humidity_method = (
                "页面逐日展开优先；缺失日期或日夜字段由Weather.com 15日预报接口补齐"
                if button_entries else
                "新版页面无逐日展开按钮，使用Weather.com 15日预报接口日夜字段"
            )
        except Exception as error:
            humidity_api_error = str(error)
            humidity_method = "Playwright逐日点击展开；直接读取白天和夜间湿度文本"
        write_json(output.parent / WEATHER_HUMIDITY_FILE, {
            "source_url": WEATHER_METRIC_URL,
            "captured_at": datetime.now().isoformat(timespec="seconds"),
            "capture_reference_date": date.today().isoformat(),
            "method": humidity_method,
            "api_source": WEATHER_DAILY_API_URL,
            "api_error": humidity_api_error,
            "publication_reference_date": publication_reference.isoformat(),
            "publication_screenshots": {
                "three_day_expanded": (
                    WEATHER_THREE_DAY_DETAIL_FILE
                    if (output.parent / WEATHER_THREE_DAY_DETAIL_FILE).is_file() else None
                ),
                "seven_day_collapsed": (
                    WEATHER_SEVEN_DAY_OVERVIEW_FILE
                    if (output.parent / WEATHER_SEVEN_DAY_OVERVIEW_FILE).is_file() else None
                ),
                "errors": publication_screenshot_errors,
            },
            "records": humidity_records,
        })
        browser.close()
    return output


# ── 页面和接口湿度互补，留存来源 ──
def extract_humidity_from_weather_detail(text: str) -> tuple[float | None, float | None]:
    """从Weather.com单日展开文本中读取白天、夜间相对湿度。"""
    segments = re.split(r"(白天|夜间|今晚)", text or "")
    humidity_by_period: dict[str, float] = {}
    # 只在对应标题的范围内查找，未标注时段的数值由结构化接口补齐。
    for label, detail in zip(segments[1::2], segments[2::2]):
        match = re.search(r"湿度\s*(\d+(?:\.\d+)?)\s*%", detail)
        if match:
            period = "白天" if label == "白天" else "夜间"
            humidity_by_period.setdefault(period, float(match.group(1)))
    return humidity_by_period.get("白天"), humidity_by_period.get("夜间")


def extract_wind_speed_range_from_weather_detail(
    text: str,
) -> tuple[float | None, float | None]:
    """读取Weather.com详情文字中的持续风速范围（km/h）。"""
    normalized = re.sub(r"\s+", " ", str(text or "")).strip()
    match = re.search(
        r"(\d+(?:\.\d+)?)\s*(?:到|至|[-—－~～])\s*(\d+(?:\.\d+)?)"
        r"\s*(?:每\s*)?km\s*/?\s*h",
        normalized,
        re.I,
    )
    if not match:
        return None, None
    low, high = float(match.group(1)), float(match.group(2))
    return (low, high) if low <= high else (high, low)


def build_daypart_humidity_records(payload: dict, reference: date) -> list[dict]:
    """把Weather.com 15日预报的日夜字段整理为逐日湿度记录。"""
    dayparts = payload.get("daypart") if isinstance(payload, dict) else None
    if not isinstance(dayparts, list) or not dayparts or not isinstance(dayparts[0], dict):
        raise ForecastError("Weather.com日夜湿度接口没有返回预期的daypart字段。")
    block = dayparts[0]
    names = block.get("daypartName") or []
    kinds = block.get("dayOrNight") or []
    humidities = block.get("relativeHumidity") or []
    narratives = block.get("narrative") or []
    count = max(len(names), len(kinds), len(humidities), len(narratives))
    by_day: dict[date, dict] = {}
    # 接口用平行数组表示日夜时段，必须按同一索引取字段再按日期归集。
    for index in range(count):
        humidity = parse_finite_number(humidities[index] if index < len(humidities) else None)
        kind = str(kinds[index] if index < len(kinds) else "").upper()
        narrative = str(narratives[index] if index < len(narratives) else "").strip()
        if kind not in {"D", "N"} or (humidity is None and not narrative):
            continue
        day = reference + timedelta(days=index // 2)
        record = by_day.setdefault(day, {
            "source_row_number": index + 1,
            "date_label": str(names[index] if index < len(names) else ""),
            "date": day.isoformat(),
            "humidity_day": None,
            "humidity_night": None,
            "humidity_mean": None,
            "wind_description_day": None,
            "wind_description_night": None,
            "wind_speed_day_min_kmh": None,
            "wind_speed_day_max_kmh": None,
            "variable_light_wind": False,
            "variable_light_wind_day": False,
            "variable_light_wind_night": False,
            "evidence_screenshot": None,
            "source": "Weather.com 15日预报日夜字段",
        })
        if humidity is not None:
            record["humidity_day" if kind == "D" else "humidity_night"] = humidity
        if narrative:
            record["wind_description_day" if kind == "D" else "wind_description_night"] = narrative
            if kind == "D":
                wind_min, wind_max = extract_wind_speed_range_from_weather_detail(narrative)
                record["wind_speed_day_min_kmh"] = wind_min
                record["wind_speed_day_max_kmh"] = wind_max
            if "微风且风向多变" in narrative:
                record["variable_light_wind"] = True
                record[
                    "variable_light_wind_day"
                    if kind == "D" else "variable_light_wind_night"
                ] = True
        if names and index < len(names) and names[index]:
            record["date_label"] = str(names[index])
    rows = []
    # 同日的白天和夜间字段归入一行，某个时段缺失时不借用另一天的数据。
    for day in sorted(by_day):
        record = by_day[day]
        values = [
            value for value in (record["humidity_day"], record["humidity_night"])
            if value is not None
        ]
        record["humidity_mean"] = round(fmean(values), 1) if values else None
        rows.append(record)
    if not rows:
        raise ForecastError("Weather.com日夜湿度接口没有可用湿度。")
    return rows


def fetch_weather_daypart_humidity(reference: date) -> tuple[list[dict], dict]:
    """从天气接口获取日夜湿度并整理为逐日记录。"""
    response = requests.get(
        WEATHER_DAILY_API_URL,
        params={
            "geocode": f"{LATITUDE},{LONGITUDE}", "format": "json",
            "units": "m", "language": "zh-CN", "apiKey": WEATHER_DAILY_API_KEY,
        },
        timeout=30,
    )
    if response.status_code != 200:
        raise ForecastError(
            f"Weather.com日夜湿度接口失败：HTTP {response.status_code} {response.text[:200]}"
        )
    payload = response.json()
    return build_daypart_humidity_records(payload, reference), payload


def combine_humidity_records(primary: list[dict], fallback: list[dict]) -> list[dict]:
    """页面展开结果优先，接口仅补页面缺少的日期或日夜字段。"""
    by_day = {str(record.get("date")): dict(record) for record in fallback if record.get("date")}
    for record in primary:
        key = str(record.get("date") or "")
        if not key:
            continue
        merged = by_day.setdefault(key, {})
        for field, value in record.items():
            if value not in (None, "") or field not in merged:
                merged[field] = value
        values = [
            parse_finite_number(merged.get(field)) for field in ("humidity_day", "humidity_night")
        ]
        values = [value for value in values if value is not None]
        merged["humidity_mean"] = round(fmean(values), 1) if values else None
    return [by_day[key] for key in sorted(by_day)]


def merge_weather_humidity(
    rows: list[WeatherDay], humidity_path: Path
) -> dict[str, object]:
    """按规范化日期把页面展开区湿度并入视觉识别的逐日天气。"""
    if not humidity_path.is_file():
        return {"source": None, "matched_days": 0, "available_days": 0}
    payload = read_json(humidity_path)
    records = payload.get("records", []) if isinstance(payload, dict) else []
    by_day = {
        str(record.get("date")): record
        for record in records if isinstance(record, dict) and record.get("date")
    }
    matched = 0
    weather_variable_wind_days: list[str] = []
    for row in rows:
        record = by_day.get(row.day.isoformat())
        if not record:
            continue
        row.humidity_day = parse_finite_number(record.get("humidity_day"))
        row.humidity_night = parse_finite_number(record.get("humidity_night"))
        # 简报逐日句描述白天卡片。夜间出现“微风且风向多变”时，不能
        # 覆盖白天卡片已经给出的风向和风速；只有白天详情明确写出该结论
        # 才能替换逐日风况。旧版记录没有日夜标记时不再盲目覆盖。
        variable_day = record.get("variable_light_wind_day")
        if variable_day is None:
            day_narrative = str(record.get("wind_description_day") or "")
            variable_day = "微风且风向多变" in day_narrative
        row.weather_variable_wind_day = bool(variable_day)
        variable_night = record.get("variable_light_wind_night")
        if variable_night is None:
            variable_night = "微风且风向多变" in str(
                record.get("wind_description_night") or ""
            )
        row.weather_variable_wind_night = bool(variable_night)
        if row.weather_variable_wind_day:
            # 白天详情只是候选信号，简报前三天都要等待逐小时校核。
            weather_variable_wind_days.append(row.day.isoformat())
        else:
            # 外层卡片常只显示一个代表值，白天详情则可能明确写“10到15
            # km/h”。简报风力按详情范围覆盖到的最高等级确定，不能只拿
            # 下限10 km/h换算成1—2级。
            wind_max = parse_finite_number(record.get("wind_speed_day_max_kmh"))
            if wind_max is None:
                _wind_min, wind_max = extract_wind_speed_range_from_weather_detail(
                    str(record.get("wind_description_day") or "")
                )
            if wind_max is not None:
                row.wind_kmh = wind_max
        if row.humidity_mean is not None:
            matched += 1
    return {
        "source": humidity_path.name,
        "matched_days": matched,
        "available_days": len(by_day),
        "weather_variable_wind_candidate_days": weather_variable_wind_days,
        "method": "逐日展开Weather.com详情，日夜湿度算术平均作为日平均湿度代理",
    }


def copy_weather_humidity_evidence(source_dir: Path, destination_dir: Path) -> None:
    """复制湿度记录及截图供归档核对。"""
    for name in (
        WEATHER_HUMIDITY_FILE,
        WEATHER_HUMIDITY_API_RAW_FILE,
        WEATHER_THREE_DAY_DETAIL_FILE,
        WEATHER_SEVEN_DAY_OVERVIEW_FILE,
    ):
        source = source_dir / name
        target = destination_dir / name
        if source.is_file() and source.resolve() != target.resolve():
            shutil.copy2(source, target)
    screenshot_dir = source_dir / WEATHER_HUMIDITY_SCREENSHOT_DIR
    destination = destination_dir / WEATHER_HUMIDITY_SCREENSHOT_DIR
    if screenshot_dir.is_dir() and screenshot_dir.resolve() != destination.resolve():
        shutil.copytree(screenshot_dir, destination, dirs_exist_ok=True)


# ── 视觉天气解析、审计与天气对象往返 ──
def parse_weather_date(label: str, reference: date) -> date:
    """按参考日期识别预报日期，处理跨年。"""
    numbers = re.findall(r"\d+", label)
    if not numbers or "今天" in label:
        return reference
    day = int(numbers[-1])
    for offset in range(0, 45):
        candidate = reference + timedelta(days=offset)
        if candidate.day == day:
            return candidate
    raise ForecastError(f"无法解析天气日期：{label}")


def weather_rows_with_audit_from_vision_raw(
    raw: dict, reference: date
) -> tuple[list[WeatherDay], dict]:
    """核对视觉识别结果并统一单位，返回天气及转换依据。"""
    if not isinstance(raw, dict) or not isinstance(raw.get("forecast"), list):
        raise ForecastError("视觉模型没有返回预期的天气 JSON。")
    temp_unit = str(raw.get("temperature_unit") or "F").upper()
    wind_unit = str(raw.get("wind_speed_unit") or "mph").lower()
    parsed: list[tuple[dict, date | None]] = []
    for item in raw["forecast"]:
        if not isinstance(item, dict):
            continue
        label = str(item.get("date_label") or "").strip()
        if "今天" in label:
            label_day = reference
        elif re.search(r"\d+", label):
            try:
                label_day = parse_weather_date(label, reference)
            except ForecastError:
                label_day = None
        else:
            label_day = None
        parsed.append((item, label_day))

    # 只要完整十日表前 7 行日期全部从“明天”开始顺延，就说明截图裁掉了“今天”导致左右列错位，直接拒绝
    legacy_shift = len(parsed) >= 10 and all(
        parsed[index][1] == reference + timedelta(days=index + 1)
        for index in range(7)
    )
    if legacy_shift:
        raise ForecastError(
            "天气识别结果出现左右列错位：日期/天气与温度/风不属于同一横行。"
            "该结果已被拒绝，必须使用保留的原始截图重新识别，禁止自动生成简报。"
        )
    # 正常情况只认第一行是“今天”（或未识别日期标签），防止从半截开始截取
    if parsed and parsed[0][1] not in (None, reference):
        raise ForecastError(
            "天气截图第一行不是“今天”，无法确认横行对应关系；"
            "请重新截取包含第一行“今天”的完整每日预报区域。"
        )

    rows = []
    # 逐行解析已对齐的字典（不再拆成同一对象的 left_item / right_item）
    for item, assigned_day in parsed:
        # 没有有效日期标签的行跳过
        if assigned_day is None:
            continue
        low = parse_finite_number(item.get("low_temperature"))
        high = parse_finite_number(item.get("high_temperature"))
        wind = parse_finite_number(item.get("wind_speed"))
        # 关键温度或风速缺失时无法构成完整一天天气，跳过该行
        if low is None or high is None or wind is None:
            continue
        # 华氏度统一转为摄氏度，mph 风速统一转为 km/h
        if temp_unit == "F":
            low, high = (low - 32) * 5 / 9, (high - 32) * 5 / 9
        if "mph" in wind_unit:
            wind *= 1.609344
        rows.append(WeatherDay(
            day=assigned_day,
            condition=str(item.get("condition") or ""),
            precipitation_probability=float(parse_finite_number(item.get("precipitation_probability")) or 0),
            low_c=low, high_c=high, wind_kmh=wind,
            wind_direction=str(item.get("wind_direction") or ""),
        ))
    unique = {item.day: item for item in rows}
    rows = [unique[key] for key in sorted(unique)]
    if len(rows) < 7:
        raise ForecastError(f"只识别到 {len(rows)} 天天气，至少需要7天。")
    audit = {
        "date_alignment_mode": "date_labels",
        "capture_reference_date": reference.isoformat(),
        "vision_date_labels": [str(item.get("date_label") or "") for item, _day in parsed],
        "normalized_dates": [item.day.isoformat() for item in rows],
    }
    return rows, audit


def weather_rows_from_vision_raw(raw: dict, reference: date) -> list[WeatherDay]:
    """从带审计的转换结果中只取逐日天气。"""
    rows, _audit = weather_rows_with_audit_from_vision_raw(raw, reference)
    return rows


def extract_weather_days_and_audit_from_image(image: Path, api_csv: Path, model: str, reference: date) -> tuple[list[WeatherDay], dict]:
    """提交天气图片并解析预报和识别依据。"""
    api_key, base_url = load_bailian_csv(api_csv)
    raw, usage = extract_weather_forecast_from_image(api_key=api_key, base_url=base_url, model=model, image_path=image, timeout=120)
    rows, normalization = weather_rows_with_audit_from_vision_raw(raw, reference)
    normalization["humidity"] = merge_weather_humidity(
        rows, image.parent / WEATHER_HUMIDITY_FILE
    )
    return rows, {
        "raw": raw, "usage": usage, "model": model,
        "normalization": normalization,
    }


def serialize_weather_days(weather: list[WeatherDay]) -> list[dict]:
    """把天气对象转成可归档的逐日记录。"""
    return [
        {
            "date": item.day.isoformat(), "condition": item.condition,
            "precipitation_probability": item.precipitation_probability,
            "low_c": round(item.low_c, 1), "high_c": round(item.high_c, 1),
            "wind_kmh": round(item.wind_kmh, 1), "wind_direction": item.wind_direction,
            "humidity_day": item.humidity_day,
            "humidity_night": item.humidity_night,
            "humidity_mean": (
                round(item.humidity_mean, 1) if item.humidity_mean is not None else None
            ),
            "estimated_cloud_cover": round(item.estimated_cloud_cover, 1),
            "estimated_solar_mj_m2": round(item.estimated_solar, 2),
            "solar_mj_m2": round(item.solar_for_model, 2),
            "solar_source": "实测/再分析" if item.solar_mj_m2 is not None else "内部估算",
        }
        for item in weather
    ]


def restore_weather_days_from_rows(rows: list[dict]) -> list[WeatherDay]:
    """从归档行恢复天气对象。"""
    return [
        WeatherDay(
            day=date.fromisoformat(str(row["date"])),
            condition=str(row["condition"]),
            precipitation_probability=float(row["precipitation_probability"]),
            low_c=float(row["low_c"]),
            high_c=float(row["high_c"]),
            wind_kmh=float(row["wind_kmh"]),
            wind_direction=str(row["wind_direction"]),
            humidity_day=parse_finite_number(row.get("humidity_day")),
            humidity_night=parse_finite_number(row.get("humidity_night")),
            solar_mj_m2=parse_finite_number(row.get("solar_mj_m2")),
        )
        for row in rows
    ]


# ── [F06] 逐小时材料 ──
# 同一天的逐小时数据要按时间对应。缺测与数值为零含义不同。
def capture_weather_com_hourly_screenshot(
    output: Path,
    show_browser: bool = False,
) -> Path:
    """截取逐小时天气页面供对照。"""
    output.parent.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as p:
        browser = launch_chromium(
            p,
            headless=not show_browser,
            args=["--disable-gpu"],
        )
        try:
            page = browser.new_page(
                locale="zh-CN",
                timezone_id="Asia/Shanghai",
                viewport={"width": 1600, "height": 1200},
            )
            page.goto(WEATHER_HOURLY_METRIC_URL, wait_until="domcontentloaded", timeout=90_000)
            _dismiss_weather_overlays(page)
            body = page.locator("body")
            page_text = ""
            for _attempt in range(45):
                page_text = body.inner_text(timeout=3_000)
                if len(re.findall(r"\d+\s*°", page_text)) >= 12 and "km/h" in page_text:
                    break
                page.wait_for_timeout(1_000)
            else:
                raise ForecastError("Weather.com逐小时页面等待45秒后仍没有形成有效小时天气内容。")
            for _ in range(5):
                page.mouse.wheel(0, 1800)
                page.wait_for_timeout(500)
            _dismiss_weather_overlays(page)
            page_text = body.inner_text(timeout=3_000)
            (output.with_suffix(".txt")).write_text(page_text, encoding="utf-8")
            page.screenshot(path=str(output), full_page=True)
        finally:
            browser.close()
    return output


def _round_int_or_none(value: object) -> int | None:
    """把有效数值舍入为整数，缺测留空。"""
    if value in (None, ""):
        return None
    try:
        if isinstance(value, str):
            value = value.strip().replace("°", "")
        return int(round(float(value)))
    except (TypeError, ValueError):
        return None


def _parse_weather_com_time(value: object) -> datetime | None:
    """将网站时间标签解析为可对齐的时次。"""
    if not value:
        return None
    text = str(value).strip().replace("Z", "+00:00")
    if re.search(r"[+-]\d{4}$", text):
        text = f"{text[:-5]}{text[-5:-2]}:{text[-2:]}"
    try:
        parsed = datetime.fromisoformat(text)
    except ValueError:
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=SHANGHAI)
    return parsed.astimezone(SHANGHAI)


def _empty_hourly_grid(start: date, days: int) -> dict[date, dict[int, HourlyWeatherPoint]]:
    """为目标日期建立空小时序列。"""
    return {
        start + timedelta(days=offset): {
            hour: HourlyWeatherPoint(day=start + timedelta(days=offset), hour=hour)
            for hour in range(24)
        }
        for offset in range(days)
    }


def fetch_weather_com_hourly_points(
    start: date,
    days: int,
    evidence_dir: Path,
) -> dict[date, dict[int, HourlyWeatherPoint]]:
    """按时次填充天气资料并保存来源记录。"""
    evidence_dir.mkdir(parents=True, exist_ok=True)
    try:
        response = requests.get(
            WEATHER_HOURLY_API_URL,
            params={
                "geocode": f"{LATITUDE},{LONGITUDE}",
                "format": "json",
                "units": "m",
                "language": "zh-CN",
                "apiKey": WEATHER_DAILY_API_KEY,
            },
            timeout=30,
        )
        response.raise_for_status()
        payload = response.json()
    except requests.RequestException as error:
        raise ForecastError(f"Weather.com逐小时数据获取失败：{error}") from error
    except ValueError as error:
        raise ForecastError("Weather.com逐小时数据不是有效JSON。") from error
    write_json(evidence_dir / WEATHER_HOURLY_API_RAW_FILE, payload)

    records = _empty_hourly_grid(start, days)
    valid_times = list(payload.get("validTimeLocal") or [])
    temperatures = list(payload.get("temperature") or [])
    wind_speeds = list(payload.get("windSpeed") or [])
    for index, time_value in enumerate(valid_times):
        timestamp = _parse_weather_com_time(time_value)
        if timestamp is None:
            continue
        point = records.get(timestamp.date(), {}).get(timestamp.hour)
        if point is None:
            continue
        point.temperature_c = _round_int_or_none(
            temperatures[index] if index < len(temperatures) else None
        )
        point.wind_speed_kmh = _round_int_or_none(
            wind_speeds[index] if index < len(wind_speeds) else None
        )
    return records


def accuweather_cardinal_to_chinese(value: str) -> str:
    """把英文方位缩写映射到中文风向。"""
    text = str(value or "").strip()
    text = text[:-1] if text.endswith("风") else text
    upper = text.upper()
    if upper in ACCUWEATHER_COMPASS_ZH:
        return ACCUWEATHER_COMPASS_ZH[upper]
    match = ACCUWEATHER_COMPASS_RE.search(upper)
    if match:
        return ACCUWEATHER_COMPASS_ZH[match.group(1).upper()]
    return text


def wind_direction_degrees(value: str | None) -> float | None:
    """将方位文字转换为角度，无法识别时保留未知。"""
    text = str(value or "").strip().removesuffix("风")
    if text in WIND_DIRECTION_DEGREES:
        return WIND_DIRECTION_DEGREES[text]
    chinese = accuweather_cardinal_to_chinese(text)
    return WIND_DIRECTION_DEGREES.get(chinese)


def _accuweather_hour_label_to_hour(label: str) -> int | None:
    """将小时标签转换成对应时刻。"""
    match = ACCUWEATHER_HOUR_RE.match(str(label or "").strip())
    if not match:
        return None
    hour = int(match.group(1)) % 12
    if match.group(2).upper() == "PM":
        hour += 12
    return hour


def parse_accuweather_hourly_winds(text: str) -> dict[int, str]:
    """从逐小时文本中按时次提取风向和风速。"""
    lines = [line.strip() for line in str(text or "").splitlines() if line.strip()]
    starts = [
        (index, _accuweather_hour_label_to_hour(line))
        for index, line in enumerate(lines)
    ]
    starts = [(index, hour) for index, hour in starts if hour is not None]
    winds: dict[int, str] = {}
    for position, (start_index, hour) in enumerate(starts):
        end_index = starts[position + 1][0] if position + 1 < len(starts) else len(lines)
        block = lines[start_index:end_index]
        for line_index, line in enumerate(block):
            if line.lower() != "wind":
                continue
            for candidate in block[line_index + 1: line_index + 5]:
                match = ACCUWEATHER_COMPASS_RE.search(candidate)
                if match:
                    winds[hour] = accuweather_cardinal_to_chinese(match.group(1))
                    break
            if hour in winds:
                break
    return winds


def _accuweather_day_index(target: date, today: date | None = None) -> int:
    """将目标日换算成预报页面的日期序号。"""
    reference = today or datetime.now(SHANGHAI).date()
    index = (target - reference).days + 1
    if index < 1:
        raise ForecastError(f"AccuWeather逐小时页无法获取过去日期：{target.isoformat()}")
    return index


def fetch_accuweather_hourly_winds(
    target: date,
    evidence_dir: Path,
    show_browser: bool = False,
) -> dict[int, str]:
    """请求目标日小时风场，保存证据后解析。"""
    evidence_dir.mkdir(parents=True, exist_ok=True)
    day_index = _accuweather_day_index(target)
    url = ACCUWEATHER_HOURLY_URL.format(day_index=day_index)
    # AccuWeather 对全新无头会话经常慢或直接拒绝；本地正常浏览器页面更稳定。
    headless = local_chromium_executable() is None and not show_browser
    last_error: Exception | None = None
    with sync_playwright() as p:
        browser = None
        try:
            browser = launch_chromium(
                p,
                headless=headless,
                args=["--disable-http2", "--disable-gpu", "--blink-settings=imagesEnabled=false"],
            )
            page = browser.new_page(
                locale="en-US",
                timezone_id="Asia/Shanghai",
                viewport={"width": 1365, "height": 1200},
            )
            try:
                page.goto(url, wait_until="commit", timeout=20_000)
            except Exception as error:
                last_error = error
            _dismiss_weather_overlays(page)
            body = page.locator("body")
            text = ""
            winds: dict[int, str] = {}
            for attempt in range(24):
                try:
                    text = body.inner_text(timeout=3_000)
                    winds = parse_accuweather_hourly_winds(text)
                except Exception as error:
                    last_error = error
                if len(winds) >= 20:
                    break
                if attempt in (4, 8, 12, 16):
                    page.mouse.wheel(0, 1800)
                page.wait_for_timeout(500)
            if winds:
                text_path = evidence_dir / f"AccuWeather逐小时风向_{target.isoformat()}.txt"
                text_path.write_text(text, encoding="utf-8")
                return winds
            last_error = ForecastError(
                f"AccuWeather逐小时页没有解析到{target.isoformat()}的风向。"
            )
        except Exception as error:
            last_error = error
        finally:
            if browser is not None:
                browser.close()
    raise ForecastError(f"AccuWeather逐小时风向获取失败：{last_error}")


def collect_hourly_weather(
    start: date,
    evidence_dir: Path,
    days: int = HOURLY_WEATHER_TABLE_DAYS,
    show_browser: bool = False,
) -> list[HourlyWeatherPoint]:
    """按时次组合天气和风场资料。"""
    print("正在截取Weather.com逐小时页面...", flush=True)
    capture_weather_com_hourly_screenshot(
        evidence_dir / WEATHER_HOURLY_PAGE_SCREENSHOT_FILE,
        show_browser=show_browser,
    )
    print("正在读取Weather.com气温和风速...", flush=True)
    by_day = fetch_weather_com_hourly_points(start, days, evidence_dir)
    accuweather_errors: dict[str, str] = {}
    for offset in range(days):
        target = start + timedelta(days=offset)
        print(f"正在读取AccuWeather风向：{target.isoformat()}...", flush=True)
        try:
            winds = fetch_accuweather_hourly_winds(
                target,
                evidence_dir,
                show_browser=show_browser,
            )
        except ForecastError as error:
            # 小时风向缺失时表格留空；简报也不能把“微风且风向多变”
            # 当作已确认结论。
            winds = {}
            accuweather_errors[target.isoformat()] = str(error)
        for hour, direction in winds.items():
            if hour in by_day[target]:
                by_day[target][hour].wind_direction = f"{direction}风"
    points = [
        by_day[target][hour]
        for target in sorted(by_day)
        for hour in range(24)
    ]
    write_json(evidence_dir / HOURLY_WEATHER_TABLE_JSON_FILE, {
        "generated_at": datetime.now(SHANGHAI).isoformat(timespec="seconds"),
        "first_day": start.isoformat(),
        "days": days,
        "source": {
            "temperature_and_wind_speed": "Weather.com hourly",
            "wind_direction": "AccuWeather hourly",
            "weather_screenshot_first_two_days": WEATHER_HOURLY_PAGE_SCREENSHOT_FILE,
            "third_day_temperature_and_wind_speed": "Weather.com 15-day hourly API",
        },
        "accuweather_errors": accuweather_errors,
        "records": [
            {
                "date": point.day.isoformat(),
                "hour": point.hour,
                "temperature_c": point.temperature_c,
                "wind_direction": point.wind_direction,
                "wind_speed_kmh": point.wind_speed_kmh,
            }
            for point in points
        ],
    })
    return points


def collect_two_day_hourly_weather(
    start: date,
    evidence_dir: Path,
    show_browser: bool = False,
) -> list[HourlyWeatherPoint]:
    """调度两日小时资料采集。"""
    return collect_hourly_weather(start, evidence_dir, days=2, show_browser=show_browser)


# ── 日间风向校核，处理跨北角度 ──
def _circular_wind_span_degrees(bearings: list[float]) -> float | None:
    """在圆周上计算跨越正北的风向跨度。"""
    if not bearings:
        return None
    values = sorted({round(value % 360.0, 3) for value in bearings})
    if len(values) == 1:
        return 0.0
    gaps = [
        values[index + 1] - values[index]
        for index in range(len(values) - 1)
    ]
    gaps.append(values[0] + 360.0 - values[-1])
    return round(360.0 - max(gaps), 1)


def hourly_wind_calibration(points: list[HourlyWeatherPoint]) -> dict[str, object]:
    """核对日间风速风向覆盖，判断能否确认微风且风向多变。"""
    daytime_points = [
        point for point in points
        if WIND_CALIBRATION_DAY_START_HOUR <= point.hour <= WIND_CALIBRATION_DAY_END_HOUR
    ]
    speed_values = [
        float(point.wind_speed_kmh)
        for point in daytime_points
        if point.wind_speed_kmh is not None
    ]
    bearings = [
        bearing
        for point in daytime_points
        if (bearing := wind_direction_degrees(point.wind_direction)) is not None
    ]
    below_level_two_hours = sum(
        speed < WIND_LEVEL_TWO_MIN_KMH for speed in speed_values
    )
    weak_ratio = (
        round(below_level_two_hours / len(speed_values), 3)
        if speed_values else None
    )
    direction_span = _circular_wind_span_degrees(bearings)
    data_complete = (
        len(speed_values) >= WIND_CALIBRATION_MIN_HOURS
        and len(bearings) >= WIND_CALIBRATION_MIN_HOURS
    )
    direction_variable = (
        direction_span is not None
        and direction_span > WIND_DIRECTION_VARIATION_THRESHOLD_DEGREES
    )
    weak_wind = weak_ratio is not None and weak_ratio >= WEAK_WIND_RATIO_THRESHOLD
    confirmed = bool(data_complete and direction_variable and weak_wind)
    # 资料不完整与已确认风向多变需要分别记录，供预报文案决定能否采用该结论。
    if not data_complete:
        status = "数据不足，未确认"
    elif confirmed:
        status = "已确认微风且风向多变"
    else:
        status = "未满足微风且风向多变条件"
    return {
        "status": status,
        "calibration_hours": (
            f"{WIND_CALIBRATION_DAY_START_HOUR:02d}:00—"
            f"{WIND_CALIBRATION_DAY_END_HOUR:02d}:00"
        ),
        "available_speed_hours": len(speed_values),
        "available_direction_hours": len(bearings),
        "below_level_two_hours": below_level_two_hours,
        "below_level_two_ratio": weak_ratio,
        "direction_span_degrees": direction_span,
        "direction_variation_over_90_degrees": direction_variable,
        "weak_wind_ratio_at_least_65_percent": weak_wind,
        "confirmed": confirmed,
    }


def apply_hourly_wind_calibration(
    weather_days: list[WeatherDay],
    reference: date,
    hourly_points: list[HourlyWeatherPoint],
) -> dict[str, object]:
    """按日期汇总小时校核结果并用于逐日预报。"""
    by_day: dict[date, list[HourlyWeatherPoint]] = {}
    for point in hourly_points:
        by_day.setdefault(point.day, []).append(point)
    results: list[dict[str, object]] = []
    for item in weather_days:
        candidate = item.weather_variable_wind_day
        lead = (item.day - reference).days
        if not candidate:
            item.wind_calibration = {"status": "Weather.com未出现候选风况", "confirmed": False}
        elif lead in {0, 1, 2}:
            calibration = hourly_wind_calibration(by_day.get(item.day, []))
            item.wind_calibration = calibration
            if bool(calibration["confirmed"]):
                item.wind_direction = "微风且风向多变"
        else:
            item.wind_calibration = {
                "status": "非简报前三天，不进行逐小时风况校核",
                "confirmed": False,
            }
        results.append({"date": item.day.isoformat(), **item.wind_calibration})
    return {
        "reference_date": reference.isoformat(),
        "criteria": {
            "direction_span": "超过90°",
            "weak_wind": "至少65%有效小时风速低于2级（<6 km/h）",
            "window": (
                f"{WIND_CALIBRATION_DAY_START_HOUR:02d}:00—"
                f"{WIND_CALIBRATION_DAY_END_HOUR:02d}:00"
            ),
            "minimum_coverage": f"风向和风速各不少于{WIND_CALIBRATION_MIN_HOURS}小时",
        },
        "days": results,
    }


# ── 小时表布局、资料日判定与出表入口 ──
def _cell_value_or_blank(value: object) -> object:
    """将缺失小时值转换为工作表空白。"""
    return "" if value is None else value


def _hourly_weather_day_layouts(sheet) -> list[dict[str, object]]:
    """根据时间标签定位模板的日期区块。"""
    layouts: list[dict[str, object]] = []
    for merged_range in sheet.merged_cells.ranges:
        if merged_range.min_col != 3 or merged_range.max_col != 3:
            continue
        top_row = merged_range.min_row
        first_label = str(sheet.cell(row=top_row, column=4).value or "").strip()
        second_label = str(sheet.cell(row=top_row + 4, column=4).value or "").strip()
        if not first_label.startswith("时间") or not second_label.startswith("时间"):
            continue
        layouts.append(
            {
                "date_cell": f"C{top_row}",
                "top_row": top_row,
                "bottom_row": top_row + 4,
                "block_end_row": merged_range.max_row,
            }
        )
    layouts.sort(key=lambda item: int(item["top_row"]))
    return layouts


def _append_hourly_weather_day_block(
    sheet, layouts: list[dict[str, object]]
) -> dict[str, object]:
    """扩展一个日期区块并调整合并单元格。"""
    if len(layouts) < 2:
        raise ForecastError("逐小时气象表模板未识别到两个完整日期区块。")
    source_start = int(layouts[-1]["top_row"])
    source_end = int(layouts[-1]["block_end_row"])
    previous_start = int(layouts[-2]["top_row"])
    block_step = source_start - previous_start
    if block_step <= 0 or source_end < source_start:
        raise ForecastError("逐小时气象表模板日期区块行距异常。")
    destination_start = source_start + block_step
    destination_end = destination_start + source_end - source_start

    # A user may already have added a third block manually. Remove only merges
    # that overlap the destination rows before copying; existing recognized
    # third blocks are handled by the caller and never reach this branch.
    for merged_range in list(sheet.merged_cells.ranges):
        if merged_range.max_row < destination_start or merged_range.min_row > destination_end:
            continue
        sheet.unmerge_cells(str(merged_range))

    for source_row in range(source_start, source_end + 1):
        destination_row = destination_start + source_row - source_start
        source_dimension = sheet.row_dimensions[source_row]
        if source_dimension.height is not None:
            sheet.row_dimensions[destination_row].height = source_dimension.height
        for column in range(1, sheet.max_column + 1):
            source = sheet.cell(row=source_row, column=column)
            target = sheet.cell(row=destination_row, column=column)
            target.value = source.value
            if source.has_style:
                target._style = copy(source._style)
            if source.number_format:
                target.number_format = source.number_format
            if source.alignment:
                target.alignment = copy(source.alignment)
            if source.protection:
                target.protection = copy(source.protection)

    for merged_range in list(sheet.merged_cells.ranges):
        if merged_range.min_row < source_start or merged_range.max_row > source_end:
            continue
        row_shift = destination_start - source_start
        sheet.merge_cells(
            start_row=merged_range.min_row + row_shift,
            start_column=merged_range.min_col,
            end_row=merged_range.max_row + row_shift,
            end_column=merged_range.max_col,
        )
    return {
        "date_cell": f"C{destination_start}",
        "top_row": destination_start,
        "bottom_row": destination_start + 4,
        "block_end_row": destination_end,
    }


def write_hourly_weather_workbook(
    template: Path,
    output: Path,
    points: list[HourlyWeatherPoint],
    start: date,
    days: int = HOURLY_WEATHER_TABLE_DAYS,
) -> Path:
    """按模板填写逐小时资料并保存工作簿。"""
    template = template.resolve()
    output = output.resolve()
    if not template.is_file():
        raise ForecastError(f"找不到逐小时气象表模板：{template}")
    if template == output:
        raise ForecastError("输出文件不能覆盖模板本身。")
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template, output)
    workbook = load_workbook(output)
    try:
        sheet = workbook.active
        points_by_key = {(point.day, point.hour): point for point in points}
        if days < 1 or days > 3:
            raise ForecastError("逐小时气象表当前支持1至3天。")
        layouts = _hourly_weather_day_layouts(sheet)
        if len(layouts) < min(days, 2):
            raise ForecastError("逐小时气象表模板未识别到足够的日期区块。")
        while len(layouts) < days:
            layouts.append(_append_hourly_weather_day_block(sheet, layouts))
        layouts = layouts[:days]
        # 先核对模板可容纳的日期区块，再按每个区块的起始行和小时标签填写。
        for day_offset, layout in enumerate(layouts):
            day = start + timedelta(days=day_offset)
            date_cell = sheet[str(layout["date_cell"])]
            date_cell.value = day
            date_cell.number_format = 'd"日"'
            for base_row, start_hour in (
                (int(layout["top_row"]), 0),
                (int(layout["bottom_row"]), 12),
            ):
                labels = ("时间（时）", "温度（℃）", "风向", "风速（km/h）")
                for offset, label in enumerate(labels):
                    cell = sheet.cell(row=base_row + offset, column=4)
                    cell.value = label
                    if offset:
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                for hour in range(start_hour, start_hour + 12):
                    column = 5 + (hour - start_hour)
                    point = points_by_key.get((day, hour))
                    sheet.cell(row=base_row, column=column).value = hour
                    sheet.cell(row=base_row + 1, column=column).value = _cell_value_or_blank(
                        point.temperature_c if point else None
                    )
                    sheet.cell(row=base_row + 2, column=column).value = _cell_value_or_blank(
                        point.wind_direction if point else None
                    )
                    sheet.cell(row=base_row + 3, column=column).value = _cell_value_or_blank(
                        point.wind_speed_kmh if point else None
                    )
        workbook.save(output)
    except AttributeError as error:
        raise ForecastError(f"逐小时气象表模板结构不兼容：{error}") from error
    finally:
        workbook.close()
    return output


def hourly_weather_markdown(points: list[HourlyWeatherPoint], start: date) -> str:
    """按日期将小时资料排成 Markdown 表格。"""
    points_by_key = {(point.day, point.hour): point for point in points}
    sections: list[str] = []
    for offset in range(HOURLY_WEATHER_TABLE_DAYS):
        day = start + timedelta(days=offset)
        sections.append(f"{day.day}日")
        for start_hour in (0, 12):
            hours = list(range(start_hour, start_hour + 12))
            rows = [
                ["项目", *[str(hour) for hour in hours]],
                ["时间（时）", *[str(hour) for hour in hours]],
                [
                    "温度（℃）",
                    *[
                        str(points_by_key[(day, hour)].temperature_c)
                        if points_by_key.get((day, hour)) and points_by_key[(day, hour)].temperature_c is not None
                        else ""
                        for hour in hours
                    ],
                ],
                [
                    "风向",
                    *[
                        str(points_by_key[(day, hour)].wind_direction or "")
                        if points_by_key.get((day, hour)) else ""
                        for hour in hours
                    ],
                ],
                [
                    "风速（km/h）",
                    *[
                        str(points_by_key[(day, hour)].wind_speed_kmh)
                        if points_by_key.get((day, hour)) and points_by_key[(day, hour)].wind_speed_kmh is not None
                        else ""
                        for hour in hours
                    ],
                ],
            ]
            sections.extend([
                "| " + " | ".join(rows[0]) + " |",
                "| " + " | ".join(["---"] * len(rows[0])) + " |",
                *["| " + " | ".join(row) + " |" for row in rows[1:]],
                "",
            ])
    sections.append(
        "数据来源：风向—AccuWeather；气温、风速—Weather.com逐小时接口；"
        "网页截图留证前两天。"
    )
    return "\n".join(sections).strip() + "\n"


def generate_hourly_weather_material(
    start: date,
    output_dir: Path,
    *,
    show_browser: bool = False,
    template: Path = HOURLY_WEATHER_TEMPLATE,
) -> tuple[list[HourlyWeatherPoint], Path, Path]:
    """采集小时天气并生成工作簿和可读文本。"""
    output_dir.mkdir(parents=True, exist_ok=True)
    points = collect_hourly_weather(
        start,
        output_dir,
        days=HOURLY_WEATHER_TABLE_DAYS,
        show_browser=show_browser,
    )
    workbook_path = write_hourly_weather_workbook(
        template,
        output_dir / (
            f"未来三天气象详细小时_{start:%Y%m%d}_"
            f"{start + timedelta(days=2):%Y%m%d}.xlsx"
        ),
        points,
        start,
        days=HOURLY_WEATHER_TABLE_DAYS,
    )
    markdown_path = output_dir / "未来三天气象详细小时可复制表.md"
    markdown_path.write_text(
        hourly_weather_markdown(points, start), encoding="utf-8"
    )
    return points, workbook_path, markdown_path


def hourly_weather_material_date(now: datetime | None = None) -> date:
    """按本地时刻确定小时材料的业务日期。"""
    local_now = now or datetime.now(SHANGHAI)
    if local_now.tzinfo is None:
        local_now = local_now.replace(tzinfo=SHANGHAI)
    local_now = local_now.astimezone(SHANGHAI)
    return (
        local_now.date()
        if local_now.hour < HOURLY_MATERIAL_ROLLOVER_HOUR
        else local_now.date() + timedelta(days=1)
    )


def run_hourly_weather(args) -> Path:
    """根据命令行选项生成独立小时材料。"""
    now = datetime.now(SHANGHAI)
    start = args.reference_date or hourly_weather_material_date(now)
    stamp = now.strftime("%Y%m%d_%H%M%S")
    output_dir = (
        args.output_dir
        or HOURLY_WEATHER_OUTPUT_ROOT / start.isoformat() / f"未来三天气象详细小时_{stamp}"
    )
    _points, workbook_path, markdown_path = generate_hourly_weather_material(
        start,
        output_dir,
        show_browser=bool(args.show_browser),
        template=Path(args.template),
    )
    print("未来三天逐小时气象表已生成：")
    print(f"Excel：{workbook_path}")
    print(f"Weather.com前两天留证截图：{output_dir / WEATHER_HOURLY_PAGE_SCREENSHOT_FILE}")
    print(f"可复制表：{markdown_path}")
    return workbook_path


# ── [F07] 模型预测 ──
# 把整理好的天气和污染数据交给模型，按预报日期读取预测结果。
# ── 验证固定模型包，缺测特征按既有规则以训练均值中和 ──
def model_predict(model: dict, feature: list[float]) -> dict[str, float]:
    """按模型列序和尺度计算预测并检查数值有效性。"""
    try:
        means = np.asarray(model["means"], dtype=float)
        scales = np.asarray(model["scales"], dtype=float)
        coefficients = np.asarray(model["coefficients"], dtype=float)
        recent_bias = np.asarray([model["recent_bias"].get(key, 0.0) for key in POLLUTANTS], dtype=float)
    except (AttributeError, KeyError, TypeError, ValueError) as error:
        raise ForecastError("预测模型包缺少有效的标准化参数或系数。") from error
    feature_count = means.size
    if (
        not 0 < feature_count <= len(FEATURES)
        or means.shape != (feature_count,)
        or scales.shape != means.shape
        or coefficients.shape != (feature_count + 1, len(POLLUTANTS))
        or recent_bias.shape != (len(POLLUTANTS),)
        or not all(np.isfinite(array).all() for array in (means, scales, coefficients, recent_bias))
        or np.any(scales <= 0)
        or ("features" in model and model["features"] != list(FEATURES[:feature_count]))
        or ("targets" in model and model["targets"] != list(POLLUTANTS))
    ):
        raise ForecastError("预测模型的特征顺序、参数维度或数值无效；请检查原模型包。")
    values = np.asarray(feature, dtype=float)
    # 兼容尚未重新训练的旧模型；新增特征放在末尾，多出的部分安全截断。
    if len(values) > len(means):
        values = values[: len(means)]
    elif len(values) < len(means):
        values = np.r_[values, np.full(len(means) - len(values), np.nan)]
    # Weather.com湿度暂时获取失败时，以训练均值代入，等价于“不施加湿度偏移”。
    values = np.where(np.isfinite(values), values, means)
    vector = np.r_[1.0, (values - means) / scales]
    predicted = vector @ coefficients + recent_bias
    if not np.isfinite(predicted).all():
        raise ForecastError("固定模型计算出非有限预测值，已停止生成预测。")
    return {key: max(0.0, float(value)) for key, value in zip(POLLUTANTS, predicted)}


# ── 从模型的留出误差估算区间，拒绝不可用的区间参数 ──
def interval_for(model: dict, key: str, center: float) -> tuple[int, int]:
    """由中心值及误差参数构建预测区间，拒绝无效输入。"""
    residual = model["residual_intervals"][key]
    # PM2.5 and O3 use the central 70% historical residual band for release.
    # The former q10—q90 O3 rule produced a nearly fixed 49–54 μg/m³ span,
    # which was wider than the observed historical forecast band.  Keep q10—q90
    # as a compatibility fallback for old model files without q15/q85.
    if key in {"pm25", "o3"} and "q15" in residual and "q85" in residual:
        lower = parse_finite_number(residual["q15"])
        upper = parse_finite_number(residual["q85"])
        if lower is None or upper is None:
            raise ForecastError(f"模型的 {key} 留出误差区间无有效数值。")
        low = max(0, int(round(center + lower)))
        high = max(low, int(round(center + upper)))
        return low, high
    lower = parse_finite_number(residual["q10"])
    upper = parse_finite_number(residual["q90"])
    if lower is None or upper is None:
        raise ForecastError(f"模型的 {key} 留出误差区间无有效数值。")
    low = max(0, int(math.floor(center + lower)))
    high = max(low, int(math.ceil(center + upper)))
    return low, high


def pollutant_iaqi(concentration: float, pollutant: str, forecast_day: date) -> int:
    """按预报日期适用的HJ 633分段线性插值，并依标准向上进位取整。"""
    value = max(0.0, float(concentration))
    if pollutant == "pm25":
        limits = (
            PM25_BREAKPOINTS_2026
            if forecast_day >= HJ633_2026_EFFECTIVE_DATE
            else PM25_BREAKPOINTS_OLD
        )
        indexes = AQI_BREAKPOINTS
    elif pollutant == "o3":
        limits = O3_8H_BREAKPOINTS
        indexes = AQI_BREAKPOINTS[: len(limits)]
    else:
        raise ForecastError(f"不支持的AQI污染物：{pollutant}")
    if value >= limits[-1]:
        return int(indexes[-1])
    for position in range(1, len(limits)):
        if value <= limits[position]:
            low_limit, high_limit = limits[position - 1], limits[position]
            low_index, high_index = indexes[position - 1], indexes[position]
            interpolated = (
                (high_index - low_index) * (value - low_limit)
                / (high_limit - low_limit)
                + low_index
            )
            return int(math.ceil(interpolated - 1e-12))
    return int(indexes[-1])


def aqi_from_pollutants(pm25: float, o3: float, forecast_day: date) -> tuple[int, str]:
    """计算污染物分指数并确定 AQI 和首要污染物。"""
    component = {
        "PM2.5": pollutant_iaqi(pm25, "pm25", forecast_day),
        "O3": pollutant_iaqi(o3, "o3", forecast_day),
    }
    aqi = max(component.values())
    if aqi <= 50:
        return aqi, "无"
    leaders = [name for name, value in component.items() if value == aqi]
    return aqi, "、".join(leaders)


def display_primary_pollutant(value: str) -> str:
    """简报首要污染物栏使用中文“臭氧”，内部仍保留O3便于规则判断。"""
    return str(value or "无").replace("O3", "臭氧")


def display_air_quality_category(value: object) -> str:
    """空气质量跨等级使用减号；数字区间仍使用范围号。"""
    return str(value or "").replace("—", "-").replace("－", "-")


def apply_pollutant_linked_aqi(row: dict) -> None:
    """按预测日期更新单日污染物对应的 AQI 字段。"""
    forecast_day = date.fromisoformat(row["date"])
    low_aqi, _ = aqi_from_pollutants(
        row["pm25_range"][0], row["o3_range"][0], forecast_day
    )
    high_aqi, primary = aqi_from_pollutants(
        row["pm25_range"][1], row["o3_range"][1], forecast_day
    )
    center_aqi, _ = aqi_from_pollutants(row["pm25"], row["o3"], forecast_day)
    row["aqi"] = center_aqi
    row["aqi_range"] = (low_aqi, max(low_aqi, high_aqi))
    row["primary_pollutant"] = primary
    low_cat, high_cat = aqi_category(low_aqi), aqi_category(max(low_aqi, high_aqi))
    row["category"] = low_cat if low_cat == high_cat else f"{low_cat}—{high_cat}"


def synchronize_pollutant_linked_aqi(rows: list[dict]) -> None:
    """逐行同步预报列表的 AQI 和污染物关系。"""
    for row in rows:
        apply_pollutant_linked_aqi(row)


def similar_forecast_weather(left: dict, right: dict) -> bool:
    """判断两个预报日的天气与气象量是否相近。"""
    left_kind = weather_kind(str(left.get("condition") or ""))
    right_kind = weather_kind(str(right.get("condition") or ""))
    same_kind = left_kind == right_kind or {left_kind, right_kind} <= {"rain", "thunderstorm"}
    return (
        same_kind
        and abs(float(left["high_c"]) - float(right["high_c"])) <= 3
        and abs(float(left["wind_kmh"]) - float(right["wind_kmh"])) <= 5
        and abs(
            float(left["precipitation_probability"])
            - float(right["precipitation_probability"])
        ) <= 20
    )


def smooth_similar_day_ranges(rows: list[dict]) -> None:
    """相邻日气象和模型中心都接近时，共用一个稳健区间，避免无意义的小幅跳动。"""
    for index in range(1, len(rows)):
        left, right = rows[index - 1], rows[index]
        if not similar_forecast_weather(left, right):
            continue
        if abs(float(left["pm25"]) - float(right["pm25"])) > 4:
            continue
        if abs(float(left["o3"]) - float(right["o3"])) > 15:
            continue
        for key in ("pm25", "o3"):
            low = min(left[f"{key}_range"][0], right[f"{key}_range"][0])
            high = max(left[f"{key}_range"][1], right[f"{key}_range"][1])
            max_smoothed_width = 11 if key == "pm25" else 40
            if high - low > max_smoothed_width:
                # 相邻日平滑只用于消除小幅跳动，不能反向把发布区间撑宽。
                continue
            common = (low, high)
            left[f"{key}_range"] = common
            right[f"{key}_range"] = common


def predict_days(
    model: dict,
    pollution: list[dict],
    weather_days: list[WeatherDay],
    count: int = 3,
    operational_corrections: dict[str, dict[str, float]] | None = None,
    replace_latest_same_day: bool = False,
) -> list[dict]:
    """在历史副本上逐日递推并校正预测，统一相邻日区间。"""
    history = [dict(item) for item in pollution]
    operational_corrections = operational_corrections or {}
    results = []
    # 每个时效使用此前已知的序列，计算完成后再向后推一天。
    for lead, item in enumerate(weather_days[:count]):
        model_weather = item.model_weather
        weather = {
            "temp_min": model_weather.get("temp_min", item.low_c),
            "temp_max": model_weather.get("temp_max", item.high_c),
            "temp_mean": model_weather.get("temp_mean", item.temp_mean),
            "precip": model_weather.get(
                "precip", max(0.0, item.precipitation_probability / 100 * 8.0)
            ),
            "wind_speed": model_weather.get("wind_speed", item.wind_kmh),
            "wind_direction": model_weather.get("wind_direction", item.wind_direction),
            "rh": model_weather.get("rh", item.humidity_mean),
            "solar": model_weather.get("solar", item.solar_for_model),
        }
        # base_center 是固定模型包（含训练时离线校准）的递归输出。
        # 运行期校正作为按预报时效估计的后处理量，不回灌基础轨迹，
        # 因而可以持续用「实测-base_center」识别系统性失配。
        base_center = model_predict(model, build_feature(item.day, history, weather))
        lead_correction = operational_corrections.get(str(lead), {})
        pm25_correction = float(lead_correction.get("pm25", 0.0))
        o3_correction = float(lead_correction.get("o3", 0.0))
        center = dict(base_center)
        center["pm25"] = max(0.0, center["pm25"] + pm25_correction)
        center["o3"] = max(0.0, center["o3"] + o3_correction)
        intervals = {key: interval_for(model, key, center[key]) for key in POLLUTANTS}
        result = {
            "date": item.day.isoformat(), "condition": item.condition,
            "precipitation_probability": item.precipitation_probability,
            "low_c": round(item.low_c, 1), "high_c": round(item.high_c, 1),
            "wind_kmh": round(item.wind_kmh, 1), "wind_direction": item.wind_direction,
            "humidity_day": item.humidity_day,
            "humidity_night": item.humidity_night,
            "humidity_mean": round(item.humidity_mean, 1) if item.humidity_mean is not None else None,
            "estimated_cloud_cover": round(item.estimated_cloud_cover, 1),
            "estimated_solar_mj_m2": round(item.estimated_solar, 2),
            "solar_mj_m2": round(item.solar_for_model, 2),
            "solar_source": "实测/再分析" if item.solar_mj_m2 is not None else "内部估算",
            "model_weather_input": dict(weather),
            "model_version": str(model.get("trained_at") or ""),
            "base_pm25": round(base_center["pm25"], 1),
            "base_o3": round(base_center["o3"], 1),
            "pm25_operational_correction": round(pm25_correction, 3),
            "o3_operational_correction": round(o3_correction, 3),
            "aqi": 0, "aqi_range": (0, 0),
            "pm25": round(center["pm25"], 1), "pm25_range": intervals["pm25"],
            "o3": round(center["o3"], 1), "o3_range": intervals["o3"],
            "category": "优", "primary_pollutant": "无",
        }
        results.append(result)
        next_history = {
            "date": item.day.isoformat(),
            "pm25": base_center["pm25"], "o3": base_center["o3"],
            "aqi": max(0.0, base_center["aqi"]),
        }
        if (
            replace_latest_same_day
            and history
            and str(history[-1].get("date")) == item.day.isoformat()
        ):
            history[-1] = next_history
        else:
            history.append(next_history)
    smooth_similar_day_ranges(results)
    synchronize_pollutant_linked_aqi(results)
    return results


# ── 日间与晚间使用不同实况窗口 ──
# ── 构造当日临时代理：用当天已出小时均值/8小时最大值生成临时污染状态，不写入正式历史 ──
def build_same_day_proxy(
    run_day: date, partial: dict, *, period_label: str = "当日"
) -> dict:
    """用已取得的当日观测估计尚未结束日期的污染水平。"""
    pm25 = parse_finite_number(partial.get("pm25_partial_mean"))
    o3 = parse_finite_number(partial.get("o3_partial_max_8h"))
    # 上午或17时只要任一临时浓度缺失，就用调用方传入的时次文案报错，避免上午报“17时缺失”
    if pm25 is None or o3 is None:
        raise ForecastError(f"{period_label}临近数据缺少PM2.5或O3临时值。")
    aqi, _primary = aqi_from_pollutants(pm25, o3, run_day)
    return {
        "date": run_day.isoformat(),
        "pm25": float(pm25),
        "o3": float(o3),
        "aqi": float(aqi),
        "status": f"{period_label}临时代理值，不写入正式历史",
    }


def predict_days_from_daily_observations(
    *,
    model: dict,
    pollution: list[dict],
    weather_days: list[WeatherDay],
    run_day: date,
    partial: dict,
    count: int = 3,
    operational_corrections: dict[str, dict[str, float]] | None = None,
) -> tuple[list[dict], dict]:
    """以D-1完整日均加D日上午最新小时状态，重新预测D、D+1、D+2。"""
    if not pollution:
        raise ForecastError("当日正式预测没有可用的完整日均历史。")
    latest = date.fromisoformat(pollution[-1]["date"])
    expected_latest = run_day - timedelta(days=1)
    if latest != expected_latest:
        raise ForecastError(
            f"当日正式预测的完整日均应截止{expected_latest.isoformat()}，实际截止{latest.isoformat()}。"
        )
    if not weather_days or weather_days[0].day != run_day:
        actual = weather_days[0].day.isoformat() if weather_days else "无"
        raise ForecastError(
            f"当日正式预测天气应从{run_day.isoformat()}开始，实际从{actual}开始。"
        )
    # 上午同日更新使用上午时次文案构造临时代理值
    proxy = build_same_day_proxy(run_day, partial, period_label="当日上午")
    predictions = predict_days(
        model,
        [*pollution, proxy],
        weather_days,
        count=count,
        operational_corrections=operational_corrections,
        replace_latest_same_day=True,
    )
    cutoff = f"{run_day.isoformat()} {int(partial['actual_latest_hour']):02d}:00"
    for row in predictions:
        row["forecast_mode"] = "当日上午同日更新预测"
        row["pollution_information_cutoff"] = cutoff
        row["same_day_proxy_used"] = True
    return predictions, proxy


def predict_days_from_evening_observations(
    *,
    model: dict,
    pollution: list[dict],
    weather_days: list[WeatherDay],
    run_day: date,
    partial: dict,
    count: int = 3,
    operational_corrections: dict[str, dict[str, float]] | None = None,
) -> tuple[list[dict], dict]:
    """以前一日完整日均加当日17时临时值预测次日起三天。"""
    if not pollution:
        raise ForecastError("17时预测没有可用的完整日均历史。")
    latest = date.fromisoformat(pollution[-1]["date"])
    expected_latest = run_day - timedelta(days=1)
    if latest != expected_latest:
        raise ForecastError(
            f"17时预测的完整日均应截止{expected_latest.isoformat()}，实际截止{latest.isoformat()}。"
        )
    forecast_start = run_day + timedelta(days=1)
    if not weather_days or weather_days[0].day != forecast_start:
        actual = weather_days[0].day.isoformat() if weather_days else "无"
        raise ForecastError(
            f"17时预测天气应从{forecast_start.isoformat()}开始，实际从{actual}开始。"
        )
    # 前一日17时临近预测使用17时文案构造临时代理值
    proxy = build_same_day_proxy(run_day, partial, period_label="17时")
    predictions = predict_days(
        model,
        [*pollution, proxy],
        weather_days,
        count=count,
        operational_corrections=operational_corrections,
    )
    for row in predictions:
        row["forecast_mode"] = "前一日17时临近预测"
        row["pollution_information_cutoff"] = (
            f"{run_day.isoformat()} {int(partial['actual_latest_hour']):02d}:00"
        )
        row["same_day_proxy_used"] = True
    return predictions, proxy


# ── [F08] 会商和建议 ──
# 根据天气和污染情况整理会商材料与建议，核对建议时可回查引用的历史案例。
def weather_cn(condition: str) -> str:
    """将天气描述转成简报中文表述。"""
    chinese_aliases = {
        "大部地区晴朗": "晴",
        "大部分地区晴朗": "晴",
        "大部分地区多云": "多云",
        "上午多云，下午晴朗": "多云转晴",
        "下午有雷雨": "午后雷阵雨",
    }
    if condition in chinese_aliases:
        return chinese_aliases[condition]
    lower = condition.lower()
    for key, value in (
        ("thunder", "雷阵雨"), ("shower", "阵雨"), ("rain", "雨"),
        ("clear", "晴"), ("sunny", "晴"), ("mostly cloudy", "多云"),
        ("partly cloudy", "局部多云"), ("cloud", "多云"),
    ):
        if key in lower:
            return value
    return condition or "天气情况待核"


def variable_light_wind(row: dict) -> bool:
    """“微风且风向多变”仅在前三天逐小时校核确认后写入。"""
    direction = str(row.get("wind_direction") or "")
    return "微风且风向多变" in direction


def diffusion_text(row: dict) -> str:
    """结合风场和天气确定扩散描述。"""
    if variable_light_wind(row):
        return "大气扩散条件较差"
    speed = float(row["wind_kmh"])
    if speed < WIND_LEVEL_TWO_MIN_KMH:
        return "大气扩散条件较差"
    if speed >= 20:
        # 逐日预报句是固定八字段模板，单个字段不能再带中文逗号。
        return "大气扩散条件较好"
    return "大气扩散条件一般"


def wind_direction_text(value: str, *, allow_variable: bool | None = None) -> str:
    """规范风向并生成方位文字。"""
    text = (value or "").strip().removesuffix("风")
    if allow_variable is None:
        allow_variable = "多变" in text
    if not text or ("多变" in text and allow_variable):
        return "微风且风向多变"
    if "多变" in text:
        return "微风且风向多变"
    # 风向属于来源字段，必须忠实保留 Weather.com 的细分方向；
    # 例如“西南偏南”不能擅自归并为“西南”。
    return f"{text}风"


def wind_force_text(wind_kmh: float) -> str:
    """把 Weather.com 的持续风速转换成简报常用的风力等级范围。"""
    speed = max(0.0, float(wind_kmh))
    if speed < 1:
        return "0—1级"
    if speed < 6:
        return "1级"
    if speed < 12:
        return "2级"
    if speed < 20:
        return "2—3级"
    if speed < 29:
        return "3—4级"
    if speed < 39:
        return "4—5级"
    if speed < 50:
        return "5—6级"
    return "6级以上"


def format_forecast_sentence(row: dict) -> str:
    """将日期、气象和空气质量预测组合成单日预报句。"""
    day = date.fromisoformat(row["date"])
    primary = (
        "无首要污染物"
        if row["primary_pollutant"] == "无"
        else f"首要污染物为{display_primary_pollutant(row['primary_pollutant'])}"
    )
    variable_wind = variable_light_wind(row)
    segments = [
        f"{day.month}月{day.day}日",
        weather_cn(row["condition"]),
        f"最高气温{round(row['high_c'])}℃",
        wind_direction_text(row["wind_direction"], allow_variable=variable_wind),
    ]
    # “微风且风向多变”是详细页的全天风况结论，不能再拼接数值风力。
    if not variable_wind:
        segments.append(f"风力{wind_force_text(row['wind_kmh'])}")
    segments.extend([
        diffusion_text(row),
        f"预计空气质量{display_air_quality_category(row['category'])}",
        primary,
    ])
    if any("，" in segment or "。" in segment for segment in segments):
        raise ForecastError("逐日预测模板字段中出现了额外逗号或句号。")
    return "，".join(segments) + "。"


def meteorological_outlook(
    weather_days: list[WeatherDay], *, suppress_overview: bool = False
) -> str:
    """把7天逐日数据合并为“总述＋连续天气过程”的业务会商表述。"""
    days = weather_days[:7]
    if len(days) < 7:
        raise ForecastError("气象形势预报至少需要连续7天天气数据。")

    def regime(item: WeatherDay) -> str:
        """七天预报分组时判定单日天气类型，供合并相邻同类日期。"""
        condition = weather_cn(item.condition)
        if item.precipitation_probability >= 45 or "雨" in condition:
            return "rain"
        if item.high_c >= 35 and item.precipitation_probability < 35:
            return "hot"
        return "transition"

    def range_text(start: date, end: date) -> str:
        """生成分组详情时按起止日组织单日或连续日期文字。"""
        if start == end:
            return f"{start.day}日"
        if start.month == end.month:
            return f"{start.day}—{end.day}日"
        return f"{start.month}月{start.day}日—{end.month}月{end.day}日"

    # 只有相邻且类型一致的日期才合并，同类天气被其他过程隔开时另起一段。
    groups: list[tuple[str, list[WeatherDay]]] = []
    for item in days:
        name = regime(item)
        if groups and groups[-1][0] == name:
            groups[-1][1].append(item)
        else:
            groups.append((name, [item]))

    kinds = [name for name, _items in groups]
    if len(kinds) == 1:
        overview = {
            "rain": "天气以降水为主",
            "hot": "天气以晴热高温为主",
            "transition": "天气以多云为主",
        }[kinds[0]]
    elif kinds[-1] == "rain":
        overview = "后期有降水过程"
    elif kinds[0] == "rain" and kinds[-1] == "hot":
        quiet_hot = all(
            item.wind_kmh < 12 and item.precipitation_probability < 30
            for item in groups[-1][1]
        )
        latter = "静稳晴热态势" if quiet_hot else "晴热高温态势"
        rain_description = "持续降水" if len(groups[0][1]) > 1 else "降水"
        overview = f"前期受{rain_description}影响，后期重回{latter}"
    elif kinds[0] == "rain":
        overview = "前期有降水，后期降水减弱"
    elif kinds[-1] == "hot":
        overview = "后期转为晴热少雨态势"
    else:
        overview = "天气有阶段性变化"

    details = []
    for index, (name, items) in enumerate(groups):
        period = range_text(items[0].day, items[-1].day)
        conditions = "".join(weather_cn(item.condition) for item in items)
        if name == "rain":
            phrase = "多雷雨、局部短时强降水" if "雷" in conditions else "以降水天气为主，具有一定雨洗作用"
        elif name == "hot":
            phrase = "晴热高温，需注意臭氧污染防范"
        elif index > 0 and groups[index - 1][0] == "rain":
            phrase = "降水减弱转为多云"
        else:
            phrase = "以多云天气为主，扩散条件一般"
        separator = "，" if name == "rain" else ""
        details.append(f"{period}{separator}{phrase}")
    detail_text = "；".join(details) + "。"
    # 天气过程过于零碎，或与前一日预报高度重合时，不强行重复总括句。
    if suppress_overview or len(groups) >= 4:
        return "预计，" + detail_text
    return f"预计，未来一周，{overview}。" + detail_text


# ── 历史情景匹配和建议检索 ──
def previous_weather_is_similar(publication: date, current: list[WeatherDay]) -> bool:
    """比较前一日正式归档的重叠预报；高度相似时避免连续两天重复同一总述。"""
    previous = daily_release_result_path(publication - timedelta(days=1))
    if not previous.is_file():
        return False
    try:
        rows = read_json(previous).get("seven_day_weather", [])
    except (OSError, ValueError, TypeError, AttributeError):
        return False
    old_by_day = {str(row.get("date")): row for row in rows}
    comparable = []
    for item in current[:7]:
        old = old_by_day.get(item.day.isoformat())
        if old is None:
            continue
        same_kind = weather_kind(str(old.get("condition") or "")) == weather_kind(item.condition)
        close_temperature = abs(float(old.get("high_c") or 0) - item.high_c) <= 2
        close_rain = abs(
            float(old.get("precipitation_probability") or 0)
            - item.precipitation_probability
        ) <= 20
        comparable.append(same_kind and close_temperature and close_rain)
    return len(comparable) >= 4 and sum(comparable) / len(comparable) >= 0.75


def scenario_tags(predictions: list[dict], weather_days: list[WeatherDay]) -> set[str]:
    """按预报条件选择历史检索标签。"""
    tags: set[str] = set()
    if any(item.precipitation_probability >= 50 or "雨" in item.condition for item in weather_days[:7]):
        tags.add("rain")
    if any(item.high_c >= 35 for item in weather_days[:7]):
        tags.add("hot")
    if any(item.wind_kmh >= 15 for item in weather_days[:7]):
        tags.add("windy")
    if sum(item.wind_kmh < 12 and item.precipitation_probability < 40 for item in weather_days[:7]) >= 3:
        tags.add("stagnant")
    if any(row["primary_pollutant"] == "O3" or row["o3_range"][1] >= 100 for row in predictions):
        tags.add("ozone")
    if any(row["primary_pollutant"] == "PM2.5" or row["pm25_range"][1] >= 35 for row in predictions):
        tags.add("pm25")
    if max(row["aqi_range"][1] for row in predictions) <= 100:
        tags.add("good_air")
    return tags


def weather_kind(text: str) -> str:
    """按文字特征判定天气类别。"""
    value = (text or "").lower()
    if any(word in value for word in ("雷", "thunder")):
        return "thunderstorm"
    if any(word in value for word in ("雨", "降水", "rain", "shower")):
        return "rain"
    if any(word in value for word in ("雪", "snow")):
        return "snow"
    if any(word in value for word in ("晴", "sunny", "clear")):
        return "sunny"
    if any(word in value for word in ("云", "阴", "cloud", "overcast")):
        return "cloudy"
    return "other"


def temperature_band(high_c: float | None) -> str | None:
    """把温度归入匹配区间。"""
    if high_c is None:
        return None
    if high_c >= 35:
        return "hot"
    if high_c >= 30:
        return "warm"
    if high_c >= 20:
        return "mild"
    if high_c >= 10:
        return "cool"
    return "cold"


def wind_quadrant(text: str) -> str | None:
    """将风向描述归入方位类别。"""
    value = (text or "").replace("偏", "").replace("风", "")
    if not value or "多变" in value or "微风" in value:
        return None
    for name, words in (
        ("northeast", ("东北",)), ("northwest", ("西北",)),
        ("southeast", ("东南",)), ("southwest", ("西南",)),
        ("north", ("北",)), ("south", ("南",)),
        ("east", ("东",)), ("west", ("西",)),
    ):
        if any(word in value for word in words):
            return name
    return None


def wind_strength_band_from_kmh(wind_kmh: float) -> str:
    """按公里每小时风速确定强度档次。"""
    if wind_kmh < 6:
        return "light"
    if wind_kmh < 20:
        return "moderate"
    return "strong"


def historical_wind_strength(text: str) -> str | None:
    """从历史建议中提取风力等级。"""
    match = re.search(r"(?:风力)?\s*(\d)(?:\s*[—～~\-]\s*(\d))?\s*级", text)
    if not match:
        return None
    upper = int(match.group(2) or match.group(1))
    if upper <= 1:
        return "light"
    if upper <= 3:
        return "moderate"
    return "strong"


def diffusion_class(text: str) -> str | None:
    """识别扩散条件类别。"""
    value = text or ""
    if any(word in value for word in ("扩散条件较好", "扩散条件好", "清除条件较好")):
        return "good"
    if any(word in value for word in ("扩散条件较差", "扩散条件差", "扩散条件不利")):
        return "poor"
    if "扩散条件一般" in value:
        return "neutral"
    return None


def normalize_advice_diffusion(text: str, expected_level: str) -> tuple[str, bool]:
    """强制管控建议沿用逐日预报的扩散等级。"""
    pattern = re.compile(
        r"((?:整体)?(?:大气)?扩散条件)(?:为)?(?:较好|一般|较差)"
    )
    if not pattern.search(text or ""):
        return text, False
    normalized = pattern.sub(rf"\1{expected_level}", text)
    return normalized, normalized != text


def current_weather_signature(predictions: list[dict], weather_days: list[WeatherDay]) -> dict:
    """以当前预报构建天气匹配特征。"""
    first_weather = weather_days[0]
    first_prediction = predictions[0]
    first_variable = variable_light_wind({
        "wind_direction": first_weather.wind_direction,
        "wind_kmh": first_weather.wind_kmh,
    })
    return {
        "date": first_weather.day.isoformat(),
        "condition": weather_cn(first_weather.condition),
        "weather_kind": weather_kind(first_weather.condition),
        "precipitation_probability": round(first_weather.precipitation_probability, 1),
        "high_c": round(first_weather.high_c, 1),
        "temperature_band": temperature_band(first_weather.high_c),
        "wind_direction": wind_direction_text(
            first_weather.wind_direction, allow_variable=first_variable
        ),
        "wind_quadrant": wind_quadrant(first_weather.wind_direction),
        "wind_kmh": round(first_weather.wind_kmh, 1),
        "wind_strength": wind_strength_band_from_kmh(first_weather.wind_kmh),
        "diffusion": diffusion_class(diffusion_text(first_prediction)) or "neutral",
        "air_quality_category": first_prediction["category"],
        "primary_pollutant": first_prediction["primary_pollutant"],
    }


def historical_weather_signature(record: dict) -> dict:
    """从历史简报还原同口径的天气特征。"""
    forecast = record.get("forecast") or []
    outlook = record.get("meteorological_outlook") or []
    first = str(forecast[0]) if forecast else ""
    combined = "\n".join([first, *[str(item) for item in outlook]])
    temperature_match = re.search(r"最高气温\s*(-?\d+(?:\.\d+)?)\s*℃", first)
    high_c = float(temperature_match.group(1)) if temperature_match else None
    direction_match = re.search(r"((?:东|南|西|北){1,2}(?:偏(?:东|南|西|北))?)风", first)
    return {
        "condition": first,
        "weather_kind": weather_kind(first),
        "high_c": high_c,
        "temperature_band": temperature_band(high_c) or ("hot" if "hot" in record.get("tags", []) else None),
        "wind_quadrant": wind_quadrant(direction_match.group(1)) if direction_match else None,
        "wind_strength": historical_wind_strength(first),
        "diffusion": diffusion_class(combined),
    }


def weather_similarity(current: dict, historical: dict) -> tuple[float, dict]:
    """根据各项匹配情况计算相似度。"""
    score = 0.0
    components: dict[str, float] = {}
    current_kind, historical_kind = current.get("weather_kind"), historical.get("weather_kind")
    if current_kind == historical_kind and current_kind != "other":
        components["same_weather_kind"] = 8.0
    elif {current_kind, historical_kind} <= {"rain", "thunderstorm"}:
        components["similar_precipitation_weather"] = 5.0
    for key, weight, label in (
        ("diffusion", 5.0, "same_diffusion"),
        ("temperature_band", 3.0, "same_temperature_band"),
        ("wind_quadrant", 2.0, "same_wind_direction"),
        ("wind_strength", 2.0, "same_wind_strength"),
    ):
        if current.get(key) is not None and current.get(key) == historical.get(key):
            components[label] = weight
    score += sum(components.values())
    return score, components


def match_historical_advice(
    publication: date,
    predictions: list[dict],
    weather_days: list[WeatherDay],
    library_path: Path = DEFAULT_ADVICE_LIBRARY,
) -> tuple[set[str], list[dict]]:
    """为当前预报筛选并排序历史建议。"""
    tags = scenario_tags(predictions, weather_days)
    current_weather = current_weather_signature(predictions, weather_days)
    if not library_path.is_file():
        return tags, []
    library = read_json(library_path)
    scored = []
    for record in library.get("records", []):
        record_tags = set(record.get("tags", []))
        overlap = len(tags & record_tags)
        mismatch = len(tags ^ record_tags)
        historical_day = date.fromisoformat(record["publication_date"])
        # 只允许引用本次发布日期之前的案例，避免同日稿反向引用自身或未来稿。
        if historical_day >= publication:
            continue
        month_distance = min(abs(publication.month - historical_day.month), 12 - abs(publication.month - historical_day.month))
        season_score = 3 if month_distance == 0 else 1 if month_distance == 1 else 0
        history_weather = historical_weather_signature(record)
        weather_score, weather_components = weather_similarity(current_weather, history_weather)
        tag_score = overlap * 3 - mismatch * 0.5
        score = tag_score + season_score + weather_score
        scored.append((score, historical_day, record, history_weather, {
            "tag_overlap": round(tag_score, 1),
            "season": season_score,
            **weather_components,
        }))
    scored.sort(key=lambda item: (item[0], item[1]), reverse=True)
    return tags, [
        {
            "score": round(score, 1),
            "publication_date": record["publication_date"],
            "annual_issue": record["annual_issue"],
            "source_file": record["source_file"],
            "tags": record.get("tags", []),
            "actions": record.get("actions", []),
            "weather_features": history_weather,
            "score_components": score_components,
            "advice_excerpt": "\n".join(record.get("advice", []))[:700],
        }
        for score, _day, record, history_weather, score_components in scored[:4]
    ]


# ── 省级指导与建议生成 ──
# ── 百炼 HTTP 请求统一禁止重定向，并在诊断中去除密钥 ──
def _call_bailian_chat(api_key: str, base_url: str, payload: dict, *, timeout: int, label: str):
    """发送百炼对话请求并检查接口响应。"""
    response = requests.post(
        f"{base_url}/chat/completions",
        headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
        json=payload, timeout=timeout, allow_redirects=False,
    )
    if response.status_code != 200:
        detail = response.text.replace(api_key, "<redacted>")[:1500]
        raise ForecastError(f"{label}返回 HTTP {response.status_code}: {detail}")
    return response


# ── 在模型业务校验前，要求返回信封内含非空文本 ──
def _bailian_content(body: dict) -> str:
    """从响应中取出模型正文，结构异常时报错。"""
    content = body["choices"][0]["message"]["content"]
    if not isinstance(content, str) or not content.strip():
        raise ValueError("content 必须是非空文本")
    return content.strip()


def call_advice_llm(
    api_csv: Path,
    model: str,
    publication: date,
    predictions: list[dict],
    weather_days: list[WeatherDay],
    tags: set[str],
    matches: list[dict],
    fallback_intro: str,
    fallback_body: str,
    required_points: list[str],
    provincial_guidance: str | None = None,
) -> tuple[str, dict]:
    """提交预报和历史建议，核验回复格式与业务约束后返回建议和调用信息。"""
    api_key, base_url = load_bailian_csv(api_csv)
    current = current_weather_signature(predictions, weather_days)
    references = [
        {
            "publication_date": item["publication_date"],
            "score": item["score"],
            "weather_features": item["weather_features"],
            "tags": item["tags"],
            "advice_excerpt": item["advice_excerpt"],
        }
        for item in matches
    ]
    context = {
        "publication_date": publication.isoformat(),
        "current_day_weather": current,
        "three_day_predictions": predictions,
        "seven_day_weather": [
            {
                "date": item.day.isoformat(), "condition": weather_cn(item.condition),
                "precipitation_probability": item.precipitation_probability,
                "high_c": round(item.high_c, 1), "wind_kmh": round(item.wind_kmh, 1),
                "wind_direction": wind_direction_text(
                    item.wind_direction,
                    allow_variable=variable_light_wind({
                        "wind_direction": item.wind_direction,
                        "wind_kmh": item.wind_kmh,
                    }),
                ),
                "humidity_mean": round(item.humidity_mean, 1) if item.humidity_mean is not None else None,
                "estimated_cloud_cover": round(item.estimated_cloud_cover, 1),
                "estimated_solar_mj_m2": round(item.estimated_solar, 2),
            }
            for item in weather_days[:7]
        ],
        "scenario_tags": sorted(tags),
        "retrieved_historical_advice": references,
        "required_action_points": required_points,
        "provincial_guidance_optional": provincial_guidance,
        "safe_fallback": {"intro": fallback_intro, "body": fallback_body},
    }
    system_prompt = (
        "你是景德镇市大气污染防治业务简报编辑。你只能依据提供的天气、空气质量预测和"
        "历史建议片段生成一段管控措施。历史片段仅用于借鉴措施，不得照抄，不得虚构企业名称、"
        "污染过程、执法结果、数值或气象系统。措施必须具体、克制、可执行，并与当天气象和预测风险一致。"
        "景德镇本地工业巡查重点必须同时包含陶瓷、焦化、花纸。措施只能围绕上下文中的required_action_points"
        "进行精炼和改写，不得增加钢铁、石化、炼油、港口、船舶、水泥等未提供的行业或场景。"
        "空气质量预测为优时不得写成污染应急响应。"
        "省厅意见若存在，只能提取与景德镇当天气象和预测风险一致的管控要求，不得照搬全省天气、全省空气质量结论或数字。"
        "日期、天气现象、时段和温度必须逐项服从输入：输入未写上午、午后、夜间等时段时不得自行补充；"
        "最高气温低于35℃的日期不得称为高温日或高温时段。"
    )
    user_prompt = (
        "请对以下上下文完成知识库增强改写。气象研判intro已经由程序确定，不要改写或复述；只生成body，"
        "给出3项简洁、按风险排序的建议，使用‘一是、二是、三是’衔接，不使用阿拉伯数字编号，"
        "body含标点总长度控制在80—110个字符。"
        "safe_fallback是事实和措施边界，必须保留其全部核心要点，只能改善表达，"
        "不能扩写新的行业、污染过程、执法行动或时间安排。不要提及知识库、检索、模型或历史日期。只输出JSON，不要Markdown，"
        "格式为{\"body\":\"...\"}。\n"
        + json.dumps(context, ensure_ascii=False)
    )
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        "temperature": 0.25,
        "max_tokens": 1000,
        "enable_thinking": False,
        "stream": False,
    }
    response = _call_bailian_chat(api_key, base_url, payload, timeout=120, label="百炼建议模型")
    body = response.json()
    parsed = parse_json_response(_bailian_content(body))
    # 能解析 JSON 仍不足以采用建议，还要逐项核验内容和格式。
    if not isinstance(parsed, dict):
        raise ForecastError("建议模型没有返回JSON对象。")
    advice = re.sub(r"\s+", "", str(parsed.get("body") or "")).strip()
    for number, chinese in ((1, "一是"), (2, "二是"), (3, "三是"), (4, "四是"), (5, "五是")):
        advice = re.sub(rf"(?<!\d){number}[.、．]", chinese, advice)
    if not advice.startswith("建议各县（市、区）"):
        advice = "建议各县（市、区）做好以下工作：" + advice
    if not (80 <= len(advice) <= 115):
        raise ForecastError("建议模型返回的措施段落长度异常。")
    if any(token not in advice for token in ("陶瓷", "焦化", "花纸")):
        raise ForecastError("建议模型遗漏景德镇陶瓷、焦化或花纸重点行业。")
    if any(mark in advice for mark in ("```", "知识库", "大语言模型", "检索结果")):
        raise ForecastError("建议模型输出包含不应出现在简报中的元信息。")
    if any(mark in advice for mark in ("钢铁", "石化", "炼油", "港口", "船舶", "水泥")):
        raise ForecastError("建议模型加入了景德镇当前规则未提供的行业或场景。")
    for row in predictions:
        day = date.fromisoformat(row["date"])
        segments = re.findall(rf"{day.day}日([^；。]*)", advice)
        source_condition = str(row.get("condition") or "")
        for segment in segments:
            for time_word in ("清晨", "早晨", "上午", "中午", "午后", "下午", "傍晚", "夜间", "夜里"):
                if time_word in segment and time_word not in source_condition:
                    raise ForecastError(f"建议模型为{day.day}日添加了输入中不存在的{time_word}时段。")
            if "高温" in segment and float(row.get("high_c") or 0) < 35:
                raise ForecastError(f"建议模型把{day.day}日错误描述为高温时段。")
    return advice, body.get("usage") or {}


def load_provincial_guidance(
    publication: date, path: Path = PROVINCIAL_GUIDANCE_FILE
) -> tuple[str | None, dict]:
    """读取可选省厅意见并记录是否适用。"""
    audit = {"path": str(path), "used": False, "reason": "文件不存在"}
    if not path.is_file():
        return None, audit
    text = path.read_text(encoding="utf-8").strip()
    match = re.search(r"(?:发布日期|日期)\s*[：:]\s*(\d{4}-\d{2}-\d{2})", text)
    if match is None:
        audit["reason"] = "缺少“发布日期：YYYY-MM-DD”，为防止误用旧意见已忽略"
        return None, audit
    if match.group(1) != publication.isoformat():
        audit["reason"] = f"文件日期为{match.group(1)}，与本次{publication.isoformat()}不一致"
        return None, audit
    guidance = re.sub(
        r"^\s*(?:发布日期|日期)\s*[：:]\s*\d{4}-\d{2}-\d{2}\s*",
        "", text, count=1,
    ).strip()
    if not guidance:
        audit["reason"] = "日期正确但正文为空"
        return None, audit
    audit.update({"used": True, "reason": "日期匹配", "excerpt": guidance[:500]})
    return guidance, audit


def generate_control_advice(
    publication: date,
    predictions: list[dict],
    weather_days: list[WeatherDay],
    *,
    api_key_csv: Path | None = None,
    llm_model: str | None = None,
    provincial_guidance: str | None = None,
) -> tuple[str, str, dict]:
    """匹配参考材料并生成带来源的管控建议。"""
    tags, matches = match_historical_advice(publication, predictions, weather_days)
    overall_low = aqi_category(min(row["aqi_range"][0] for row in predictions))
    overall_high = aqi_category(max(row["aqi_range"][1] for row in predictions))
    overall_category = overall_low if overall_low == overall_high else f"{overall_low}—{overall_high}"
    first = predictions[0]
    first_is_rain = (
        float(first.get("precipitation_probability") or 0) >= 50
        or "雨" in weather_cn(str(first.get("condition") or ""))
    )
    current_diffusion = "降水清除作用较好" if first_is_rain else diffusion_text(first)
    first_primary = display_primary_pollutant(first["primary_pollutant"])
    intro = (
        f"{publication.day}日，{weather_cn(first['condition'])}，{current_diffusion}，"
        f"区域空气质量预计以{display_air_quality_category(first['category'])}为主"
    )
    if first_primary != "无":
        intro += f"，首要污染物为{first_primary}。"
    else:
        intro += "。"

    ozone_risk = any(
        "O3" in row["primary_pollutant"] or row["o3_range"][1] >= 100
        for row in predictions
    )
    pm25_risk = any(
        "PM2.5" in row["primary_pollutant"] or row["pm25_range"][1] >= 35
        for row in predictions
    )
    stagnant_without_rain = "stagnant" in tags and not first_is_rain

    actions = ["monitoring", "industrial"]
    if first_is_rain:
        actions.append("rain_inspection")
    if ozone_risk:
        actions.extend(["vocs", "mobile"])
    if pm25_risk or stagnant_without_rain:
        actions.extend(["dust", "road_cleaning", "catering", "burning"])
    if not ozone_risk and not pm25_risk and not stagnant_without_rain:
        actions.extend(["catering", "mobile"])

    allowed_historical_actions = {"monitoring", "industrial", "catering", "mobile", "transport_response"}
    if ozone_risk:
        allowed_historical_actions.add("vocs")
    if pm25_risk or stagnant_without_rain:
        allowed_historical_actions.update({"dust", "road_cleaning", "burning"})
    for match in matches:
        actions.extend(
            action for action in match.get("actions", [])
            if action in allowed_historical_actions
        )
    ordered = []
    for action in actions:
        if action in ACTION_TEXT and action not in ordered:
            ordered.append(action)
    # 保持建议短而可执行；臭氧或PM风险对应的专项措施优先。
    ordered = ordered[:5]
    required_points = [
        "密切关注指标和气象变化，保持常态化督导",
        "紧盯陶瓷、焦化、花纸等重点企业，确保治污设施稳定运行",
    ]
    if first_is_rain and ozone_risk:
        required_points.append(
            "结合降水巡查，后期强化涉VOCs工序和移动源管控，防范臭氧污染"
        )
    elif first_is_rain:
        required_points.append("结合降水加强巡查，防范降雨间歇期污染物短时抬升")
    elif ozone_risk:
        required_points.append("晴热少雨时段强化涉VOCs工序和移动源管控，防范臭氧污染")
    if pm25_risk or stagnant_without_rain:
        required_points.append("强化施工和道路扬尘、餐饮油烟及移动源管控，减少静稳条件下局地污染累积")
    elif not ozone_risk and not first_is_rain:
        required_points.append("持续做好工业废气、餐饮油烟和移动源常态化管控")
    if provincial_guidance:
        required_points[0] = (
            "按省厅意见利用空气质量、在线监控和高空瞭望盯控高值及异常排放"
        )
    body = "建议各县（市、区）：" + "；".join(required_points) + "。"
    generation_mode = "local_rules"
    llm_usage: dict = {}
    llm_error = None
    if api_key_csv is not None and llm_model:
        try:
            body, llm_usage = call_advice_llm(
                api_key_csv, llm_model, publication, predictions, weather_days,
                tags, matches, intro, body, required_points, provincial_guidance,
            )
            generation_mode = "knowledge_retrieval_plus_llm"
        except Exception as exc:
            # 每日简报不能因模型临时不可用而中断；保留本地规则版并记录可审计原因。
            llm_error = f"{type(exc).__name__}: {exc}"[:1500]
            generation_mode = "local_rules_fallback"
    audit = {
        "scenario_tags": sorted(tags),
        "weather_query": current_weather_signature(predictions, weather_days),
        "matched_history": matches,
        "selected_action_categories": ordered,
        "required_action_points": required_points,
        "generation": "先按当天气象、扩散条件、污染物预测和季节检索历史建议，再由大语言模型受约束改写；失败时自动使用本地规则版。",
        "generation_mode": generation_mode,
        "llm_model": llm_model,
        "llm_usage": llm_usage,
        "llm_error": llm_error,
        "provincial_guidance_used": bool(provincial_guidance),
    }
    return intro, body, audit


# ── [F09] 文档和短信 ──
# 同一批预测结果需要用于不同篇幅的文字，检查日期和数值是否一致。
def calculate_issue_numbers(publication: date) -> tuple[int, int]:
    """根据日期与已有资料推算简报期号。"""
    annual = publication.timetuple().tm_yday
    offset = 58
    if DEFAULT_ADVICE_LIBRARY.is_file():
        offset = int(read_json(DEFAULT_ADVICE_LIBRARY).get("issue_policy", {}).get("total_offset", offset))
    return annual, annual + offset


def publication_metadata(publication: date) -> dict[str, int | str]:
    """整理期号及发布日期字段。"""
    annual_issue, total_issue = calculate_issue_numbers(publication)
    return {
        "publication_date": publication.isoformat(),
        "publication_year": publication.year,
        "annual_issue": annual_issue,
        "total_issue": total_issue,
    }


def estimate_daily_cost(
    usage: dict,
    model: str,
    advice_usage: dict | None = None,
    advice_model: str | None = None,
) -> dict:
    """按实际模型及用量估算当日费用。"""
    calls = [("weather_vision", usage, model)]
    if advice_usage:
        calls.append(("control_advice", advice_usage, advice_model or model))
    components = []
    for purpose, call_usage, call_model in calls:
        prompt = int(call_usage.get("prompt_tokens") or 0)
        completion = int(call_usage.get("completion_tokens") or 0)
        # 阿里云百炼 qwen3.5-flash（0-128K）：输入0.2元/百万Token，输出2元/百万Token。
        input_rate = 0.2 if call_model.startswith("qwen3.5-flash") else None
        output_rate = 2.0 if call_model.startswith("qwen3.5-flash") else None
        call_cost = None
        if input_rate is not None and output_rate is not None:
            call_cost = prompt * input_rate / 1_000_000 + completion * output_rate / 1_000_000
        components.append({
            "purpose": purpose, "model": call_model,
            "prompt_tokens": prompt, "completion_tokens": completion,
            "input_price_cny_per_million_tokens": input_rate,
            "output_price_cny_per_million_tokens": output_rate,
            "estimated_api_cost_cny": round(call_cost, 6) if call_cost is not None else None,
        })
    known_costs = [item["estimated_api_cost_cny"] for item in components]
    api_cost = round(sum(known_costs), 6) if all(value is not None for value in known_costs) else None
    return {
        "model": model, "calls": components,
        "prompt_tokens": sum(item["prompt_tokens"] for item in components),
        "completion_tokens": sum(item["completion_tokens"] for item in components),
        "estimated_api_cost_cny": api_cost,
        "other_program_cost": "平台下载、Weather.com网页截图、Word生成和本地计算不产生本程序可计量的API费用。",
        "note": "不含电脑电费、网络费及第三方套餐或免费额度抵扣；实际以百炼账单为准。",
    }


def xml_paragraph_text(paragraph) -> str:
    """合并段落中各文本节点的内容。"""
    return "".join(node.text or "" for node in paragraph.xpath(".//w:t", namespaces=W))


def ensure_xml_western_font(text_node) -> None:
    """设置 Word 文本片段的西文字体。"""
    run = text_node.getparent()
    if run.tag != f"{{{W_NS}}}r":
        return
    run_properties = run.find(f"{{{W_NS}}}rPr")
    if run_properties is None:
        run_properties = etree.Element(f"{{{W_NS}}}rPr")
        run.insert(0, run_properties)
    fonts = run_properties.find(f"{{{W_NS}}}rFonts")
    if fonts is None:
        fonts = etree.Element(f"{{{W_NS}}}rFonts")
        run_properties.insert(0, fonts)
    fonts.set(f"{{{W_NS}}}ascii", "Times New Roman")
    fonts.set(f"{{{W_NS}}}hAnsi", "Times New Roman")


def new_xml_text_run(
    template_run,
    text: str,
    *,
    degree_celsius: bool = False,
    subscript: bool = False,
    bold: bool = False,
):
    """参照模板格式创建文字片段。"""
    run = etree.Element(f"{{{W_NS}}}r")
    run_properties = template_run.find(f"{{{W_NS}}}rPr")
    if run_properties is not None:
        run.append(deepcopy(run_properties))
    properties = run.find(f"{{{W_NS}}}rPr")
    if properties is None:
        properties = etree.Element(f"{{{W_NS}}}rPr")
        run.insert(0, properties)
    for tag in ("b", "bCs", "vertAlign"):
        for existing in properties.findall(f"{{{W_NS}}}{tag}"):
            properties.remove(existing)
    if bold:
        bold_node = etree.SubElement(properties, f"{{{W_NS}}}b")
        bold_node.set(f"{{{W_NS}}}val", "1")
        bold_cs = etree.SubElement(properties, f"{{{W_NS}}}bCs")
        bold_cs.set(f"{{{W_NS}}}val", "1")
    if subscript:
        vertical = etree.SubElement(properties, f"{{{W_NS}}}vertAlign")
        vertical.set(f"{{{W_NS}}}val", "subscript")
    node = etree.SubElement(run, f"{{{W_NS}}}t")
    node.text = text
    if text[:1].isspace() or text[-1:].isspace():
        node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    ensure_xml_western_font(node)
    if degree_celsius:
        fonts = properties.find(f"{{{W_NS}}}rFonts")
        fonts.set(f"{{{W_NS}}}ascii", "Times New Roman")
        fonts.set(f"{{{W_NS}}}hAnsi", "Times New Roman")
        fonts.set(f"{{{W_NS}}}eastAsia", "Times New Roman")
        fonts.set(f"{{{W_NS}}}cs", "Times New Roman")
    return run


def rich_text_segments(text: str, *, bold_conclusion: bool = False) -> list[tuple[str, dict]]:
    """按混排格式拆分文本。"""
    bold_start = text.find("空气质量") if bold_conclusion else -1
    bold_end = len(text)
    if bold_start >= 0 and text.endswith("。"):
        bold_end -= 1
    tokens = list(re.finditer(r"PM2\.5|O3|℃", text))
    boundaries = {0, len(text)}
    for match in tokens:
        boundaries.update((match.start(), match.end()))
    if bold_start >= 0:
        boundaries.update((bold_start, bold_end))
    ordered = sorted(boundaries)
    segments: list[tuple[str, dict]] = []
    for start, end in zip(ordered, ordered[1:]):
        value = text[start:end]
        if not value:
            continue
        is_bold = bold_start >= 0 and start >= bold_start and end <= bold_end
        if value == "PM2.5":
            segments.extend((("PM", {"bold": is_bold}), ("2.5", {"bold": is_bold, "subscript": True})))
        elif value == "O3":
            segments.extend((("O", {"bold": is_bold}), ("3", {"bold": is_bold, "subscript": True})))
        elif value == "℃":
            segments.append((value, {"bold": is_bold, "degree_celsius": True}))
        else:
            segments.append((value, {"bold": is_bold}))
    return segments


def set_xml_paragraph_text(paragraph, text: str, *, bold_conclusion: bool = False) -> None:
    """沿用模板格式替换段落内容。"""
    nodes = paragraph.xpath(".//w:t", namespaces=W)
    if not nodes:
        raise ForecastError("Word模板段落缺少可编辑文本节点。")
    template_run = nodes[0].getparent()
    if template_run.tag != f"{{{W_NS}}}r":
        raise ForecastError("Word模板文本节点不在标准run中。")
    for node in nodes:
        node.text = ""
    parts = rich_text_segments(text, bold_conclusion=bold_conclusion)
    if not parts:
        return
    parent = template_run.getparent()
    insert_at = parent.index(template_run) + 1
    for part, formatting in parts:
        parent.insert(insert_at, new_xml_text_run(template_run, part, **formatting))
        insert_at += 1


def set_xml_table_range_text(paragraph, text: str) -> None:
    """填充表格数值范围，并显式沿用模板的Times西文字体。"""
    set_xml_paragraph_text(paragraph, text)
    for node in paragraph.xpath(".//w:t", namespaces=W):
        ensure_xml_western_font(node)


def replace_xml_numeric_tokens(paragraph, values: list[int]) -> None:
    """按位置倒序替换数字，避免文本长度变化影响定位。"""
    nodes = paragraph.xpath(".//w:t", namespaces=W)
    original = [node.text or "" for node in nodes]
    full_text = "".join(original)
    matches = list(re.finditer(r"\d+", full_text))
    if len(matches) != len(values):
        raise ForecastError(f"模板数字槽数量不符：{full_text}")
    starts = []
    position = 0
    for text in original:
        starts.append(position)
        position += len(text)
    for match, value in reversed(list(zip(matches, values))):
        affected = [
            index for index, (start, text) in enumerate(zip(starts, original))
            if start < match.end() and start + len(text) > match.start()
        ]
        if not affected:
            raise ForecastError(f"无法定位模板数字槽：{match.group(0)}")
        first, last = affected[0], affected[-1]
        prefix = (nodes[first].text or "")[: match.start() - starts[first]]
        suffix = (nodes[last].text or "")[match.end() - starts[last] :]
        nodes[first].text = prefix + str(value) + (suffix if first == last else "")
        for index in affected[1:-1]:
            nodes[index].text = ""
        if last != first:
            nodes[last].text = suffix
    for node in nodes:
        if node.text:
            ensure_xml_western_font(node)


def xml_paragraphs_after_heading(paragraphs: list, heading: str, count: int = 1) -> list:
    """按标题定位待填写段落，找不到时报错。"""
    for index, paragraph in enumerate(paragraphs):
        if xml_paragraph_text(paragraph).strip().startswith(heading):
            values = [item for item in paragraphs[index + 1 :] if xml_paragraph_text(item).strip()]
            if len(values) < count:
                break
            return values[:count]
    raise ForecastError(f"Word模板中找不到“{heading}”后的 {count} 个内容段落。")


def keep_heading_with_next(paragraphs: list, heading: str) -> None:
    """避免业务标题孤立在页尾；不改变字体、段距或元素顺序。"""
    paragraph = next(
        (item for item in paragraphs if xml_paragraph_text(item).strip().startswith(heading)),
        None,
    )
    if paragraph is None:
        raise ForecastError(f"Word模板中找不到“{heading}”标题。")
    properties = paragraph.find(f"{{{W_NS}}}pPr")
    if properties is None:
        properties = etree.Element(f"{{{W_NS}}}pPr")
        paragraph.insert(0, properties)
    if properties.find(f"{{{W_NS}}}keepNext") is None:
        # w:pPr 对子元素顺序敏感；keepNext必须位于pStyle之后、其他段落属性之前。
        insert_at = 1 if (
            len(properties) and properties[0].tag == f"{{{W_NS}}}pStyle"
        ) else 0
        properties.insert(insert_at, etree.Element(f"{{{W_NS}}}keepNext"))


def start_heading_on_new_page(paragraphs: list, heading: str) -> None:
    """模板第二部分固定从新页开始，避免标题孤立在第一页页尾。"""
    paragraph = next(
        (item for item in paragraphs if xml_paragraph_text(item).strip().startswith(heading)),
        None,
    )
    if paragraph is None:
        raise ForecastError(f"Word模板中找不到“{heading}”标题。")
    # 使用正文中的显式分页符，而不是段落 pageBreakBefore 属性。
    # 两者视觉结果相同；显式分页符对旧版 Word 的 PDF 导出更稳定。
    if paragraph.find(f".//{{{W_NS}}}br[@{{{W_NS}}}type='page']") is not None:
        return
    page_break_run = etree.Element(f"{{{W_NS}}}r")
    page_break = etree.SubElement(page_break_run, f"{{{W_NS}}}br")
    page_break.set(f"{{{W_NS}}}type", "page")
    properties = paragraph.find(f"{{{W_NS}}}pPr")
    insert_at = 1 if properties is not None else 0
    paragraph.insert(insert_at, page_break_run)


def generate_docx(
    template: Path,
    output: Path,
    predictions: list[dict],
    weather_days: list[WeatherDay],
    publication: date,
    advice_intro: str,
    advice_body: str,
    recap: str | None = None,
    outlook_text: str | None = None,
) -> Path:
    """将期号、预报和简报段落写入 Word 模板。"""
    if not template.is_file():
        raise ForecastError(f"找不到Word模板：{template}")
    # Keep the document consistent even when a caller supplied a stale AQI
    # range after manually adjusting PM2.5 or O3 intervals.
    document_predictions = [dict(row) for row in predictions]
    synchronize_pollutant_linked_aqi(document_predictions)
    annual_issue, total_issue = calculate_issue_numbers(publication)
    with ZipFile(template, "r") as source:
        document_xml = source.read("word/document.xml")
    root = etree.fromstring(document_xml)
    body = root.find(f"{{{W_NS}}}body")
    if body is None:
        raise ForecastError("Word模板缺少正文 XML。")
    paragraphs = body.findall(f"{{{W_NS}}}p")
    replace_xml_numeric_tokens(paragraphs[1], [publication.year, annual_issue, total_issue])
    replace_xml_numeric_tokens(paragraphs[6], [publication.year, publication.month, publication.day])
    if recap:
        set_xml_paragraph_text(paragraphs[9], recap.strip())
    # 业务顺序：先把模型结果固化为表格字段，再从同一row生成固定模板文字；
    # 文档显示顺序仍完全服从原模板，即三条文字在前、表格在后。
    tables = body.findall(f"{{{W_NS}}}tbl")
    if not tables:
        raise ForecastError("Word模板缺少三日预测表。")
    table_rows = tables[0].findall(f"{{{W_NS}}}tr")
    for table_row, row in zip(table_rows[1:4], document_predictions):
        day = date.fromisoformat(row["date"])
        category = display_air_quality_category(row["category"])
        values = [
            f"{day.month}月{day.day}日", category, f"{row['aqi_range'][0]}—{row['aqi_range'][1]}",
            display_primary_pollutant(row["primary_pollutant"]),
            f"{row['o3_range'][0]}—{row['o3_range'][1]}",
            f"{row['pm25_range'][0]}—{row['pm25_range'][1]}",
        ]
        cells = table_row.findall(f"{{{W_NS}}}tc")
        for index, (cell, value) in enumerate(zip(cells, values)):
            cell_paragraph = cell.find(f"{{{W_NS}}}p")
            if cell_paragraph is None:
                raise ForecastError("Word模板表格单元格缺少段落。")
            if index in {2, 4, 5}:
                set_xml_table_range_text(cell_paragraph, value)
            else:
                set_xml_paragraph_text(cell_paragraph, value)
    for paragraph, row in zip(
        xml_paragraphs_after_heading(paragraphs, "空气质量预报", 3),
        document_predictions,
    ):
        set_xml_paragraph_text(paragraph, format_forecast_sentence(row), bold_conclusion=True)
    set_xml_paragraph_text(
        xml_paragraphs_after_heading(paragraphs, "气象形势预报", 1)[0],
        outlook_text or meteorological_outlook(weather_days),
    )
    advice_paragraphs = xml_paragraphs_after_heading(paragraphs, "大气管控建议", 2)
    set_xml_paragraph_text(advice_paragraphs[0], advice_intro)
    set_xml_paragraph_text(advice_paragraphs[1], advice_body)
    keep_heading_with_next(paragraphs, "气象形势预报")
    keep_heading_with_next(paragraphs, "大气管控建议")
    # 分页由正式Word模板自身控制；不要在填充时额外插入分页符，
    # 否则草稿会与正式发布件出现不同页数和内容位置。
    patched_document_xml = etree.tostring(
        root, encoding="UTF-8", xml_declaration=True, standalone=True
    )
    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = output.with_suffix(".tmp.docx")
    with ZipFile(template, "r") as source, ZipFile(temporary, "w") as target:
        for info in source.infolist():
            data = patched_document_xml if info.filename == "word/document.xml" else source.read(info.filename)
            target.writestr(info, data)
    temporary.replace(output)
    return output


# ── 短信和回顾材料复制 ──
def compose_sms(publication: date, full_text: str | None) -> str:
    """将回顾及预报组织为文字短报。"""
    annual_issue, _total_issue = calculate_issue_numbers(publication)
    title = f"今日发布《景德镇市环境空气质量简报（{publication.year}年第{annual_issue}期）》（详见图片）。"
    if not full_text:
        return title

    # 微信发布短报采用独立固定版式，不直接沿用计算文件中的紧凑排版。
    # 8个半角空格约等于4个汉字宽度，使回顾正文与备注在纯文本中左侧对齐。
    indent = " " * 8
    note = "备注：优良率从1月1日起按新国标统计，数据部分审核，非最终数据，仅供参考。"
    source_lines = [line.strip() for line in full_text.replace("\r\n", "\n").split("\n")]
    second_index = next(
        (index for index, line in enumerate(source_lines) if line.startswith("二、")),
        len(source_lines),
    )
    first_lines = [
        line for line in source_lines[:second_index]
        if line and not line.startswith("一、") and not line.startswith("备注")
    ]
    second_lines = [line for line in source_lines[second_index:] if line]

    # 官方发布用语保留“为”，只修饰文字短报，不改变底层计算结果。
    first_lines = [
        re.sub(r"年优良天数比例(?!为)(?=\d)", "年优良天数比例为", line)
        for line in first_lines
    ]
    formatted = [
        title,
        "",
        "一、空气质量回顾",
        *[f"{indent}{line}" for line in first_lines],
        f"{indent}{note}",
    ]
    if second_lines:
        formatted.extend(["", *second_lines])
    return "\n".join(formatted)


def write_sms_from_existing_recap(
    publication: date,
    *,
    project_dir: Path = PROJECT_DIR,
    archive_root: Path = DAILY_ARCHIVE_ROOT,
) -> Path:
    """只读取已有回顾结果并生成文字短报，不访问平台、天气网站或大模型。"""
    recap_day = publication - timedelta(days=1)
    source = project_dir / "briefing_outputs" / recap_day.isoformat() / "briefing_full_text.txt"
    if not source.is_file():
        raise ForecastError(
            f"找不到{recap_day.isoformat()}的回顾结果。"
            "请先在主菜单运行“空气质量简报与文字短报”获取昨日数据，再使用本功能更新文字短报。"
        )
    output_dir = archive_root / publication.isoformat()
    output_dir.mkdir(parents=True, exist_ok=True)
    target = output_dir / "文字短报.txt"
    text = compose_sms(publication, source.read_text(encoding="utf-8").strip())
    target.write_text(text + "\n", encoding="utf-8")
    publication_info = publication_metadata(publication)
    (output_dir / "简报发布信息.txt").write_text(
        "\n".join(
            [
                f"发布日期：{publication_info['publication_date']}",
                f"年度期号：{publication_info['publication_year']}年第{publication_info['annual_issue']}期",
                f"总期号：总第{publication_info['total_issue']}期",
                f"空气质量回顾数据日期：{recap_day.isoformat()}",
                "年度期号按发布日在当年的日序计算；总期号按历史简报确认的偏移量计算。",
            ]
        )
        + "\n",
        encoding="utf-8",
    )
    recap_dir = source.parent
    archived_outputs = copy_daily_recap_outputs(recap_dir, output_dir)
    download_dir = output_dir / "下载数据"
    copied = copy_daily_downloads(recap_dir, download_dir)
    # 兼容旧版本曾把计算结果混入“下载数据”的归档：结果已复制到外层后，
    # 再清理其中的重复件，使当天目录保持“下载数据在内、成品在外”。
    for name in DAILY_RECAP_OUTPUT_FILES:
        misplaced = download_dir / name
        if misplaced.is_file() and (output_dir / name).is_file():
            misplaced.unlink()
    (output_dir / "下载数据清单.json").write_text(
        json.dumps(
            {
                "publication_date": publication.isoformat(),
                "issue": publication_info,
                "recap_date": recap_day.isoformat(),
                "source_directory": str(recap_dir),
                "download_directory": "下载数据",
                "files": copied,
                "output_files": archived_outputs,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    return target


def copy_daily_recap_outputs(recap_dir: Path, destination: Path) -> list[str]:
    """把简报计算结果放在每日简报归档外层，和原始下载件分开。"""
    destination.mkdir(parents=True, exist_ok=True)
    copied: list[str] = []
    for name in DAILY_RECAP_OUTPUT_FILES:
        source = recap_dir / name
        if not source.is_file():
            continue
        shutil.copy2(source, destination / name)
        copied.append(name)
    return copied


def copy_daily_downloads(recap_dir: Path, destination: Path) -> list[str]:
    """只归档平台下载件；兼容新旧两种briefing_outputs目录结构。"""
    destination.mkdir(parents=True, exist_ok=True)
    copied: list[str] = []
    if not recap_dir.is_dir():
        return copied
    nested = recap_dir / "下载数据"
    source_dir = nested if nested.is_dir() else recap_dir
    metadata_names = {"national_stations.json", "county_stations.json"}
    for source in sorted(source_dir.iterdir()):
        if not source.is_file():
            continue
        is_download = source.suffix.lower() in {".xls", ".xlsx"}
        is_download = is_download or source.name in metadata_names
        if not is_download:
            continue
        target = destination / source.name
        shutil.copy2(source, target)
        copied.append(target.name)
    return copied


# ── [F10] 调试预览 ──
# 预览用于核对输入和计算结果。历史日期可用哪些天气资料由当时的数据覆盖范围决定。
# ── 8 方位显示沿用统一方位表；未知角度独立显示 ──
def degrees_to_wind_direction(value: float | None) -> str:
    """按角度区间选取中文风向。"""
    if value is None:
        return "未知"
    section = int(((value % 360) + 22.5) // 45) % 8
    return tuple(WIND_DIRECTION_DEGREES)[section * 2]


def apply_open_meteo_prediction_weather(
    rows: list[WeatherDay], reference: date, evidence_dir: Path, days: int = 3
) -> dict:
    """写入模型专用气象量；绝不覆盖Weather.com简报字段。"""
    end = reference + timedelta(days=days - 1)
    response = requests.get(
        OPEN_METEO_FORECAST_URL,
        params={
            "latitude": LATITUDE,
            "longitude": LONGITUDE,
            "timezone": "Asia/Shanghai",
            "start_date": reference.isoformat(),
            "end_date": end.isoformat(),
            "wind_speed_unit": "kmh",
            "hourly": (
                "temperature_2m,relative_humidity_2m,precipitation_probability,"
                "precipitation,wind_speed_10m,wind_direction_10m,wind_gusts_10m,"
                "shortwave_radiation"
            ),
        },
        timeout=30,
    )
    if response.status_code != 200:
        raise ForecastError(
            f"Open-Meteo近三天预测失败：HTTP {response.status_code} {response.text[:200]}"
        )
    payload = response.json()
    hourly = payload.get("hourly") or {}
    times = hourly.get("time") or []
    required = (
        "temperature_2m", "relative_humidity_2m", "precipitation_probability",
        "precipitation", "wind_speed_10m", "wind_direction_10m",
        "wind_gusts_10m", "shortwave_radiation",
    )
    if not times or any(len(hourly.get(key) or []) != len(times) for key in required):
        raise ForecastError("Open-Meteo逐小时预测字段缺失或长度不一致。")
    evidence_dir.mkdir(parents=True, exist_ok=True)
    write_json(evidence_dir / OPEN_METEO_RAW_FILE, payload)
    by_day: dict[date, list[tuple[int, int]]] = {}
    for index, value in enumerate(times):
        timestamp = datetime.fromisoformat(str(value))
        by_day.setdefault(timestamp.date(), []).append((index, timestamp.hour))
    row_by_day = {item.day: item for item in rows}
    summaries = []
    for day in sorted(by_day):
        if day not in row_by_day:
            continue
        day_hours = by_day[day]
        hour_count = len({hour for _index, hour in day_hours})
        if hour_count != len(day_hours):
            raise ForecastError(f"Open-Meteo {day.isoformat()} 返回重复小时，无法汇总。")

        def values(key: str) -> list[float]:
            """按当前日期筛出指定气象量的有效小时值，供当日汇总。"""
            return [
                value for index, _hour in day_hours
                if (value := parse_finite_number(hourly[key][index])) is not None
            ]

        temperatures = values("temperature_2m")
        pop = values("precipitation_probability")
        precipitation = values("precipitation")
        gusts = values("wind_gusts_10m")
        radiation = values("shortwave_radiation")
        hourly_winds = [
            (parse_finite_number(hourly["wind_speed_10m"][index]),
             parse_finite_number(hourly["wind_direction_10m"][index]))
            for index, _hour in day_hours
        ]
        winds = [speed for speed, _bearing in hourly_winds if speed is not None]
        humidity_by_daypart: dict[bool, list[float]] = {}
        for index, hour in day_hours:
            humidity = parse_finite_number(hourly["relative_humidity_2m"][index])
            if humidity is not None:
                humidity_by_daypart.setdefault(8 <= hour < 20, []).append(humidity)
        if not all((temperatures, humidity_by_daypart, winds)):
            raise ForecastError(f"Open-Meteo {day.isoformat()} 的核心逐小时数据不完整。")
        # 矢量平均只使用同小时成对记录，标量平均仍使用所有有效风速。
        wind_pairs = [
            (speed, math.radians(bearing))
            for speed, bearing in hourly_winds if speed is not None and bearing is not None
        ]
        mean_wind = fmean(winds)
        calm_ratio = sum(value < 6.0 for value in winds) / len(winds)
        resultant = None
        model_wind_direction = "未知"
        if wind_pairs:
            east = fmean(speed * math.sin(angle) for speed, angle in wind_pairs)
            north = fmean(speed * math.cos(angle) for speed, angle in wind_pairs)
            resultant = math.hypot(east, north) / max(fmean(speed for speed, _ in wind_pairs), 0.1)
            variable_light = mean_wind < 7.0 and (calm_ratio >= 0.5 or resultant < 0.45)
            model_wind_direction = (
                "微风且风向多变" if variable_light
                else degrees_to_wind_direction((math.degrees(math.atan2(east, north)) + 360) % 360)
            )
        row = row_by_day[day]
        model_humidity = fmean(fmean(daypart) for daypart in humidity_by_daypart.values())
        humidities = [value for daypart in humidity_by_daypart.values() for value in daypart]
        # 日累计要求逐小时齐全，部分累计与确认的零量含义不同。
        model_precipitation = sum(precipitation) if len(precipitation) == 24 else None
        model_solar = sum(radiation) * 0.0036 if len(radiation) == 24 else None
        row.model_weather = {
            "temp_min": min(temperatures),
            "temp_max": max(temperatures),
            "temp_mean": (min(temperatures) + max(temperatures)) / 2,
            "precip": model_precipitation,
            "wind_speed": mean_wind,
            "wind_direction": model_wind_direction,
            "rh": model_humidity,
            "solar": model_solar,
        }
        summaries.append({
            "date": day.isoformat(), "source": "Open-Meteo逐小时预报",
            "temperature_range_c": [round(min(temperatures), 1), round(max(temperatures), 1)],
            "humidity_range_percent": [round(min(humidities), 1), round(max(humidities), 1)],
            "precipitation_probability_range_percent": [round(min(pop), 1), round(max(pop), 1)] if pop else None,
            "precipitation_total_mm": round(model_precipitation, 2) if model_precipitation is not None else None,
            "wind_mean_kmh": round(mean_wind, 1),
            "wind_range_kmh": [round(min(winds), 1), round(max(winds), 1)],
            "publication_wind_direction": row.wind_direction,
            "gust_range_kmh": [round(min(gusts), 1), round(max(gusts), 1)] if gusts else None,
            "wind_direction": model_wind_direction,
            "wind_direction_resultant": round(resultant, 3) if resultant is not None else None,
            "paired_wind_hours": len(wind_pairs),
            "calm_hour_ratio": round(calm_ratio, 3),
            "model_input_wind_kmh": round(mean_wind, 1),
        })
    if len(summaries) < days:
        raise ForecastError(f"Open-Meteo只取得{len(summaries)}天可用数据，预期{days}天。")
    audit = {
        "scope": "仅用于空气质量预测模块近三天数值输入",
        "narrative_source": "Weather.com",
        "numeric_source": "Open-Meteo逐小时预报",
        "generated_at": datetime.now(SHANGHAI).isoformat(timespec="seconds"),
        "days": summaries,
    }
    write_json(evidence_dir / OPEN_METEO_SUMMARY_FILE, audit)
    return audit


def archived_weather_for_preview(
    target: date, source_date: date | None = None
) -> tuple[list[WeatherDay], str, Path, Path] | None:
    """从每日归档查找预览天气。"""
    candidates = []
    for folder in DAILY_ARCHIVE_ROOT.iterdir() if DAILY_ARCHIVE_ROOT.is_dir() else []:
        if not folder.is_dir():
            continue
        try:
            day = date.fromisoformat(folder.name)
        except ValueError:
            continue
        if source_date is not None and day != source_date:
            continue
        if (
            source_date is None
            and target >= date.today()
            and (target - day).days > 2
        ):
            continue
        roots = [folder]
        for archive_name in (DAILY_ARCHIVE_DIR, EVENING_ARCHIVE_DIR):
            legacy_root = folder / archive_name
            if legacy_root.is_dir():
                roots.append(legacy_root)
                roots.extend(path for path in legacy_root.iterdir() if path.is_dir())
        internal_day = FORECAST_RUN_ROOT / day.isoformat()
        if internal_day.is_dir():
            roots.extend(
                run
                for issue_root in internal_day.iterdir() if issue_root.is_dir()
                for run in issue_root.iterdir() if run.is_dir()
            )
        for root in roots:
            recognition = root / "weather_recognition.json"
            screenshot = root / "Weather.com未来天气截图.png"
            if day <= target and recognition.is_file() and screenshot.is_file():
                candidates.append((day, root.name, recognition))
    for day, _run_name, path in sorted(candidates, reverse=True):
        meta = read_json(path)
        raw = meta.get("raw") if isinstance(meta, dict) else None
        if not isinstance(raw, dict):
            continue
        try:
            rows = weather_rows_from_vision_raw(raw, day)
            merge_weather_humidity(rows, path.parent / WEATHER_HUMIDITY_FILE)
        except ForecastError:
            continue
        window = [item for item in rows if target <= item.day <= target + timedelta(days=6)]
        if len(window) >= 7:
            return (
                window[:7], f"{day.isoformat()}归档的Weather.com预报",
                path.parent / "Weather.com未来天气截图.png", path,
            )
    return None


# ── 历史预览只用 ERA5 已有资料，辐射缺测不等同于零 ──
def era5_weather_for_preview(target: date) -> tuple[list[WeatherDay], str, None, None]:
    """从 ERA5 历史表恢复预览所需天气。"""
    if not DEFAULT_ERA5.is_file():
        raise ForecastError("找不到ERA5历史气象文件，无法进行历史回测。")
    by_day = load_weather_history(DEFAULT_ERA5)
    weather = []
    for offset in range(7):
        day = target + timedelta(days=offset)
        row = by_day.get(day.isoformat())
        if not row:
            raise ForecastError(f"ERA5缺少{day.isoformat()}数据。")
        if any(row.get(key) is None for key in ("temp_min", "temp_max", "precip", "wind_speed")):
            raise ForecastError(f"ERA5的{day.isoformat()}数据不完整。")
        precip = row["precip"]
        solar = row.get("solar")
        if precip >= 8:
            condition, probability = "雨", 90.0
        elif precip >= 1:
            condition, probability = "阵雨", 65.0
        elif solar is None:
            condition, probability = "未知", 20.0
        elif solar >= 18:
            condition, probability = "晴", 10.0
        else:
            condition, probability = "多云", 20.0
        weather.append(WeatherDay(
            day=day, condition=condition, precipitation_probability=probability,
            low_c=row["temp_min"], high_c=row["temp_max"],
            wind_kmh=row["wind_speed"],
            wind_direction=degrees_to_wind_direction(row.get("wind_direction")),
            humidity_day=row.get("rh"), humidity_night=row.get("rh"),
            solar_mj_m2=solar,
            model_weather={"solar": solar},
        ))
    return weather, "ERA5历史实况代理（仅用于回测，不等同于当时天气预报）", None, None


def load_preview_weather(
    target: date, source_date: date | None = None
) -> tuple[list[WeatherDay], str, Path | None, Path | None]:
    """按可用材料选择预览输入，缺少天气时报错。"""
    archived = archived_weather_for_preview(target, source_date)
    if archived is not None:
        return archived
    if target < date.today():
        return era5_weather_for_preview(target)
    source_hint = f"{source_date.isoformat()}归档" if source_date else "现有归档"
    raise ForecastError(f"{source_hint}没有覆盖{target.isoformat()}起连续7天的天气，请先运行一次正式预测获取最新Weather.com预报。")


def preview_comparison(predictions: list[dict], pollution: list[dict]) -> list[dict]:
    """计算预览与对照结果的差异。"""
    actual_by_day = {row["date"]: row for row in pollution}
    rows = []
    for predicted in predictions:
        actual = actual_by_day.get(predicted["date"])
        if actual is None:
            continue
        rows.append({
            "date": predicted["date"],
            "predicted_pm25": predicted["pm25"], "actual_pm25": actual.get("pm25"),
            "pm25_error": round(predicted["pm25"] - float(actual["pm25"]), 1) if actual.get("pm25") is not None else None,
            "predicted_o3": predicted["o3"], "actual_o3": actual.get("o3"),
            "o3_error": round(predicted["o3"] - float(actual["o3"]), 1) if actual.get("o3") is not None else None,
            "predicted_aqi": predicted["aqi"], "actual_aqi": actual.get("aqi"),
            "aqi_error": round(predicted["aqi"] - float(actual["aqi"]), 1) if actual.get("aqi") is not None else None,
        })
    return rows


def run_preview(args) -> Path:
    """运行预览并独立保存结果。

    返回预览文档 docx_path。需要复核预测值时，请同时查看这次预览使用的天气和污染记录。
    """
    settings = load_settings()
    model = read_json(DEFAULT_MODEL)
    reference = args.reference_date or (date.today() + timedelta(days=1))
    stamp = datetime.now().strftime("%H%M%S")
    output_dir = PROJECT_DIR / "调试预览" / f"{reference.isoformat()}_{stamp}"
    output_dir.mkdir(parents=True, exist_ok=True)
    screenshot_name: str | None = None
    recognition_name: str | None = None
    live_error: str | None = None

    should_refresh = (
        reference >= date.today()
        and args.source_date is None
        and not args.reuse_weather_archive
    )
    if should_refresh:
        image = output_dir / "Weather.com未来天气截图.png"
        try:
            capture_weather(image, show_browser=False, forecast_reference=reference)
            all_weather, vision_meta = extract_weather_days_and_audit_from_image(
                image, Path(settings["api_key_csv"]), settings["vision_model"], date.today()
            )
            weather = [
                item for item in all_weather
                if reference <= item.day <= reference + timedelta(days=6)
            ]
            if len(weather) < 7:
                raise ForecastError(
                    f"最新Weather.com截图未覆盖{reference.isoformat()}起连续7天。"
                )
            weather = weather[:7]
            weather_source = f"{date.today().isoformat()}现场截取的Weather.com预报"
            write_json(output_dir / "weather_recognition.json", vision_meta)
            screenshot_name = image.name
            recognition_name = "weather_recognition.json"
        # 现场识别失败时保留诊断，再找可复用的预览材料。两种来源都失败时同时报告原因。
        except Exception as error:
            live_error = str(error)
            if image.is_file():
                image.replace(output_dir / "Weather.com现场截图_识别失败.png")
            (output_dir / "现场识别失败原因.txt").write_text(
                live_error + "\n", encoding="utf-8"
            )
            try:
                weather, weather_source, source_image, source_recognition = load_preview_weather(
                    reference, args.source_date
                )
            except Exception as archive_error:
                raise ForecastError(
                    f"现场Weather.com识别失败：{live_error}；"
                    f"同时无法使用留证归档：{archive_error}"
                ) from archive_error
            weather_source = f"现场获取失败，改用{weather_source}"
            shutil.copy2(source_image, output_dir / "Weather.com未来天气截图.png")
            shutil.copy2(source_recognition, output_dir / "weather_recognition.json")
            copy_weather_humidity_evidence(source_recognition.parent, output_dir)
            screenshot_name = "Weather.com未来天气截图.png"
            recognition_name = "weather_recognition.json"
    else:
        weather, weather_source, source_image, source_recognition = load_preview_weather(
            reference, args.source_date
        )
        if source_image is not None and source_recognition is not None:
            shutil.copy2(source_image, output_dir / "Weather.com未来天气截图.png")
            shutil.copy2(source_recognition, output_dir / "weather_recognition.json")
            copy_weather_humidity_evidence(source_recognition.parent, output_dir)
            screenshot_name = "Weather.com未来天气截图.png"
            recognition_name = "weather_recognition.json"
    all_pollution = load_pollution()
    historical_context = [row for row in all_pollution if date.fromisoformat(row["date"]) < reference]
    if len(historical_context) < 30:
        raise ForecastError("指定日期之前的污染物历史数据不足30天，不能生成调试预测。")
    operational_bias = estimate_operational_bias_corrections(
        reference=reference, pollution=historical_context, model=model
    )
    predictions = predict_days(
        model, historical_context, weather, count=3,
        operational_corrections=operational_bias["corrections"],
    )
    outlook_text = meteorological_outlook(
        weather, suppress_overview=previous_weather_is_similar(reference, weather)
    )
    provincial_guidance, provincial_audit = load_provincial_guidance(reference)
    advice_enabled = bool(settings.get("llm_advice_enabled", True)) and not args.disable_llm_advice
    advice_model = str(settings.get("advice_model") or settings["vision_model"])
    advice_intro, advice_body, advice_audit = generate_control_advice(
        reference, predictions, weather,
        api_key_csv=Path(settings["api_key_csv"]) if advice_enabled else None,
        llm_model=advice_model if advice_enabled else None,
        provincial_guidance=provincial_guidance,
    )
    if provincial_guidance:
        shutil.copy2(PROVINCIAL_GUIDANCE_FILE, output_dir / PROVINCIAL_GUIDANCE_FILE.name)
    comparison = preview_comparison(predictions, all_pollution)
    recap = "【调试预览】空气质量回顾及年度累计排名须在正式发布日获取平台审核数据后补齐，本预览不作正式发布。"
    annual_issue, _ = calculate_issue_numbers(reference)
    docx_path = output_dir / (
        f"景德镇市空气质量简报（{reference.year}-{annual_issue}）"
        f"{reference.year}.{reference.month:02d}.{reference.day:02d}_调试预览.docx"
    )
    generate_docx(
        Path(settings["template"]), docx_path, predictions, weather, reference,
        advice_intro, advice_body, recap=recap, outlook_text=outlook_text,
    )
    payload = {
        "mode": "debug_preview", "publication_date": reference.isoformat(),
        "weather_source": weather_source,
        "weather_evidence": {
            "screenshot": screenshot_name,
            "recognition": recognition_name,
            "humidity_details": WEATHER_HUMIDITY_FILE if (output_dir / WEATHER_HUMIDITY_FILE).is_file() else None,
            "humidity_screenshots": WEATHER_HUMIDITY_SCREENSHOT_DIR if (output_dir / WEATHER_HUMIDITY_SCREENSHOT_DIR).is_dir() else None,
            "live_refresh_error": live_error,
        },
        "limitations": [
            "第一部分空气质量回顾未计算，正式发布前必须重新运行正式简报。",
            "历史日期使用ERA5实况时属于回测代理，不代表当时实际天气预报。",
            "历史回测使用当前保存模型，结果用于查错，不作为严格独立验证。",
        ],
        "predictions": predictions,
        "meteorological_outlook": outlook_text,
        "control_advice": {
            "intro": advice_intro, "body": advice_body,
            "provincial_guidance": provincial_audit, **advice_audit,
        },
        "actual_comparison": comparison,
        "operational_bias_correction": operational_bias,
        "word": docx_path.name,
    }
    write_json(output_dir / "调试结果.json", payload)
    lines = [
        f"调试发布日期：{reference.isoformat()}", f"气象来源：{weather_source}",
        f"气象截图：{screenshot_name or '无（ERA5历史回测没有当时的Weather.com截图）'}",
        "注意：第一部分未计算，不能作为正式简报发布。", "", "三日预测：",
        *[format_forecast_sentence(row) for row in predictions], "", "气象形势：", outlook_text,
        "", "管控建议：", advice_intro, advice_body,
    ]
    if comparison:
        lines.extend(["", "与历史实测对比（预测-实测）："])
        for row in comparison:
            lines.append(
                f"{row['date']} PM2.5误差{row['pm25_error']:+.1f}，"
                f"O3误差{row['o3_error']:+.1f}，AQI误差{row['aqi_error']:+.1f}"
            )
    else:
        lines.extend(["", "目标日期尚无实测数据，待日期结束后可再次运行对比。"])
    (output_dir / "调试报告.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("调试预览完成（不可直接作为正式简报发布）：")
    print(f"天气来源：{weather_source}")
    if screenshot_name:
        print(f"天气截图：{output_dir / screenshot_name}")
    print(f"Word预览：{docx_path}")
    print(f"调试报告：{output_dir / '调试报告.txt'}")
    return docx_path


# ── [F11] 晚间预报 ──
# 从 run_evening() 看晚间已经取得的实况，再看这些数据怎样进入当期预报。
def write_readable_forecast_summary(
    output_dir: Path,
    *,
    reference: date,
    generated_at: str,
    revision: int,
    rows: list[dict[str, object]],
) -> tuple[Path, Path]:
    """将预测摘要输出为表格和文本。"""
    csv_path = output_dir / "预测结果汇总.csv"
    txt_path = output_dir / "预测结果汇总.txt"
    _write_forecast_csv(csv_path, rows)
    lines = [
        "景德镇市空气质量预测结果汇总",
        f"发布日：{reference.isoformat()}",
        f"生成时间：{generated_at}",
        f"本日正式运行：第{revision}次（第1次为首次正式预测，后续为修订）",
        "说明：误差=预测值-实测值；实测尚未形成时对应栏目留空。",
        "",
    ]
    for row in rows:
        lines.extend([
            f"目标日期：{row['目标日']}（提前{row['提前天数']}天）",
            f"天气：{row['天气现象']}，{row['最低气温(℃)']}—{row['最高气温(℃)']}℃，"
            f"{row['风向']}风，{row['风速(km/h)']} km/h，降水概率{row['降水概率(%)']}%，"
            f"平均湿度{row['平均湿度(%)']}%",
            f"PM2.5：{row['PM2.5预测']} μg/m³（范围{row['PM2.5下限']}—{row['PM2.5上限']}）",
            f"O3：{row['O3预测']} μg/m³（范围{row['O3下限']}—{row['O3上限']}）",
            f"AQI：{row['AQI预测']}（范围{row['AQI下限']}—{row['AQI上限']}），"
            f"{row['空气质量等级']}，首要污染物：{row['首要污染物']}",
            "",
        ])
    txt_path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return csv_path, txt_path


def write_evening_pollution_result(
    output_dir: Path, *, reference: date, predictions: list[dict], generated_at: str
) -> Path:
    """输出供业务人员查看的真正预测结果；不混入气象文字或内部模型字段。"""
    lines = [
        "景德镇市未来三天空气质量预测结果",
        f"发布日期：{reference.isoformat()}",
        f"生成时间：{generated_at}",
        "说明：本文件为前一日17时形成的预测结果；中心值和区间均为预测值。",
    ]
    for row in predictions[:3]:
        day = date.fromisoformat(str(row["date"]))
        primary = display_primary_pollutant(str(row.get("primary_pollutant") or "无"))
        lines.extend([
            "",
            f"{day.month}月{day.day}日",
            f"  PM2.5：{_human_number(row.get('pm25'))} μg/m³（区间{_human_range(row.get('pm25_range'))} μg/m³）",
            f"  O3：{_human_number(row.get('o3'))} μg/m³（区间{_human_range(row.get('o3_range'))} μg/m³）",
            f"  AQI：{_human_number(row.get('aqi'))}（区间{_human_range(row.get('aqi_range'))}）",
            f"  空气质量等级：{row.get('category')}",
            f"  首要污染物：{primary}",
        ])
    target = output_dir / EVENING_POLLUTION_RESULT_FILE
    target.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return target


# ── 晚间与次日上午共用天气取材；各自继续管理污染观测和期次 ──
def prepare_forecast_weather(
    run_dir: Path, reference: date, settings: dict, *,
    weather_image: Path | None, show_browser: bool,
) -> tuple[list[WeatherDay], dict, str]:
    """汇集识别与补充气象字段，返回天气对象、取材记录和采集时间。"""
    image = run_dir / "Weather.com未来天气截图.png"
    if weather_image:
        source_image = weather_image.resolve()
        if not source_image.is_file():
            raise ForecastError(f"找不到指定的天气截图：{source_image}")
        shutil.copy2(source_image, image)
        copy_weather_humidity_evidence(source_image.parent, run_dir)
        captured = datetime.fromtimestamp(source_image.stat().st_mtime, SHANGHAI)
    else:
        capture_weather(image, show_browser=show_browser, forecast_reference=reference)
        captured = datetime.now(SHANGHAI)
    weather, audit = extract_weather_days_and_audit_from_image(
        image, Path(settings["api_key_csv"]), settings["vision_model"], reference
    )
    audit["open_meteo_model_input"] = apply_open_meteo_prediction_weather(
        weather, reference, run_dir, days=3
    )
    return weather, audit, captured.isoformat(timespec="seconds")


# ── 生成晚间正式预测；可选文案失败时保留核心结果和原因 ──
def run_evening(args) -> Path:
    """组织晚间实况和天气输入，归档核心预测及附加材料。

    返回污染预测结果文件的路径 pollution_result_path。核查附加文案时，先确认核心预测结果是否已经保存。
    """
    settings = load_settings()
    forecast_model_data = read_json(DEFAULT_MODEL)
    now = datetime.now(SHANGHAI)
    publication_date = args.reference_date or (now.date() + timedelta(days=1))
    run_day = publication_date - timedelta(days=1)
    nominal_issue = getattr(args, "nominal_issue_time", None)
    backfilled = bool(getattr(args, "backfilled", False) or nominal_issue is not None)
    if nominal_issue is not None and nominal_issue.tzinfo is None:
        nominal_issue = nominal_issue.replace(tzinfo=SHANGHAI)
    issue_datetime = nominal_issue or now
    if publication_date == now.date() + timedelta(days=1) and now.hour < 16 and not args.allow_early_run:
        raise ForecastError("前一日17时预测尚未到运行时间；请在16时以后、平台形成16—17时数据后运行。")

    output_dir = DAILY_ARCHIVE_ROOT / publication_date.isoformat()
    stamp = now.strftime("%Y%m%d_%H%M%S_%f")
    archive_dir = output_dir / EVENING_ARCHIVE_DIR
    archive_dir.mkdir(parents=True, exist_ok=True)
    run_dir = forecast_run_directory(publication_date, EVENING_BASE, stamp)
    run_dir.mkdir(parents=True, exist_ok=True)
    # 先取得完整日均和当日临时观测，后者只用于估计未结束日期的污染水平。
    pollution, partial, pollution_audit = prepare_evening_pollution_context(
        run_day=run_day,
        output_dir=run_dir,
        state_path=Path(args.state_path or (PRIVATE_DIR / "storage_state.json")),
        show_browser=args.show_browser,
    )

    weather, vision_meta, weather_snapshot_time = prepare_forecast_weather(
        run_dir, publication_date, settings, weather_image=args.weather_image, show_browser=args.show_browser,
    )
    operational_bias = estimate_operational_bias_corrections(
        reference=publication_date, pollution=pollution, model=forecast_model_data
    )
    predictions, same_day_proxy = predict_days_from_evening_observations(
        model=forecast_model_data,
        pollution=pollution,
        weather_days=weather,
        run_day=run_day,
        partial=partial,
        count=3,
        operational_corrections=operational_bias["corrections"],
    )
    # 未来三天小时表同时是简报风况校核依据；污染物模型已在上一步使用
    # 独立的Open-Meteo数值输入，因此这里的文字校核不会改变预测数值。
    hourly_material_dir = (
        HOURLY_WEATHER_OUTPUT_ROOT / publication_date.isoformat()
        / f"未来三天气象详细小时_{stamp}"
    )
    hourly_workbook_path: Path | None = None
    hourly_markdown_path: Path | None = None
    hourly_warning = None
    try:
        hourly_points, hourly_workbook_path, hourly_markdown_path = (
            generate_hourly_weather_material(
                publication_date,
                hourly_material_dir,
                show_browser=bool(args.show_browser),
            )
        )
    except ForecastError as error:
        # 小时资料异常不能阻断核心空气质量预测；前三天不满足校核条件时
        # 一律回退到Weather.com白天风况，并留下明确的失败记录。
        hourly_points = []
        hourly_warning = str(error)
        (run_dir / "逐小时气象表生成失败说明.txt").write_text(
            f"{hourly_warning}\n", encoding="utf-8"
        )
    hourly_wind_review = apply_hourly_wind_calibration(
        weather, publication_date, hourly_points
    )
    hourly_wind_review["hourly_material_directory"] = str(hourly_material_dir.resolve())
    hourly_wind_review["hourly_workbook"] = (
        str(hourly_workbook_path.resolve()) if hourly_workbook_path is not None else None
    )
    hourly_wind_review["hourly_table_warning"] = hourly_warning
    hourly_wind_review_path = run_dir / "未来三天逐小时风况校核.json"
    write_json(hourly_wind_review_path, hourly_wind_review)
    vision_meta["hourly_wind_calibration"] = hourly_wind_review
    # 先完成逐日固定模板校验，再写正式预测/天气台账。
    # 避免天气字段格式异常时，台账有记录却找不到对应的预报文件。
    forecast_text = "\n".join(format_forecast_sentence(row) for row in predictions)
    outlook_text = meteorological_outlook(
        weather, suppress_overview=previous_weather_is_similar(publication_date, weather)
    )
    write_json(run_dir / "weather_recognition.json", vision_meta)
    cost = estimate_daily_cost(vision_meta.get("usage", {}), vision_meta.get("model", ""))
    write_json(run_dir / "每日成本估算.json", cost)
    generated_at = now.isoformat(timespec="seconds")
    nominal_issue_time = issue_datetime.isoformat(timespec="seconds")
    issue_id = make_issue_id(EVENING_BASE, now)
    observation_cutoff = str(pollution_audit["hourly_actual_cutoff"])
    annotate_issue_predictions(
        predictions,
        issue_id=issue_id,
        issue_type=EVENING_BASE,
        issue_time=nominal_issue_time,
        source_issue_id=None,
        observation_cutoff_time=observation_cutoff,
        backfilled=backfilled,
        actual_run_time=generated_at,
        weather_snapshot_time=weather_snapshot_time,
    )
    revision, verification_rows, ledger_path = update_forecast_verification_ledger(
        reference=publication_date,
        generated_at=generated_at,
        predictions=predictions,
        pollution=pollution,
        issue_id=issue_id,
        issue_type=EVENING_BASE,
        issue_time=nominal_issue_time,
        observation_cutoff_time=observation_cutoff,
        backfilled=backfilled,
        actual_run_time=generated_at,
        weather_snapshot_time=weather_snapshot_time,
    )
    weather_ledger_path, weather_evidence_dir = archive_weather_forecast(
        reference=publication_date,
        generated_at=generated_at,
        revision=revision,
        weather=weather[:7],
        evidence_dir=run_dir,
    )
    summary_csv, summary_txt = write_readable_forecast_summary(
        run_dir,
        reference=publication_date,
        generated_at=generated_at,
        revision=revision,
        rows=verification_rows,
    )
    data_attachment_dir = archive_dir / USER_DATA_ATTACHMENT_DIR
    generation_evidence_dir = archive_dir / USER_GENERATION_EVIDENCE_DIR
    briefing_material_dir = archive_dir / USER_BRIEFING_MATERIAL_DIR
    data_attachment_dir.mkdir(parents=True, exist_ok=True)
    generation_evidence_dir.mkdir(parents=True, exist_ok=True)
    briefing_material_dir.mkdir(parents=True, exist_ok=True)
    for source in (summary_csv, summary_txt):
        shutil.copy2(source, data_attachment_dir / source.name)
    prompt_path = write_briefing_ai_prompt(generation_evidence_dir, predictions, weather)
    actual_prompt_path = run_dir / BRIEFING_PROMPT_ACTUAL_FILE
    shutil.copy2(prompt_path, actual_prompt_path)
    match_record_path = generation_evidence_dir / HISTORICAL_ADVICE_MATCH_FILE
    if match_record_path.is_file():
        shutil.copy2(match_record_path, run_dir / HISTORICAL_ADVICE_MATCH_FILE)
    publication_weather_images = copy_weather_publication_images(run_dir, archive_dir)
    shutil.copy2(hourly_wind_review_path, briefing_material_dir / hourly_wind_review_path.name)
    # 先生成到独立的本次运行目录。生成失败时不把旧文案误当成本次结果。
    preview_path = None
    try:
        preview_path, preview_audit = generate_briefing_preview_with_llm(
            prompt_path=prompt_path,
            three_day_image=archive_dir / WEATHER_THREE_DAY_DETAIL_FILE,
            seven_day_image=archive_dir / WEATHER_SEVEN_DAY_OVERVIEW_FILE,
            output_dir=run_dir,
            api_key_csv=Path(settings["api_key_csv"]),
            model=str(settings.get("advice_model") or settings["vision_model"]),
            weather_days=weather,
            predictions=predictions,
        )
    except (ForecastError, OSError, ValueError, requests.RequestException) as error:
        preview_audit = {"status": "manual_review_required", "error": str(error)}
        write_json(run_dir / BRIEFING_PREVIEW_AUDIT_FILE, preview_audit)
        print(f"简报预览需人工补齐：{error}")
    control_advice_warning = None
    try:
        if not settings.get("llm_advice_enabled", True) or getattr(args, "disable_llm_advice", False):
            raise ForecastError("已关闭自动管控建议，管控措施请人工填写。")
        if preview_path is None:
            raise ForecastError("本次简报预览未生成，未调用管控建议模型。")
        control_advice_path, _control_prompt_path, control_advice_audit = generate_historical_control_advice_with_llm(
            preview_path=preview_path,
            match_record_path=match_record_path,
            output_dir=run_dir,
            api_key_csv=Path(settings["api_key_csv"]),
            model=str(settings.get("advice_model") or settings["vision_model"]),
        )
    except (ForecastError, OSError, ValueError, KeyError, TypeError, IndexError, requests.RequestException) as exc:
        # 管控举措第二段属于人工审核材料。模型调用或文字验收失败时保留诊断，
        # 但不能否定此前已经完成的污染物预测和简报预览。
        control_advice_warning = str(exc)
        rejected_path = run_dir / "历史匹配管控建议拒绝记录.json"
        rejected_output = ""
        if rejected_path.is_file():
            rejected_output = str(read_json(rejected_path).get("rejected_output") or "").strip()
        control_advice_path = run_dir / CONTROL_ADVICE_REVIEW_FILE
        review_lines = [
            "自动生成的管控建议未通过程序验收，请人工确认后使用。",
            f"原因：{control_advice_warning}",
        ]
        if rejected_output:
            review_lines.extend(("", "大模型原始输出：", rejected_output))
        control_advice_path.write_text("\n".join(review_lines).rstrip() + "\n", encoding="utf-8")
        control_advice_audit = {
            "generated_at": datetime.now(SHANGHAI).isoformat(timespec="seconds"),
            "status": "manual_review_required",
            "error": control_advice_warning,
            "rejected_output_preserved": bool(rejected_output),
        }
        write_json(run_dir / HISTORICAL_CONTROL_ADVICE_AUDIT_FILE, control_advice_audit)
        print(f"管控建议需人工确认：{control_advice_warning}")
    # 简报预览和管控材料完成后同步生成Word草稿；草稿失败不能否定evening_base。
    briefing_draft_path = None
    briefing_draft_warning = None
    try:
        try:
            recap_source = _draft_recap_source(publication_date)
            recap_text = recap_source.read_text(encoding="utf-8")
            draft_state = "回顾TXT已填入，待人工审核"
        except ForecastError:
            recap_source = None
            recap_text = (
                "（草稿占位：发布日期对应的空气质量回顾TXT尚未生成；"
                "请先运行昨日简报回顾，再重新生成草稿。）"
            )
            draft_state = "回顾TXT待补入"
        draft_intro, draft_body = _draft_advice_material(
            publication_date,
            {"briefing_preview_llm": preview_audit, "historical_control_advice_llm": control_advice_audit},
            material_dir=run_dir,
        )
        briefing_draft_path = write_briefing_draft(
            publication_date,
            {"predictions": predictions, "seven_day_weather": serialize_weather_days(weather[:7]),
             "meteorological_outlook": outlook_text},
            run_dir,
            recap_text=recap_text,
            recap_source=recap_source,
            advice_intro=draft_intro,
            advice_body=draft_body,
            state=draft_state,
        )
    except Exception as exc:
        briefing_draft_warning = f"{type(exc).__name__}: {exc}"
        (archive_dir / "简报草稿生成失败说明.txt").write_text(
            "Word草稿未能同步生成。\n"
            f"原因：{briefing_draft_warning}\n",
            encoding="utf-8",
        )
        print(f"提示：简报Word草稿生成失败，不影响预测结果：{briefing_draft_warning}")
    # 最终文案仍在用户目录，诊断从本次运行复制；提前失败时提示词可能还未产生。
    if preview_path is not None:
        preview_path = Path(shutil.copy2(preview_path, archive_dir / preview_path.name))
    control_advice_path = Path(shutil.copy2(control_advice_path, archive_dir / control_advice_path.name))
    for filename in (
        BRIEFING_PREVIEW_AUDIT_FILE,
        HISTORICAL_CONTROL_ADVICE_PROMPT_FILE,
        HISTORICAL_CONTROL_ADVICE_AUDIT_FILE,
        "简报预览大模型拒绝记录.json",
        "历史匹配管控建议拒绝记录.json",
    ):
        evidence_path = run_dir / filename
        if evidence_path.is_file():
            shutil.copy2(evidence_path, generation_evidence_dir / filename)
    advice_reference = generation_evidence_dir / CONTROL_ADVICE_REFERENCE_FILE
    if advice_reference.is_file():
        shutil.copy2(advice_reference, run_dir / advice_reference.name)
    (run_dir / "forecast_text.txt").write_text(forecast_text + "\n", encoding="utf-8")
    briefing_sentence_path = briefing_material_dir / EVENING_BRIEFING_SENTENCE_FILE
    briefing_sentence_path.write_text(forecast_text + "\n", encoding="utf-8")
    pollution_result_path = write_evening_pollution_result(
        archive_dir, reference=publication_date, predictions=predictions, generated_at=generated_at
    )

    relative_run_dir = project_archive_path(run_dir)
    payload = {
        "mode": "formal_previous_day_17h_forecast",
        "issue_id": issue_id,
        "issue_type": EVENING_BASE,
        "issue_time": nominal_issue_time,
        "nominal_issue_time": nominal_issue_time,
        "actual_run_time": generated_at,
        "backfilled": backfilled,
        "weather_snapshot_time": weather_snapshot_time,
        "source_issue_id": None,
        "observation_cutoff_time": observation_cutoff,
        "publication_date": publication_date.isoformat(),
        "forecast_run_day": run_day.isoformat(),
        "generated_at": generated_at,
        "artifact_directory": relative_run_dir,
        "model_status": forecast_model_data["status"],
        "model_training_period": forecast_model_data["training_period"],
        "scope": forecast_model_data["scope"],
        "information_cutoff": pollution_audit["hourly_actual_cutoff"],
        "complete_daily_cutoff": pollution_audit["formal_daily_cutoff"],
        "same_day_proxy": same_day_proxy,
        "same_day_partial_observation": partial,
        "pollution_input_audit": pollution_audit,
        "predictions": predictions,
        "seven_day_weather": serialize_weather_days(weather[:7]),
        "meteorological_outlook": outlook_text,
        "issue": {"annual": calculate_issue_numbers(publication_date)[0], "total": calculate_issue_numbers(publication_date)[1]},
        "cost_estimate": cost,
        "daily_recent_bias": forecast_model_data["recent_bias"],
        "operational_bias_correction": operational_bias,
        "formal_revision": revision,
        "verification_rows": verification_rows,
        "verification_ledger": str(ledger_path.resolve()),
        "weather_forecast_ledger": str(weather_ledger_path.resolve()),
        "weather_revision_evidence": str(weather_evidence_dir.resolve()),
        "weather_evidence": {
            "screenshot": "Weather.com未来天气截图.png",
            "recognition": "weather_recognition.json",
            "narrative_source": "Weather.com",
            "numeric_model_source_first_three_days": "Open-Meteo逐小时预报",
            "open_meteo_raw": OPEN_METEO_RAW_FILE,
            "open_meteo_model_input_summary": OPEN_METEO_SUMMARY_FILE,
            "hourly_wind_review": str(hourly_wind_review_path.resolve()),
            "hourly_weather_workbook": (
                str(hourly_workbook_path.resolve())
                if hourly_workbook_path is not None else None
            ),
            "hourly_weather_material_directory": str(hourly_material_dir.resolve()),
        },
        "forecast_summary_csv": str((data_attachment_dir / summary_csv.name).resolve()),
        "forecast_summary_txt": str(pollution_result_path.resolve()),
        "briefing_sentence_reference": str(briefing_sentence_path.resolve()),
        "publication_material_directory": str(archive_dir.resolve()),
        "briefing_ai_prompt": str(prompt_path.resolve()),
        "briefing_preview": str(preview_path.resolve()) if preview_path is not None else None,
        "briefing_draft": str(briefing_draft_path.resolve())
        if briefing_draft_path is not None else None,
        "briefing_draft_warning": briefing_draft_warning,
        "briefing_preview_llm": preview_audit,
        "historical_control_advice": str(control_advice_path.resolve()),
        "historical_control_advice_llm": control_advice_audit,
        "historical_control_advice_warning": control_advice_warning,
        "publication_weather_images": [str(path.resolve()) for path in publication_weather_images],
        "word_generated": False,
        "word_draft_generated": briefing_draft_path is not None,
        "warning": "当天小时值为17时临时代理，不是正式日均；预测区间仍需业务人员审核。",
    }
    write_json(run_dir / EVENING_RESULT_FILE, payload)
    issue_path = save_immutable_issue(output_dir, payload)
    print("前一日17时正式预测完成：")
    print(forecast_text)
    print(f"\n污染物信息截止：{payload['information_cutoff']}")
    print(f"完整日均截止：{payload['complete_daily_cutoff']}")
    print(f"预测数据：{pollution_result_path}")
    print(f"简报逐日预报参考：{briefing_sentence_path}")
    if hourly_workbook_path is not None:
        print(f"未来三天气象详细小时表：{hourly_workbook_path}")
    elif hourly_warning:
        print(f"提示：未来三天气象详细小时表未生成：{hourly_warning}")
    print(f"预测归档：{run_dir}")
    print(f"永久预测版本：{issue_path}")
    print(f"前一日17时预测材料：{archive_dir}")
    if briefing_draft_path is not None:
        print(f"简报Word草稿：{briefing_draft_path}")
    if control_advice_warning:
        print(f"提示：核心预测已完成，管控建议需人工确认：{control_advice_path}")
    print("正式Word未生成，须由人工编辑。")
    return pollution_result_path


# ── [F12] 日间发布 ──
# 先核对是否已有同一期预测，再决定生成新结果还是恢复缺少的发布材料。
# ── 还原归档区间，统一 JSON 数组和内存元组的比较口径 ──
def forecast_comparison_interval(value: object) -> tuple[float, float] | None:
    """提取期次比较所用的区间边界。"""
    if not isinstance(value, (list, tuple)) or len(value) != 2:
        return None
    low, high = map(parse_finite_number, value)
    return (low, high) if low is not None and high is not None and low <= high else None


def compare_release_to_base(base_rows: list[dict], release_rows: list[dict]) -> dict:
    """按目标日对齐晚间与日间预测，区分数值变动与需修订的业务变化。"""
    base_by_date = {str(row.get("date") or "").strip(): row for row in base_rows}
    release_dates = [str(row.get("date") or "").strip() for row in release_rows]
    ambiguous = (
        "" in base_by_date or "" in release_dates
        or len(base_by_date) != len(base_rows) or len(set(release_dates)) != len(release_dates)
    )
    invalid_numbers = False
    changes = []
    material_text_change = False
    number_only_change = False
    material_change_reasons: set[str] = set()
    # 含重复目标日的期次无法确定唯一比较对象。
    # 用目标日期匹配晚间底稿，不能把列表中位置相同的记录直接视为同一天。
    for target, release in zip(release_dates, release_rows) if not ambiguous else ():
        base = base_by_date.get(target)
        if not base:
            continue
        weather_changed = not similar_forecast_weather(base, release)
        category_changed = str(base.get("category")) != str(release.get("category"))
        primary_changed = display_primary_pollutant(str(base.get("primary_pollutant"))) != display_primary_pollutant(
            str(release.get("primary_pollutant"))
        )
        numeric_changed = False
        for key in ("pm25", "o3", "aqi"):
            base_center = parse_finite_number(base.get(key))
            release_center = parse_finite_number(release.get(key))
            base_interval = forecast_comparison_interval(base.get(f"{key}_range"))
            release_interval = forecast_comparison_interval(release.get(f"{key}_range"))
            if None in (base_center, release_center, base_interval, release_interval):
                invalid_numbers = True
                continue
            numeric_changed |= base_center != release_center or base_interval != release_interval
        # 次日上午运行只作校验，不重新生成或覆盖昨晚简报。天气快照变化仅留证；
        # 只有空气质量等级或首要污染物变化，才需要提示人工复核业务结论。
        material_text_change = material_text_change or category_changed or primary_changed
        number_only_change = number_only_change or numeric_changed
        if category_changed:
            material_change_reasons.add("空气质量等级")
        if primary_changed:
            material_change_reasons.add("首要污染物")
        changes.append({
            "target_date": release["date"],
            "pm25": {"base": base.get("pm25_range"), "release": release.get("pm25_range")},
            "o3": {"base": base.get("o3_range"), "release": release.get("o3_range")},
            "aqi": {"base": base.get("aqi_range"), "release": release.get("aqi_range")},
            "category": {"base": base.get("category"), "release": release.get("category")},
            "primary_pollutant": {
                "base": display_primary_pollutant(str(base.get("primary_pollutant"))),
                "release": display_primary_pollutant(str(release.get("primary_pollutant"))),
            },
            "weather_changed": weather_changed,
            "category_changed": category_changed,
            "primary_pollutant_changed": primary_changed,
            "numeric_changed": numeric_changed,
        })
    ordered_reasons = [
        label for label in ("空气质量等级", "首要污染物")
        if label in material_change_reasons
    ]
    if not changes or invalid_numbers:
        revision_level = "unavailable"
        reason = "目标日缺失或重复" if ambiguous else "预测数值或区间无效" if invalid_numbers else "没有共同目标日"
        recommendation = f"校验结论：{reason}，无法完成期次比较，需人工核对。"
    elif material_text_change:
        revision_level = "manual_review"
        recommendation = (
            "校验结论：空气质量业务结论发生变化，需要人工复核。"
            f"变化项目：{'、'.join(ordered_reasons)}；本次校验不自动覆盖昨晚预测或简报预览。"
        )
    elif number_only_change:
        revision_level = "numbers_only"
        recommendation = (
            "校验结论：空气质量等级和首要污染物与昨晚一致，昨晚简报结论可继续沿用。"
            "PM2.5、O3和AQI区间变化仅作次日上午校验记录，不覆盖昨晚预测数值和简报预览。"
        )
    else:
        revision_level = "none"
        recommendation = "校验结论：与昨晚17时预测一致，无需处理。"
    if changes and set(base_by_date) != set(release_dates):
        recommendation += f"本次只校验双方共有的{len(changes)}个目标日。"
    return {
        "changes": changes,
        "weather_changed": any(item["weather_changed"] for item in changes),
        "revision_level": revision_level,
        "material_change_reasons": ordered_reasons,
        "recommendation": recommendation,
    }


def verification_text_for_target(rows: list[dict[str, object]], target: date) -> str:
    """提取指定日期的实测核验文字。"""
    target_rows = [row for row in rows if row.get("目标日") == target.isoformat()]
    if not target_rows or not any(row.get("PM2.5实测") != "" for row in target_rows):
        return f"{target.isoformat()}完整实况尚未形成，本次未生成虚假核验。"
    lines = [f"核验目标日：{target.isoformat()}"]
    for issue_type, label in ((EVENING_BASE, "前一日17时预测"), (DAILY_RELEASE, "次日上午校验")):
        row = next((item for item in target_rows if item.get("预测类型") == issue_type), None)
        if not row:
            lines.append(f"{label}：无可用历史记录。")
            continue
        lines.append(
            f"{label}：PM2.5误差{row.get('PM2.5误差(预测-实测)')}，区间命中{row.get('PM2.5区间命中') or '待核验'}；"
            f"O3误差{row.get('O3误差(预测-实测)')}，区间命中{row.get('O3区间命中') or '待核验'}；"
            f"AQI区间命中{row.get('AQI区间命中') or '待核验'}；"
            f"等级命中{row.get('空气质量等级命中') or '待核验'}；"
            f"首要污染物命中{row.get('首要污染物命中') or '待核验'}。"
        )
        if issue_type == DAILY_RELEASE:
            lines.append(
                f"相对昨晚：PM2.5改善={row.get('PM2.5相对基准改善') or '无法比较'}；"
                f"O3改善={row.get('O3相对基准改善') or '无法比较'}。"
            )
    return "\n".join(lines)


def _human_number(value: object) -> str:
    """格式化有效数值，保留缺失状态。"""
    parsed = parse_finite_number(value)
    if parsed is None:
        return "—"
    if abs(parsed - round(parsed)) < 1e-9:
        return str(int(round(parsed)))
    return f"{parsed:.1f}".rstrip("0").rstrip(".")


def _human_range(value: object) -> str:
    """按统一精度展示区间两端。"""
    if not isinstance(value, (list, tuple)) or len(value) < 2:
        return "—"
    return f"{_human_number(value[0])}—{_human_number(value[1])}"


def release_comparison_lines(comparison: dict) -> list[str]:
    """按目标日组织复核差异说明。"""
    lines: list[str] = []
    for change in comparison.get("changes") or []:
        lines.extend([
            str(change["target_date"]),
            f"  PM2.5：{_human_range(change['pm25']['base'])} → "
            f"{_human_range(change['pm25']['release'])} μg/m³",
            f"  O3：{_human_range(change['o3']['base'])} → "
            f"{_human_range(change['o3']['release'])} μg/m³",
            f"  AQI：{_human_range(change['aqi']['base'])} → "
            f"{_human_range(change['aqi']['release'])}",
            f"  空气质量等级：{change['category']['base']} → {change['category']['release']}",
            "  首要污染物："
            f"{change['primary_pollutant']['base']} → {change['primary_pollutant']['release']}",
            f"  天气：{'有明显变化' if change.get('weather_changed') else '无明显变化'}",
        ])
    return lines or ["未找到可逐日比较的昨晚基准记录。"]


def release_revision_recommendation(comparison: dict) -> str:
    """根据对照结论生成预报修订建议。"""
    recommendation = str(comparison.get("recommendation") or "")
    if recommendation.startswith(("校核结论：", "校验结论：")):
        return recommendation.replace("校核结论：", "校验结论：", 1)
    if comparison.get("revision_level") == "unavailable" or not comparison.get("changes"):
        return "校验结论：没有可比较的目标日，需人工核对。"
    changes = comparison.get("changes") or []
    reasons = [
        label for key, label in (
            ("category_changed", "空气质量等级"),
            ("primary_pollutant_changed", "首要污染物"),
        )
        if any(bool(change.get(key)) for change in changes)
    ]
    if reasons:
        return (
            "校验结论：空气质量业务结论发生变化，需要人工复核。"
            f"变化项目：{'、'.join(reasons)}；本次校验不自动覆盖昨晚预测或简报预览。"
        )
    if any(bool(change.get("numeric_changed")) for change in changes):
        return (
            "校验结论：空气质量等级和首要污染物与昨晚一致，昨晚简报结论可继续沿用。"
            "PM2.5、O3和AQI区间变化仅作次日上午校验记录，不覆盖昨晚预测数值和简报预览。"
        )
    return "校验结论：与昨晚17时预测一致，无需处理。"


# ── 简报提示词、建议材料、图片和发布报告 ──
def write_briefing_ai_prompt(
    output_dir: Path, predictions: list[dict], weather_days: list[WeatherDay]
) -> Path:
    """根据本次预测和历史情景写出简报提示词。"""
    lines = [
        "【本次未来3天空气质量预测数据】",
        "污染物数值由预测程序生成；天气现象和最高气温从随附Weather.com截图读取。",
        "未来三天白天风况已按Weather.com逐小时风速与AccuWeather逐小时风向完成校核；",
        "下列‘已审定风况和扩散条件’是简报和管控建议的唯一风况依据，不得重新判断。",
    ]
    weather_by_day = {item.day: item for item in weather_days}
    for row in predictions[:3]:
        day = date.fromisoformat(str(row["date"]))
        primary = (
            "无首要污染物" if str(row.get("primary_pollutant")) == "无"
            else display_primary_pollutant(str(row.get("primary_pollutant") or ""))
        )
        lines.extend([
            "", f"{day.month}月{day.day}日：",
            f"- PM₂.₅预测浓度：{_human_range(row.get('pm25_range'))} μg/m³",
            f"- O₃预测浓度：{_human_range(row.get('o3_range'))} μg/m³",
            f"- AQI预测范围：{_human_range(row.get('aqi_range'))}",
            f"- 空气质量级别：{row.get('category')}",
            f"- 首要污染物：{primary}",
        ])
        weather_item = weather_by_day.get(day)
        if weather_item is not None:
            variable = variable_light_wind({
                "wind_direction": weather_item.wind_direction,
                "wind_kmh": weather_item.wind_kmh,
            })
            wind_text = (
                "微风且风向多变"
                if variable else
                f"{wind_direction_text(weather_item.wind_direction, allow_variable=False)}，"
                f"风力{wind_force_text(weather_item.wind_kmh)}"
            )
            diffusion = diffusion_text({
                "wind_direction": weather_item.wind_direction,
                "wind_kmh": weather_item.wind_kmh,
            }).removeprefix("大气扩散条件")
            review_status = str(
                weather_item.wind_calibration.get("status") or "Weather.com白天风况"
            )
            lines.extend([
                f"- 已审定白天风况：{wind_text}",
                f"- 已审定大气扩散条件：{diffusion}",
                f"- 风况校核状态：{review_status}",
            ])
    prediction_block = "\n".join(lines)
    publication = date.fromisoformat(str(predictions[0]["date"]))
    matched_tags, historical_matches = match_historical_advice(
        publication, predictions, weather_days
    )
    library_meta: dict[str, object] = {}
    if DEFAULT_ADVICE_LIBRARY.is_file():
        library_payload = read_json(DEFAULT_ADVICE_LIBRARY)
        library_meta = {
            "library_file": str(DEFAULT_ADVICE_LIBRARY.resolve()),
            "record_count": library_payload.get("record_count"),
            "first_publication": library_payload.get("first_publication"),
            "last_publication": library_payload.get("last_publication"),
        }
    write_json(output_dir / HISTORICAL_ADVICE_MATCH_FILE, {
        "publication_date": publication.isoformat(),
        "generated_at": datetime.now(SHANGHAI).isoformat(timespec="seconds"),
        "policy": "仅检索本次发布日期之前的历史简报；按情景标签、天气、扩散条件、温度、风况和季节综合评分。",
        "current_scenario_tags": sorted(matched_tags),
        "library": library_meta,
        "selected_count": len(historical_matches),
        "matches": historical_matches,
    })
    reference_lines = [
        "管控建议人工参考",
        "",
        f"发布日期：{publication.isoformat()}",
        f"本次情景标签：{'、'.join(sorted(matched_tags)) or '无'}",
        "",
        "说明：以下历史案例只供人工选择措施和参考行文。不得直接照抄历史日期、污染过程、监测数值；",
        "不得把本次没有依据的区域传输、沙尘、高温臭氧、烟花爆竹等情景写入当前简报。",
    ]
    for index, item in enumerate(historical_matches[:3], 1):
        reference_lines.extend([
            "",
            f"【参考{index}】{item['publication_date']}，相似度{item['score']}",
            f"来源：{item.get('source_file') or ''}",
            f"措施标签：{'、'.join(item.get('actions') or [])}",
            str(item.get("advice_excerpt") or "").strip(),
        ])
    if not historical_matches:
        reference_lines.append("未找到合适的历史案例，请结合当天实际情况人工编写措施。")
    (output_dir / CONTROL_ADVICE_REFERENCE_FILE).write_text(
        "\n".join(reference_lines).rstrip() + "\n", encoding="utf-8"
    )
    prompt = f"""我需要编制《景德镇市环境空气质量简报》。

{prediction_block}

【我还会提供的资料】
我会在发送本提示词时一并提供：
①程序生成的未来3天预测结果汇总；
②未来3天天气详细截图；
③未来7天天气概览截图。

请直接编写四块基本内容：空气质量预报、未来三天空气质量预测表、气象形势预报、大气管控建议第一段。

【资料用途】
1. 程序预测结果汇总中，只采用PM₂.₅、O₃、AQI的预测范围、空气质量级别和首要污染物。即使汇总中同时出现天气、温度、风向、风速、降水概率和湿度，也不要用这些字段编写简报气象文字。
2. 未来3天逐日天气、最高气温、风况和风力，只从未来3天天气详细截图读取。
3. 未来7天气象形势，只根据未来7天天气概览截图概括。
4. 不得沿用旧稿中的任何日期、天气或预测数值。
5. 历史管控案例不属于本提示词输入；具体管控举措由人工结合另行提供的《管控建议人工参考.txt》选择和修改，本次不得代写具体举措第二段。

【一、空气质量预报】
连续写3个自然段，每天严格采用：
“8月×日，××天气，最高气温××℃，××风况，风力×级/×—×级，大气扩散条件××，预计空气质量为×，无首要污染物/首要污染物为××。”
如果详细页写有“微风且风向多变”，则改用：
“8月×日，××天气，最高气温××℃，微风且风向多变，大气扩散条件较差，预计空气质量为×，无首要污染物/首要污染物为××。”

规则：
- 天气及“上午、下午、夜间、局部、晚些时候”等限定词必须忠实读取详细截图，不得擅自简化；
- 最高气温读取当日白天最高气温；
- 逐日预报只按白天卡片填写风况。未来三天的“微风且风向多变”必须以程序给出的已审定风况为准：白天风向跨度超过90°且至少65%有效小时风速低于2级（<6 km/h）才成立；任一条件不成立或数据不足即恢复Weather.com白天固定风况。夜间卡片不得覆盖白天卡片；
- 只有已审定为“微风且风向多变”时才固定写“大气扩散条件较差”，不得写具体风向、风速或风力等级；
- 常规风况按Weather.com白天持续风速换算风力。换算标准：小于1 km/h为0级，1—5 km/h为1级，6—11 km/h为2级，12—19 km/h为3级，20—28 km/h为4级，29—38 km/h为5级；
- 不得使用未来7天概览外层卡片的单一风向、风速确定前三天风况；
- 大气扩散条件只写“较好、一般、较差”。低于2级固定写“较差”，2级和2—3级写“一般”，3—4级及以上写“较好”；风速为范围时按上限覆盖到的等级判断，例如10—15 km/h必须写2—3级和“一般”。不得因为降雨就直接写“较好”；若仅夜间出现静稳特征，不得套用白天“微风且风向多变”结论。
- 日预报中不要写降雨清除作用等解释；
- 空气质量等级和首要污染物严格采用预测结果汇总。AQI≤50时写“预计空气质量为优，无首要污染物”。

【二、未来三天空气质量预测表】
输出6列：时间、空气质量级别、AQI值、首要污染物、O₃浓度、PM₂.₅浓度。
逐日抄录预测结果汇总中的范围，不得采用中心值替代范围，不得把污染物浓度范围当成AQI范围。AQI≤50时填写“优”和“无”。只有跨空气质量等级写普通减号，如“优-良”；AQI、O₃、PM₂.₅数字范围必须使用范围号“—”，如“27—46”，不得写成“27-46”。

【三、气象形势预报】
只根据未来7天天气概览截图写1—2句话，采用Word原有风格：
“预计，×—×日……；×—×日……。”
概括降水集中时段、降水减弱或再次出现、晴雨转换和最高气温变化。必要时可写“具有一定雨洗作用”。如果后期仍有局地雷雨，必须保留，不得写成降水完全结束。不要逐日罗列。
- 截图未明确出现“雷暴大风、短时强降水、暴雨、强对流”等词时，禁止自行添加这些天气现象。

【四、大气管控建议第一段】
只写第1天气象和风险判断，严格采用：
“8月×日，××天气，××风况，风力×级/×—×级，大气扩散条件××，预计区域空气质量为×，无首要污染物/首要污染物为××。”
如果第1天详细页写有“微风且风向多变”，则改用：
“8月×日，××天气，微风且风向多变，大气扩散条件较差，预计区域空气质量为×，无首要污染物/首要污染物为××。”
必须与空气质量预报第1天完全一致，不得重新采用七天概览外层卡片修改风况，也不得重新判断扩散等级；逐日预报写“一般”时本段必须写“一般”，逐日预报写“较差”时本段必须写“较差”。不要写降雨清除作用等原因。
- 如果详细页显示夜间微风、风向多变或其他静稳特征，即使预计空气质量为优，也应在空气质量结论后补充一句：“夜间静稳条件有所增强，需关注污染物短时累积。”
- 该风险提示只用于大气管控建议，不加入上方未来3天逐日空气质量预报，也不得擅自改变预测等级和首要污染物。
- 注意标点衔接，不得出现连续两个逗号、空缺风况字段或重复句号。

【输出要求】
先在内部检查日期、天气、最高气温、风况、风力、AQI、等级、首要污染物及四部分之间是否一致；特别检查出现“微风且风向多变”的日期是否保留该文字、删除具体风向风速和风力等级，并固定使用“扩散条件较差”；不要输出检查过程。
最终只输出上述四块基本内容；第四块只输出第一段风险判断，严禁代写“请各县（市、区）……”开头的具体管控措施。不要解释资料来源，不要提及程序或内部气象模型，不要增加第五部分。
"""
    # 固定规则以项目级模板为唯一可编辑来源；归档中的文件只是本次填充后的实际输入留证。
    if BRIEFING_PROMPT_TEMPLATE.is_file():
        template = BRIEFING_PROMPT_TEMPLATE.read_text(encoding="utf-8")
        if "{{未来三天预测数据}}" not in template:
            raise ForecastError(
                f"基础简报提示词模板缺少占位符 {{{{未来三天预测数据}}}}：{BRIEFING_PROMPT_TEMPLATE}"
            )
        prompt = template.replace("{{未来三天预测数据}}", prediction_block)
    target = output_dir / "简报AI固定提示词.txt"
    target.parent.mkdir(parents=True, exist_ok=True)
    version_dir = output_dir / BRIEFING_PROMPT_VERSION_DIR
    version_dir.mkdir(parents=True, exist_ok=True)
    # 先保护可能已存在的当前版，再保存新版本；版本文件以内容哈希命名，禁止覆盖。
    if target.is_file():
        previous = target.read_text(encoding="utf-8")
        previous_hash = hashlib.sha256(previous.encode("utf-8")).hexdigest()
        previous_path = version_dir / f"提示词_{previous_hash[:16]}.txt"
        if not previous_path.exists():
            previous_path.write_text(previous, encoding="utf-8")
    prompt_hash = hashlib.sha256(prompt.encode("utf-8")).hexdigest()
    version_path = version_dir / f"提示词_{prompt_hash[:16]}.txt"
    if not version_path.exists():
        version_path.write_text(prompt, encoding="utf-8")
    target.write_text(prompt, encoding="utf-8")
    return target


# ── 校验模型预览，每次失败都把具体问题交给下一轮纠错 ──
def generate_briefing_preview_with_llm(
    *, prompt_path: Path, three_day_image: Path, seven_day_image: Path,
    output_dir: Path, api_key_csv: Path, model: str,
    weather_days: list[WeatherDay], predictions: list[dict],
) -> tuple[Path, dict]:
    """用完整提示词和两张天气图生成可直接粘贴的简报预览TXT。"""
    for path in (prompt_path, three_day_image, seven_day_image):
        if not path.is_file():
            raise ForecastError(f"生成简报预览缺少输入文件：{path}")
    api_key, base_url = load_bailian_csv(api_key_csv)
    prompt = prompt_path.read_text(encoding="utf-8").strip()
    prompt_sha256 = hashlib.sha256(prompt.encode("utf-8")).hexdigest()
    payload = {
        "model": model,
        "messages": [{
            "role": "user",
            "content": [
                {"type": "text", "text": prompt},
                {"type": "text", "text": (
                    "为保证程序固定排版，不要直接输出成稿或Markdown。只输出一个JSON对象，不要代码围栏："
                    '{"forecast":[{"date":"8月13日","weather":"下午有雷雨",'
                    '"high_temp_c":31,"diffusion":"较差"}],'
                    '"outlook":"预计，……。","advice_intro":"……。",'
                    '"consistency":"经检查，……。"}'
                    "。forecast必须恰好3项；weather忠实读取三天详细图，不添加‘天气’二字；"
                    "天气词须忠实截图：截图为雷雨就输出雷雨，不得改成雷暴或雷阵雨；"
                    "固定规范：中雨统一输出为雨，少云统一输出为局部多云；"
                    "不要输出表格，污染物表格由程序排版。"
                )},
                {"type": "text", "text": "图片1：未来3天天气详细截图。"},
                {"type": "image_url", "image_url": {"url": build_image_data_url(three_day_image)}},
                {"type": "text", "text": "图片2：未来7天天气概览截图。"},
                {"type": "image_url", "image_url": {"url": build_image_data_url(seven_day_image)}},
            ],
        }],
        "temperature": 0.15,
        "max_tokens": 3000,
        "enable_thinking": False,
        "stream": False,
    }
    original_content = payload["messages"][0]["content"]
    errors_for_retry = ""
    # 图片和原提示词只读一次，重试仅增加上一轮的纠错信息。
    for attempt in range(1, 4):
        attempt_payload = payload
        if errors_for_retry:
            correction = "上一次输出未通过程序验收，请完整重写四个模块。必须修正：" + errors_for_retry
            content = [*original_content[:2], {"type": "text", "text": correction}, *original_content[2:]]
            attempt_payload = {**payload, "messages": [{"role": "user", "content": content}]}
        response = _call_bailian_chat(api_key, base_url, attempt_payload, timeout=180, label="简报预览大模型")
        errors: list[str] = []
        body = {}
        raw_content = ""
        try:
            response_payload = response.json()
            if isinstance(response_payload, dict):
                body = response_payload
            raw_content = _bailian_content(body)
            structured = parse_json_response(raw_content)
        except (ValueError, KeyError, IndexError, TypeError) as error:
            structured = {}
            errors.append(f"没有返回有效JSON：{str(error).replace(api_key, '<redacted>')}")
        forecast_items = structured.get("forecast", []) if isinstance(structured, dict) else []
        if not isinstance(forecast_items, list) or len(forecast_items) != 3:
            errors.append("forecast必须恰好包含3天")
            forecast_items = []
        # 逐项校验排版直接使用的数据，避免验收通过后才因格式错误崩溃。
        for day_number, item in enumerate(forecast_items, start=1):
            if not isinstance(item, dict):
                errors.append(f"forecast第{day_number}天必须是对象")
                continue
            high_temp = item.get("high_temp_c")
            high_temp_c = parse_finite_number(high_temp)
            if isinstance(high_temp, bool) or high_temp_c is None:
                errors.append(f"forecast第{day_number}天的high_temp_c必须是有限数字")
            else:
                item["high_temp_c"] = high_temp_c
            weather_label = item.get("weather")
            if not isinstance(weather_label, str) or not weather_label.strip().removesuffix("天气"):
                errors.append(f"forecast第{day_number}天必须提供天气现象")
                continue
            weather_text = weather_label.strip().removesuffix("天气")
            # 由程序统一两处固定用语，避免模型偶尔忽略模板。
            weather_text = weather_text.replace("雷暴天气", "雷雨").replace("雷暴", "雷雨")
            weather_text = weather_text.replace("中雨", "雨").replace("少云", "局部多云")
            item["weather"] = weather_text
        advice_intro = str(structured.get("advice_intro") or "") if isinstance(structured, dict) else ""
        advice_intro = advice_intro.replace("雷暴天气", "雷雨").replace("雷暴", "雷雨")
        advice_intro = advice_intro.replace("中雨", "雨").replace("少云", "局部多云")
        expected_advice_diffusion = diffusion_text({
            "wind_direction": weather_days[0].wind_direction,
            "wind_kmh": weather_days[0].wind_kmh,
        }).removeprefix("大气扩散条件")
        advice_diffusion_before = diffusion_class(advice_intro)
        advice_intro, advice_diffusion_corrected = normalize_advice_diffusion(
            advice_intro, expected_advice_diffusion
        )
        if advice_diffusion_before is None:
            errors.append("管控建议第一段必须明确写出与逐日预报第一天相同的扩散条件")
        outlook = structured.get("outlook") if isinstance(structured, dict) else None
        if not isinstance(outlook, str) or not outlook.strip():
            outlook = ""
            errors.append("缺少气象形势预报")
        consistency = structured.get("consistency") if isinstance(structured, dict) else None
        if not isinstance(consistency, str) or not consistency.strip():
            errors.append("缺少一致性检查结果")
        recognized_weather = " ".join(str(item.condition or "") for item in weather_days[:7])
        unsupported = [
            word for word in ("雷暴大风", "短时强降水", "暴雨", "强对流")
            if word in outlook and word not in recognized_weather
        ]
        if unsupported:
            errors.append(f"删除天气识别结果未提供的表述：{'、'.join(unsupported)}")
        unsupported_advice = [
            word for word in ("短时强降水", "暴雨", "强对流")
            if word in advice_intro and word not in recognized_weather
        ]
        if unsupported_advice:
            errors.append(f"管控建议删除本次资料未提供的表述：{'、'.join(unsupported_advice)}")
        if "湿清除" in advice_intro and "短时强降水" not in recognized_weather:
            errors.append("本次资料未明确短时强降水，管控建议不得自行添加湿清除作用")
        first_variable = variable_light_wind({
            "wind_direction": weather_days[0].wind_direction,
            "wind_kmh": weather_days[0].wind_kmh,
        })
        if first_variable:
            if "扩散条件较差" not in advice_intro:
                errors.append("第1天为微风且风向多变，管控建议必须保留‘大气扩散条件较差’判断")
        if not errors:
            break
        rejection = {
            "generated_at": datetime.now(SHANGHAI).isoformat(timespec="seconds"),
            "model": model, "attempt": attempt, "errors": errors,
            "rejected_output_excerpt": raw_content.replace(api_key, "<redacted>")[:2000]
            if isinstance(raw_content, str) else "",
            "usage": body.get("usage") or {},
        }
        write_json(output_dir / "简报预览大模型拒绝记录.json", rejection)
        errors_for_retry = "；".join(errors)
    else:
        raise ForecastError(f"简报预览大模型连续3次未通过验收：{errors_for_retry}")
    forecast_lines = []
    for index, (item, prediction) in enumerate(zip(forecast_items, predictions[:3])):
        variable = variable_light_wind({
            "wind_direction": weather_days[index].wind_direction,
            "wind_kmh": weather_days[index].wind_kmh,
        })
        weather_item = weather_days[index]
        # 风况和扩散等级由结构化逐日数据固定生成，避免模型漏写普通
        # 风向/风力，或在同一风速条件下给出互相矛盾的扩散判断。
        diffusion = diffusion_text({
            "wind_direction": weather_item.wind_direction,
            "wind_kmh": weather_item.wind_kmh,
        }).removeprefix("大气扩散条件")
        if variable and diffusion != "较差":
            raise ForecastError(f"第{index + 1}天微风且风向多变，扩散条件必须为较差。")
        day = date.fromisoformat(str(prediction["date"]))
        primary = "无首要污染物" if prediction["primary_pollutant"] == "无" else f"首要污染物为{display_primary_pollutant(prediction['primary_pollutant'])}"
        wind_text = (
            "微风且风向多变，"
            if variable else
            f"{wind_direction_text(weather_item.wind_direction, allow_variable=variable)}，"
            f"风力{wind_force_text(weather_item.wind_kmh)}，"
        )
        forecast_lines.append(
            f"{day.month}月{day.day}日，{str(item.get('weather') or '').removesuffix('天气')}，"
            f"最高气温{round(item['high_temp_c'])}℃，{wind_text}大气扩散条件{diffusion}，"
            f"预计空气质量为{display_air_quality_category(prediction['category'])}，{primary}。"
        )
    table_lines = ["时间\t空气质量级别\tAQI值\t首要污染物\tO₃浓度\tPM₂.₅浓度"]
    for prediction in predictions[:3]:
        day = date.fromisoformat(str(prediction["date"]))
        primary = "无" if prediction["primary_pollutant"] == "无" else display_primary_pollutant(prediction["primary_pollutant"])
        table_lines.append(
            f"{day.month}月{day.day}日\t{display_air_quality_category(prediction['category'])}\t{_human_range(prediction['aqi_range'])}\t{primary}\t"
            f"{_human_range(prediction['o3_range'])}\t{_human_range(prediction['pm25_range'])}"
        )
    content = (
        "一、空气质量预报\n" + "\n".join(forecast_lines)
        + "\n\n二、未来三天空气质量预测表\n" + "\n".join(table_lines)
        + "\n\n三、气象形势预报\n" + outlook.strip()
        + "\n\n四、大气管控建议第一段\n" + advice_intro.strip()
        + "\n\n五、一致性检查结果\n" + consistency.strip()
    )
    target = output_dir / BRIEFING_PREVIEW_FILE
    target.write_text(content.rstrip() + "\n", encoding="utf-8")
    audit = {
        "generated_at": datetime.now(SHANGHAI).isoformat(timespec="seconds"),
        "generation_mode": "multimodal_llm",
        "model": model,
        "accepted_attempt": attempt,
        "inputs": [prompt_path.name, three_day_image.name, seven_day_image.name],
        "prompt_sha256": prompt_sha256,
        "output": target.name,
        "usage": body.get("usage") or {},
        "character_count": len(content),
        "validation": {"structured_json": True, "fixed_layout": True},
        "advice_diffusion": {
            "expected": expected_advice_diffusion,
            "program_corrected": advice_diffusion_corrected,
        },
    }
    write_json(output_dir / BRIEFING_PREVIEW_AUDIT_FILE, audit)
    return target, audit


def generate_historical_control_advice_with_llm(
    *, preview_path: Path, match_record_path: Path, output_dir: Path,
    api_key_csv: Path, model: str,
) -> tuple[Path, Path, dict]:
    """用基本预览和历史匹配记录，单独生成供人工审核的具体管控部分。"""
    for path in (preview_path, match_record_path):
        if not path.is_file():
            raise ForecastError(f"生成历史匹配管控建议缺少输入文件：{path}")
    preview = preview_path.read_text(encoding="utf-8").strip()
    match_payload = read_json(match_record_path)
    matches = list(match_payload.get("matches") or [])[:3]
    publication = date.fromisoformat(str(match_payload.get("publication_date")))
    previous_archive = (
        DAILY_ARCHIVE_ROOT / (publication - timedelta(days=1)).isoformat()
        / EVENING_ARCHIVE_DIR
    )
    previous_adopted_path = previous_archive / ADOPTED_CONTROL_ADVICE_FILE
    previous_generated_path = previous_archive / HISTORICAL_CONTROL_ADVICE_FILE
    previous_advice_path = (
        previous_adopted_path if previous_adopted_path.is_file() else previous_generated_path
    )
    previous_advice = (
        previous_advice_path.read_text(encoding="utf-8").strip()
        if previous_advice_path.is_file() else "未找到前一日已归档管控建议。"
    )
    previous_match_candidates = (
        previous_archive / "生成留证" / "历史管控建议匹配记录.json",
        previous_archive / "历史管控建议匹配记录.json",
    )
    previous_match_path = next((path for path in previous_match_candidates if path.is_file()), None)
    current_tags = set(match_payload.get("current_scenario_tags") or [])
    previous_tags: set[str] = set()
    if previous_match_path is not None:
        previous_tags = set(read_json(previous_match_path).get("current_scenario_tags") or [])
    scenario_similarity = (
        len(current_tags & previous_tags) / len(current_tags | previous_tags)
        if current_tags and previous_tags else None
    )
    previous_available = not previous_advice.startswith("未找到前一日")
    continuity_expected = bool(
        previous_available and scenario_similarity is not None and scenario_similarity >= 0.5
    )
    prompt = """你是景德镇市环境空气质量简报管控建议辅助编辑。

你将收到本次《简报预览内容》和程序检索出的历史相似案例。请只生成“大气管控建议”的具体举措第二段，不要重复第一段天气和空气质量判断。

要求：
1. 以“请各县（市、区）”开头，只写一个自然段，70—160个汉字。
2. 历史案例只用于参考措施方向和行文风格，严禁照抄历史日期、监测数值、污染过程或企业事件。
3. 只写本次预览内容有依据的风险。不得从历史案例带入本次没有依据的沙尘、区域传输、烟花爆竹、高温臭氧、露天焚烧等情景。
4. 预计空气质量为优时不得写成应急响应，不得使用“严峻、攻坚、全面停产”等夸大措辞。
5. 若本次第一天为微风且风向多变、扩散条件较差或提示夜间静稳，建议必须针对夜间涉气企业排放、夜市餐饮油烟、重点路段移动源和小时浓度异常巡查，防范局地短时累积。
6. 输出必须具体、克制、可执行，并保留人工进一步修改空间。
7. 只输出建议正文，不要标题、编号、解释、Markdown或资料来源。
"""
    history_lines: list[str] = []
    if matches:
        for index, item in enumerate(matches, 1):
            history_lines.append(
                f"\n参考{index}：日期{item.get('publication_date')}；"
                f"相似度{item.get('score')}；措施标签{'、'.join(item.get('actions') or [])}\n"
                f"{item.get('advice_excerpt') or ''}\n"
            )
    else:
        history_lines.append("没有可用历史案例，请仅依据本次预览内容生成克制的常态化建议。\n")
    history_block = "".join(history_lines).strip()
    if CONTROL_ADVICE_PROMPT_TEMPLATE.is_file():
        template = CONTROL_ADVICE_PROMPT_TEMPLATE.read_text(encoding="utf-8")
        required = ("{{前一日管控建议}}", "{{简报预览内容}}", "{{历史匹配记录}}")
        missing = [placeholder for placeholder in required if placeholder not in template]
        if missing:
            raise ForecastError(
                f"管控建议提示词模板缺少占位符：{'、'.join(missing)}；{CONTROL_ADVICE_PROMPT_TEMPLATE}"
            )
        prompt = (
            template.replace("{{前一日管控建议}}", previous_advice)
            .replace("{{简报预览内容}}", preview)
            .replace("{{历史匹配记录}}", history_block)
        )
    else:
        prompt += "\n【本次简报预览内容】\n" + preview
        prompt += "\n\n【历史相似案例】\n" + history_block + "\n"
    continuity_note = (
        "前后两日情景相近，本次措施应体现持续落实，不得写成首次部署。"
        if continuity_expected
        else "未判定前后两日情景相近，不强制使用持续性措辞；应按本次资料确定措施。"
    )
    prompt += f"\n\n【程序连续性判断】\n{continuity_note}\n"
    prompt_path = output_dir / HISTORICAL_CONTROL_ADVICE_PROMPT_FILE
    prompt_path.write_text(prompt.rstrip() + "\n", encoding="utf-8")
    api_key, base_url = load_bailian_csv(api_key_csv)
    payload = {
        "model": model,
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.2,
        "max_tokens": 1000,
        "enable_thinking": False,
        "stream": False,
    }
    response = _call_bailian_chat(api_key, base_url, payload, timeout=180, label="历史匹配管控建议大模型")
    body = response.json()
    advice = _bailian_content(body)
    advice = re.sub(r"^```(?:text|markdown)?\s*|\s*```$", "", advice, flags=re.I | re.S).strip()
    advice = re.sub(r"^#+\s*.*?(?:\r?\n)+", "", advice).strip()
    errors = []
    # 模型返回了文字仍需核对业务格式及情景限制，不符合要求的建议不能直接采用。
    if not advice.startswith("请各县（市、区）"):
        errors.append("未以‘请各县（市、区）’开头")
    if not 70 <= len(advice) <= 180:
        errors.append("长度不在70—180字验收范围")
    first_preview = preview.split("二、", 1)[0]
    night_case = any(word in first_preview for word in ("微风且风向多变", "扩散条件较差", "夜间静稳"))
    if night_case:
        required_concepts = {
            "涉气企业": ("涉气企业",),
            "夜市餐饮油烟": ("夜市餐饮油烟", "餐饮油烟"),
            "移动源管控": ("移动源", "重点路段"),
        }
        absent = [
            concept for concept, alternatives in required_concepts.items()
            if not any(word in advice for word in alternatives)
        ]
        if absent:
            errors.append(f"夜间针对性措施缺少：{'、'.join(absent)}")
    continuity_terms = ("持续", "继续", "保持", "常态化")
    if continuity_expected and not any(term in advice for term in continuity_terms):
        errors.append("已有前一日管控建议，本次延续相近措施时须体现持续性表述")
    unsupported_extra_measures = [
        term for term in ("夜间巡查", "夜间检查", "夜间监测", "加密小时浓度监测", "异常点位")
        if term in advice and term not in preview
    ]
    if unsupported_extra_measures:
        errors.append(f"本次资料未要求，不得自行新增：{'、'.join(unsupported_extra_measures)}")
    if "短时累积" in advice and "多措并举" not in advice:
        errors.append("短时累积应作为整段措施共同目标，并由‘多措并举’承接")
    forbidden = [
        word for word in ("沙尘", "区域传输", "烟花爆竹", "高温臭氧", "露天焚烧")
        if word in advice and word not in preview
    ]
    if forbidden:
        errors.append(f"带入本次无依据情景：{'、'.join(forbidden)}")
    if errors:
        write_json(output_dir / "历史匹配管控建议拒绝记录.json", {
            "generated_at": datetime.now(SHANGHAI).isoformat(timespec="seconds"),
            "model": model, "errors": errors, "rejected_output": advice,
            "usage": body.get("usage") or {},
        })
        raise ForecastError(f"历史匹配管控建议未通过验收：{'；'.join(errors)}")
    target = output_dir / HISTORICAL_CONTROL_ADVICE_FILE
    target.write_text(advice.rstrip() + "\n", encoding="utf-8")
    audit = {
        "generated_at": datetime.now(SHANGHAI).isoformat(timespec="seconds"),
        "generation_mode": "historical_retrieval_plus_llm",
        "model": model,
        "inputs": [preview_path.name, match_record_path.name, prompt_path.name],
        "prompt_sha256": hashlib.sha256(prompt.encode("utf-8")).hexdigest(),
        "matched_case_count": len(matches),
        "previous_advice": str(previous_advice_path.resolve()) if previous_available else None,
        "previous_advice_kind": (
            "人工最终采用" if previous_advice_path == previous_adopted_path and previous_available
            else "模型生成" if previous_available else None
        ),
        "previous_match_record": str(previous_match_path.resolve()) if previous_match_path else None,
        "scenario_tag_similarity": scenario_similarity,
        "continuity_expected": continuity_expected,
        "usage": body.get("usage") or {},
        "character_count": len(advice),
    }
    write_json(output_dir / HISTORICAL_CONTROL_ADVICE_AUDIT_FILE, audit)
    return target, prompt_path, audit


def copy_weather_publication_images(source_dir: Path, output_dir: Path) -> list[Path]:
    """复制发布所需的天气图片。"""
    copied: list[Path] = []
    output_dir.mkdir(parents=True, exist_ok=True)
    for name in (WEATHER_THREE_DAY_DETAIL_FILE, WEATHER_SEVEN_DAY_OVERVIEW_FILE):
        source = source_dir / name
        target = output_dir / name
        if source.is_file() and source.resolve() != target.resolve():
            shutil.copy2(source, target)
        if target.is_file():
            copied.append(target)
    return copied


# ── 用已确定的预测值生成主校验报告，完整写成后才替换 ──
def write_daily_release_report(
    output_dir: Path,
    *,
    reference: date,
    predictions: list[dict],
    comparison: dict,
    observation_cutoff: str,
    verification_text: str,
    filename: str = DAILY_RELEASE_REPORT_FILE,
    issue_type: str = DAILY_RELEASE,
) -> Path:
    """将复核结论和指标写为可读报告。"""
    lines = [
        f"{reference.isoformat()} 景德镇市环境空气质量次日上午预测校验结果",
        "",
        (
            "【07时前临时校验值】"
            if issue_type == DAILY_PREVIEW else "【次日上午未来三日校验值】"
        ),
        "说明：本功能只校验昨晚17时预测，不形成新的正式预测，不覆盖昨晚预测数值或简报预览。",
    ]
    for row in predictions:
        lines.extend([
            "",
            str(row["date"]),
            f"  PM2.5：{_human_range(row.get('pm25_range'))} μg/m³",
            f"  O3：{_human_range(row.get('o3_range'))} μg/m³",
            f"  AQI：{_human_range(row.get('aqi_range'))}",
            f"  空气质量等级：{row['category']}",
            f"  首要污染物：{display_primary_pollutant(row['primary_pollutant'])}",
        ])
    lines.extend([
        "",
        "【与昨晚17时相比变化】",
        "说明：仅记录次日上午新数据与昨晚预测的差异，不作为模型准确率评价；准确率只在完整实况形成后核验。",
        *release_comparison_lines(comparison),
        "",
        "【昨日预测核验】",
        "说明：本节仅使用已经形成的完整日实况评价历史正式预测。",
        verification_text,
        "",
        "【校验结论】",
        release_revision_recommendation(comparison),
        "",
        "【数据截止时间】",
        observation_cutoff,
    ])
    target = output_dir / filename
    with _write_forecast_file_atomically(target, encoding="utf-8") as stream:
        stream.write("\n".join(lines).rstrip() + "\n")
    return target


# ── 从永久期次生成可重建材料，最后写清单作为完成凭据 ──
def _write_daily_release_materials(
    issue_path: Path, payload: dict, run_dir: Path, result_dir: Path, forecast_text: str
) -> Path:
    """按确定的期次内容生成日间发布材料。"""
    reference = date.fromisoformat(payload["publication_date"])
    issue_type = payload["issue_type"]
    with _write_forecast_file_atomically(run_dir / "forecast_text.txt", encoding="utf-8") as stream:
        stream.write(forecast_text + "\n")
    release_report = write_daily_release_report(
        result_dir,
        reference=reference,
        predictions=payload["predictions"],
        comparison=payload["comparison_with_evening_base"],
        observation_cutoff=payload["observation_cutoff_time"],
        verification_text=payload["yesterday_verification"],
        issue_type=issue_type,
        filename=(
            f"今日预测复核与发布结果_预览_{run_dir.name}.txt"
            if issue_type == DAILY_PREVIEW else DAILY_RELEASE_REPORT_FILE
        ),
    )
    manifest = {
        "publication_date": payload["publication_date"],
        "forecast_mode": issue_type,
        "source_issue_id": payload["source_issue_id"],
        "issue_id": payload["issue_id"],
        "observation_cutoff_time": payload["observation_cutoff_time"],
        "word_generated": False,
        "release_report": release_report.name,
        "verification": "已并入主校验报告",
        "forecast_summary_csv": "预测结果汇总.csv",
        "forecast_summary_txt": "预测结果汇总.txt",
        "verification_ledger": payload["verification_ledger"],
        "permanent_issue": str(issue_path),
        "weather_changed": payload["weather_changed"],
        "weather_snapshot_id": payload["weather_snapshot_id"],
    }
    with _write_forecast_file_atomically(run_dir / "归档清单.json", encoding="utf-8") as stream:
        json.dump(manifest, stream, ensure_ascii=False, indent=2)
    return release_report


# ── 核对已有期次和原运行留证，只恢复同一期次的未完成材料 ──
def _recover_daily_release(
    reference: date, output_dir: Path, issue_path: Path, payload: dict
) -> Path:
    """利用已有正式期次恢复发布材料，避免重复预测。"""
    result_dir = output_dir / DAILY_ARCHIVE_DIR
    report_path = result_dir / DAILY_RELEASE_REPORT_FILE
    artifact_directory = payload.get("artifact_directory")
    if payload.get("publication_date") != reference.isoformat() or not artifact_directory:
        raise ForecastError(f"正式daily_release已存在，但缺少本期运行目录，无法自动恢复：{issue_path}")
    run_dir = (PROJECT_DIR / artifact_directory).resolve()
    expected_parent = (FORECAST_RUN_ROOT / reference.isoformat() / DAILY_RELEASE).resolve()
    if run_dir.parent != expected_parent:
        raise ForecastError(f"正式daily_release已存在，但运行目录不属于本期，无法自动恢复：{issue_path}")
    try:
        original_payload = read_json(run_dir / "forecast_result.json")
    except (OSError, ValueError) as error:
        raise ForecastError(f"正式daily_release已存在，但原运行留证不可读：{run_dir}") from error
    if original_payload != payload:
        raise ForecastError(f"正式daily_release与原运行留证不一致，无法自动恢复：{issue_path}")

    manifest_path = run_dir / "归档清单.json"
    try:
        manifest = read_json(manifest_path)
    except (OSError, ValueError):
        manifest = None
    # 清单须属于同一期次且两份必需成品都存在，才视为已经完整发布。
    if (
        isinstance(manifest, dict) and manifest.get("issue_id") == payload["issue_id"]
        and manifest.get("release_report") == report_path.name
        and all(path.is_file() and path.stat().st_size for path in (report_path, run_dir / "forecast_text.txt"))
    ):
        raise ForecastError(f"{reference.isoformat()}的正式daily_release已经存在，不能重复或覆盖：{issue_path}")
    forecast_text = "\n".join(format_forecast_sentence(row) for row in payload["predictions"])
    release_report = _write_daily_release_materials(issue_path, payload, run_dir, result_dir, forecast_text)
    print(f"已从正式期次 {payload['issue_id']} 恢复校验材料：{release_report}")
    return release_report


# ── 日间正式发布、日常命令及独立短信 ──
def run_daily_release(args, reference: date) -> Path:
    """根据截止时间分开预览与正式发布，在日期锁内选择恢复或新建。

    同一日期的发布任务共用一把锁，避免两个任务同时创建同一期预报。恢复已有期次时沿用已保存的预测结果。
    """
    now = datetime.now(SHANGHAI)
    output_dir = DAILY_ARCHIVE_ROOT / reference.isoformat()
    cutoff_hour = getattr(args, "observation_cutoff_hour", None)
    if cutoff_hour is None:
        cutoff_hour = max(1, min(23, now.hour if reference == now.date() else 10))
    if not 1 <= int(cutoff_hour) <= 23:
        raise ForecastError("观测截止小时必须在1—23之间。")
    issue_type = DAILY_PREVIEW if int(cutoff_hour) < DAILY_RELEASE_HOUR else DAILY_RELEASE
    # 提前预览直接计算并返回，不进入下方正式期次的恢复分支。
    if issue_type == DAILY_PREVIEW:
        return _generate_daily_forecast(args, reference, output_dir, now, issue_type, int(cutoff_hour))

    # 正式期次按发布日期互斥，覆盖不同 issue_id 的同时启动及恢复重试。
    # 关闭文件或进程退出时，系统自动释放锁，遗留锁文件不表示任务仍在运行。
    lock_path = issue_directories(output_dir)[0] / ".daily_release.lock"
    lock_path.parent.mkdir(parents=True, exist_ok=True)
    with lock_path.open("a+b") as lock_file:
        if lock_file.tell() == 0:
            lock_file.write(b"0")
            lock_file.flush()
        if not _try_lock(lock_file):
            raise ForecastError(f"{reference.isoformat()}正在生成或恢复正式daily_release，请稍后重试。")
        # 获取日期锁后重新查找正式期次，避免等待期间另一进程已完成发布。
        existing_issues = find_issues(output_dir, DAILY_RELEASE)
        if len(existing_issues) > 1:
            raise ForecastError(f"{reference.isoformat()}存在多个正式daily_release，无法自动选择恢复期次。")
        # 唯一已有期次交给恢复流程，没有正式期次才调用预测计算。
        if existing_issues:
            issue_path, payload = existing_issues[0]
            return _recover_daily_release(reference, output_dir, issue_path, payload)
        return _generate_daily_forecast(args, reference, output_dir, now, issue_type, int(cutoff_hour))


# ── 采集实况和天气，生成本次日间预测并保存版本 ──
def _generate_daily_forecast(
    args, reference: date, output_dir: Path, now: datetime, issue_type: str, cutoff_hour: int
) -> Path:
    """读取晚间底稿并更新核验，计算日间预报和保存期次。"""
    settings = load_settings()
    model = read_json(DEFAULT_MODEL)
    stamp = now.strftime("%Y%m%d_%H%M%S_%f")
    run_dir = forecast_run_directory(reference, issue_type, stamp)
    run_dir.mkdir(parents=True, exist_ok=True)
    evening, evening_path = load_evening_base_issue(reference)
    base_predictions = list(evening.get("predictions") or [])
    if not base_predictions:
        raise ForecastError("evening_base中没有预测数据，不能生成当日更新预测。")
    try:
        pollution, partial, pollution_audit = prepare_evening_pollution_context(
            run_day=reference,
            output_dir=run_dir,
            state_path=Path(args.state_path or (PRIVATE_DIR / "storage_state.json")),
            show_browser=args.show_browser,
            cutoff_hour=cutoff_hour,
            context_mode=issue_type,
        )
    except ForecastError as error:
        fallback = run_dir / "当日预测失败说明.txt"
        fallback.write_text(
            f"未生成{issue_type}：{error}\n已保留evening_base，仅可供人工参考，不能冒充当日更新预测。\n",
            encoding="utf-8",
        )
        raise ForecastError(f"{error}；{issue_type}未生成，evening_base仅保留供人工参考。") from error

    verified_rows, ledger_path = refresh_forecast_verification_ledger(pollution)
    yesterday_verification = verification_text_for_target(
        verified_rows, reference - timedelta(days=1)
    )
    weather, vision_meta, _ = prepare_forecast_weather(
        run_dir, reference, settings, weather_image=args.weather_image, show_browser=args.show_browser,
    )
    image = run_dir / "Weather.com未来天气截图.png"
    operational_bias = estimate_operational_bias_corrections(
        reference=reference, pollution=pollution, model=model
    )
    predictions, same_day_proxy = predict_days_from_daily_observations(
        model=model,
        pollution=pollution,
        weather_days=weather,
        run_day=reference,
        partial=partial,
        count=3,
        operational_corrections=operational_bias["corrections"],
    )
    # 与evening一致，先完成固定模板文字校验，再写正式预测和天气台账。
    forecast_text = "\n".join(format_forecast_sentence(row) for row in predictions)
    generated_at = now.isoformat(timespec="seconds")
    issue_id = make_issue_id(issue_type, now)
    source_issue_id = str(evening.get("issue_id") or f"legacy_evening_base_{reference.isoformat()}")
    observation_cutoff = str(pollution_audit["hourly_actual_cutoff"])
    annotate_issue_predictions(
        predictions,
        issue_id=issue_id,
        issue_type=issue_type,
        issue_time=generated_at,
        source_issue_id=source_issue_id,
        observation_cutoff_time=observation_cutoff,
    )
    comparison = compare_release_to_base(base_predictions, predictions)
    snapshot_id = weather_snapshot_id(weather)
    outlook_text = meteorological_outlook(
        weather, suppress_overview=previous_weather_is_similar(reference, weather)
    )
    write_json(run_dir / "weather_recognition.json", vision_meta)
    cost = estimate_daily_cost(vision_meta.get("usage", {}), vision_meta.get("model", ""))
    write_json(run_dir / "每日成本估算.json", cost)
    revision, verification_rows, ledger_path = update_forecast_verification_ledger(
        reference=reference,
        generated_at=generated_at,
        predictions=predictions,
        pollution=pollution,
        issue_id=issue_id,
        issue_type=issue_type,
        issue_time=generated_at,
        source_issue_id=source_issue_id,
        observation_cutoff_time=observation_cutoff,
    )
    weather_ledger_path, weather_evidence_dir = archive_weather_forecast(
        reference=reference,
        generated_at=generated_at,
        revision=revision,
        weather=weather[:7],
        evidence_dir=run_dir,
    )
    result_dir = run_dir if issue_type == DAILY_PREVIEW else output_dir / DAILY_ARCHIVE_DIR
    result_dir.mkdir(parents=True, exist_ok=True)
    # 汇总表和机器校验材料保存在内部运行记录；用户可见目录只输出一份主校验报告。
    write_readable_forecast_summary(
        run_dir,
        reference=reference,
        generated_at=generated_at,
        revision=revision,
        rows=verification_rows,
    )
    payload = {
        "mode": issue_type,
        "issue_id": issue_id,
        "issue_type": issue_type,
        "issue_time": generated_at,
        "run_time": generated_at,
        "source_issue_id": source_issue_id,
        "observation_cutoff_time": observation_cutoff,
        "publication_date": reference.isoformat(),
        "artifact_directory": project_archive_path(run_dir),
        "forecast_source": str(evening_path.resolve()),
        "model_status": model["status"],
        "model_training_period": model["training_period"],
        "scope": model["scope"],
        "same_day_proxy": same_day_proxy,
        "same_day_partial_observation": partial,
        "pollution_input_audit": pollution_audit,
        "predictions": predictions,
        "seven_day_weather": serialize_weather_days(weather[:7]),
        "weather_changed": comparison["weather_changed"],
        "weather_snapshot_id": snapshot_id,
        "meteorological_outlook": outlook_text,
        "comparison_with_evening_base": comparison,
        "yesterday_verification": yesterday_verification,
        "operational_bias_correction": operational_bias,
        "formal_revision": revision,
        "verification_rows": verification_rows,
        "verification_ledger": str(ledger_path.resolve()),
        "weather_forecast_ledger": str(weather_ledger_path.resolve()),
        "weather_revision_evidence": str(weather_evidence_dir.resolve()),
        "weather_evidence": {
            "screenshot": "Weather.com未来天气截图.png",
            "recognition": "weather_recognition.json",
            "narrative_source": "Weather.com",
            "numeric_model_source_first_three_days": "Open-Meteo逐小时预报",
            "open_meteo_raw": OPEN_METEO_RAW_FILE,
            "open_meteo_model_input_summary": OPEN_METEO_SUMMARY_FILE,
        },
        "publication_material_directory": str(result_dir.resolve()),
        "warning": (
            "daily_preview仅用于07时前诊断，不替代正式daily_release。"
            if issue_type == DAILY_PREVIEW else
            "daily_release仅校验昨晚evening_base并更新正式预测数值，不生成或改写简报预览。"
        ),
    }
    write_json(run_dir / "forecast_result.json", payload)
    issue_path = save_immutable_issue(output_dir, payload)
    # 先保存本期正式预测结果；报告写入失败时可在下次运行直接从它恢复。
    release_report = _write_daily_release_materials(issue_path, payload, run_dir, result_dir, forecast_text)
    print("【昨日预测核验】")
    print(yesterday_verification)
    print("\n【次日上午未来三日校验值】")
    print(forecast_text)
    print("\n【与昨晚17时相比变化】")
    print("（用于校核当天发布值，不作为模型准确率评价）")
    print("\n".join(release_comparison_lines(comparison)))
    print("\n【数据截止时间】")
    print(observation_cutoff)
    print("\n【校验结论】")
    print(release_revision_recommendation(comparison))
    print(f"\n预测类型：{issue_type}")
    print(f"次日上午预测校验结果：{release_report}")
    if issue_type == DAILY_PREVIEW:
        print("本次为07时前daily_preview，不替代正式daily_release，也不进入正式业务准确率考核。")
    print("本功能只作次日上午校验，不形成新的正式预测，不覆盖昨晚预测或简报预览。")
    return release_report


def run_daily(args) -> Path:
    """确定业务日并交给日间发布调度。"""
    reference = args.reference_date or date.today()
    return run_daily_release(args, reference)


def run_sms(args) -> Path:
    """从已有回顾生成指定日期的短报。"""
    reference = args.reference_date or date.today()
    target = write_sms_from_existing_recap(reference)
    print("文字短报已单独生成或更新：")
    print(target)
    print()
    print(target.read_text(encoding="utf-8").rstrip())
    return target


# ── [F13] 初稿 ──
# 从已有材料生成可供人工检查的简报初稿，检查时把数字与对应期次的预报对照。
def _draft_recap_source(publication: date) -> Path:
    """按回顾日期定位草稿来源。"""
    recap_day = publication - timedelta(days=1)
    candidates = (
        PROJECT_DIR / "briefing_outputs" / recap_day.isoformat() / "briefing_full_text.txt",
        DAILY_ARCHIVE_ROOT / publication.isoformat() / "briefing_full_text.txt",
    )
    source = next((path for path in candidates if path.is_file()), None)
    if source is None:
        raise ForecastError(
            f"找不到{recap_day.isoformat()}的简报回顾TXT；请先运行 generate_briefing.py。"
        )
    return source


# ── 从本期晚间材料读取草稿文案，旧期次回退到按日归档 ──
def _draft_advice_material(
    publication: date,
    evening: dict,
    *,
    material_dir: Path | None = None,
) -> tuple[str, str]:
    """从现有建议中提取草稿段落，缺失时标为待确认。"""
    stored_directory = str(evening.get("publication_material_directory") or "").strip()
    # 空字段不能构造为 Path("")，它会指向当前工作目录。
    if material_dir is None and stored_directory:
        material_dir = Path(stored_directory)
    if material_dir is None or not material_dir.is_dir():
        material_dir = DAILY_ARCHIVE_ROOT / publication.isoformat() / EVENING_ARCHIVE_DIR
    preview = material_dir / BRIEFING_PREVIEW_FILE
    preview_failed = (evening.get("briefing_preview_llm") or {}).get("status") == "manual_review_required"
    preview_text = preview.read_text(encoding="utf-8") if not preview_failed and preview.is_file() else ""
    intro_marker = "四、大气管控建议第一段"
    intro = ""
    if intro_marker in preview_text:
        intro = preview_text.split(intro_marker, 1)[1].split("五、", 1)[0].strip()
    weather_rows_payload = list(evening.get("seven_day_weather") or [])
    if intro and weather_rows_payload:
        first_weather = weather_rows_payload[0]
        expected_level = diffusion_text({
            "wind_direction": first_weather.get("wind_direction"),
            "wind_kmh": first_weather.get("wind_kmh"),
        }).removeprefix("大气扩散条件")
        intro, _corrected = normalize_advice_diffusion(intro, expected_level)
    advice_path = material_dir / HISTORICAL_CONTROL_ADVICE_FILE
    advice_failed = (evening.get("historical_control_advice_llm") or {}).get("status") == "manual_review_required"
    body = advice_path.read_text(encoding="utf-8").strip() if not advice_failed and advice_path.is_file() else ""
    return intro or "（草稿：管控建议第一段待人工确认）", body or "（草稿：管控建议第二段待人工确认）"


def write_briefing_draft(
    publication: date,
    evening: dict,
    evening_path: Path,
    *,
    recap_text: str,
    recap_source: Path | None,
    advice_intro: str,
    advice_body: str,
    state: str,
) -> Path:
    """恢复预报内容并按期号与回顾资料填充简报草稿。"""
    predictions = [dict(row) for row in list(evening.get("predictions") or [])]
    weather = restore_weather_days_from_rows(list(evening.get("seven_day_weather") or []))
    if len(predictions) < 3 or len(weather) < 3:
        raise ForecastError(f"{publication.isoformat()}的前一日17时预测材料不完整，不能生成草稿。")
    artifact_value = str(evening.get("artifact_directory") or "").strip()
    artifact_dir = Path(artifact_value) if artifact_value else None
    if artifact_dir is not None and not artifact_dir.is_absolute():
        artifact_dir = PROJECT_DIR / artifact_dir
    if artifact_dir is not None:
        merge_weather_humidity(weather, artifact_dir / WEATHER_HUMIDITY_FILE)
    # 草稿中的逐日文字必须使用同一份已复核Weather.com天气。旧issue可能
    # 只保存了外层卡片单值，这里用详情中的风速范围上限补齐后再生成。
    for prediction, weather_item in zip(predictions[:3], weather[:3]):
        prediction.update({
            "condition": weather_item.condition,
            "high_c": round(weather_item.high_c, 1),
            "wind_direction": weather_item.wind_direction,
            "wind_kmh": round(weather_item.wind_kmh, 1),
        })
    annual_issue, total_issue = calculate_issue_numbers(publication)
    output_dir = DAILY_ARCHIVE_ROOT / publication.isoformat() / "简报草稿"
    output_dir.mkdir(parents=True, exist_ok=True)
    output = output_dir / (
        f"景德镇市空气质量简报（{publication.year}-{annual_issue}）"
        f"{publication.year}.{publication.month:02d}.{publication.day:02d}_草稿.docx"
    )
    recap = "【草稿，需人工审核】\n" + recap_text.strip()
    generate_docx(
        DEFAULT_TEMPLATE,
        output,
        predictions[:3],
        weather[:7],
        publication,
        advice_intro,
        advice_body,
        recap=recap,
        outlook_text=str(evening.get("meteorological_outlook") or "（草稿：气象形势待人工确认）"),
    )
    metadata = publication_metadata(publication)
    (output_dir / "草稿说明.txt").write_text(
        "\n".join(
            [
                "这是根据已有简报TXT和前一日17时预测材料生成的Word草稿，不得直接作为正式发布件。",
                f"发布日期：{metadata['publication_date']}",
                f"年度期号：{metadata['publication_year']}年第{metadata['annual_issue']}期",
                f"总期号：总第{metadata['total_issue']}期",
                f"回顾TXT：{recap_source or '尚未生成，当前为待补回顾草稿'}",
                f"预测来源：{evening_path}",
                f"草稿状态：{state}",
                "请人工核对回顾数据、天气图片、期号、管控建议和版式后再发布。",
            ]
        )
        + "\n",
        encoding="utf-8",
    )
    print(f"每日简报草稿已生成：{output}")
    return output


def run_draft(args) -> Path:
    """选择晚间底稿和回顾资料后启动草稿生成。"""
    # 与前一日17时预测一致：当天运行默认生成次日发布的简报草稿。
    publication = args.reference_date or (date.today() + timedelta(days=1))
    evening, evening_path = load_evening_base_issue(publication)
    # 简报预览是预测内容，不是前一日空气质量回顾；回顾TXT只作为可选的
    # 已有材料。没有回顾时仍生成草稿，留出明确的人工补录位置。
    try:
        recap_source = _draft_recap_source(publication)
        recap_text = recap_source.read_text(encoding="utf-8")
        draft_state = "回顾TXT已填入，待人工审核"
    except ForecastError:
        recap_source = None
        recap_text = (
            "（草稿占位：发布日期对应的空气质量回顾TXT尚未生成；"
            "请在正式发布前补入前一日空气质量回顾。）"
        )
        draft_state = "回顾TXT待补入"
    advice_intro, advice_body = _draft_advice_material(publication, evening)
    return write_briefing_draft(
        publication,
        evening,
        evening_path,
        recap_text=recap_text,
        recap_source=recap_source,
        advice_intro=advice_intro,
        advice_body=advice_body,
        state=draft_state,
    )


# ── [F14] 命令入口 ──
# 从 main() 查看命令如何选择任务。需要核对默认设置时再读 build_argument_parser()。
def build_argument_parser() -> argparse.ArgumentParser:
    """声明初始化、预测、复核和文稿生成等子命令。"""
    root = argparse.ArgumentParser(description="景德镇空气质量预测项目")
    subs = root.add_subparsers(dest="command", required=True)
    setup = subs.add_parser("bootstrap", help="首次导入历史数据、下载ERA5并训练")
    setup.add_argument("--pollution-xlsx", required=True, type=Path)
    setup.add_argument("--template", required=True, type=Path)
    setup.add_argument("--api-key-csv", required=True, type=Path)
    setup.add_argument("--vision-model", default="qwen3.5-flash")
    setup.add_argument("--advice-model")
    setup.add_argument("--disable-llm-advice", action="store_true")
    daily = subs.add_parser("daily", help="核验昨日预测并生成今日daily_release与AI输入材料")
    daily.add_argument("--reference-date", type=date.fromisoformat)
    daily.add_argument("--weather-image", type=Path)
    daily.add_argument("--state-path", type=Path)
    daily.add_argument("--observation-cutoff-hour", type=int)
    daily.add_argument("--show-browser", action="store_true")
    daily.add_argument("--disable-llm-advice", action="store_true", help=argparse.SUPPRESS)
    evening = subs.add_parser("evening", help="前一日17时生成未来三日evening_base基准预测")
    evening.add_argument("--reference-date", type=date.fromisoformat)
    evening.add_argument("--weather-image", type=Path)
    evening.add_argument("--state-path", type=Path)
    evening.add_argument("--show-browser", action="store_true")
    evening.add_argument("--disable-llm-advice", action="store_true")
    evening.add_argument("--backfilled", action="store_true")
    evening.add_argument("--nominal-issue-time", type=datetime.fromisoformat)
    evening.add_argument(
        "--allow-early-run", action="store_true",
        help="仅用于调试；允许当天16时前尝试获取17时数据",
    )
    preview = subs.add_parser("preview", help="指定发布日期生成不含正式回顾数据的调试预览")
    preview.add_argument("--reference-date", type=date.fromisoformat)
    preview.add_argument("--source-date", type=date.fromisoformat)
    preview.add_argument(
        "--reuse-weather-archive", action="store_true",
        help="不重新截图，复用已有Weather.com归档（用于离线核对或节省一次视觉API调用）",
    )
    preview.add_argument("--disable-llm-advice", action="store_true")
    sms = subs.add_parser("sms", help="只根据已有回顾结果生成或更新文字短报")
    sms.add_argument("--reference-date", type=date.fromisoformat)
    draft = subs.add_parser("draft", help="根据已有简报TXT和预测材料生成待人工审核的Word草稿")
    draft.add_argument("--reference-date", type=date.fromisoformat)
    hourly = subs.add_parser("hourly-weather", help="生成未来三天逐小时气象Excel表")
    hourly.add_argument(
        "--reference-date",
        type=date.fromisoformat,
        help="第一天日期；默认10时前为当天，10时后为次日",
    )
    hourly.add_argument("--template", type=Path, default=HOURLY_WEATHER_TEMPLATE)
    hourly.add_argument("--output-dir", type=Path)
    hourly.add_argument("--show-browser", action="store_true")
    subs.add_parser("retrain", help="补齐历史数据后人工重训并更新KZ诊断")
    return root


# ── CLI 统一返回失败状态，并在私有目录保留异常诊断 ──
def main(argv: list[str] | None = None) -> int:
    """分派命令，业务拒绝记录原因，未知错误另存堆栈。"""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    args = build_argument_parser().parse_args(argv)
    try:
        if args.command == "bootstrap":
            initialize_forecast_data_and_model(args)
        elif args.command == "daily":
            run_daily(args)
        elif args.command == "evening":
            run_evening(args)
        elif args.command == "preview":
            run_preview(args)
        elif args.command == "sms":
            run_sms(args)
        elif args.command == "draft":
            run_draft(args)
        elif args.command == "hourly-weather":
            run_hourly_weather(args)
        else:
            # 重训命令仅在存在手工导出表时重新导入历史资料，之后训练模型并分析趋势。
            if MANUAL_IMPORT_DIR.is_dir() and any(MANUAL_IMPORT_DIR.glob("*.xls*")):
                rows = import_platform_exports()
                download_era5(date.fromisoformat(rows[0]["date"]), date.fromisoformat(rows[-1]["date"]))
            model = train_model()
            trend = trend_analysis()
            print(f"重训完成：{model['status']}；{trend['status']}")
        return 0
    except Exception as exc:
        # 业务拒绝提供可操作原因；未知异常额外保留调用堆栈。
        diagnosis = f"{type(exc).__name__}: {exc}\n" if isinstance(exc, ForecastError) else traceback.format_exc()
        print(f"预测失败：{exc}", file=sys.stderr)
    try:
        PRIVATE_DIR.mkdir(parents=True, exist_ok=True)
        (PRIVATE_DIR / "last_forecast_error.txt").write_text(diagnosis, encoding="utf-8")
    except OSError as log_error:
        # 日志目录不可写时，仍返回原任务的失败状态。
        print(f"无法保存预测错误记录：{log_error}", file=sys.stderr)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
