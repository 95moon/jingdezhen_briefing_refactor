"""下载空气质量数据并生成每日 Excel 图表台账。

正式数据范围：
1. 城市日均值台账：本月使用原始（实况）；每月1—9日上月也使用原始，
   每月10日起上月及更早使用审核（实况），合并后计算累计指标；
2. 上年同期剔沙审核报表（新标准）：提供上年同期 PM2.5 和优良率；
3. 站点监测数据查询：景德镇四个十五五国控站，小时值，
   统计日 01:00 至次日 07:00，共 31 小时；
4. 出图前质控：全省十五五国控站统计日 01:00 至次日 00:00 小时值，
   独立复算城市PM2.5日值并与城市日均直下载值交叉核对。

Excel 文件由 chart_runtime/build_daily_charts.mjs 使用 @oai/artifact-tool 生成。

============================================================================
程序整体结构与执行路线（教学导读）
============================================================================

本文件约 100 个函数，真正的主执行路线只用到其中一小部分，其余是支撑
各阶段的辅助/工具函数。学习时先建立下面的"运行地图"，再沿主路线逐段深入。

【程序入口】
  文件末尾的 `if __name__ == "__main__":` 直接运行时触发 main()；
  被 briefing_launcher.py 的菜单 daily_charts() 调用时，也是调用这里的
  main()（或 run()），因此 main() 是唯一的对外入口。

【真实执行路线】
  main()                                   入口门面：配输出编码、解析参数、调 run()、兜底异常、返回退出码
    └─ parse_args(argv)                    用 argparse 登记并解析命令行开关，得到 args 对象
    └─ run(args)                           总控：定日期 → 建归档目录 → 备数据 → 写出图数据 → 出图
         ├─ new_run_directory(...)         在"每日图表归档"下按日期建本次结果目录 run_dir
         ├─ 数据来源三选一（互斥）：
         │    --sample      → payload_from_sample()         本地样例，不联网
         │    --ledger-only → build_ledger_only_payload()   只用本地台账+缓存离线出图
         │    默认(在线)    → build_live_payload()          在线下载平台数据（日常菜单走这里）
         ├─ 把 payload 写入 run_dir/出图数据.json           （交给出图脚本的输入）
         ├─ write_jingdezhen_ganzhou_pm25_difference(...)    额外写景德镇vs赣州 PM2.5 差值
         ├─ write_manifest(...)                             写"数据口径与文件清单"
         ├─ --download-only 时提前 return，不更新 Excel/图片
         └─ 出图二选一（互斥）：
              --manual-screenshot → run_native_excel_update() + crop_ranking_pngs()  桌面Excel出图
              默认               → run_builder() + crop_rendered_pngs()               自带Node脚本出图
  最后 return run_dir 交回 main()，main() 打开目录并返回退出码 0。

【主路线核心：build_live_payload()（日常在线出图的真正主体）】
  它内部大致按"下载→解析→质控→组装"推进，是后续逐段深入的重点：
     download_text_report()                 操控浏览器登录平台、点菜单、导出 .xls/.xlsx
     parse_dust_accumulation()              解析剔沙同比报表
     parse_city_daily()                     解析城市日均值报表
     parse_hourly() / parse_partial_hourly() 解析四站小时值报表
     assess_city_daily_quality() 等          出图前质控（只拦截/提示，不改写平台数据）
     build_daily_rows() / build_accumulation_rows_from_daily() 组装最终行数据

【函数分类速览】
  主流程骨架：main / parse_args / run
  数据准备（主路线）：build_live_payload 及其调用的下载、解析、质控、组装函数
  出图阶段：run_builder / run_native_excel_update / crop_ranking_pngs / crop_rendered_pngs
  纯工具（被上述阶段反复调用，用到时再展开）：normalize_text / parse_number /
    parse_flagged_number / read_xls_matrix / _filled_parent_headers / _round_one_half_up / node_executable 等
  其他功能（当前路线可能不涉及）：select_target_stations / select_all_national_stations 等
============================================================================
"""

# ---------------------------------------------------------------------------
# 导入分区导读：本文件的 import 分三类，来源不同、职责不同。
#   1) 标准库：随 Python 自带，无需安装，负责通用能力（参数、JSON、路径、时间、压缩等）。
#   2) 第三方库：需 pip 安装，负责本项目特有的外部能力（读旧版Excel、图像处理、浏览器自动化）。
#   3) 项目内部模块：本项目的其它 .py 文件，提供台账读写、平台地址、校验规则等复用逻辑。
# 学习时先按分区认全"从哪来"，具体某个模块/函数在哪个阶段被用到，等走到对应函数再展开。
# ---------------------------------------------------------------------------

from __future__ import annotations

# —— 标准库：命令行参数、数据格式、数学、系统与文件操作 ——
import argparse  # 解析命令行开关（如 --date），见 parse_args()
import json  # 读写 JSON 文件（出图数据、清单、台账缓存）
import math  # 数学函数与常量（如 math.isfinite 判断数值是否有限）
import os  # 操作系统接口（环境变量、路径、进程相关）
import re  # 正则表达式（从带单位/带标记的文本中提取数字）
import shutil  # 高级文件操作（复制/删除目录树，如 shutil.rmtree）
import subprocess  # 启动外部子进程（调用 node / powershell 出图脚本）
import sys  # 解释器接口（sys.stdout、sys.exit 退出码）
import time as time_module  # 时间模块；起别名避免与下方 datetime.time 类重名
import traceback  # 获取并格式化异常堆栈（写错误日志用）
import zipfile  # 读写 .zip；.xlsx 本质是 zip 包，直接解包/改包用
import xml.etree.ElementTree as ET  # 解析/生成 XML；Excel 内部用 XML 存数据
from collections import defaultdict  # 字典变种：访问缺失键时用工厂函数自动建默认值
from datetime import date, datetime, time, timedelta, timezone  # 日期/时间/时区类型
from decimal import Decimal, ROUND_HALF_EVEN, ROUND_HALF_UP  # 精确十进制与舍入规则
from pathlib import Path  # 面向对象的路径类型：/ 拼接、.exists()/.mkdir() 等
from statistics import fmean, median  # 算术平均、中位数（质控历史基准用）
from typing import Any, Iterable, Sequence  # 类型标注辅助（仅提示，不影响运行）

# —— 第三方库：旧版Excel读取、图像处理、浏览器自动化 ——
import xlrd  # 读取旧版 .xls（平台下载的旧格式报表）
from PIL import Image  # Pillow 图像库：打开/裁剪 PNG 排名图
from playwright.sync_api import Frame, Page, TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright  # 微软浏览器自动化：模拟登录平台、点菜单、导出数据

# —— 项目内部模块：台账读写、平台地址、校验规则等复用逻辑 ——
# 说明：下面每个模块都在本项目其它 .py 中定义，本文件只"借用"其函数/常量。
# 括号内是它在本文件主流程中的角色；具体实现等走到对应阶段再进入该模块。
from platform_access_lock import AIR_PLATFORM, platform_locked
#   ↑ AIR_PLATFORM=空气质量平台标识；platform_locked=装饰器，给平台访问加锁防并发冲突
from pollutant_source_policy import (
    PREVIOUS_MONTH_RAW_THROUGH_DAY,       # 上月原始数据用到几号（决定原始/审核切换口径）
    split_reviewed_and_raw_periods,      # 把时间区间拆成"审核段/原始段"
)
from city_daily_ledger import (
    # 城市日均值台账：长期存储、Excel人工修正导入/导出、月度审核刷新等
    apply_excel_manual_overrides,        # 应用从 Excel 读入的人工修正值
    CityDailyLedgerError,                # 台账相关异常类
    export_excel_view as export_city_daily_ledger_excel,  # 导出台账 Excel 视图
    import_excel_manual_overrides,       # 从 Excel 导入人工修正
    load_ledger,                         # 加载台账
    materialize as materialize_city_daily_ledger,  # 物化/导出台账为可用数据
    merge_source as merge_city_daily_source,        # 合并数据源到台账
    missing_dates as missing_city_daily_dates,      # 查台账缺失日期
    monthly_review_refresh_required,     # 判断是否需要月度审核刷新
    record_completed_monthly_review,     # 记录已完成的月度审核
    save_ledger,                         # 保存台账
)

from generate_briefing import (
    # 简报生成模块：提供平台各页面地址、城市名映射、解析/下载工具（本文件大量复用）
    CITY_NAMES,                          # 城市名映射字典（构造 CITY_SET 用）
    DAILY_URL,                           # 城市日均值页面地址
    EXPECTED_NATIONAL_STATION_COUNT,     # 预期国控站数量（校验用）
    ROOT_URL,                            # 平台根地址
    SELECTOR_URL,                        # 站点选择页面地址
    BriefingError,                       # 简报/取数通用异常类
    download_city_daily_data,            # 下载城市日均值数据
    parse_exported_date,                 # 解析导出的日期文本
    parse_number,                        # 把文本解析为数值（基础解析工具）
)
from output_directory import open_output_directory  # 在资源管理器打开结果目录
from daily_official_validators import (
    # 官方导出数据的校验规则（剔沙报表、全省小时质控）
    DailyOfficialValidationError,
    validate_dust_reference_export,      # 校验剔沙参考数据导出
    validate_province_hourly_qc_export,  # 校验全省小时质控导出
)
from daily_ledger_only import (
    # 纯离线（ledger-only）出图所需的台账材料查询
    DailyLedgerOnlyError,
    dust_reference_query,                # 查询剔沙参考数据
    load_ledger_only_materials,          # 加载离线出图所需全部材料
)
from data_paths import (
    # 集中定义各种数据文件路径的模块（本文件直接引用这些路径常量）
    CITY_DAILY_LEDGER_PATH,              # 城市日值台账文件路径
    CITY_DAILY_MANUAL_OVERRIDES_PATH,    # 城市日值人工修正文件路径
    DAILY_LOCAL_CACHE_ROOT,              # 每日本地缓存根目录
    DAILY_OFFICIAL_CACHE_INDEX_PATH,     # 官方报表缓存索引路径
    FOUR_STATION_HOURLY_LEDGER_PATH,     # 四站小时值台账路径
)
from official_report_cache import OfficialReportCacheError, acquire_official_report
#   ↑ 官方报表缓存：acquire_official_report 获取（下载或读缓存）官方报表
from station_hourly_ledger import (
    # 站点小时值台账：四站小时数据的长期存储与导出
    StationHourlyLedgerError,
    acquire_four_station_hourly_window,  # 获取四站小时值窗口数据
    build_hourly_payload_from_ledger,    # 从台账构建小时数据 payload
    export_station_hourly_manual_workbook,  # 导出站点小时人工质控工作簿
    import_excel_manual_quality_actions,    # 导入 Excel 人工质控动作
    load_hourly_ledger,                  # 加载小时台账
)


PROJECT = Path(__file__).resolve().parent
STATE_PATH = PROJECT / "private" / "storage_state.json"
OUTPUT_ROOT = PROJECT / "每日图表归档"
DOWNLOAD_DIRECTORY_NAME = "下载数据"
CHART_RUNTIME = PROJECT / "chart_runtime"
BUILDER = CHART_RUNTIME / "update_original_template.mjs"
NATIVE_EXCEL_UPDATER = CHART_RUNTIME / "update_excel_native.ps1"
TEMPLATE_PATH = PROJECT / "templates" / "空气质量模板-hbk.xlsx"
SAMPLE_PAYLOAD = CHART_RUNTIME / "sample_payload.json"
ERROR_LOG = PROJECT / "private" / "last_daily_chart_error.txt"
DAILY_QC_CORRECTIONS_PATH = PROJECT / "每日图表人工质控修正.json"
DAILY_MANUAL_IMPORT_ROOT = PROJECT / "手工导入" / "每日五图"
SHANGHAI = timezone(timedelta(hours=8))

CITY_SET = set(CITY_NAMES.values())
ALL_AREAS = CITY_SET | {"江西省"}
TARGET_STATIONS = ("部陶研所", "老干部活动中心", "青少年活动中心", "兽医站")
POLLUTANTS = ("PM2.5", "PM10", "SO2", "NO2", "CO", "O3")

# 城市日值异常只作为“出图前拦截”，不自动改写平台数据。统计异常并不等于
# 监测无效；只有核对到站点小时原始记录、平台标记或运维记录后，才能剔除。
CITY_DAILY_QC_HISTORY_DAYS = 14
CITY_DAILY_QC_MIN_HISTORY = 7
CITY_DAILY_QC_RULES = {
    "pm25": {
        "label": "PM2.5",
        "minimum_jump": 15.0,
        "minimum_ratio": 2.5,
        "minimum_robust_z": 5.0,
    },
    "o3": {
        "label": "O3",
        "minimum_jump": 60.0,
        "minimum_ratio": 1.8,
        "minimum_robust_z": 5.0,
    },
    "aqi": {
        "label": "AQI",
        "minimum_jump": 45.0,
        "minimum_ratio": 1.8,
        "minimum_robust_z": 5.0,
    },
}

# 每日城市日值与全省国控站小时值的交叉质控。小时异常只产生复核提示和证据，
# 不阻断出图，不在程序内删除或改写任何城市日值。
STATION_HOURLY_QC_MIN_VALID_HOURS = 20
STATION_HOURLY_QC_DAILY_TOLERANCE = 1.0
STATION_HOURLY_QC_SPIKE_MINIMUM = 150.0
STATION_HOURLY_QC_SPIKE_JUMP = 100.0
STATION_HOURLY_QC_SPIKE_RATIO = 4.0
STATION_HOURLY_QC_EXTREME_VALUE = 1000.0

DUST_PARENT_LABELS = ("剔除沙尘浓度报表", "剔除沙尘报表")
DUST_CHILD_LABELS = ("剔除沙尘浓度报表",)
DUST_REPORT_LABELS = (
    "全省各设区市浓度及同比变化情况(剔除沙尘保留1位小数)",
    "全省各设区市浓度及同比变化情况（剔除沙尘保留1位小数）",
)
PRIOR_DUST_NS_TYPE = "2"
HOURLY_PARENT_LABELS = ("数据查询",)
HOURLY_CHILD_LABELS = ("站点",)
HOURLY_REPORT_LABELS = ("站点监测数据查询",)


# [BEGINNER-GUIDE] 类 DailyChartError
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class DailyChartError(RuntimeError):
    """可直接展示给非开发使用者的错误。"""


# [BEGINNER-GUIDE] 函数 previous_year_date()
# 作用：把某个日期映射到"上年同日"，用于同比查询（闰年2月29日特殊处理为2月28日）。
#       date.replace(year=...) 返回新 date（不改原值）；若年份减1后无此日（如2/29），
#       抛 ValueError，则回退为上年2月28日。
# 谁调用：build_live_payload（算 prior_target_date / prior_month_start）。
# 返回结果：上年同日（date）。
def previous_year_date(value: date) -> date:
    """映射到上年同日；闰年2月29日按上年2月28日处理。"""
    try:
        return value.replace(year=value.year - 1)
    except ValueError:
        return value.replace(year=value.year - 1, month=2, day=28)


# [BEGINNER-GUIDE] 函数 current_year_daily_periods()
# 作用：按项目"跨月口径规则"计算两个关键分界日期——
#       reviewed_end：本年"审核段"截止日（审核值用到哪天）；raw_start：本年"原始段"起始日。
#       规则（见 docstring）：本月恒用原始；每月1—9日上月整月也用原始，10日起上月用审核。
# 谁调用：build_live_payload（阶段前，算台账完整性检查区间）；也决定 materialize 时的口径。
# 输入：target_date 统计日；policy_date 口径判断日（默认=统计日）。
# 返回结果：元组 (reviewed_end 或 None, raw_start)。1月本年内无审核段时 reviewed_end 为 None。
def current_year_daily_periods(
    target_date: date,
    *,
    policy_date: date | None = None,
) -> tuple[date | None, date]:
    """计算本年城市日均审核段的截止日和原始段的起始日。

    本月始终使用原始；每月1—9日上月整月也使用原始，每月10日起
    上月及更早使用审核。1月份本年内没有审核段。
    """
    year_start = date(target_date.year, 1, 1)
    decision_date = policy_date or target_date
    target_month_start = target_date.replace(day=1)
    if (
        decision_date.year == target_date.year
        and decision_date.month == target_date.month
        and decision_date.day > PREVIOUS_MONTH_RAW_THROUGH_DAY
    ):
        raw_start = target_month_start
    else:
        raw_start = (target_month_start - timedelta(days=1)).replace(day=1)
    raw_start = max(year_start, raw_start)
    reviewed_end = raw_start - timedelta(days=1)
    return (reviewed_end if reviewed_end >= year_start else None), raw_start


# [BEGINNER-GUIDE] 函数 parse_args()
# 作用：用 argparse 登记并解析脚本支持的命令行开关（--date/--sample/--manual-screenshot 等），
#       得到 args 对象供 main()/run() 读取；并检查互斥开关组合（如 --ledger-only 与 --sample）。
# 谁调用：main()。
# 输入：argv 命令行参数列表；为 None 时 argparse 自动读取 sys.argv。
# 返回结果：argparse.Namespace（含 date、sample、manual_screenshot 等属性）。
def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成景德镇空气质量每日图表 Excel。")  # 创建解析工具，随后登记脚本支持的选项。
    # --date 指定统计日期；不填时由 run() 采用默认统计日。
    parser.add_argument(
        "--date",
        type=date.fromisoformat,
        help="统计日，格式 YYYY-MM-DD；默认使用北京时间昨天。",
    )
    # --report-date 指定汇报和归档日期，和统计日期分开设置。
    parser.add_argument(
        "--report-date",
        type=date.fromisoformat,
        help=(
            "汇报/归档日期，格式 YYYY-MM-DD；默认使用北京时间今天。"
            "只控制正式归档日期，不改变由--date指定的数据统计日。"
        ),
    )
    # --state 可以覆盖默认登录状态文件位置。
    parser.add_argument(
        "--state",
        type=Path,
        default=STATE_PATH,
        help="登录会话文件。",
    )
    # --output-root 可以覆盖每日结果的归档根目录。
    parser.add_argument(
        "--output-root",
        type=Path,
        default=OUTPUT_ROOT,
        help="按日归档的根目录。",
    )
    # 下方开关选项使用 store_true：命令中出现时，对应 args 属性为 True。
    parser.add_argument(
        "--show-browser",
        action="store_true",
        help="显示平台浏览器，便于首次联调。",
    )
    # --sample 使用本地样例数据，跳过在线平台取数。
    parser.add_argument(
        "--sample",
        action="store_true",
        help="不访问网站，使用项目内样例数据验证 Excel 模板。",
    )
    # --ledger-only 只根据本地台账和缓存准备图表数据。
    parser.add_argument(
        "--ledger-only",
        action="store_true",
        help=(
            "只从城市日值长期台账、Excel人工有效值、四站小时长期数据和"
            "精确同比缓存完全离线重新生成每日五图；缺失材料时直接报错。"
        ),
    )
    # --manual-screenshot 选择桌面 Excel 更新模板并导出图片。
    parser.add_argument(
        "--manual-screenshot",
        action="store_true",
        help=(
            "使用桌面版 Microsoft Excel 原生更新模板、完整重算并导出5张 PNG；"
            "保留上下标、原生图表尺寸和格式。"
        ),
    )
    # --download-only 只准备材料，不更新 Excel 或导出图片。
    parser.add_argument(
        "--download-only",
        action="store_true",
        help="只下载并整理每日五图所需数据，不更新Excel、不导出图片。",
    )
    # 此开关用于人工复核质控报警后允许继续生成。
    parser.add_argument(
        "--allow-daily-qc-alerts",
        action="store_true",
        help=(
            "人工复核并确认城市日值异常为真实过程后，允许继续出图；"
            "质控报告仍会保留。"
        ),
    )
    args = parser.parse_args(argv)  # argv=None 时，argparse 自动读取 Python 保存的 sys.argv。
    # 检查互相冲突的开关组合；有冲突就显示用法错误，不进入 run()。
    if args.ledger_only and args.sample:
        parser.error("--ledger-only不能与--sample同时使用。")
    if args.ledger_only and args.show_browser:
        parser.error("--ledger-only禁止使用--show-browser。")
    if args.ledger_only and args.download_only:
        parser.error("--ledger-only用于完整离线出图，不能与--download-only同时使用。")
    return args  # 把解析结果交给 main()，再由 main() 传给 run(args)。


# [BEGINNER-GUIDE] 函数 normalize_text()
# [BEGINNER-GUIDE] 函数 normalize_text()
# 作用：把平台报表里写法不统一的文本，规整成可比较的标准格式，供表头匹配/字段定位用。
#       例如把下标"₂"变"2"、全角括号"（）"变半角"()"、去掉空格换行、统一转大写，
#       这样"PM2.5"和"PM₂．５"之类的差异就能被当成同一个字段。
# 谁调用：parse_dust_accumulation、_filled_parent_headers、_find_header_row 等多个解析函数。
# 输入 value：任意对象（可能是数字、None、带单位字符串）。
#   str(value or "")  —— value 为 None 时用空串，再转成字符串；
#   .strip()          —— 去掉首尾空白；
#   连续 .replace()   —— 逐个替换下标/全角符号/换行/空格，均返回新字符串（不改原串，可链式调用）；
#   .upper()          —— 统一转大写。
# 返回结果：规整后的字符串。
def normalize_text(value: object) -> str:
    text = str(value or "").strip()
    return (
        text.replace("₂", "2")
        .replace("₃", "3")
        .replace("₅", "5")
        .replace("₁₀", "10")
        .replace("．", ".")
        .replace("（", "(")
        .replace("）", ")")
        .replace("：", ":")
        .replace("\n", "")
        .replace("\r", "")
        .replace(" ", "")
        .upper()
    )


# [BEGINNER-GUIDE] 函数 parse_flagged_number()
# 作用：把平台报表里"可能带标记/带单位"的数值文本解析成浮点数。
#       优先用 parse_number() 直接解析；失败时用正则从文本里"抠"出第一个数字。
# 谁调用：解析城市日均值/小时值的多个函数（作为兜底数值解析工具）。
# 输入 value：任意对象（字符串、数字、None）。
# 关键点：
#   parse_number(value)     —— 先尝试直接解析（来自 generate_briefing 模块）；
#   re.search(r"...", ...)  —— 正则匹配"带可选正负号的小数"；group(0) 取命中的整段；
#   float(...)              —— 转成浮点数；
#   math.isfinite(number)   —— 判断是否为有限数（排除 inf/nan），是才返回，否则返回 None。
# 返回结果：解析出的 float；解析失败或结果非有限数时返回 None。
def parse_flagged_number(value: object) -> float | None:
    direct = parse_number(value)
    if direct is not None:
        return direct
    matched = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", str(value or ""))
    if matched is None:
        return None
    number = float(matched.group(0))
    return number if math.isfinite(number) else None


def parse_hourly_heatmap_number(value: object) -> float | None:
    """只接受平台小时报表中的纯数值，任何带标值均按无效处理。

    与 parse_flagged_number 不同：这里不"剥离标记"强取数字，带标值（如 526(H)）
    一律返回 None，避免把非纯监测值伪装成普通数值进入最终图表。
    """
    return parse_number(value)


# [BEGINNER-GUIDE] 函数 read_xls_matrix()
# 作用：把旧版 .xls 报表整体读成一个"二维列表"（list[list[object]]），
#       外层是行、内层是该行各单元格的值，供后续按行/列定位字段。
# 谁调用：parse_dust_accumulation、parse_city_daily、parse_hourly 等解析函数。
# 输入 path：.xls 文件路径。
# 关键点：
#   xlrd.open_workbook(path, on_demand=True)  按需打开工作簿（省内存）；
#   workbook.sheet_by_index(0)                取第一个工作表；
#   sheet.row_values(index)                   取第 index 行的所有单元格值；
#   [ ... for index in range(sheet.nrows) ]   列表推导式，逐行收集，nrows 是总行数；
#   finally: workbook.release_resources()     无论是否出错都释放文件句柄。
# 返回结果：二维列表，每行一个 list。
# 外部行为：读取 .xls 文件（只读）。
def read_xls_matrix(path: Path) -> list[list[object]]:
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_index(0)
        return [sheet.row_values(index) for index in range(sheet.nrows)]
    finally:
        workbook.release_resources()


# [BEGINNER-GUIDE] 函数 _filled_parent_headers()
# 作用：处理 Excel 表头里的"合并单元格"问题。表头常常是"PM2.5"这类大类名只写在
#       第一个单元格、右边连续若干列是空白（合并单元格只在左上角有值）。
#       本函数把空白格用"左边最近的非空值"向下填充，得到每列对应的完整父表头。
# 谁调用：parse_dust_accumulation()。
# 输入 row：一行表头（list）。
# 关键点：
#   last 变量记住"当前已遇到的最新非空表头"；
#   遍历每个单元格：normalize_text 规整后若非空，就更新 last；然后把 last 加入结果。
#   因此空单元格会沿用上一个非空的 last。
# 返回结果：与输入等长的 list，每个元素是该列对应的父表头文本。
def _filled_parent_headers(row: Sequence[object]) -> list[str]:
    result: list[str] = []
    last = ""
    for item in row:
        current = normalize_text(item)
        if current:
            last = current
        result.append(last)
    return result


# [BEGINNER-GUIDE] 函数 parse_dust_accumulation()
# 位置：解析辅助函数。被 build_payload_from_prepared_daily_data() 调用，用于读取"剔沙同比报表"。
# 作用：从平台导出的 .xls 剔沙报表中，提取"景德镇/全省的 PM2.5 和优良天数"的
#       基础值（本年）与对比值（上年同期），供计算同比变化。
# 输入 path：剔沙报表文件路径（prior_year_dust_path 或 prior_month_dust_path）。
# 关键步骤：
#   1) read_xls_matrix 把 .xls 读成二维列表（每行是一个 list）；
#   2) 扫描相邻两行，找到"表头行"（含 PM2.5、优良天数）和"子表头行"（含 基础值/对比值）；
#   3) _filled_parent_headers 把合并单元格的表头向下填充；find_column 定位各字段列号；
#   4) 逐行读取，提取各城市的基础值/对比值，整理成字典列表。
# 返回结果：list[dict]，每个 dict 是一条城市记录（含 PM2.5/优良天数 的本年与上年值）。
# 外部行为：读取 .xls 文件。
def parse_dust_accumulation(path: Path) -> list[dict[str, float | int | str]]:
    """解析剔沙同比报表中的 PM2.5 和优良率基础值/对比值。"""
    matrix = read_xls_matrix(path)
    # 步骤1：扫描相邻两行，定位"表头行"和"子表头行"——表头行含 PM2.5、优良天数，
    #        子表头行含 基础值/对比值，二者相邻出现才算找到。
    header_index = None
    subheader_index = None
    for index in range(len(matrix) - 1):
        parent = [normalize_text(value) for value in matrix[index]]
        child = [normalize_text(value) for value in matrix[index + 1]]
        if (
            any("PM2.5" in value for value in parent)
            and any("优良天数" in value for value in parent)
            and "基础值" in child
            and "对比值" in child
        ):
            header_index = index
            subheader_index = index + 1
            break
    if header_index is None or subheader_index is None:
        raise DailyChartError(f"无法识别剔沙报表表头：{path.name}")

    # 步骤2：把合并单元格的表头向下填充（_filled_parent_headers），子表头逐格规整，
    #        得到"父表头列表"和"子表头列表"，供下面定位列号。
    parents = _filled_parent_headers(matrix[header_index])
    children = [normalize_text(value) for value in matrix[subheader_index]]

    # 内部工具 find_column()：在剔沙报表表头里定位"父表头含 parent_key、且子表头等于
    # child_key"的列号（如 PM2.5/基础值）。必须恰好唯一匹配，否则抛错。
    def find_column(parent_key: str, child_key: str) -> int:
        matches = [
            index
            for index, (parent, child) in enumerate(zip(parents, children))
            if parent_key in parent and child_key == child
        ]
        if len(matches) != 1:
            raise DailyChartError(
                f"剔沙报表字段“{parent_key}/{child_key}”数量为 {len(matches)}，应为1。"
            )
        return matches[0]

    # 步骤3：定位 PM2.5 和优良天数的"基础值(本年)/对比值(上年)"四列。
    pm25_current_index = find_column("PM2.5", "基础值")
    pm25_prior_index = find_column("PM2.5", "对比值")
    good_current_index = find_column("优良天数", "基础值")
    good_prior_index = find_column("优良天数", "对比值")

    # 步骤4：从子表头之后逐行读取各城市数据，提取四个值，去重并校验完整性。
    rows: list[dict[str, float | int | str]] = []
    seen: set[str] = set()
    for row in matrix[subheader_index + 1 :]:
        city = str(row[0]).strip() if row else ""
        if city not in ALL_AREAS:
            continue
        if city in seen:
            raise DailyChartError(f"剔沙报表中“{city}”出现重复。")
        seen.add(city)
        required_values = [
            parse_flagged_number(row[pm25_current_index]),
            parse_flagged_number(row[pm25_prior_index]),
            parse_flagged_number(row[good_current_index]),
            parse_flagged_number(row[good_prior_index]),
        ]
        if any(value is None for value in required_values):
            raise DailyChartError(f"剔沙报表中“{city}”的 PM2.5 或优良率不是有效数值。")
        rows.append(
            {
                "city": city,
                "pm25_current": required_values[0],
                "pm25_prior": required_values[1],
                "good_current": required_values[2],
                "good_prior": required_values[3],
                "pollution_days": 0,
            }
        )
    # 步骤5：校验是否覆盖了所有地区（ALL_AREAS），缺了就抛错。
    missing = sorted(ALL_AREAS - seen)
    if missing:
        raise DailyChartError(f"剔沙报表缺少地区：{'、'.join(missing)}。")
    return rows


# [BEGINNER-GUIDE] 函数 _find_header_row()
# 作用：在平台报表前 20 行内定位"表头行"——即同时包含所有必需字段名的那一行。
#       报表表头位置不固定（前面可能有标题/说明行），所以要扫描而非写死行号。
# 谁调用：parse_city_daily、parse_hourly、parse_partial_hourly 等解析函数。
# 输入：matrix 报表二维列表；required 必需字段名（如 ("日期","PM2.5","O3","AQI")）。
# 关键点：normalize_text 规整每格后，用 all(any(key in value ...) for key in required)
#         判断"每个必需字段名都出现在本行某格中"；命中即返回行号与规整后的表头。
# 返回结果：元组 (表头行号, 规整后的表头列表)；找不到则抛 DailyChartError。
def _find_header_row(
    matrix: Sequence[Sequence[object]], required: Sequence[str]
) -> tuple[int, list[str]]:
    for index, row in enumerate(matrix[:20]):
        normalized = [normalize_text(value) for value in row]
        if all(any(key in value for value in normalized) for key in required):
            return index, normalized
    raise DailyChartError(f"Excel 表头缺少字段：{'、'.join(required)}。")


# [BEGINNER-GUIDE] 函数 _column_index()
# 作用：根据字段名在表头里定位"列号"，供后续按列取值。支持多种别名写法
#       （如同时传 ("城市代码","城市")，任一匹配即可）。
# 谁调用：parse_city_daily、parse_hourly、parse_partial_hourly 等。
# 输入：headers 规整后的表头列表；keys 候选字段名。
# 关键点：列表推导式找出"任一 key 等于表头、或包含在表头中"的列号，取第一个。
# 返回结果：列号（int）；找不到则抛 DailyChartError。
def _column_index(headers: Sequence[str], keys: Sequence[str]) -> int:
    matches = [
        index
        for index, header in enumerate(headers)
        if any(key == header or key in header for key in keys)
    ]
    if not matches:
        raise DailyChartError(f"Excel 中找不到字段：{'/'.join(keys)}。")
    return matches[0]


# [BEGINNER-GUIDE] 函数 parse_city_daily()
# 作用：把平台导出的"城市日均值"报表（.xls）解析成结构化数据：
#       城市 → 日期 → {pm25, o3, aqi} 三层字典，作为城市日值台账的来源。
# 谁调用：build_live_payload() 阶段3（parse_city_daily([raw_path])）。
# 输入 paths：一个或多个报表文件路径；后出现的文件覆盖同一城市同一天（合并多份导出）。
# 关键步骤：
#   1) read_xls_matrix 读成二维表；_find_header_row 定位表头；_column_index 定位各字段列；
#   2) 逐行读数据：识别城市名（把城市代码/简称映射到 CITY_NAMES 全称，或"江西省/全省合计"归并）；
#   3) parse_exported_date 解析日期；parse_flagged_number 解析 pm25/o3/aqi 三个数值；
#   4) 写入 result[城市][日期]。
# 返回结果：dict[城市][日期] = {pm25, o3, aqi}（值可能为 None 表示缺数）。
# 外部行为：读取 .xls 文件。
def parse_city_daily(
    paths: Iterable[Path],
) -> dict[str, dict[date, dict[str, float | None]]]:
    """合并城市日均导出；后出现的文件覆盖同一城市同一天。"""
    # result 用 defaultdict(dict)：首次访问某城市时自动创建空 dict，省去手动判断。
    result: dict[str, dict[date, dict[str, float | None]]] = defaultdict(dict)
    # 步骤1：逐个文件解析；后出现的文件覆盖同城市同一天（实现"多份导出合并"）。
    for path in paths:
        matrix = read_xls_matrix(path)
        header_index, headers = _find_header_row(
            matrix, ("日期", "PM2.5", "O3", "AQI")
        )
        # 步骤2：定位 城市/日期/PM2.5/O3/AQI 五列的列号。
        city_index = _column_index(headers, ("城市代码", "城市"))
        date_index = _column_index(headers, ("日期",))
        pm25_index = _column_index(headers, ("PM2.5",))
        o3_index = _column_index(headers, ("O3", "O3_8H"))
        aqi_index = _column_index(headers, ("AQI",))

        # 步骤3：逐行读数据。先跳过"列号超出该行长度"的残缺行。
        for row in matrix[header_index + 1 :]:
            if max(city_index, date_index, pm25_index, o3_index, aqi_index) >= len(row):
                continue
            # 步骤4：识别城市名——城市代码/简称映射到 CITY_NAMES 全称，
            #        "江西省/全省合计"归并为"江西省"，否则尝试从行首四格里找匹配。
            city_token = str(row[city_index]).strip().removesuffix(".0")
            if city_token in CITY_NAMES:
                city = CITY_NAMES[city_token]
            elif city_token in CITY_SET:
                city = city_token
            elif city_token in {"江西省", "全省合计"}:
                city = "江西省"
            else:
                # 某些导出同时有"城市代码"和"城市"两列，尝试全行识别。
                city = next(
                    (str(value).strip() for value in row[:4] if str(value).strip() in CITY_SET),
                    "",
                )
                if not city and any(
                    str(value).strip() in {"江西省", "全省合计"} for value in row[:4]
                ):
                    city = "江西省"
            # 步骤5：解析日期，识别不出城市或日期则跳过该行。
            observation_date = parse_exported_date(row[date_index])
            if not city or observation_date is None:
                continue
            # 步骤6：解析三个污染物值，写入 result[城市][日期]。
            result[city][observation_date] = {
                "pm25": parse_flagged_number(row[pm25_index]),
                "o3": parse_flagged_number(row[o3_index]),
                "aqi": parse_flagged_number(row[aqi_index]),
            }
    return result


# [BEGINNER-GUIDE] 函数 apply_city_daily_quality_corrections()
# 作用：读取"人工质控修正文件"(每日图表人工质控修正.json)，把已由小时原始值核实过的
#       修正应用到 daily 里对应城市/日期/污染物上，并严格核对原值是否匹配。
#       只应用统计年份内、且不晚于统计日的修正。
# 谁调用：build_payload_from_prepared_daily_data()。
# 输入：daily 城市日均数据（会被原地修改）；target_date 统计日；corrections_path 修正文件。
# 返回结果：已应用的修正列表（每个 dict 带 status 说明是否匹配原值）。
# 外部行为：读取修正 JSON 文件。
def apply_city_daily_quality_corrections(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
    corrections_path: Path = DAILY_QC_CORRECTIONS_PATH,
    start_date: date | None = None,
) -> list[dict[str, object]]:
    """应用已经由小时原始值核实的人工质控修正，并严格核对原值。"""

    if not corrections_path.is_file():
        return []
    payload = json.loads(corrections_path.read_text(encoding="utf-8"))
    applied: list[dict[str, object]] = []
    for item in payload.get("corrections", []):
        correction_date = date.fromisoformat(str(item["date"]))
        # 当前年份已确认的历史修正必须持续进入后续累计计算；未来日期和
        # 其他年份不属于本次载荷，直接跳过。
        if correction_date.year != target_date.year or correction_date > target_date:
            continue
        # 周图只准备当前日历窗口；窗口之前的历史修正与本次七图无关。
        # 每日图不传 start_date，仍保持从年初累计应用的原行为。
        if start_date is not None and correction_date < start_date:
            continue
        city = str(item["city"])
        pollutant = str(item["pollutant"])
        expected_original = float(item["original_value"])
        accepted_originals = {
            float(value)
            for value in item.get("accepted_original_values", [expected_original])
        }
        corrected = float(item["corrected_value"])
        record = daily.get(city, {}).get(correction_date)
        if record is None or pollutant not in record:
            raise DailyChartError(
                f"人工质控修正找不到对应数据：{city}/{correction_date}/{pollutant}。"
            )
        actual = record[pollutant]
        if actual is None:
            raise DailyChartError(
                f"人工质控修正对应原值为空：{city}/{correction_date}/{pollutant}。"
            )
        if not any(
            math.isclose(float(actual), candidate, abs_tol=1e-9)
            for candidate in accepted_originals
        ):
            if math.isclose(float(actual), corrected, abs_tol=1e-9):
                status = "source_already_corrected"
            else:
                raise DailyChartError(
                    f"人工质控修正原值不一致：{city}/{correction_date}/{pollutant}，"
                    f"配置期望{expected_original}，平台实际{actual}。"
                )
        else:
            record[pollutant] = corrected
            status = (
                "applied"
                if math.isclose(float(actual), expected_original, abs_tol=1e-9)
                else "applied_over_reviewed_revision"
            )
        applied.append(
            {
                **item,
                "status": status,
                "corrections_file": str(corrections_path.resolve()),
            }
        )
    return applied


# [BEGINNER-GUIDE] 函数 assess_city_daily_quality()
# 作用：出图前质控——用"统计日前 N 天的稳健基线"筛查当天城市日值是否异常抬升。
#       注意：本函数"只报警、不改数据"（automatic_exclusion=False），异常由人工复核。
# 谁调用：build_payload_from_prepared_daily_data()。
# 输入：daily 城市日均数据；target_date 统计日。
# 关键算法（对每个城市、每个受控指标 PM2.5/O3/AQI）：
#   1) 取统计日前 CITY_DAILY_QC_HISTORY_DAYS(=14) 天、且至少有 MIN_HISTORY(=7) 天历史；
#   2) 基线=历史中位数 median；MAD=各值到基线距离的中位数（稳健离散度）；
#   3) 计算三项：jump(绝对增量)、ratio(倍数)、robust_z(稳健Z分数=jump/(1.4826*MAD))；
#   4) 三项同时超过 CITY_DAILY_QC_RULES 里的阈值才判定"异常报警"。
# 返回结果：质控结果字典，含 status(blocked/passed)、alert_count、alerts、checks、policy。
# 外部行为：无（纯内存计算）。
def assess_city_daily_quality(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
) -> dict[str, object]:
    """用近期稳健基线筛查统计日城市日值的异常抬升。

    同时满足绝对增量、倍数和稳健 Z 分数才报警，避免把正常污染过程仅因
    环比上升就误判为无效。MAD 为 0 时仍要求满足前两项硬阈值。此函数只
    报警，不修改任何原始值。
    """

    # 步骤1：确定历史窗口起点 = 统计日前 14 天，并准备 alerts/checks 两个结果列表。
    history_start = target_date - timedelta(days=CITY_DAILY_QC_HISTORY_DAYS)
    alerts: list[dict[str, object]] = []
    checks: list[dict[str, object]] = []
    # 步骤2：遍历每个城市。
    for city in CITY_NAMES.values():
        city_daily = daily.get(city, {})
        current = city_daily.get(target_date)
        if current is None:
            continue
        # 步骤3：遍历每个受控指标（PM2.5/O3/AQI），值缺失或 <=0 则跳过。
        for pollutant, rule in CITY_DAILY_QC_RULES.items():
            raw_value = current.get(pollutant)
            if raw_value is None or float(raw_value) <= 0:
                continue
            # 步骤4：取该城市统计日前 14 天内、该指标的有效正值作为"历史基线样本"。
            history = [
                float(record[pollutant])
                for day, record in city_daily.items()
                if history_start <= day < target_date
                and record.get(pollutant) is not None
                and float(record[pollutant]) > 0
            ]
            # 步骤5：历史不足 7 天则不做质控（样本太少不可靠）。
            if len(history) < CITY_DAILY_QC_MIN_HISTORY:
                continue
            # 步骤6：算基线(历史中位数)和 MAD(各值到基线距离的中位数，稳健离散度)。
            baseline = float(median(history))
            mad = float(median(abs(value - baseline) for value in history))
            # 步骤7：算三个指标——jump(绝对增量)、ratio(倍数)、robust_z(稳健Z分数)。
            value = float(raw_value)
            jump = value - baseline
            ratio = value / baseline if baseline > 0 else math.inf
            robust_z = jump / (1.4826 * mad) if mad > 0 else None
            # 步骤8：三项同时超阈值才判定"异常"（避免正常污染过程被误判）。
            triggered = (
                jump >= float(rule["minimum_jump"])
                and ratio >= float(rule["minimum_ratio"])
                and (
                    robust_z is None
                    or robust_z >= float(rule["minimum_robust_z"])
                )
            )
            # 步骤9：记录本次检查结果（无论是否触发都记入 checks）。
            check = {
                "city": city,
                "date": target_date.isoformat(),
                "pollutant": str(rule["label"]),
                "value": value,
                "history_start": history_start.isoformat(),
                "history_end": (target_date - timedelta(days=1)).isoformat(),
                "history_count": len(history),
                "history_median": baseline,
                "history_mad": mad,
                "increase_from_median": jump,
                "ratio_to_median": round(ratio, 3),
                "robust_z": round(robust_z, 3) if robust_z is not None else None,
                "triggered": triggered,
            }
            checks.append(check)
            # 步骤10：触发异常则追加到 alerts（附建议动作，供人工复核）。
            if triggered:
                alerts.append(
                    {
                        **check,
                        "severity": "blocking",
                        "recommended_action": (
                            "核对该市国控站小时原始值、平台质控标记和运维记录；"
                            "确认无效后由数据源修正或按确认口径重算，确认真实后再放行。"
                        ),
                    }
                )

    # 步骤11：汇总结果——有报警则 status=blocked，否则 passed。
    return {
        "status": "blocked" if alerts else "passed",
        "target_date": target_date.isoformat(),
        "policy": {
            "history_days": CITY_DAILY_QC_HISTORY_DAYS,
            "minimum_history_days": CITY_DAILY_QC_MIN_HISTORY,
            "method": "近期中位数+MAD稳健筛查；绝对增量、倍数、稳健Z分数同时超阈值",
            "automatic_exclusion": False,
            "rules": CITY_DAILY_QC_RULES,
        },
        "alert_count": len(alerts),
        "alerts": alerts,
        "checks": checks,
    }


# [BEGINNER-GUIDE] 函数 write_city_daily_quality_control()
# 用途：同时保存机器可读记录和便于业务人员查看的中文摘要。
# [BEGINNER-GUIDE] 函数 write_city_daily_quality_control()
# 作用：把城市日值质控结果同时落盘成两份：机器可读 JSON + 面向业务人员的中文 txt。
# 谁调用：build_payload_from_prepared_daily_data()。
# 返回结果：元组 (json路径, txt路径)。
def write_city_daily_quality_control(
    run_dir: Path,
    report: dict[str, object],
) -> tuple[Path, Path]:
    """同时保存机器可读记录和便于业务人员查看的中文摘要。"""

    json_path = run_dir / "城市日值出图前质控记录.json"
    text_path = run_dir / "城市日值出图前质控结果.txt"
    json_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    alerts = list(report.get("alerts", []))
    status_labels = {
        "passed": "通过",
        "passed_after_correction": "已应用核实修正并通过",
        "blocked": "需人工复核，已拦截出图",
        "allowed_after_review": "发现异常，已由人工复核放行",
        "review_required_but_output_allowed": "发现异常，仅提示复核，不影响出图",
        "not_run_in_ledger_only_offline_mode": "离线重生成，不重复执行全省小时交叉质控",
    }
    lines = [
        "城市日值出图前质控结果",
        f"统计日：{report['target_date']}",
        f"状态：{status_labels.get(str(report.get('status')), str(report.get('status')))}",
        "说明：统计异常不等于监测无效，程序不会自动删除平台原始值。",
    ]
    for item in report.get("applied_corrections", []):
        before = item.get(
            "original_value",
            item.get("value_before_excel_override", item.get("source_value")),
        )
        after = item.get("corrected_value", item.get("confirmed_value"))
        reason = item.get(
            "reason", item.get("note", "年度Excel台账人工有效值")
        )
        lines.extend(
            [
                "",
                (
                    f"已修正：{item['city']} {item['pollutant']} "
                    f"{before} → {after}"
                ),
                f"依据：{reason}",
            ]
        )
    for item in alerts:
        lines.extend(
            [
                "",
                f"{item['city']} {item['pollutant']}：{item['value']}",
                (
                    f"近{item['history_count']}日中位数 {item['history_median']}，"
                    f"增加 {item['increase_from_median']}，"
                    f"为中位数的 {item['ratio_to_median']} 倍，"
                    f"稳健Z分数 {item['robust_z']}。"
                ),
                f"建议：{item['recommended_action']}",
            ]
        )
    text_path.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return json_path, text_path


# [BEGINNER-GUIDE] 函数 apply_pollution_days()
# 作用：给累计行(rows)补上"污染天数"字段——统计区间内 AQI>100 的天数。
#       省级"江西省"的污染天数 = 11 个设区市污染天数之和（沿用原模板口径）。
# 谁调用：build_accumulation_rows_from_daily（计算累计行时）。
# 输入：rows 累计行列表（会被原地修改）；daily 城市日均数据；start_date/end_date 区间。
# 返回结果：无（直接修改传入的 rows 里每个 dict 的 pollution_days）。
def apply_pollution_days(
    rows: list[dict[str, float | int | str]],
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    start_date: date,
    end_date: date,
) -> None:
    city_pollution_days: dict[str, int] = {}
    for row in rows:
        city = str(row["city"])
        if city == "江西省":
            continue
        values = [
            record["aqi"]
            for day, record in daily.get(city, {}).items()
            if start_date <= day <= end_date and record["aqi"] is not None
        ]
        pollution_days = sum(float(value) > 100 for value in values)
        row["pollution_days"] = pollution_days
        city_pollution_days[city] = pollution_days
    province = next((row for row in rows if row["city"] == "江西省"), None)
    if province is not None:
        # 原模板“江西省”污染天数为11个设区市污染天数之和，不是省级日历天数。
        province["pollution_days"] = sum(city_pollution_days.values())


# [BEGINNER-GUIDE] 函数 apply_prior_good_rates_from_dust()
# 作用：把"新标准剔沙报表"里上年同期的优良率(good_current)写进累计行的 good_prior 列，
#       使"优良率同比"与剔除沙尘、新标准两个口径保持一致。
# 谁调用：build_accumulation_rows_from_daily（累计行生成后）。
# 输入：rows 累计行（原地修改）；prior_new_standard_rows 剔沙报表解析结果。
# 返回结果：无；缺少地区时抛 DailyChartError。
def apply_prior_good_rates_from_dust(
    rows: list[dict[str, float | int | str]],
    prior_new_standard_rows: list[dict[str, float | int | str]],
) -> None:
    """把新标准剔沙累计报表的本期优良率写入上年同期列。

    上年同期区间使用 ``NsType=2`` 单独查询。优良率取报表的
    ``good_current``，以同时满足“新标准”和“剔除沙尘”两个口径。
    """
    prior_by_city = {
        str(row["city"]): row for row in prior_new_standard_rows
    }
    expected = ALL_AREAS
    missing = sorted(expected - set(prior_by_city))
    if missing:
        raise DailyChartError(
            f"新标准剔沙累计报表缺少地区：{'、'.join(missing)}。"
        )
    for row in rows:
        city = str(row["city"])
        row["good_prior"] = float(prior_by_city[city]["good_current"])


# [BEGINNER-GUIDE] 函数 _round_one_half_up()
# 作用：把 Decimal 数值按 Excel ROUND(...,1) 的"四舍五入"规则修约到 1 位小数。
#       quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)：精确到 0.1，遇 .5 向上进位。
# 谁调用：_percentage_change_one、_difference_one 等同比/差值计算。
# 返回结果：修约后的 float。与 _round_pm25_mean 的"五成双"规则相对，注意区分。
def _round_one_half_up(value: Decimal) -> float:
    """模拟 Excel ROUND(..., 1) 的五入规则。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


# [BEGINNER-GUIDE] 函数 _round_pm25_mean()
# 作用：复现原模板 PM2.5 均值的"四舍六入五成双"修约（ROUND_HALF_EVEN：.5 时进位到最近的偶数）。
#       这是 PM2.5 均值专门采用的舍入规则，与上面 _round_one_half_up 的"四舍五入"不同。
# 谁调用：build_accumulation_rows_from_daily 内计算 PM2.5 均值。
# 返回结果：修约后的 float。
def _round_pm25_mean(value: Decimal) -> float:
    """复现原模板 PM2.5 均值的“五成双”修约公式。"""
    return float(value.quantize(Decimal("0.1"), rounding=ROUND_HALF_EVEN))


# [BEGINNER-GUIDE] 函数 _percentage_change_one()
# 作用：用"已显示的一位小数"计算同比变化率(%)，并按 Excel 规则保留 1 位。
#       公式：(本年 / 上年 - 1) × 100；对比值为 0 时抛错（不能除以 0）。
# 谁调用：build_accumulation_rows_from_daily 内计算各指标同比。
# 返回结果：同比变化率（float，百分数数值，如 -3.5 表示下降 3.5%）。
def _percentage_change_one(current: float, prior: float) -> float:
    """使用已显示的一位小数计算同比，并按 Excel 规则保留1位。"""
    current_decimal = Decimal(str(current))
    prior_decimal = Decimal(str(prior))
    if prior_decimal == 0:
        raise DailyChartError("同比对比值不能为0。")
    value = (current_decimal / prior_decimal - Decimal("1")) * Decimal("100")
    return _round_one_half_up(value)


# [BEGINNER-GUIDE] 函数 _difference_one()
# 作用：计算两项一位小数指标的差值，并按 Excel 规则保留 1 位。
# 谁调用：build_accumulation_rows_from_daily 内计算本年与上年差值。
# 返回结果：差值（float）。
def _difference_one(current: float, prior: float) -> float:
    """计算两项一位小数指标的差值，并按 Excel 规则保留1位。"""
    return _round_one_half_up(Decimal(str(current)) - Decimal(str(prior)))


# [BEGINNER-GUIDE] 函数 build_accumulation_rows_from_daily()
# 作用：为每个城市计算"年累计/月累计"指标行，是出图数据里 year.rows / month.rows 的来源。
#       复现原 Excel 模板的累计计算口径，保证程序结果与模板一致。
# 谁调用：build_payload_from_prepared_daily_data()（对年、月各调一次）。
# 输入：daily 城市日均数据；prior_new_standard_rows 上年同期剔沙报表解析结果（作同比基准）；
#       start_date/end_date 累计区间（年=年初~统计日，月=月初~统计日）。
# 关键口径（见 docstring）：
#   PM2.5 本年 = 区间内日均有效值(>0)的算术平均，按"四舍六入五成双"修约到1位；
#   优良率 = AQI<=100 的天数 / 区间日历天数；污染天数 = AQI>100 的天数；
#   上年同期用剔沙报表"基础值"，与本年为同一评价标准。
# 返回结果：list[dict]，每个 dict 是一个城市的累计行（含 pm25/优良率/同比变化等）。
# 外部行为：无（纯计算）；缺日期/缺地区时抛 DailyChartError。
def build_accumulation_rows_from_daily(
    daily: dict[str, dict[date, dict[str, float | None]]],
    prior_new_standard_rows: list[dict[str, float | int | str]],
    *,
    start_date: date,
    end_date: date,
) -> list[dict[str, float | int | str]]:
    """复现原 Excel 的累计表计算链。

    当前期：
    - PM2.5 为城市日均有效值（>0）的算术平均，按五成双修约至1位；
    - 优良率为 AQI<=100 的天数除以区间日历天数；
    - 污染天数为 AQI>100 的天数。

    上年同期：
    - 使用新标准剔沙审核报表的“基础值”，与本年保持同一评价标准。

    “daily”应已经由台账按审核段和原始段物化；每月1—9日原始段
    从上月1日开始，每月10日起从本月1日开始。
    """
    # 步骤1：校验区间合法（结束不早于开始）。
    if end_date < start_date:
        raise DailyChartError("累计统计结束日期不能早于开始日期。")

    # 步骤2：把上年同期剔沙报表按城市建索引，校验是否覆盖所有城市。
    prior_by_city = {
        str(row["city"]): row for row in prior_new_standard_rows
    }
    missing_prior = sorted(set(CITY_NAMES.values()) - set(prior_by_city))
    if missing_prior:
        raise DailyChartError(
            f"上年同期新标准剔沙报表缺少地区：{'、'.join(missing_prior)}。"
        )

    # 步骤3：算出区间内每一天（expected_dates），供后面逐天统计。
    day_count = (end_date - start_date).days + 1
    expected_dates = [
        start_date + timedelta(days=offset) for offset in range(day_count)
    ]
    rows: list[dict[str, float | int | str]] = []

    # 步骤4：逐城市计算累计指标。
    for city in CITY_NAMES.values():
        city_daily = daily.get(city, {})
        # 4.1 校验该城市在区间内每天都数据完整，缺了就抛错。
        missing_dates = [day for day in expected_dates if day not in city_daily]
        if missing_dates:
            sample = "、".join(day.isoformat() for day in missing_dates[:3])
            suffix = "等" if len(missing_dates) > 3 else ""
            raise DailyChartError(
                f"{city}在累计区间缺少城市日均数据：{sample}{suffix}。"
            )

        # 4.2 逐天累加：PM2.5 有效正值收集起来算均值；AQI<=100 记优良天，AQI>100 记污染天。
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

        # 4.3 若区间内没有任何有效 PM2.5 值则抛错（无法算均值）。
        if not pm25_values:
            raise DailyChartError(
                f"{city}在 {start_date} 至 {end_date} 没有有效 PM2.5 日均值。"
            )

        # 4.4 计算本年 PM2.5 均值(用 Decimal 精确求和再平均)和优良率(优良天数/日历天数)。
        pm25_mean = sum(pm25_values, Decimal("0")) / Decimal(len(pm25_values))
        good_rate = Decimal(good_days) * Decimal("100") / Decimal(day_count)
        # 4.5 取上年同期剔沙报表里的 PM2.5 基础值/优良天数对比值，无效则抛错。
        prior = prior_by_city[city]
        prior_pm25 = parse_flagged_number(prior.get("pm25_current"))
        prior_good = parse_flagged_number(prior.get("good_current"))
        if prior_pm25 is None or prior_good is None:
            raise DailyChartError(
                f"上年同期新标准剔沙报表中“{city}”的数据无效。"
            )

        # 4.6 按模板舍入规则修约本年值，并计算同比变化率/差值。
        current_pm25 = _round_pm25_mean(pm25_mean)
        prior_pm25_value = float(prior_pm25)
        current_good = _round_one_half_up(good_rate)
        prior_good_value = float(prior_good)
        # 4.7 组装该城市的累计行。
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


# [BEGINNER-GUIDE] 函数 build_jingdezhen_ganzhou_pm25_difference()
# 作用：复现原模板 Q4 公式——"景德镇市 PM2.5 年累计总量 - 赣州市 PM2.5 年累计总量"。
#       把两市区间内有效日均 PM2.5 逐日累加（用 Decimal 精确求和），再相减。
# 谁调用：build_payload_from_prepared_daily_data()。
# 返回结果：含 start_date/end_date/jingdezhen_total/ganzhou_total/difference 的字典。
def build_jingdezhen_ganzhou_pm25_difference(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    start_date: date,
    end_date: date,
) -> dict[str, object]:
    """复现模板 Q4：景德镇年累计 PM2.5 总量减赣州累计总量。"""
    totals: dict[str, Decimal] = {}
    # 步骤1：分别对景德镇、赣州两市，逐日累加区间内有效 PM2.5 值（Decimal 精确求和）。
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

    # 内部工具 number()：把 Decimal 变成"整数则返回 int、否则返回 float"，便于 JSON 展示。
    def number(value: Decimal) -> int | float:
        integral = value.to_integral_value()
        return int(integral) if value == integral else float(value)

    # 步骤2：景德镇累计总量减赣州累计总量，得到差值，连同两端总量一起返回。
    difference = totals["景德镇市"] - totals["赣州市"]
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "formula": "景德镇市PM2.5年累计总量-赣州市PM2.5年累计总量",
        "jingdezhen_total": number(totals["景德镇市"]),
        "ganzhou_total": number(totals["赣州市"]),
        "difference": number(difference),
    }


# [BEGINNER-GUIDE] 函数 write_jingdezhen_ganzhou_pm25_difference()
# 作用：把"景德镇-赣州 PM2.5 累计差值"结果写成一份可读的 txt 报告，归档到 run_dir。
# 谁调用：run()（写出图数据后）。
# 输入：run_dir 归档目录；payload 出图数据字典（从中取差值结果）。
# 返回结果：写出的 txt 路径；payload 里没有差值结果时返回 None。
def write_jingdezhen_ganzhou_pm25_difference(
    run_dir: Path,
    payload: dict[str, object],
) -> Path | None:
    comparison = payload.get("jingdezhen_ganzhou_pm25_difference")
    if not isinstance(comparison, dict):
        return None
    periods = payload.get("current_year_daily_periods", {})
    if not isinstance(periods, dict):
        periods = {}
    reviewed = (
        f"{periods.get('reviewed_start')}至{periods.get('reviewed_end')}"
        if periods.get("reviewed_start") and periods.get("reviewed_end")
        else "无"
    )
    raw = f"{periods.get('raw_start')}至{periods.get('raw_end')}"
    difference = float(comparison["difference"])
    direction = (
        "景德镇市累计总量高于赣州市"
        if difference > 0
        else "景德镇市累计总量低于赣州市"
        if difference < 0
        else "两市累计总量相同"
    )
    end_date = str(comparison["end_date"])
    daily_rows = payload.get("daily", {}).get("rows", [])
    jingdezhen_daily = next(
        (
            row
            for row in daily_rows
            if isinstance(row, dict) and row.get("city") == "景德镇市"
        ),
        None,
    )
    aqi = jingdezhen_daily.get("aqi") if jingdezhen_daily else None
    path = run_dir / f"景德镇与赣州PM2.5累计差值_{end_date}.txt"
    path.write_text(
        "\n".join(
            [
                "景德镇市与赣州市PM2.5年累计总量差值",
                f"统计区间：{comparison['start_date']}至{end_date}",
                f"审核数据段：{reviewed}",
                f"原始数据段：{raw}",
                f"景德镇市PM2.5累计总量：{comparison['jingdezhen_total']}",
                f"赣州市PM2.5累计总量：{comparison['ganzhou_total']}",
                f"差值（景德镇市-赣州市）：{comparison['difference']}",
                f"含义：{direction}",
                "",
                "补充材料：",
                f"{end_date}景德镇市AQI：{aqi if aqi is not None else '缺失'}",
                "公式来源：原空气质量Excel模板“年累计月累计结果”工作表Q4。",
            ]
        )
        + "\n",
        encoding="utf-8-sig",
    )
    return path


# [BEGINNER-GUIDE] 函数 build_daily_rows()
# 作用：为每个城市生成"统计日当天"的一行数据（city/pm25/o3/aqi），是出图数据里
#       daily.rows 的来源，用于当日排名与展示。
# 谁调用：build_payload_from_prepared_daily_data()。
# 输入：daily 城市日均数据；target_date 统计日。
# 关键点：对 CITY_NAMES 里每个城市，取 target_date 当天的 pm25/o3/aqi；
#         任一缺失就抛 DailyChartError（当日数据必须完整才能出图）。
# 返回结果：list[dict]，每个 dict 是一个城市的当日行。
# 外部行为：无（纯计算）。
def build_daily_rows(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
) -> list[dict[str, float | str]]:
    rows: list[dict[str, float | str]] = []
    # 遍历每个城市，取 target_date 当天的 pm25/o3/aqi；三项任一缺失即抛错（当日必须完整）。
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


# [BEGINNER-GUIDE] 函数 parse_hourly_time()
# 作用：把小时报表里的"时间"单元格文本解析成 datetime（日期+小时）。
#       例如 "2026-10-29 13:00" 这类文本，用正则提取前 4 个数字作为 年月日时。
# 谁调用：parse_hourly、parse_partial_hourly。
# 输入 value：时间文本（可能是字符串或其它）。
# 关键点：re.findall(r"\d+", ...) 取出所有连续数字；不足 4 个或构造 datetime 失败则返回 None。
# 返回结果：datetime；解析失败返回 None。
def parse_hourly_time(value: object) -> datetime | None:
    # 用正则取出文本里所有连续数字（如 "2026-10-29 13:00" → [2026,10,29,13,0]）。
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    # 至少要有 年/月/日/时 四个数字才够构造 datetime。
    if len(parts) < 4:
        return None
    try:
        # 取前四个数字作为 年、月、日、时 构造 datetime（忽略分钟/秒）。
        return datetime(parts[0], parts[1], parts[2], parts[3])
    except ValueError:
        return None


# [BEGINNER-GUIDE] 函数 parse_hourly()
# 作用：解析景德镇四国控站的"站点小时值"报表，得到结构化的
#       污染物 → 站点 → 时刻 → 数值 四层字典，供热力图使用。
# 谁调用：旧版小时数据解析路径（parse_partial_hourly 是其变体）。
# 输入：path 小时报表文件；start_date/end_date 小时窗口（应为统计日01时至次日07时，共31小时）。
# 关键点：
#   1) 定位 站点/时间/6 项污染物 的列；
#   2) 校验窗口正好是 31 小时（01:00~次日07:00），否则抛错；
#   3) 逐行读：只保留 TARGET_STATIONS 四个站、且时刻在 expected 内的记录；
#   4) 数值用 parse_hourly_heatmap_number（只接受纯数值，带标值如 526(H) 一律留空）。
# 返回结果：dict[污染物][站点][时刻] = 数值(可为 None)。
# 外部行为：读取 .xls 文件。
def parse_hourly(
    path: Path,
    *,
    start_date: date,
    end_date: date,
) -> dict[str, object]:
    # 步骤1：读报表、定位表头，并找到 站点/时间/6项污染物 的列号。
    matrix = read_xls_matrix(path)
    header_index, headers = _find_header_row(
        matrix, ("站点", "时间", "PM2.5", "PM10", "SO2", "NO2", "CO", "O3")
    )
    station_index = _column_index(headers, ("站点",))
    time_index = _column_index(headers, ("时间",))
    pollutant_indexes = {
        "PM2.5": _column_index(headers, ("PM2.5",)),
        "PM10": _column_index(headers, ("PM10",)),
        "SO2": _column_index(headers, ("SO2",)),
        "NO2": _column_index(headers, ("NO2",)),
        "CO": _column_index(headers, ("CO",)),
        "O3": _column_index(headers, ("O3",)),
    }
    # 步骤2：构造期望的 31 个时刻（统计日01时 ~ 次日07时），并校验窗口正确。
    expected = [
        datetime.combine(start_date, time(hour=1)) + timedelta(hours=index)
        for index in range(31)
    ]
    if expected[-1] != datetime.combine(end_date, time(hour=7)):
        raise DailyChartError("小时窗口必须为统计日01时至次日07时。")

    # 步骤3：准备四层结构 污染物→站点→时刻→值（全初始化为空 dict）。
    values: dict[str, dict[str, dict[datetime, float | None]]] = {
        pollutant: {station: {} for station in TARGET_STATIONS}
        for pollutant in POLLUTANTS
    }
    # 步骤4：逐行读数据——只保留 TARGET_STATIONS 四个站、且时刻在 expected 内的记录。
    for row in matrix[header_index + 1 :]:
        if max(station_index, time_index, *pollutant_indexes.values()) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_hourly_time(row[time_index])
        if station not in TARGET_STATIONS or observation_time not in expected:
            continue
        # 步骤5：逐污染物填值——同一时刻重复出现即抛错；带标值（如 526(H)）一律留空。
        for pollutant, column in pollutant_indexes.items():
            if observation_time in values[pollutant][station]:
                raise DailyChartError(f"{station}/{pollutant}/{observation_time} 出现重复小时值。")
            # 小时热力图沿用模板原有的简单质控：只有纯数值有效。
            # 526(H)、18.6(TSL)、5(PM) 等任何带标值都必须留空，
            # 不能剥掉标记后伪装成普通监测值进入最终 Excel/PNG。
            values[pollutant][station][observation_time] = (
                parse_hourly_heatmap_number(row[column])
            )

    # 步骤6：按污染物整理成列表结构，校验每个站每个污染物都覆盖了全部 31 小时，缺了就抛错。
    pollutants: dict[str, list[dict[str, object]]] = {}
    for pollutant in POLLUTANTS:
        records = []
        for station in TARGET_STATIONS:
            missing = [item for item in expected if item not in values[pollutant][station]]
            if missing:
                raise DailyChartError(
                    f"{station}/{pollutant} 缺少 {len(missing)} 个小时，"
                    f"首个缺失为 {missing[0]:%Y-%m-%d %H}:00。"
                )
            records.append(
                {
                    "station": station,
                    "values": [values[pollutant][station][item] for item in expected],
                }
            )
        pollutants[pollutant] = records

    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "stations": list(TARGET_STATIONS),
        "hours": [{"time": item.isoformat(), "label": f"{item:%H}时"} for item in expected],
        "pollutants": pollutants,
        "source": "站点监测数据查询／小时值／景德镇四个十五五国控站",
    }


# [BEGINNER-GUIDE] 函数 parse_partial_hourly()
# 作用：计算"预测模型"使用的当日临时污染物代理值（非正式日均值）。
#       PM2.5 取 01 时至最新共同小时的城市均值；O3 用 8 小时滑动均值（或上午更新时
#       用最长连续窗口）。用于给预测模型补充"当天已经形成"的信息。
# 谁调用：预测相关流程（非每日五图主路线，此处仅说明用途）。
# 输入：path 小时报表；observation_date 观测日；cutoff_hour 截止时次等参数。
# 返回结果：含 PM2.5/O3 代理值的字典。
# 外部行为：读取 .xls 文件。
def parse_partial_hourly(
    path: Path,
    *,
    observation_date: date,
    cutoff_hour: int = 17,
    minimum_valid_stations: int = 3,
    minimum_valid_hours: int = 12,
    allow_short_o3_window: bool = False,
    quality_control_path: Path | None = None,
) -> dict[str, object]:
    """计算预测使用的当日临时污染物状态代理值。

    PM2.5是01时至实际最新共同小时的城市小时均值之均值；O3先按小时
    计算城市均值。17时基准要求完整连续8小时滑动均值；上午更新在实际
    可用小时不足8个时使用最长连续窗口，并明确记录窗口长度。它们都不是
    正式日均值，只用于给预测模型补充当天已经形成的信息。
    """
    minimum_cutoff_hour = 1 if allow_short_o3_window else 8
    if not minimum_cutoff_hour <= cutoff_hour <= 23:
        raise DailyChartError(
            f"小时临近值截止时次必须在{minimum_cutoff_hour:02d}—23时之间。"
        )
    if not 1 <= minimum_valid_stations <= len(TARGET_STATIONS):
        raise DailyChartError("小时临近值的最少有效站点数设置无效。")
    if not 1 <= minimum_valid_hours <= cutoff_hour:
        raise DailyChartError("小时临近值的最少有效小时数设置无效。")

    matrix = read_xls_matrix(path)
    header_index, headers = _find_header_row(
        matrix, ("站点", "时间", "PM2.5", "O3")
    )
    station_index = _column_index(headers, ("站点",))
    time_index = _column_index(headers, ("时间",))
    pollutant_indexes = {
        "PM2.5": _column_index(headers, ("PM2.5",)),
        "O3": _column_index(headers, ("O3",)),
    }
    expected = [
        datetime.combine(observation_date, time(hour=hour))
        for hour in range(1, cutoff_hour + 1)
    ]
    expected_set = set(expected)
    station_values: dict[str, dict[datetime, dict[str, float | None]]] = {
        station: {} for station in TARGET_STATIONS
    }
    rejected_flagged_values: list[dict[str, object]] = []
    for row in matrix[header_index + 1 :]:
        if max(station_index, time_index, *pollutant_indexes.values()) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_hourly_time(row[time_index])
        if station not in station_values or observation_time not in expected_set:
            continue
        if observation_time in station_values[station]:
            raise DailyChartError(f"{station}/{observation_time} 出现重复小时记录。")
        parsed_values: dict[str, float | None] = {}
        for pollutant, column in pollutant_indexes.items():
            raw_value = row[column]
            # 预测输入只接受纯数值。任何带括号、字母、星号等标记的值
            # 均按无效处理，禁止截取标记前数字参与城市均值。
            parsed = parse_hourly_heatmap_number(raw_value)
            parsed_values[pollutant] = parsed
            raw_text = str(raw_value or "").strip()
            if parsed is None and raw_text and re.search(r"\d", raw_text):
                rejected_flagged_values.append({
                    "date": observation_time.date().isoformat(),
                    "hour": observation_time.hour,
                    "time": observation_time.isoformat(),
                    "station": station,
                    "pollutant": pollutant,
                    "raw_value": raw_text,
                    "reason": "带字符或标记，预测输入仅接受纯数值",
                })
        station_values[station][observation_time] = parsed_values

    city_hourly: list[dict[str, object]] = []
    for observation_time in expected:
        row: dict[str, object] = {"time": observation_time.isoformat()}
        for pollutant in pollutant_indexes:
            values = [
                float(station_values[station][observation_time][pollutant])
                for station in TARGET_STATIONS
                if observation_time in station_values[station]
                and station_values[station][observation_time][pollutant] is not None
            ]
            row[pollutant] = fmean(values) if len(values) >= minimum_valid_stations else None
            row[f"{pollutant}_valid_stations"] = len(values)
        city_hourly.append(row)

    quality_control = {
        "numeric_policy": "PM2.5和O3只接受纯数值；带括号、字母、星号等标记值按无效剔除",
        "minimum_valid_stations_per_pollutant_hour": minimum_valid_stations,
        "minimum_valid_hours": minimum_valid_hours,
        "rejected_flagged_count": len(rejected_flagged_values),
        "rejected_flagged_values": rejected_flagged_values,
        "invalid_city_hours": [
            {
                "time": row["time"],
                "PM2.5_valid_stations": row["PM2.5_valid_stations"],
                "O3_valid_stations": row["O3_valid_stations"],
            }
            for row in city_hourly
            if row["PM2.5"] is None or row["O3"] is None
        ],
    }
    if quality_control_path is not None:
        quality_control_path.parent.mkdir(parents=True, exist_ok=True)
        quality_control_path.write_text(
            json.dumps(quality_control, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )

    complete = [
        row for row in city_hourly
        if row["PM2.5"] is not None and row["O3"] is not None
    ]
    if not complete:
        raise DailyChartError("当日小时报表没有形成PM2.5和O3共同有效的城市小时值。")
    latest_time = datetime.fromisoformat(str(complete[-1]["time"]))
    if latest_time.hour < cutoff_hour - 1:
        raise DailyChartError(
            f"平台小时数据只更新到{latest_time.hour:02d}时，尚不足以进行{cutoff_hour:02d}时预测。"
        )

    usable = [
        row for row in city_hourly
        if datetime.fromisoformat(str(row["time"])) <= latest_time
    ]
    pm25_values = [float(row["PM2.5"]) for row in usable if row["PM2.5"] is not None]
    if len(pm25_values) < minimum_valid_hours:
        context = "上午临时状态" if allow_short_o3_window else "17时临近值"
        raise DailyChartError(
            f"当日PM2.5有效城市小时值只有{len(pm25_values)}个，"
            f"少于{context}要求的{minimum_valid_hours}个。"
        )

    o3_by_time = {
        datetime.fromisoformat(str(row["time"])): float(row["O3"])
        for row in usable if row["O3"] is not None
    }
    o3_window_hours = 8
    if allow_short_o3_window:
        # 上午可能尚未形成8个完整小时。此时只使用从01时起已经实际形成的
        # 最长连续窗口，并把真实窗口长度写入审计，绝不伪装成正式8小时值。
        o3_window_hours = min(8, latest_time.hour)
    o3_windows: list[dict[str, object]] = []
    for end_time in sorted(o3_by_time):
        window_times = [
            end_time - timedelta(hours=offset)
            for offset in range(o3_window_hours - 1, -1, -1)
        ]
        if any(item not in o3_by_time for item in window_times):
            continue
        value = fmean(o3_by_time[item] for item in window_times)
        o3_windows.append({
            "start": window_times[0].isoformat(),
            "end": end_time.isoformat(),
            "hours": o3_window_hours,
            "value": value,
        })
    if not o3_windows:
        raise DailyChartError(
            f"当日O3没有形成连续{o3_window_hours}小时城市均值，不能计算临时状态代理值。"
        )
    maximum_o3_window = max(o3_windows, key=lambda item: float(item["value"]))

    return {
        "observation_date": observation_date.isoformat(),
        "requested_cutoff_hour": cutoff_hour,
        "actual_latest_hour": latest_time.hour,
        "minimum_valid_stations": minimum_valid_stations,
        "pm25_partial_mean": round(fmean(pm25_values), 3),
        "pm25_valid_hours": len(pm25_values),
        "o3_partial_max_8h": round(float(maximum_o3_window["value"]), 3),
        "o3_proxy_window_hours": o3_window_hours,
        "o3_proxy_is_full_8h": o3_window_hours == 8,
        "o3_max_8h_window": maximum_o3_window,
        "city_hourly": usable,
        "quality_control": quality_control,
        "source": "站点监测数据查询／原始小时值／景德镇四个十五五国控站",
        "status": (
            "临时代理值，不是正式日均值，不写入历史训练数据"
            if o3_window_hours == 8 else
            f"上午临时代理值；O3使用连续{o3_window_hours}小时窗口，"
            "不是正式8小时值或日均值，不写入历史训练数据"
        ),
    }


# [BEGINNER-GUIDE] 函数 _visible_locator()
# 作用：在页面（或 iframe）里找到"文本完全匹配、且当前可见"的元素定位器。
#       用正则 ^\s*文本\s*$ 做全字匹配，遍历同名元素，返回第一个可见者。
# 谁调用：_click_first_text（点菜单时用）。
# 返回结果：可见的 Locator；找不到返回 None。
def _visible_locator(scope: Page | Frame, text: str):
    locator = scope.get_by_text(re.compile(rf"^\s*{re.escape(text)}\s*$"))
    for index in range(locator.count()):
        candidate = locator.nth(index)
        try:
            if candidate.is_visible():
                return candidate
        except Exception:
            continue
    return None


# [BEGINNER-GUIDE] 函数 _click_first_text()
# 作用：点击页面上第一个匹配给定菜单文字（labels 里任一）的可见元素。
#       是"按菜单文字逐级点入平台报表"的核心动作。20 秒内轮询重试，
#       主页面和所有 iframe 都找；找不到才抛错。
# 谁调用：download_text_report 内的 open_report_from_navigation 等。
# 返回结果：实际点中的 label 文本。
def _click_first_text(page: Page, labels: Sequence[str]) -> str:
    deadline = datetime.now().timestamp() + 20
    while datetime.now().timestamp() < deadline:
        fallback = None
        fallback_label = ""
        for label in labels:
            for scope in [page, *page.frames]:
                locator = scope.get_by_text(re.compile(rf"^\s*{re.escape(label)}\s*$"))
                if fallback is None and locator.count():
                    fallback = locator.first
                    fallback_label = label
                candidate = _visible_locator(scope, label)
                if candidate is not None:
                    try:
                        candidate.click(timeout=4_000)
                    except Exception:
                        candidate.click(force=True)
                    page.wait_for_timeout(1_200)
                    return label
        if fallback is not None:
            # 旧式 iframe 页有时会把可见标签报告为不可见；force 点击精确文本仍可触发选项卡。
            try:
                fallback.click(timeout=4_000)
            except Exception:
                fallback.click(force=True)
            page.wait_for_timeout(1_200)
            return fallback_label
        page.wait_for_timeout(300)
    raise DailyChartError(f"平台页面找不到菜单：{' / '.join(labels)}。")


# [BEGINNER-GUIDE] 函数 _report_scopes()
# 作用：收集"所有可能承载报表的作用域"= 主页面 + 所有 iframe（frame）。
#       平台报表常嵌在 iframe 里，所以点菜单/找控件时要逐个 iframe 找。
# 谁调用：_click_first_text、_find_report_scope、_click_comparison_report_tab 等。
# 返回结果：list[Page|Frame]。
def _report_scopes(page: Page) -> list[Page | Frame]:
    return [page, *[frame for frame in page.frames if frame != page.main_frame]]


# [BEGINNER-GUIDE] 函数 _find_report_scope()
# 作用：在所有作用域里找到"报表查询页"所在的 frame：判定条件是同时存在
#       开始日期(#sdtDate)、结束日期(#edtDate)和"导出Excel"(#btnExportExcel)控件。
# 谁调用：download_text_report（打开报表页后定位真正承载报表的 iframe）。
# 返回结果：Page|Frame（找到的报表作用域）；超时抛 DailyChartError。
def _find_report_scope(
    page: Page,
    preferred_url_fragment: str | None = None,
    require_compare_dates: bool = False,
    timeout_seconds: float = 20,
) -> Page | Frame:
    deadline = datetime.now().timestamp() + timeout_seconds
    while datetime.now().timestamp() < deadline:
        scopes = _report_scopes(page)
        if preferred_url_fragment:
            scopes.sort(
                key=lambda scope: preferred_url_fragment not in str(scope.url)
            )
        for scope in scopes:
            start_field = scope.locator("#sdtDate")
            end_field = scope.locator("#edtDate")
            compare_ready = (
                not require_compare_dates
                or (
                    scope.locator("#sdtCompareDate").count()
                    and scope.locator("#edtCompareDate").count()
                    and scope.locator("#sdtCompareDate").first.is_visible()
                    and scope.locator("#edtCompareDate").first.is_visible()
                )
            )
            if (
                scope.locator("#btnExportExcel, #btnExport").count()
                and start_field.count()
                and end_field.count()
                and start_field.first.is_visible()
                and end_field.first.is_visible()
                and compare_ready
                and (
                    not preferred_url_fragment
                    or preferred_url_fragment in str(scope.url)
                )
            ):
                return scope
        page.wait_for_timeout(500)
    raise DailyChartError("报表页面没有出现日期和“导出Excel”控件。")


# [BEGINNER-GUIDE] 函数 _click_comparison_report_tab()
# 作用：点击县区"同比比较报表"页签，并校验其四个日期字段（本期+比较期）就绪。
#       平台可能隐藏重复页签，所以要逐个尝试可见的精确匹配项，直到真正激活
#       带"本期/比较期"日期范围的比较报表。
# 谁调用：download_text_report（当报表名含"同比"时，用本函数代替普通点菜单）。
# 返回结果：找到的比较报表作用域（Page|Frame）。
def _click_comparison_report_tab(
    page: Page, labels: Sequence[str]
) -> Page | Frame:
    """Click the exact county comparison tab and verify its four date fields.

    The county report frame initially opens on a monthly concentration tab.  The
    platform may keep hidden duplicate tab labels in the DOM, so merely finding
    matching text is insufficient: every visible exact match is tried until the
    comparison report with current-period and comparison-period date ranges is
    actually active.
    """
    deadline = datetime.now().timestamp() + 25
    candidates: list[tuple[Any, str | None]] = []
    while datetime.now().timestamp() < deadline and not candidates:
        for label in labels:
            pattern = re.compile(rf"^\s*{re.escape(label)}\s*$")
            for scope in _report_scopes(page):
                # 当前县区报表用 span.tab-item[key] 控制一组懒加载 iframe。
                # 先限定真实页签元素，避免名称相近的正文或隐藏副本被当作页签。
                locator = scope.locator("span.tab-item[key]").filter(
                    has_text=pattern
                )
                if not locator.count():
                    # 兼容仍使用普通文字链接的旧报表页。
                    locator = scope.get_by_text(pattern)
                for index in range(locator.count()):
                    candidate = locator.nth(index)
                    try:
                        if candidate.is_visible():
                            candidates.append(
                                (candidate, candidate.get_attribute("key"))
                            )
                    except Exception:
                        continue
        if not candidates:
            page.wait_for_timeout(300)

    if candidates:
        last_error: DailyChartError | None = None
        for candidate, report_key in candidates:
            if report_key:
                # 标签文字会先于页签插件和默认子报表完成初始化。此时直接
                # click() 虽不报错，却不会触发目标 iframe 导航。等待任一
                # 已激活子报表同时出现查询/导出控件，作为页签宿主可交互的
                # 明确信号；不依赖固定 sleep，也不靠重复点击碰运气。
                host_ready = False
                while datetime.now().timestamp() < deadline:
                    for current_scope in _report_scopes(page):
                        try:
                            if (
                                current_scope.locator("#btnSearch").count()
                                and current_scope.locator(
                                    "#btnExportExcel, #btnExport"
                                ).count()
                            ):
                                host_ready = True
                                break
                        except Exception:
                            continue
                    if host_ready:
                        break
                    page.wait_for_timeout(250)
                if not host_ready:
                    raise DailyChartError(
                        "县区报表页签已经显示，但默认子报表尚未完成初始化。"
                    )

            candidate.scroll_into_view_if_needed()
            try:
                candidate.click(timeout=4_000)
            except Exception:
                candidate.click(force=True)

            # 点击会把对应的懒加载 iframe 从 about:blank 导航到
            # /Page/<key>。只点击一次并等待这个明确的目标 iframe 就绪；
            # 旧逻辑每4秒重复点击，平台响应较慢时会不断重置 iframe。
            preferred_fragment = (
                f"/Page/{report_key}" if report_key else None
            )
            remaining = max(1.0, deadline - datetime.now().timestamp())
            try:
                return _find_report_scope(
                    page,
                    preferred_url_fragment=preferred_fragment,
                    require_compare_dates=True,
                    timeout_seconds=remaining,
                )
            except DailyChartError as error:
                last_error = error
                # 已经进入目标路由却仍没有完整表单，继续点击其他相似
                # 元素没有意义，也会掩盖真正的子页加载/服务端错误。
                if preferred_fragment and any(
                    preferred_fragment in str(scope.url)
                    for scope in _report_scopes(page)
                ):
                    raise DailyChartError(
                        "区县同比报表子页已加载，但没有同时出现本期日期、"
                        "同期日期、查询和导出控件。"
                    ) from error
        raise DailyChartError(
            "已找到区县同比报表标签，但点击后没有进入对应的报表子页。"
        ) from last_error
    raise DailyChartError(f"平台页面找不到菜单：{' / '.join(labels)}。")


# [BEGINNER-GUIDE] 函数 _select_hourly_tab()
# 作用：把站点查询页切到"小时值"报表 tab（key=tabHourQuery），
#       并等待 /Page/StationSearchHourQuery 这个 iframe 真正加载出来，
#       避免误用仍留在页面中的五分钟值 iframe。
# 谁调用：download_text_report（select_hourly=True 时）。
# 返回结果：无（None）；切换失败抛 DailyChartError。
def _select_hourly_tab(page: Page) -> None:
    """精确切换到小时值 iframe，避免误用仍留在页面中的五分钟值 iframe。"""
    deadline = datetime.now().timestamp() + 20
    while datetime.now().timestamp() < deadline:
        for scope in _report_scopes(page):
            tab = scope.locator('[key="tabHourQuery"]')
            if tab.count() and tab.first.is_visible():
                tab.first.click()
                hourly_deadline = datetime.now().timestamp() + 20
                while datetime.now().timestamp() < hourly_deadline:
                    if any(
                        "/Page/StationSearchHourQuery" in frame.url
                        for frame in page.frames
                    ):
                        return
                    page.wait_for_timeout(300)
                raise DailyChartError("已点击“小时值”，但小时值报表没有加载。")
        page.wait_for_timeout(300)
    raise DailyChartError("平台页面找不到“小时值”选项卡。")


# [BEGINNER-GUIDE] 函数 _select_daily_tab()
# 作用：把站点查询页切到"日均值"报表 tab（key=tabDayQuery），
#       并等待 /Page/StationSearchDayQuery 这个 iframe 加载完成。
# 谁调用：download_text_report（select_daily=True 时）。
# 返回结果：无（None）；切换失败抛 DailyChartError。
def _select_daily_tab(page: Page) -> None:
    """Switch the station query page to the daily-value report."""
    deadline = datetime.now().timestamp() + 20
    while datetime.now().timestamp() < deadline:
        for scope in _report_scopes(page):
            tab = scope.locator('[key="tabDayQuery"]')
            if not tab.count():
                tab = scope.get_by_text(re.compile(r"^\s*日均值\s*$"))
            if tab.count() and tab.first.is_visible():
                tab.first.click()
                daily_deadline = datetime.now().timestamp() + 20
                while datetime.now().timestamp() < daily_deadline:
                    if any(
                        "/Page/StationSearchDayQuery" in frame.url
                        for frame in page.frames
                    ):
                        return
                    page.wait_for_timeout(300)
                raise DailyChartError(
                    "已点击“日均值”，但站点日均值报表没有加载。"
                )
        page.wait_for_timeout(300)
    raise DailyChartError("平台页面找不到“日均值”选项卡。")


# [BEGINNER-GUIDE] 函数 _set_hidden()
# 作用：向页面上"隐藏表单域"(input[name=...])写入值并触发 change 事件。
#       平台有些查询参数放在隐藏 input 里，普通 fill 无法直接填，需用
#       JS 设置 value 并派发事件让页面感知到。
# 谁调用：_query_and_export（填写报表的隐藏查询字段）。
# 返回结果：无；副作用是修改页面表单状态。
def _set_hidden(scope: Page | Frame, name: str, value: str) -> None:
    locator = scope.locator(f'input[name="{name}"]')
    if locator.count():
        locator.first.evaluate(
            """(element, newValue) => {
                element.value = newValue;
                element.dispatchEvent(new Event('change', {bubbles: true}));
            }""",
            value,
        )


# [BEGINNER-GUIDE] 函数 _fill_if_present()
# 作用：若页面存在指定选择器(selector)的输入框，就向第一个填入 value；
#       不存在则静默跳过（不报错）。用于填平台表单里"可能有也可能没有"的字段。
# 谁调用：_query_and_export。
# 返回结果：无；副作用是填写表单。
def _fill_if_present(scope: Page | Frame, selector: str, value: str) -> None:
    locator = scope.locator(selector)
    if locator.count():
        locator.first.fill(value)


# [BEGINNER-GUIDE] 函数 _wait_for_report_idle()
# 作用：等待平台报表"查询完成"——检测加载遮罩(.blockUI/.blockMsg)或"正在处理请求"
#       提示是否消失。给查询阶段最多 4 分钟（大范围查询人工操作也常需约1分钟），
#       避免把正常计算误判为失败。
# 谁调用：_query_and_export（点击查询/导出后等待）。
# 返回结果：无；超时抛 DailyChartError。
def _wait_for_report_idle(page: Page, scope: Page | Frame) -> None:
    page.wait_for_timeout(500)
    # 大范围查询在该内网平台上人工操作也常需约1分钟。查询和导出分别
    # 计时，给查询阶段4分钟，避免把仍在正常计算误判为失败。
    deadline = time_module.monotonic() + 240
    while time_module.monotonic() < deadline:
        busy = False
        for current_scope in (scope, page):
            try:
                if current_scope.locator(".blockUI:visible, .blockMsg:visible").count():
                    busy = True
                    break
                processing = current_scope.get_by_text(re.compile(r"正在处理请求"))
                if any(
                    processing.nth(index).is_visible()
                    for index in range(processing.count())
                ):
                    busy = True
                    break
            except Exception:
                continue
        if not busy:
            page.wait_for_timeout(300)
            return
        page.wait_for_timeout(300)
    raise DailyChartError("平台查询超过4分钟仍未完成。")


# [BEGINNER-GUIDE] 函数 _set_station_fields()
# 作用：把"站点代码"和"站点名称"（各自用逗号连接的字符串）写入报表的
#       #StationCode / #StationCode_Text 两个字段，并用 JS 触发 change 事件，
#       让平台按指定站点查询（如景德镇四站或全省国控站）。
# 谁调用：_query_and_export。
# 返回结果：无；字段缺失抛 DailyChartError。
def _set_station_fields(
    scope: Page | Frame, station_codes: Sequence[str], station_names: Sequence[str]
) -> None:
    code_value = ",".join(station_codes)
    name_value = ",".join(station_names)
    for selector, value in [
        ("#StationCode", code_value),
        ("#StationCode_Text", name_value),
    ]:
        locator = scope.locator(selector)
        if not locator.count():
            raise DailyChartError(f"平台报表缺少站点字段 {selector}。")
        locator.first.evaluate(
            """(element, newValue) => {
                element.value = newValue;
                element.dispatchEvent(new Event('change', {bubbles: true}));
            }""",
            value,
        )


# [BEGINNER-GUIDE] 函数 _query_and_export()
# 作用：在已定位的报表页(scope)上：填起止日期（含同比对比日期、站点、口径等）→
#       校验表单已生效 → 点击查询 → 等待完成 → 导出文件到 output_path。
#       这是"从平台真正导出数据文件"的最后一环。
# 谁调用：download_text_report（末尾）。
# 输入：scope 报表作用域；start_date/end_date 查询区间；verity_state 审核口径(0原始/1审核)；
#       ns_type 报表类型；station_codes/names 站点；hourly_window 是否小时窗口。
# 返回结果：output_path（导出的文件路径）。
# 外部行为：填表单、触发事件、点击查询/导出、等待下载；缺失控件或日期未生效即抛错。
def _query_and_export(
    *,
    page: Page,
    scope: Page | Frame,
    output_path: Path,
    start_date: date,
    end_date: date,
    verity_state: str,
    station_codes: Sequence[str] | None = None,
    station_names: Sequence[str] | None = None,
    ns_type: str | None = None,
    hourly_window: bool = False,
    hourly_start_hour: int = 1,
    hourly_end_hour: int = 7,
) -> Path:
    if hourly_window and not (
        0 <= hourly_start_hour <= 23 and 0 <= hourly_end_hour <= 23
    ):
        raise DailyChartError("小时报表起止时次必须在00—23时之间。")
    start_value = (
        f"{start_date.isoformat()} {hourly_start_hour:02d}:00"
        if hourly_window else start_date.isoformat()
    )
    end_value = (
        f"{end_date.isoformat()} {hourly_end_hour:02d}:00"
        if hourly_window else end_date.isoformat()
    )
    # 这个旧平台的日期控件不仅读取输入框 value，还依赖 change/blur 事件
    # 更新内部查询参数。只调用 fill() 时，界面看似已改日期，点击查询却偶尔
    # 又按默认日期执行。显式触发事件，保证手工输入与自动输入走同一条路径。
    date_values = [("#sdtDate", start_value), ("#edtDate", end_value)]
    compare_start = (
        f"{start_date.year - 1:04d}-{start_date.month:02d}-{start_date.day:02d}"
    )
    compare_end = (
        f"{end_date.year - 1:04d}-{end_date.month:02d}-{end_date.day:02d}"
    )
    compare_fields = (
        scope.locator("#sdtCompareDate").count(),
        scope.locator("#edtCompareDate").count(),
    )
    if any(compare_fields) and not all(compare_fields):
        raise DailyChartError("同比报表的同期起止日期控件不完整。")
    if all(compare_fields):
        date_values.extend(
            [
                ("#sdtCompareDate", compare_start),
                ("#edtCompareDate", compare_end),
            ]
        )

    for selector, value in date_values:
        field = scope.locator(selector)
        field.fill(value)
        field.dispatch_event("input")
        field.dispatch_event("change")
        field.evaluate("element => element.blur()")
    _set_hidden(scope, "VerityState", verity_state)
    if ns_type is not None:
        _set_hidden(scope, "NsType", ns_type)
    if station_codes is not None and station_names is not None:
        _set_station_fields(scope, station_codes, station_names)

    # 日均值 iframe 的旧脚本会在控件已经可见后继续做一次异步初始化，
    # 偶尔把刚写入的日期和站点恢复成默认值。稍等后再核验，避免导出
    # “文件名正确、内容却是今天全省站点”的错误文件。
    page.wait_for_timeout(800)

    # 先在提交查询前核验表单。部分平台页面在查询完成后会把顶部日期框和
    # 站点框恢复为默认值，但下方结果表实际仍是刚刚提交的查询结果；若在
    # 查询后检查这些输入框，会把正确结果误判成失败。下载内容随后还会由
    # 调用方按实际日期、站点和完整天数再次校验。
    if not scope.locator("#sdtDate").input_value().startswith(start_value):
        raise DailyChartError("平台未接受起始日期，已停止下载。")
    if not scope.locator("#edtDate").input_value().startswith(end_value):
        raise DailyChartError("平台未接受截止日期，已停止下载。")
    if all(compare_fields):
        if not scope.locator("#sdtCompareDate").input_value().startswith(
            compare_start
        ):
            raise DailyChartError("平台未接受同期起始日期，已停止下载。")
        if not scope.locator("#edtCompareDate").input_value().startswith(
            compare_end
        ):
            raise DailyChartError("平台未接受同期截止日期，已停止下载。")
    verity_field = scope.locator('input[name="VerityState"]')
    if verity_field.count() and verity_field.first.input_value() != verity_state:
        raise DailyChartError("平台数据源不是预期的审核/原始状态。")
    if station_codes is not None:
        actual_codes = [
            value
            for value in scope.locator("#StationCode").input_value().split(",")
            if value
        ]
        if actual_codes != list(station_codes):
            raise DailyChartError("平台站点编码与预期站点清单不一致。")

    search = scope.locator("#btnSearch")
    if not search.count():
        search = scope.get_by_text(re.compile(r"^\s*查询\s*$"))
    if not search.count():
        raise DailyChartError("报表页面没有“查询”按钮。")
    try:
        search.first.click(timeout=5_000)
    except Exception:
        search.first.click(force=True)
    _wait_for_report_idle(page, scope)

    export_button = scope.locator("#btnExportExcel, #btnExport")
    if not export_button.count():
        raise DailyChartError("报表页面没有“导出 Excel”按钮。")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # 平台存在两种导出实现：浏览器 download 事件，以及延迟调用
    # window.open(导出地址)。区县累计表生成文件可能再耗时约1分钟，不能
    # 只在点击瞬间读取 window.open，也不能只等待 download 事件。这里点击
    # 一次后同时监听两条路径，最长独立等待5分钟。
    downloads: list[Any] = []
    opened_pages: list[Any] = []
    page.on("download", lambda item: downloads.append(item))
    page.context.on("page", lambda item: opened_pages.append(item))
    scope.evaluate(
        """() => {
            window.__codexExportUrl = null;
            window.__codexOriginalOpen = window.open;
            window.open = (url) => {
                window.__codexExportUrl = new URL(url, document.baseURI).href;
                return { focus() {}, close() {} };
            };
        }"""
    )
    export_url: str | None = None
    try:
        try:
            export_button.first.click(timeout=5_000)
        except Exception:
            export_button.first.click(force=True)
        deadline = time_module.monotonic() + 300
        while time_module.monotonic() < deadline:
            try:
                export_url = scope.evaluate("() => window.__codexExportUrl")
            except Exception:
                export_url = None
            if export_url or downloads:
                break
            for opened in opened_pages:
                try:
                    candidate = str(opened.url)
                except Exception:
                    continue
                if candidate and candidate != "about:blank":
                    export_url = candidate
                    break
            if export_url:
                break
            page.wait_for_timeout(250)
    finally:
        try:
            scope.evaluate(
                """() => {
                    if (window.__codexOriginalOpen) {
                        window.open = window.__codexOriginalOpen;
                    }
                    delete window.__codexOriginalOpen;
                }"""
            )
        except Exception:
            pass

    if export_url:
        response = page.context.request.get(
            export_url,
            headers={"Referer": str(scope.url)},
            timeout=300_000,
        )
        if not response.ok:
            raise DailyChartError(
                f"平台导出接口返回HTTP {response.status}，未能下载 Excel。"
            )
        output_path.write_bytes(response.body())
    elif downloads:
        download = downloads[0]
        download.save_as(str(output_path))
    else:
        raise DailyChartError(
            "点击导出后等待5分钟仍未收到文件；可手动导出并使用每周七图的手动补数功能。"
        )

    body = output_path.read_bytes()
    if not body.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        output_path.unlink(missing_ok=True)
        raise DailyChartError("平台返回的文件不是有效的 Excel .xls 文件。")
    return output_path


# [BEGINNER-GUIDE] 函数 _open_authenticated_context()
# 位置：浏览器下载的底层入口。被 download_text_report() 调用，是"登录平台→操控浏览器"的第一步。
# 作用：启动 Playwright 浏览器，用登录会话文件恢复登录态，返回可操作的浏览器对象三元组。
# 关键点：
#   sync_playwright().start()   启动 Playwright 引擎（返回 playwright 总入口）
#   playwright.chromium.launch(headless=not show_browser)  启动 Chromium 浏览器；
#       headless=True 表示无界面后台运行（show_browser=False 时），False 则显示窗口
#   browser.new_context(storage_state=..., locale="zh-CN", timezone_id="Asia/Shanghai")
#       新建浏览器上下文，用 storage_state 恢复登录 cookie、设定中文/上海时区
# 返回结果：元组 (playwright, browser, context)，供 download_text_report 后续 new_page、关闭资源使用。
def _open_authenticated_context(state_path: Path, show_browser: bool):
    playwright = sync_playwright().start()
    browser = playwright.chromium.launch(headless=not show_browser)
    context = browser.new_context(
        storage_state=str(state_path), locale="zh-CN", timezone_id="Asia/Shanghai"
    )
    return playwright, browser, context


# [BEGINNER-GUIDE] 函数 download_text_report()
# 位置：在线下载的通用入口。build_live_payload() 的 6 个阶段中，凡需要"从平台导出报表"的地方，
#       都通过 acquire_official_report 的 downloader 参数（lambda）调用本函数。
# 谁调用：build_live_payload() 内多处 lambda 下载器。
# 装饰器 @platform_locked(AIR_PLATFORM)：来自 platform_access_lock 模块，作用是给"访问空气质量
#       平台"的操作加互斥锁，防止多个任务同时操控平台导致冲突；AIR_PLATFORM 是平台标识。
# 作用：登录平台 → 按 parent_labels/intermediate_labels/report_labels 逐级点菜单找到报表页 →
#       填查询条件 → 导出数据文件到 output_path。
# 关键流程：
#   1) 校验 select_hourly/select_daily 不互斥、登录会话文件存在；
#   2) _open_authenticated_context 启动浏览器，new_page 开新页；
#   3) 若给了 direct_report_path 则直接跳转报表直达页，否则从首页菜单逐级点击进入
#      （open_report_from_navigation 内部函数）；
#   4) 调用 _query_and_export 填写起止日期/口径/站点并点击导出，把文件落到 output_path；
#   5) 任何异常：截屏+保存页面 HTML 到 output_path 旁（.页面诊断.png/.html）便于排查，再 re-raise；
#   6) finally 关闭 context/browser/playwright，释放浏览器资源。
# 返回结果：output_path（导出的报表文件路径）。
# 外部行为：驱动浏览器访问平台、点击、填表、下载文件；失败时写诊断截图/HTML。
@platform_locked(AIR_PLATFORM)
def download_text_report(
    *,
    state_path: Path,
    output_path: Path,
    parent_labels: Sequence[str],
    report_labels: Sequence[str],
    intermediate_labels: Sequence[str] | None = None,
    start_date: date,
    end_date: date,
    verity_state: str,
    show_browser: bool,
    station_codes: Sequence[str] | None = None,
    station_names: Sequence[str] | None = None,
    ns_type: str | None = None,
    select_hourly: bool = False,
    select_daily: bool = False,
    hourly_window: bool = False,
    hourly_start_hour: int = 1,
    hourly_end_hour: int = 7,
    direct_report_path: str | None = None,
) -> Path:
    if select_hourly and select_daily:
        raise DailyChartError("小时值和日均值不能同时选择。")
    if not state_path.is_file():
        raise DailyChartError("尚未找到登录会话，请先在主菜单选择功能6。")
    playwright, browser, context = _open_authenticated_context(state_path, show_browser)
    page = context.new_page()
    try:
        # [BEGINNER-GUIDE] 内部函数 open_report_from_navigation()
        # 作用：从平台首页按菜单逐级点击进入目标报表页（goto 首页→点父菜单→点子菜单→
        #       必要时点同比页签/小时页签→定位报表 frame），返回承载报表的作用域。
        #       仅在本函数内使用，作为"报表直达页"失败时的兜底入口。
        def open_report_from_navigation() -> Page | Frame:
            response = page.goto(
                ROOT_URL, wait_until="domcontentloaded", timeout=45_000
            )
            page.wait_for_timeout(1_500)
            if response is None or "/Home/LogOn" in page.url:
                raise DailyChartError("登录会话已失效，请先在主菜单选择功能6重新登录。")
            if not response.ok or "/Home/Page500" in page.url:
                raise DailyChartError(
                    f"平台首页当前不可用（HTTP {response.status}）。"
                )
            _click_first_text(page, parent_labels)
            if intermediate_labels:
                _click_first_text(page, intermediate_labels)
            if any("同比" in label for label in report_labels):
                return _click_comparison_report_tab(page, report_labels)
            _click_first_text(page, report_labels)
            if select_hourly:
                _select_hourly_tab(page)
            elif select_daily:
                _select_daily_tab(page)
            return _find_report_scope(
                page,
                preferred_url_fragment=(
                    "/Page/StationSearchHourQuery"
                    if select_hourly
                    else (
                        "/Page/StationSearchDayQuery"
                        if select_daily
                        else None
                    )
                ),
            )

        if direct_report_path:
            direct_url = f"{ROOT_URL.rstrip('/')}/{direct_report_path.lstrip('/')}"
            report_response = page.goto(
                direct_url, wait_until="domcontentloaded", timeout=45_000
            )
            if report_response is None or "/Home/LogOn" in page.url:
                raise DailyChartError("登录会话已失效，请先在主菜单选择功能6重新登录。")
            if report_response.status >= 500 or "/Home/Page500" in page.url:
                # 小时报表直达页偶发502；同一会话从首页菜单进入通常可正常加载。
                scope = open_report_from_navigation()
            elif not report_response.ok:
                raise DailyChartError(
                    "平台打开报表直达页失败"
                    f"（HTTP {report_response.status}）：{direct_report_path}。"
                )
            else:
                scope = _find_report_scope(
                    page,
                    preferred_url_fragment=f"/{direct_report_path.lstrip('/')}",
                    require_compare_dates=any(
                        "同比" in label for label in report_labels
                    ),
                    timeout_seconds=25,
                )
        else:
            scope = open_report_from_navigation()
        return _query_and_export(
            page=page,
            scope=scope,
            output_path=output_path,
            start_date=start_date,
            end_date=end_date,
            verity_state=verity_state,
            station_codes=station_codes,
            station_names=station_names,
            ns_type=ns_type,
            hourly_window=hourly_window,
            hourly_start_hour=hourly_start_hour,
            hourly_end_hour=hourly_end_hour,
        )
    except Exception:
        try:
            page.screenshot(path=str(output_path.with_suffix(".页面诊断.png")), full_page=True)
            output_path.with_suffix(".页面诊断.html").write_text(
                page.content(), encoding="utf-8"
            )
        except Exception:
            pass
        raise
    finally:
        context.close()
        browser.close()
        playwright.stop()


# [BEGINNER-GUIDE] 函数 select_target_stations()
# 作用：从"全国/全省国控站清单"里挑出景德镇四个目标站（TARGET_STATIONS），
#       返回它们的站点代码列表和名称列表，供四站小时值查询使用。
# 谁调用：build_live_payload（阶段6，准备四站31小时数据前）。
# 输入：national_stations 国控站清单（每个元素含 code/name）。
# 关键点：按站名匹配 TARGET_STATIONS；站名重复或缺失时抛 DailyChartError。
# 返回结果：元组 (站点代码列表, 站点名称列表)，两者顺序对应。
def select_target_stations(
    national_stations: Sequence[dict[str, str]]
) -> tuple[list[str], list[str]]:
    by_name: dict[str, str] = {}
    for item in national_stations:
        name = str(item["name"]).strip()
        if name in TARGET_STATIONS:
            if name in by_name:
                raise DailyChartError(f"全国国控清单中“{name}”重复。")
            by_name[name] = str(item["code"]).strip()
    missing = [name for name in TARGET_STATIONS if name not in by_name]
    if missing:
        raise DailyChartError(f"全国国控清单缺少景德镇站点：{'、'.join(missing)}。")
    names = list(TARGET_STATIONS)
    return [by_name[name] for name in names], names


# [BEGINNER-GUIDE] 函数 select_all_national_stations()
# 作用：返回"全省国控站"的代码/名称列表，供全省小时交叉质控查询使用；
#       并校验站点数量=预期值、无重复代码/重复站名，避免脏数据进入质控。
# 谁调用：build_live_payload（阶段5，全省小时质控前）。
# 输入：national_stations 国控站清单。
# 返回结果：元组 (全部站点代码列表, 全部站点名称列表)。
def select_all_national_stations(
    national_stations: Sequence[dict[str, str]],
) -> tuple[list[str], list[str]]:
    """返回全省国控站清单，并阻止重复代码或重复站名进入小时质控。"""

    codes = [str(item["code"]).strip() for item in national_stations]
    names = [str(item["name"]).strip() for item in national_stations]
    if len(codes) != EXPECTED_NATIONAL_STATION_COUNT:
        raise DailyChartError(
            f"国控站数量为{len(codes)}，应为{EXPECTED_NATIONAL_STATION_COUNT}，"
            "无法开展全省站点小时交叉质控。"
        )
    if len(set(codes)) != len(codes):
        raise DailyChartError("全国国控站清单存在重复代码，已停止小时交叉质控。")
    if len(set(names)) != len(names):
        raise DailyChartError("全国国控站清单存在重复站名，已停止小时交叉质控。")
    return codes, names


# [BEGINNER-GUIDE] 函数 _station_hourly_qc_spike()
# 作用：判断某个小时值是否为"需复核的孤立尖峰"——同时做空间（高于同城其他站）和
#       时间（高于本站相邻小时）比对，超极端量级(>1000)单独报警。只列复核项，不改数据。
# 谁调用：assess_city_daily_with_station_hours（小时交叉质控内）。
# 返回结果：元组 (是否触发, 原因列表, 同城站点中位数, 相邻小时中位数)。
def _station_hourly_qc_spike(
    value: float,
    *,
    peer_values: Sequence[float],
    neighbor_values: Sequence[float],
) -> tuple[bool, list[str], float | None, float | None]:
    """识别需复核的孤立数值尖峰，不把结果直接当作无效数据。"""

    peer_median = float(median(peer_values)) if len(peer_values) >= 2 else None
    neighbor_median = (
        float(median(neighbor_values)) if len(neighbor_values) >= 2 else None
    )

    # 内部工具 exceeds()：判断 value 相对参考值是否"显著偏高"（满足最低阈值、跳变、倍数三项）。
    def exceeds(reference: float | None) -> bool:
        return bool(
            reference is not None
            and value >= STATION_HOURLY_QC_SPIKE_MINIMUM
            and value - reference >= STATION_HOURLY_QC_SPIKE_JUMP
            and value >= max(
                STATION_HOURLY_QC_SPIKE_MINIMUM,
                reference * STATION_HOURLY_QC_SPIKE_RATIO,
            )
        )

    spatial = exceeds(peer_median)
    temporal = exceeds(neighbor_median)
    reasons: list[str] = []
    if value >= STATION_HOURLY_QC_EXTREME_VALUE:
        reasons.append("超过极端量级阈值")
    if spatial:
        reasons.append("显著高于同城其他站")
    if temporal:
        reasons.append("显著高于本站相邻小时")
    # 普通尖峰同时要求空间和时间两方面均异常；超过1000的极端值单独报警。
    triggered = value >= STATION_HOURLY_QC_EXTREME_VALUE or (spatial and temporal)
    return triggered, reasons, peer_median, neighbor_median


# [BEGINNER-GUIDE] 函数 assess_city_daily_with_station_hours()
# 作用：出图前交叉质控——用"全省国控站 01时~次日00时 的 PM2.5 小时值"独立复算各城市
#       PM2.5 日值，与城市日均直下载值对比，发现不一致或尖峰时生成复核提示。
#       注意：只列复核项，绝不自动改写/剔除城市日值（automatic 排除不存在）。
# 谁调用：build_live_payload（阶段5，全省小时质控后）。
# 输入：daily 城市日均数据；hourly_path 全省小时报表；target_date 统计日；expected_station_names 预期站点。
# 返回结果：质控报告字典（含城市复算值、尖峰、结构告警等）。
# 外部行为：读取 .xls 小时报表。
def assess_city_daily_with_station_hours(
    daily: dict[str, dict[date, dict[str, float | None]]],
    hourly_path: Path,
    *,
    target_date: date,
    expected_station_names: Sequence[str],
) -> dict[str, object]:
    """用全省国控站自然日01时至次日00时PM2.5交叉核对城市日值。

    平台小时时标表示前1小时的截止时刻；因此自然日使用当日01时
    至次日00时共24个时标。先计算各站有效小时均值，再取同城站均值。纯数字尖峰
    同时做空间和时间比对，但只列为复核项；程序绝不自动剔除或改写城市日值。
    """

    expected_names = list(expected_station_names)
    if len(set(expected_names)) != len(expected_names):
        raise DailyChartError("小时质控的预期站点清单存在重复站名。")
    expected_set = set(expected_names)
    window_start = datetime.combine(target_date, time(hour=1))
    window_end = datetime.combine(target_date + timedelta(days=1), time(hour=0))
    expected_hours = [window_start + timedelta(hours=offset) for offset in range(24)]
    expected_hour_set = set(expected_hours)

    matrix = read_xls_matrix(hourly_path)
    header_index, headers = _find_header_row(
        matrix, ("城市", "站点", "时间", "PM2.5")
    )
    city_index = _column_index(headers, ("城市",))
    station_index = _column_index(headers, ("站点",))
    time_index = _column_index(headers, ("时间",))
    pm25_index = _column_index(headers, ("PM2.5",))

    station_values: dict[str, dict[datetime, float | None]] = {
        station: {} for station in expected_names
    }
    station_cities: dict[str, set[str]] = {
        station: set() for station in expected_names
    }
    rejected_flagged: list[dict[str, object]] = []
    structural_alerts: list[dict[str, object]] = []
    unexpected_stations: set[str] = set()

    for row in matrix[header_index + 1 :]:
        if max(city_index, station_index, time_index, pm25_index) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = parse_hourly_time(row[time_index])
        if observation_time not in expected_hour_set:
            continue
        if station not in expected_set:
            if station:
                unexpected_stations.add(station)
            continue
        city = str(row[city_index]).strip()
        if city in CITY_SET:
            station_cities[station].add(city)
        if observation_time in station_values[station]:
            structural_alerts.append(
                {
                    "city": city or "未识别",
                    "type": "duplicate_hour",
                    "message": f"{station} {observation_time:%Y-%m-%d %H}:00出现重复记录。",
                }
            )
            continue
        raw_value = row[pm25_index]
        value = parse_hourly_heatmap_number(raw_value)
        station_values[station][observation_time] = value
        if value is None and str(raw_value or "").strip():
            rejected_flagged.append(
                {
                    "city": city,
                    "station": station,
                    "time": observation_time.isoformat(),
                    "raw_value": str(raw_value),
                    "reason": "平台带标值或非纯数值，不进入复算",
                }
            )

    if unexpected_stations:
        structural_alerts.append(
            {
                "city": "全省",
                "type": "unexpected_station",
                "message": "小时报表出现未选择站点：" + "、".join(sorted(unexpected_stations)),
            }
        )

    station_city: dict[str, str] = {}
    for station in expected_names:
        cities = station_cities[station]
        if len(cities) == 1:
            station_city[station] = next(iter(cities))
        elif not cities:
            structural_alerts.append(
                {
                    "city": "未识别",
                    "type": "missing_station",
                    "message": f"小时报表未找到国控站“{station}”。",
                }
            )
        else:
            structural_alerts.append(
                {
                    "city": "、".join(sorted(cities)),
                    "type": "station_city_conflict",
                    "message": f"国控站“{station}”在小时报表中对应多个城市。",
                }
            )

    city_stations: dict[str, list[str]] = defaultdict(list)
    for station, city in station_city.items():
        city_stations[city].append(station)

    suspicious_hours: list[dict[str, object]] = []
    suspicious_keys: set[tuple[str, datetime]] = set()
    for station, city in station_city.items():
        for observation_time, raw_value in station_values[station].items():
            if raw_value is None:
                continue
            peer_values = [
                float(peer_value)
                for peer in city_stations[city]
                if peer != station
                for peer_value in [station_values[peer].get(observation_time)]
                if peer_value is not None
            ]
            neighbor_values = [
                float(neighbor_value)
                for offset in (-2, -1, 1, 2)
                for neighbor_value in [
                    station_values[station].get(
                        observation_time + timedelta(hours=offset)
                    )
                ]
                if neighbor_value is not None
            ]
            triggered, reasons, peer_median, neighbor_median = _station_hourly_qc_spike(
                float(raw_value),
                peer_values=peer_values,
                neighbor_values=neighbor_values,
            )
            if not triggered:
                continue
            suspicious_keys.add((station, observation_time))
            suspicious_hours.append(
                {
                    "city": city,
                    "station": station,
                    "time": observation_time.isoformat(),
                    "value": float(raw_value),
                    "same_city_peer_median": peer_median,
                    "station_neighbor_median": neighbor_median,
                    "reasons": reasons,
                    "decision": "仅标记并提示复核，不影响出图，未自动剔除",
                }
            )

    station_summaries: list[dict[str, object]] = []
    raw_station_means: dict[str, float] = {}
    screened_station_means: dict[str, float] = {}
    for station in expected_names:
        city = station_city.get(station)
        rows = station_values[station]
        missing_hours = [item for item in expected_hours if item not in rows]
        raw_values = [float(value) for value in rows.values() if value is not None]
        screened_values = [
            float(value)
            for observation_time, value in rows.items()
            if value is not None and (station, observation_time) not in suspicious_keys
        ]
        if len(raw_values) >= STATION_HOURLY_QC_MIN_VALID_HOURS:
            raw_station_means[station] = fmean(raw_values)
        if len(screened_values) >= STATION_HOURLY_QC_MIN_VALID_HOURS:
            screened_station_means[station] = fmean(screened_values)
        if missing_hours:
            structural_alerts.append(
                {
                    "city": city or "未识别",
                    "type": "missing_hours",
                    "message": (
                        f"{station}缺少{len(missing_hours)}条小时记录，"
                        f"首个缺失为{missing_hours[0]:%H}:00。"
                    ),
                }
            )
        if len(raw_values) < STATION_HOURLY_QC_MIN_VALID_HOURS:
            structural_alerts.append(
                {
                    "city": city or "未识别",
                    "type": "insufficient_valid_hours",
                    "message": (
                        f"{station}只有{len(raw_values)}个有效PM2.5小时值，"
                        f"少于{STATION_HOURLY_QC_MIN_VALID_HOURS}个。"
                    ),
                }
            )
        station_summaries.append(
            {
                "city": city,
                "station": station,
                "row_count": len(rows),
                "valid_hour_count": len(raw_values),
                "screened_valid_hour_count": len(screened_values),
                "raw_station_mean": round(raw_station_means[station], 4)
                if station in raw_station_means
                else None,
                "screened_station_mean_for_diagnosis_only": round(
                    screened_station_means[station], 4
                )
                if station in screened_station_means
                else None,
            }
        )

    alerts = list(structural_alerts)
    city_checks: list[dict[str, object]] = []
    for city in CITY_NAMES.values():
        stations = city_stations.get(city, [])
        raw_means = [raw_station_means[item] for item in stations if item in raw_station_means]
        screened_means = [
            screened_station_means[item]
            for item in stations
            if item in screened_station_means
        ]
        raw_city_mean = fmean(raw_means) if raw_means else None
        screened_city_mean = fmean(screened_means) if screened_means else None
        direct_value = daily.get(city, {}).get(target_date, {}).get("pm25")
        direct_number = float(direct_value) if direct_value is not None else None
        raw_difference = (
            raw_city_mean - direct_number
            if raw_city_mean is not None and direct_number is not None
            else None
        )
        city_suspicious = [item for item in suspicious_hours if item["city"] == city]
        city_structural = [item for item in structural_alerts if item["city"] == city]
        if direct_number is None:
            alerts.append(
                {
                    "city": city,
                    "type": "missing_direct_daily",
                    "message": f"平台城市日值缺少{city} {target_date} PM2.5。",
                }
            )
        elif raw_city_mean is None:
            alerts.append(
                {
                    "city": city,
                    "type": "cannot_recompute",
                    "message": f"{city}有效站点不足，无法从小时值复算城市日值。",
                }
            )
        elif abs(raw_difference) > STATION_HOURLY_QC_DAILY_TOLERANCE:
            alerts.append(
                {
                    "city": city,
                    "type": "daily_mismatch",
                    "message": (
                        f"{city}平台PM2.5日值{direct_number:g}，"
                        f"站点小时值复算{raw_city_mean:.2f}，"
                        f"差值{raw_difference:+.2f}超过容差。"
                    ),
                }
            )
        if city_suspicious:
            alerts.append(
                {
                    "city": city,
                    "type": "suspicious_numeric_hours",
                    "message": f"{city}发现{len(city_suspicious)}条孤立异常高小时数值。",
                }
            )
        has_city_alert = bool(
            city_structural
            or city_suspicious
            or direct_number is None
            or raw_city_mean is None
            or (
                raw_difference is not None
                and abs(raw_difference) > STATION_HOURLY_QC_DAILY_TOLERANCE
            )
        )
        city_checks.append(
            {
                "city": city,
                "station_count": len(stations),
                "valid_station_mean_count": len(raw_means),
                "direct_city_daily_pm25": direct_number,
                "recomputed_from_all_numeric_hours": round(raw_city_mean, 4)
                if raw_city_mean is not None
                else None,
                "difference_recomputed_minus_direct": round(raw_difference, 4)
                if raw_difference is not None
                else None,
                "diagnostic_mean_after_suspect_exclusion": round(screened_city_mean, 4)
                if screened_city_mean is not None
                else None,
                "suspicious_numeric_hour_count": len(city_suspicious),
                "credibility": "需复核" if has_city_alert else "可信",
            }
        )

    # 全省/未识别类结构问题也只记录为复核证据，不阻断出图。
    report = {
        "status": "review_required_but_output_allowed" if alerts else "passed",
        "blocks_output": False,
        "target_date": target_date.isoformat(),
        "source_file": str(hourly_path.resolve()),
        "policy": {
            "scope": "全省十五五国控站统计日01时至次日00时PM2.5",
            "window_start": window_start.isoformat(),
            "window_end": window_end.isoformat(),
            "hour_label_semantics": "整点时标为前1小时的截止时刻",
            "station_daily_method": "每站有效小时算术平均",
            "city_daily_method": "各有效站日均值的算术平均",
            "minimum_valid_hours_per_station": STATION_HOURLY_QC_MIN_VALID_HOURS,
            "daily_comparison_tolerance": STATION_HOURLY_QC_DAILY_TOLERANCE,
            "numeric_spike_method": "同城同小时空间中位数＋本站相邻小时中位数",
            "automatic_exclusion": False,
            "reviewed_value_priority": True,
        },
        "alert_count": len(alerts),
        "alerts": alerts,
        "suspicious_numeric_hour_count": len(suspicious_hours),
        "suspicious_numeric_hours": suspicious_hours,
        "rejected_flagged_count": len(rejected_flagged),
        "rejected_flagged_values": rejected_flagged,
        "city_checks": city_checks,
        "station_summaries": station_summaries,
    }
    return report


# [BEGINNER-GUIDE] 函数 target_daily_is_complete()
# 作用：判断"统计日当天"所有城市是否都有完整的 pm25/o3/aqi 三个日均值。
#       用于在写入台账前校验下载数据是否齐全，不齐全就拒绝入账。
# 谁调用：build_live_payload（阶段3，下载城市日均后校验）。
# 返回结果：bool（全部城市三项齐全返回 True）。
def target_daily_is_complete(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
) -> bool:
    return all(
        all(
            daily.get(city, {}).get(target_date, {}).get(pollutant) is not None
            for pollutant in ("pm25", "o3", "aqi")
        )
        for city in CITY_NAMES.values()
    )


# [BEGINNER-GUIDE] 函数 replace_target_daily_with_reviewed()
# 作用：用"同日的审核值"替换 daily 里统计日当天的原始值（切换审核口径时用）。
#       替换前先校验审核值是否完整，不完整则拒绝替换。
# 谁调用：build_live_payload（次月审核切换场景，可选）。
# 返回结果：无（原地修改 daily）。
def replace_target_daily_with_reviewed(
    daily: dict[str, dict[date, dict[str, float | None]]],
    reviewed_target: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
) -> None:
    if not target_daily_is_complete(reviewed_target, target_date=target_date):
        raise DailyChartError("同日审核城市日值不完整，不能替换原始日值。")
    for city in CITY_NAMES.values():
        daily.setdefault(city, {})[target_date] = dict(reviewed_target[city][target_date])


# [BEGINNER-GUIDE] 函数 write_station_hourly_daily_quality_control()
# 作用：把"城市日值 vs 站点小时值"交叉质控结果落盘成 JSON + 中文 txt 两份。
# 谁调用：build_payload_from_prepared_daily_data()。
# 返回结果：元组 (json路径, txt路径)。
def write_station_hourly_daily_quality_control(
    run_dir: Path,
    report: dict[str, object],
) -> tuple[Path, Path]:
    """保存站点小时值交叉质控的明细和中文摘要。"""

    json_path = run_dir / "城市日值与站点小时值交叉质控记录.json"
    text_path = run_dir / "城市日值与站点小时值交叉质控结果.txt"
    json_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    status_labels = {
        "passed": "通过",
        "blocked": "需人工复核，已拦截出图",
        "resolved_by_reviewed": "原始值异常，但已改用完整审核值",
        "allowed_after_review": "发现异常，已由人工复核放行",
        "review_required_but_output_allowed": "发现异常，仅提示复核，不影响出图",
    }
    lines = [
        "城市日值与国控站小时值交叉质控结果",
        f"统计日：{report['target_date']}",
        f"状态：{status_labels.get(str(report.get('status')), str(report.get('status')))}",
        "原则：异常小时只标记、不自动删除；质控仅供复核，不影响出图。",
        f"异常数值小时：{report.get('suspicious_numeric_hour_count', 0)}条",
        f"平台带标/非纯数值：{report.get('rejected_flagged_count', 0)}条",
    ]
    lines.append("当日出图值：来自“所有地市日数据更新”台账中的原始（实况）值。")
    for check in report.get("city_checks", []):
        lines.append(
            f"{check['city']}：直下载{check['direct_city_daily_pm25']}，"
            f"小时复算{check['recomputed_from_all_numeric_hours']}，"
            f"诊断性剔除后{check['diagnostic_mean_after_suspect_exclusion']}，"
            f"判定{check['credibility']}。"
        )
    for item in report.get("suspicious_numeric_hours", []):
        lines.append(
            f"需复核：{item['city']} {item['station']} {item['time']} "
            f"PM2.5={item['value']:g}；{'、'.join(item['reasons'])}。"
        )
    for item in report.get("alerts", []):
        lines.append(f"质控提示：{item['message']}")
    text_path.write_text("\n".join(lines) + "\n", encoding="utf-8-sig")
    return json_path, text_path


# [BEGINNER-GUIDE] 函数 new_run_directory()
# 作用：为本次出图任务创建"独立的结果目录"：在 output_root/日期/ 下建一个
#       以"时间戳"命名（如 20261030_143000）的子目录，避免多次运行互相覆盖。
#       若同名已存在，自动加后缀 _2、_3…。
# 谁调用：run()（阶段2）。
# 返回结果：新建的结果目录路径（Path）。
# 外部行为：在磁盘上创建目录。
def new_run_directory(output_root: Path, target_date: date) -> Path:
    day_dir = output_root.expanduser().resolve() / target_date.isoformat()
    stamp = datetime.now(SHANGHAI).strftime("%Y%m%d_%H%M%S")
    run_dir = day_dir / stamp
    suffix = 1
    while run_dir.exists():
        suffix += 1
        run_dir = day_dir / f"{stamp}_{suffix}"
    run_dir.mkdir(parents=True, exist_ok=False)
    return run_dir


# [BEGINNER-GUIDE] 函数 daily_download_directory()
# 作用：返回本次归档里统一存放"平台下载件"的子目录（下载数据），
#       并兼容旧归档的"原始下载"命名（发现旧目录则改名为"下载数据"）。
# 谁调用：build_live_payload（raw_dir 的来源）。
# 返回结果：下载数据子目录路径（Path）。
def daily_download_directory(run_dir: Path) -> Path:
    """返回统一下载目录，并兼容单次旧归档的“原始下载”命名。"""
    destination = run_dir / DOWNLOAD_DIRECTORY_NAME
    legacy = run_dir / "原始下载"
    if legacy.is_dir() and not destination.exists():
        legacy.rename(destination)
    destination.mkdir(parents=True, exist_ok=True)
    return destination


# [BEGINNER-GUIDE] 函数 node_executable()
# 作用：找到可用的 Node.js 可执行文件路径——优先用项目自带的 node.exe，
#       否则用系统 PATH 里的 node；都找不到则抛错（无法出图）。
# 谁调用：run_builder（出图前）。
# 返回结果：node 可执行文件的路径字符串。
def node_executable() -> str:
    bundled = (
        Path.home()
        / ".cache"
        / "codex-runtimes"
        / "codex-primary-runtime"
        / "dependencies"
        / "node"
        / "bin"
        / "node.exe"
    )
    if bundled.is_file():
        return str(bundled)
    found = shutil.which("node")
    if found:
        return found
    raise DailyChartError("没有找到 Node.js 运行环境，无法生成 Excel 图表。")


# [BEGINNER-GUIDE] 函数 run_builder()
# 位置：出图阶段默认路径（run() 在未指定 --manual-screenshot 时调用）。
# 谁调用：run()（else 分支）。
# 作用：调用项目自带的 Node.js 脚本 BUILDER（chart_runtime/update_original_template.mjs），
#       让它读取 出图数据.json，把数据填进 Excel 模板 TEMPLATE_PATH，并渲染出图片。
# 参数：payload_path 出图数据.json 的路径；output_dir 本次归档目录；output_date 图表日期。
# 关键实现：
#   1) 预检 BUILDER 和 TEMPLATE_PATH 是否存在，缺失即抛 DailyChartError；
#   2) 用环境变量把"模板路径/数据路径/输出目录/日期"传给 Node 脚本（跨语言传参的常用方式）；
#   3) subprocess.run 启动 node 执行 BUILDER，cwd=PROJECT，捕获 stdout/stderr；
#   4) 把 Node 的输出写入 run_dir/原模板更新日志.txt；
#   5) returncode != 0 时抛错（取 stderr/stdout 末 600 字符作为原因）。
# 返回结果：无显式返回值（None）；副作用是生成/更新 Excel 与图片，并写日志文件。
# 外部行为：启动外部子进程 node，读模板、写 Excel 和图片。
def run_builder(
    payload_path: Path,
    output_dir: Path,
    *,
    output_date: date | None = None,
    manual_screenshot: bool = False,
) -> None:
    if not BUILDER.is_file():
        raise DailyChartError(f"缺少 Excel 生成器：{BUILDER}")
    if not TEMPLATE_PATH.is_file():
        raise DailyChartError(f"缺少原始 Excel 出图模板：{TEMPLATE_PATH}")
    environment = os.environ.copy()
    environment["TEMPLATE_MODE"] = "update"
    environment["TEMPLATE_XLSX"] = str(TEMPLATE_PATH.resolve())
    environment["TEMPLATE_PAYLOAD"] = str(payload_path.resolve())
    environment["TEMPLATE_OUTPUT_DIR"] = str(output_dir.resolve())
    if output_date is not None:
        environment["TEMPLATE_OUTPUT_DATE"] = output_date.isoformat()
    if manual_screenshot:
        environment["TEMPLATE_SKIP_RENDER"] = "1"
    environment["NODE_PATH"] = str((CHART_RUNTIME / "node_modules").resolve())
    completed = subprocess.run(
        [node_executable(), str(BUILDER)],
        cwd=PROJECT,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    (output_dir / "原模板更新日志.txt").write_text(
        completed.stdout + completed.stderr, encoding="utf-8"
    )
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()
        raise DailyChartError(f"原始 Excel 模板更新失败：{detail[-600:]}")


# [BEGINNER-GUIDE] 函数 run_native_excel_update()
# 位置：出图阶段备选路径（run() 在 --manual-screenshot 时调用，用于得到保留原生格式的图片）。
# 谁调用：run()（if args.manual_screenshot 分支）。
# 作用：用桌面版 Microsoft Excel 打开模板、完整重算公式并原生导出 5 张 PNG（可保留上下标、
#       原生图表尺寸），代替默认的 Node.js 渲染。
# 参数：payload_path 出图数据.json；output_dir 归档目录；output_date 图表日期。
# 关键实现：
#   1) 预检 NATIVE_EXCEL_UPDATER（PowerShell 脚本）和 TEMPLATE_PATH；
#   2) 把模板复制成 output_dir/空气质量模板更新_{日期}.xlsx；
#   3) 通过大量环境变量（SHEET_*、IMG_*、TARGET_CITY 等）把"各工作表名、5张图片的输出路径、
#      目标城市/省份"传给 PowerShell 脚本；
#   4) subprocess.run 启动 powershell.exe 执行更新脚本（-File NATIVE_EXCEL_UPDATER，附带
#      -WorkbookPath / -PayloadPath）；
#   5) 写 Excel原生更新日志.txt；returncode != 0 抛错；
#   6) 校验 output_path 和 5 张 PNG 是否都生成，缺一即抛错。
# 返回结果：元组 (output_path, "Microsoft Excel")——前者是更新后的 xlsx 路径，
#           后者是渲染器名称，供 run() 写入 manifest 的 renderer 字段。
# 外部行为：复制模板、启动 powershell.exe 驱动桌面 Excel 读写文件并导出图片。
def run_native_excel_update(
    payload_path: Path, output_dir: Path, *, output_date: date
) -> tuple[Path, str]:
    """用桌面版 Microsoft Excel 更新原模板、重算并原生导出5张图片。"""
    if not NATIVE_EXCEL_UPDATER.is_file():
        raise DailyChartError(f"缺少 Excel 原生更新器：{NATIVE_EXCEL_UPDATER}")
    if not TEMPLATE_PATH.is_file():
        raise DailyChartError(f"缺少原始 Excel 出图模板：{TEMPLATE_PATH}")

    output_path = output_dir / f"空气质量模板更新_{output_date}.xlsx"
    shutil.copy2(TEMPLATE_PATH, output_path)

    environment = os.environ.copy()
    environment.update(
        {
            "SHEET_CITY_DAILY": "所有地市日数据更新",
            "SHEET_HOURLY_SOURCE": "国控点小时数据更新",
            "SHEET_TRANSFER": "年累计月累计结果 (中转)",
            "SHEET_ACCUMULATION": "年累计月累计结果",
            "SHEET_HOURLY_RESULT": "国控站点逐小时结果",
            "SHEET_PM25": "PM2.5全省排名",
            "SHEET_O3": "O3全省排名",
            "TARGET_CITY": "景德镇市",
            "PROVINCE_NAME": "江西省",
            "PM25_TITLE_SUFFIX": "全省PM2.5排名",
            "O3_TITLE_SUFFIX": "全省O3排名",
            "IMG_YEAR": str((output_dir / f"年累计_{output_date}.png").resolve()),
            "IMG_MONTH": str((output_dir / f"月累计_{output_date}.png").resolve()),
            "IMG_HOURLY": str((output_dir / f"小时热力图_{output_date}.png").resolve()),
            "IMG_PM25": str(
                (output_dir / f"PM2.5全省排名_{output_date}.png").resolve()
            ),
            "IMG_O3": str((output_dir / f"O3全省排名_{output_date}.png").resolve()),
        }
    )
    completed = subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(NATIVE_EXCEL_UPDATER.resolve()),
            "-WorkbookPath",
            str(output_path.resolve()),
            "-PayloadPath",
            str(payload_path.resolve()),
        ],
        cwd=PROJECT,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    (output_dir / "Excel原生更新日志.txt").write_text(
        completed.stdout + completed.stderr, encoding="utf-8"
    )
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip()
        raise DailyChartError(f"Excel 原生更新失败：{detail[-1200:]}")

    required = [
        output_path,
        output_dir / f"年累计_{output_date}.png",
        output_dir / f"月累计_{output_date}.png",
        output_dir / f"小时热力图_{output_date}.png",
        output_dir / f"PM2.5全省排名_{output_date}.png",
        output_dir / f"O3全省排名_{output_date}.png",
    ]
    missing = [path.name for path in required if not path.is_file()]
    if missing:
        raise DailyChartError(f"Excel 原生输出缺少文件：{'、'.join(missing)}")
    return output_path, "Microsoft Excel"


# [BEGINNER-GUIDE] 函数 _set_xml_cell()
# 作用：向 Excel 内部 XML 的某个单元格写入值，同时保留该单元格原有样式
#       （只替换内容，不动 <c> 节点上的样式属性 s=）。是 _direct_template_output 的底层工具。
# 谁调用：_direct_template_output 内的 write_section/patch_hourly/patch_ranking。
# 返回结果：无（原地修改 XML 元素树）。
def _set_xml_cell(row: ET.Element, column: str, value: object) -> None:
    """写入单元格值但保留原单元格样式。"""
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    cell = next((item for item in row.findall(f"{{{ns}}}c") if item.get("r") == f"{column}{row.get('r')}"), None)
    if cell is None:
        cell = ET.SubElement(row, f"{{{ns}}}c", {"r": f"{column}{row.get('r')}"})
    for child in list(cell):
        cell.remove(child)
    if isinstance(value, str):
        cell.set("t", "inlineStr")
        inline = ET.SubElement(cell, f"{{{ns}}}is")
        text = ET.SubElement(inline, f"{{{ns}}}t")
        text.text = value
    else:
        cell.attrib.pop("t", None)
        value_node = ET.SubElement(cell, f"{{{ns}}}v")
        value_node.text = str(value)


# [BEGINNER-GUIDE] 函数 _direct_template_output()
# 作用：备选出图路径——不用 Node 脚本/桌面 Excel，而是直接复制模板 .xlsx、
#       用 Python 解包并修改其内部 OOXML（第一张表的结果单元格），保留其余格式对象。
#       属于更底层的兜底实现，非默认主路线。
# 谁调用：非默认路径（本文件当前主流程 run() 不直接调用，作为备选实现保留）。
# 返回结果：写出的 xlsx 路径（Path）。
# 外部行为：复制模板、解包/改包 .xlsx（本质是 zip+XML 操作）。
def _direct_template_output(payload_path: Path, output_dir: Path) -> Path:
    """复制原始模板，只修改第一张表的结果单元格，保留其余 OOXML 对象。"""
    payload = json.loads(payload_path.read_text(encoding="utf-8"))
    output_name = f"空气质量模板更新_{payload['daily']['date']}.xlsx"
    output_path = output_dir / output_name
    shutil.copy2(TEMPLATE_PATH, output_path)
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns)

    # 内部工具 period_title()：把 section 的起止日期拼成"X年X月X日~Y年Y月Y日"中文标题。
    def period_title(section: dict[str, object]) -> str:
        # 内部工具 cn()：把 "YYYY-MM-DD" 转成"YYYY年M月D日"。
        def cn(value: str) -> str:
            current = date.fromisoformat(value)
            return f"{current.year}年{current.month}月{current.day}日"
        return f"{cn(str(section['start_date']))}~{cn(str(section['end_date']))}"

    # 内部工具 write_section()：把某个 section(年/月累计)的行按模板行位置写入 XML。
    def write_section(root: ET.Element, section: dict[str, object], start_row: int, highlight_row: int) -> None:
        base_cities = [row for row in section["rows"] if row["city"] != "江西省"]
        for item in base_cities:
            item["pm25_growth"] = round((float(item["pm25_current"]) - float(item["pm25_prior"])) / float(item["pm25_prior"]) * 100, 1)
            item["good_change"] = round(float(item["good_current"]) - float(item["good_prior"]), 1)
        cities = sorted(
            base_cities,
            key=lambda row: (float(row["pm25_current"]), row["city"] != "景德镇市"),
        )
        # 内部工具 rank()：计算某值在列表中的名次（descending 控制"数值越大名次越前"）。
        def rank(rows: list[dict[str, object]], field: str, value: object, descending: bool = False) -> int:
            numeric = [float(item[field]) for item in rows]
            current = float(value)
            return 1 + sum((item > current if descending else item < current) for item in numeric)
        province = next(row for row in section["rows"] if row["city"] == "江西省")
        province["pm25_growth"] = round((float(province["pm25_current"]) - float(province["pm25_prior"])) / float(province["pm25_prior"]) * 100, 1)
        province["good_change"] = round(float(province["good_current"]) - float(province["good_prior"]), 1)
        rows = {int(item.get("r")): item for item in root.findall(f".//{{{ns}}}sheetData/{{{ns}}}row")}
        first_row = start_row + 3
        last_city_row = first_row + 10
        for row_index in range(first_row, last_city_row + 1):
            row = rows[row_index]
            source = cities[row_index - first_row]
            values = {
                "D": source["city"], "E": float(source["pm25_current"]), "F": rank(cities, "pm25_current", source["pm25_current"]),
                "G": float(source["pm25_prior"]), "H": float(source["pm25_growth"]), "I": rank(cities, "pm25_growth", source["pm25_growth"]),
                "J": float(source["good_current"]), "K": rank(cities, "good_current", source["good_current"], True), "L": float(source["good_prior"]),
                "M": float(source["good_change"]), "N": rank(cities, "good_change", source["good_change"], True), "O": int(source["pollution_days"]),
            }
            for column, value in values.items():
                _set_xml_cell(row, column, value)
            # 模板中的黄色景德镇行是固定样式；把这组样式随景德镇数据移动。
            if source["city"] == "景德镇市" or row_index == highlight_row:
                template_rows = rows[highlight_row] if source["city"] == "景德镇市" else rows[first_row]
                for column in "DEFGHIJKLMNO":
                    template_cell = next(c for c in template_rows.findall(f"{{{ns}}}c") if c.get("r") == f"{column}{template_rows.get('r')}")
                    target_cell = next(c for c in row.findall(f"{{{ns}}}c") if c.get("r") == f"{column}{row.get('r')}")
                    if "s" in template_cell.attrib:
                        target_cell.set("s", template_cell.get("s"))
        province_row = last_city_row + 1
        row = rows[province_row]
        values = {
            "D": province["city"], "E": float(province["pm25_current"]), "F": "", "G": float(province["pm25_prior"]),
            "H": float(province["pm25_growth"]), "I": "", "J": float(province["good_current"]), "K": "",
            "L": float(province["good_prior"]), "M": float(province["good_change"]), "N": "", "O": int(province["pollution_days"]),
        }
        for column, value in values.items():
            _set_xml_cell(row, column, value)
        _set_xml_cell(rows[start_row], "D", period_title(section))
        current_year = int(section["current_year"])
        prior_year = int(section["prior_year"])
        for column, label in {"E": f"{current_year}年累计", "G": f"{prior_year}年同期", "J": f"{current_year}年累计", "L": f"{prior_year}年同期"}.items():
            _set_xml_cell(rows[start_row + 2], column, label)
        note = (
            f"备注：{current_year}年当前值按本月原始、每月1—9日上月也原始、"
            f"10日起上月及更早审核的口径合并计算；{prior_year}年同期采用剔沙审核报表。"
        )
        _set_xml_cell(rows[province_row + 1], "D", note)

    with zipfile.ZipFile(output_path, "r") as source:
        members = {name: source.read(name) for name in source.namelist()}
    root = ET.fromstring(members["xl/worksheets/sheet1.xml"])
    write_section(root, payload["year"], 37, 41)
    write_section(root, payload["month"], 101, 105)
    members["xl/worksheets/sheet1.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    # 内部工具 sheet_rows()：把工作表的 <row> 节点按行号(r)收集成字典。
    def sheet_rows(sheet_root: ET.Element) -> dict[int, ET.Element]:
        return {int(item.get("r")): item for item in sheet_root.findall(f".//{{{ns}}}sheetData/{{{ns}}}row")}

    # 内部工具 excel_serial()：把 "YYYY-MM-DD" 转成 Excel 日期序列号（自1899-12-30起的天数）。
    def excel_serial(value: str) -> float:
        return float((date.fromisoformat(value) - date(1899, 12, 30)).days)

    # 内部工具 patch_hourly()：把小时热力图数据写入 sheet3 对应单元格。
    def patch_hourly() -> None:
        hourly_root = ET.fromstring(members["xl/worksheets/sheet3.xml"])
        rows = sheet_rows(hourly_root)
        hourly = payload["hourly"]
        _set_xml_cell(rows[3], "D", excel_serial(str(hourly["start_date"])))
        _set_xml_cell(rows[3], "AB", excel_serial(str(hourly["end_date"])))
        for index, hour in enumerate(hourly["hours"], start=4):
            _set_xml_cell(rows[4], chr(64 + index) if index <= 26 else "A" + chr(64 + index - 26), hour["label"])
        columns = [chr(64 + i) if i <= 26 else "A" + chr(64 + i - 26) for i in range(4, 35)]
        first_rows = {"PM2.5": 5, "PM10": 10, "SO2": 15, "NO2": 20, "CO": 25, "O3": 30}
        for pollutant, first_row in first_rows.items():
            for offset, record in enumerate(hourly["pollutants"][pollutant]):
                row = rows[first_row + offset]
                _set_xml_cell(row, "C", record["station"])
                for column, value in zip(columns, record["values"]):
                    _set_xml_cell(row, column, "" if value is None else float(value))
        members["xl/worksheets/sheet3.xml"] = ET.tostring(hourly_root, encoding="utf-8", xml_declaration=True)

    # 内部工具 patch_ranking()：把 PM2.5/O3 全省排名数据写入排名工作表。
    def patch_ranking(sheet_file: str, pollutant: str, first_row: int, title_cell: str, helper_row: int) -> None:
        ranking_root = ET.fromstring(members[sheet_file])
        rows = sheet_rows(ranking_root)
        key = "pm25" if pollutant == "PM2.5" else "o3"
        ranked = sorted(
            [(row, index) for index, row in enumerate(payload["daily"]["rows"])],
            key=lambda item: (
                float(item[0][key]),
                0 if item[0]["city"] == "景德镇市" else 1,
                item[1],
            ),
        )
        values = [float(item[0][key]) for item in ranked]
        for offset, (item, _) in enumerate(ranked):
            rank = 1 + sum(value < float(item[key]) for value in values)
            row = rows[first_row + offset]
            _set_xml_cell(row, "A", rank); _set_xml_cell(row, "B", item["city"]); _set_xml_cell(row, "C", float(item[key]))
            classes = [0.0] * 6
            thresholds = [35, 75, 115, 150, 250] if pollutant == "PM2.5" else [100, 160, 215, 265, 800]
            class_index = next((i for i, threshold in enumerate(thresholds) if float(item[key]) <= threshold), 5)
            classes[class_index] = float(item[key])
            for column, value in zip("EFGHIJKLM", [rank, item["city"], float(item[key]), *classes]):
                _set_xml_cell(row, column, value)
        _set_xml_cell(rows[int(title_cell[1:])], title_cell[0], f"{payload['daily']['date'].replace('-', '年', 1).replace('-', '月', 1)}日")
        helper = rows[helper_row]
        for column, (item, _) in zip([chr(81 + i) for i in range(11)], ranked):
            _set_xml_cell(helper, column, 1 + sum(value < float(item[key]) for value in values))
        helper_values = rows[helper_row + 1]
        for column, (item, _) in zip([chr(81 + i) for i in range(11)], ranked):
            _set_xml_cell(helper_values, column, float(item[key]))
        if pollutant == "PM2.5":
            for offset, item in enumerate(payload["daily"]["rows"], start=19):
                row = rows[offset]
                _set_xml_cell(row, "B", item["city"]); _set_xml_cell(row, "C", float(item["pm25"])); _set_xml_cell(row, "D", 1 + sum(value < float(item["pm25"]) for value in values))
        members[sheet_file] = ET.tostring(ranking_root, encoding="utf-8", xml_declaration=True)

    patch_hourly()
    patch_ranking("xl/worksheets/sheet8.xml", "PM2.5", 3, "B16", 24)
    patch_ranking("xl/worksheets/sheet12.xml", "O3", 5, "B18", 28)
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as target:
        for name, content in members.items():
            target.writestr(name, content)
    (output_dir / "原模板直接复制写入日志.txt").write_text(
        "已直接复制原始 hbk 模板，仅修改第一张表的年/月累计数据、排序和景德镇行样式。\n",
        encoding="utf-8",
    )
    return output_path


# [BEGINNER-GUIDE] 函数 _crop_ranking_content()
# 作用：识别排名截图里的非白内容边界(getbbox)，按内容裁剪并保留少量安全边距。
# 谁调用：crop_ranking_pngs（对每张排名图调用）。
# 返回结果：裁剪后的新 Image 对象。
def _crop_ranking_content(source: Image.Image) -> Image.Image:
    """按实际图表内容收紧排名截图，同时保留少量白色安全边距。"""
    border = 5
    if source.width <= border * 2 or source.height <= border * 2:
        raise DailyChartError("排名截图尺寸异常，无法识别图表范围。")

    # Excel 导出的最外圈带有一像素边框，先忽略边框再寻找非白内容。
    rgb_source = source.convert("RGB")
    inner = rgb_source.crop(
        (border, border, source.width - border, source.height - border)
    ).convert("L")
    mask = inner.point(lambda value: 255 if value < 250 else 0)
    content_box = mask.getbbox()
    if content_box is None:
        raise DailyChartError("排名截图为空，无法识别图表范围。")

    # 只留防止抗锯齿边缘被切掉的窄安全边距；排名图应贴住实际内容，
    # 不能把 Excel 导出画布的大块白边带进最终 PNG。
    horizontal_padding = 12
    vertical_padding = 10
    desired_left = border + content_box[0] - horizontal_padding
    desired_top = border + content_box[1] - vertical_padding
    desired_right = border + content_box[2] + horizontal_padding
    desired_bottom = border + content_box[3] + vertical_padding

    # 当 Excel 图表内容靠近导出画布底边时，补足白边而不是继续压缩图片，
    # 确保城市名、排名和污染物数值下方始终保留完整空间。
    result = Image.new(
        "RGB",
        (desired_right - desired_left, desired_bottom - desired_top),
        "white",
    )
    source_left = max(border, desired_left)
    source_top = max(border, desired_top)
    source_right = min(source.width - border, desired_right)
    source_bottom = min(source.height - border, desired_bottom)
    result.paste(
        rgb_source.crop((source_left, source_top, source_right, source_bottom)),
        (source_left - desired_left, source_top - desired_top),
    )
    return result


# [BEGINNER-GUIDE] 函数 crop_ranking_pngs()
# 作用：把桌面 Excel 导出的两张排名图(PM2.5/O3)裁剪到实际内容边界，去掉外围白边。
# 谁调用：run()（--manual-screenshot 出图后）；crop_rendered_pngs 末尾也会调它。
# 返回结果：无（原地覆盖对应 PNG）。
def crop_ranking_pngs(output_dir: Path, output_date: date) -> None:
    """收紧正式 Excel 导出的两张排名图，不改变图表纵横比例。"""
    suffix = output_date.isoformat()
    for filename in (
        f"PM2.5全省排名_{suffix}.png",
        f"O3全省排名_{suffix}.png",
    ):
        path = output_dir / filename
        if not path.is_file():
            raise DailyChartError(f"缺少待裁剪截图：{filename}")
        with Image.open(path) as source:
            _crop_ranking_content(source).save(path)


# [BEGINNER-GUIDE] 函数 crop_rendered_pngs()
# 作用：裁剪默认出图（Node 脚本）生成的 年累计/月累计/小时热力图，裁掉表头空白，
#       再调用 crop_ranking_pngs 收紧两张排名图。
# 谁调用：run()（默认 run_builder 出图后）。
# 返回结果：无（原地覆盖对应 PNG）。
def crop_rendered_pngs(output_dir: Path, target_date: date) -> None:
    """裁掉 Excel 表头，并收紧两张排名图的外围空白。"""
    suffix = target_date.isoformat()
    crop_specs = {
        f"年累计_{suffix}.png": (56, 34, 0, None),
        f"月累计_{suffix}.png": (56, 34, 0, None),
        f"小时热力图_{suffix}.png": (46, 25, 0, None),
    }
    for filename, (left, top, right, target_ratio) in crop_specs.items():
        path = output_dir / filename
        if not path.is_file():
            raise DailyChartError(f"缺少待裁剪截图：{filename}")
        with Image.open(path) as source:
            if source.width <= left + right or source.height <= top:
                raise DailyChartError(f"截图尺寸异常，无法裁剪：{filename}")
            cropped = source.crop((left, top, source.width - right, source.height))
            if target_ratio is not None:
                target_height = max(1, round(cropped.width / target_ratio))
                cropped = cropped.resize(
                    (cropped.width, target_height), Image.Resampling.LANCZOS
                )
            cropped.save(path)

    crop_ranking_pngs(output_dir, target_date)


# [BEGINNER-GUIDE] 函数 payload_from_sample()
# 作用：--sample 模式：读取项目内 sample_payload.json 作为出图数据，不访问平台，
#       仅用于离线核对 Excel 公式/版式/图表。
# 谁调用：run()（--sample 分支）。
# 返回结果：元组 (payload 字典, 样例数据日期)。
def payload_from_sample(run_dir: Path) -> tuple[dict[str, object], date]:
    payload = json.loads(SAMPLE_PAYLOAD.read_text(encoding="utf-8"))
    target_date = date.fromisoformat(payload["daily"]["date"])
    payload["generated_at"] = datetime.now(SHANGHAI).isoformat()
    (run_dir / "样例说明.txt").write_text(
        "这是离线样例，仅用于核对 Excel 公式、版式和图表，不代表当日正式平台数据。\n",
        encoding="utf-8",
    )
    return payload, target_date


# [BEGINNER-GUIDE] 函数 build_payload_from_prepared_daily_data()
# 位置：数据准备阶段的"收尾组装"函数。build_live_payload()（在线）和 build_ledger_only_payload()
#       （离线）在各自取完材料后，都把最终组装工作委托给本函数，因此它是两种模式共用的出口。
# 谁调用：build_live_payload() / build_ledger_only_payload()。
# 参数：target_date 统计日；daily 物化后的城市日均数据；hourly 四站小时数据；
#       prior_year_dust_path / prior_month_dust_path 剔沙同比报表；以及各类质控/来源文件信息。
# 主要步骤：
#   1) 对 daily 应用两类修正：apply_city_daily_quality_corrections（质控修正）
#      与 apply_excel_manual_overrides（Excel 人工修正）；
#   2) assess_city_daily_quality 评估城市日值质量，结合站点小时质控结果，
#      计算 status（passed_after_correction / allowed_after_review / review_required_... 等）
#      并写入两份质控文件；
#   3) parse_dust_accumulation 解析两份剔沙报表 → build_accumulation_rows_from_daily
#      生成"年度累计行"和"月度累计行"；build_daily_rows 生成"当日行"；
#      并算景德镇vs赣州 PM2.5 差值；
#   4) 组装并返回最终出图字典。
# 返回结果：最终出图数据字典。这个字典由 run() 序列化为 run_dir/出图数据.json，
#           作为出图脚本（run_builder / run_native_excel_update）的唯一输入。
# 返回字典的顶层键（供理解出图脚本要读什么）：
#   year / month / daily / hourly       四类核心数据（年度、月度、当日、小时）
#   station_hourly_quality_control / city_daily_quality_control   两份质控结果
#   source_files / local_data_reuse    来源文件清单与本地复用记录
#   jingdezhen_ganzhou_pm25_difference 景德镇vs赣州 PM2.5 差值
def build_payload_from_prepared_daily_data(
    *,
    target_date: date,
    run_dir: Path,
    decision_date: date,
    reviewed_end: date | None,
    raw_start: date,
    daily: dict[str, dict[date, dict[str, float | None]]],
    hourly: dict[str, object],
    prior_year_dust_path: Path,
    prior_month_dust_path: Path,
    station_hourly_quality_control: dict[str, object],
    excel_manual_import: dict[str, object],
    source_files: dict[str, object],
    local_data_reuse: dict[str, object],
    data_mode: str,
    reviewed_start: date | None,
    allow_daily_qc_alerts: bool = False,
) -> dict[str, object]:
    """Build one payload from already prepared data for both online and offline modes."""
    # 步骤1：确定年/月累计区间的起止日期（年初、月初）。
    year_start = date(target_date.year, 1, 1)
    month_start = date(target_date.year, target_date.month, 1)
    # 步骤2：对 daily 应用两类修正（质控修正 + Excel 人工值），后者失败转成 DailyChartError。
    applied_daily_corrections = apply_city_daily_quality_corrections(
        daily, target_date=target_date
    )
    try:
        applied_excel_overrides = apply_excel_manual_overrides(
            daily,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH,
            target_date=target_date,
        )
    except CityDailyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc
    # 步骤3：评估城市日值质量，并把"应用了哪些修正"记进质控结果。
    daily_quality_control = assess_city_daily_quality(
        daily, target_date=target_date
    )
    daily_quality_control["applied_corrections"] = (
        applied_daily_corrections + applied_excel_overrides
    )
    # 步骤4：根据"是否有修正 / 是否有报警 / 是否人工放行"，设置质控状态
    #        （passed_after_correction / allowed_after_review 等）。
    if (
        applied_daily_corrections or applied_excel_overrides
    ) and not daily_quality_control["alert_count"]:
        daily_quality_control["status"] = "passed_after_correction"
    daily_quality_control["manual_override"] = bool(
        daily_quality_control["alert_count"] and allow_daily_qc_alerts
    )
    if daily_quality_control["manual_override"]:
        daily_quality_control["status"] = "allowed_after_review"
    # 步骤5：站点小时质控同理设置 manual_override 与状态；有 blocks_output 时按人工放行结果处理。
    station_hourly_quality_control["manual_override"] = bool(
        station_hourly_quality_control.get("blocks_output")
        and allow_daily_qc_alerts
    )
    if station_hourly_quality_control["manual_override"]:
        station_hourly_quality_control["status"] = "allowed_after_review"
        station_hourly_quality_control["blocks_output"] = False
    # 质控是台账旁证和复核提示，不作为停止出图的理由。
    if station_hourly_quality_control.get("blocks_output"):
        station_hourly_quality_control["blocks_output"] = False
        station_hourly_quality_control["status"] = (
            "review_required_but_output_allowed"
        )
    if daily_quality_control["alert_count"] and not allow_daily_qc_alerts:
        daily_quality_control["status"] = "review_required_but_output_allowed"
    # 步骤6：把两份质控结果落盘（JSON + 中文 txt）。
    write_station_hourly_daily_quality_control(
        run_dir, station_hourly_quality_control
    )
    write_city_daily_quality_control(run_dir, daily_quality_control)

    # 步骤7：解析两份剔沙同比报表，生成"年度累计行"和"月度累计行"，并算景德镇-赣州 PM2.5 差值。
    prior_year_rows = parse_dust_accumulation(prior_year_dust_path)
    prior_month_rows = parse_dust_accumulation(prior_month_dust_path)
    year_rows = build_accumulation_rows_from_daily(
        daily,
        prior_year_rows,
        start_date=year_start,
        end_date=target_date,
    )
    month_rows = build_accumulation_rows_from_daily(
        daily,
        prior_month_rows,
        start_date=month_start,
        end_date=target_date,
    )
    pm25_difference = build_jingdezhen_ganzhou_pm25_difference(
        daily,
        start_date=year_start,
        end_date=target_date,
    )
    # 步骤8：整理"来源文件清单"，把质控修正、Excel 人工值、两份剔沙报表的路径补进去。
    payload_source_files = dict(source_files)
    payload_source_files.update(
        {
            "quality_corrections": (
                str(DAILY_QC_CORRECTIONS_PATH.resolve())
                if applied_daily_corrections
                else None
            ),
            "excel_ledger_manual_overrides": (
                str(CITY_DAILY_MANUAL_OVERRIDES_PATH.resolve())
                if applied_excel_overrides
                else None
            ),
            "prior_year_dust": str(prior_year_dust_path.resolve()),
            "prior_month_dust": str(prior_month_dust_path.resolve()),
        }
    )
    # 步骤9：组装并返回最终出图字典（顶层键见函数前导读），交给 run() 序列化为 出图数据.json。
    return {
        "generated_at": datetime.now(SHANGHAI).isoformat(),
        "data_mode": data_mode,
        "source_files": payload_source_files,
        "current_year_daily_periods": {
            "reviewed_start": reviewed_start.isoformat() if reviewed_start else None,
            "reviewed_end": reviewed_end.isoformat() if reviewed_end else None,
            "raw_start": raw_start.isoformat(),
            "raw_end": target_date.isoformat(),
            "previous_month_kept_raw": (
                decision_date.day <= PREVIOUS_MONTH_RAW_THROUGH_DAY
            ),
            "previous_month_raw_through_day": PREVIOUS_MONTH_RAW_THROUGH_DAY,
        },
        "year": {
            "start_date": year_start.isoformat(),
            "end_date": target_date.isoformat(),
            "current_year": target_date.year,
            "prior_year": target_date.year - 1,
            "source": (
                f"本年：所有地市日数据更新台账，审核至{reviewed_end or '无审核段'}＋"
                f"原始{raw_start}至{target_date}，按台账有效版本计算；"
                "上年同期：新标准剔沙审核报表"
            ),
            "rows": year_rows,
        },
        "month": {
            "start_date": month_start.isoformat(),
            "end_date": target_date.isoformat(),
            "current_year": target_date.year,
            "prior_year": target_date.year - 1,
            "source": (
                "本月：所有地市日数据更新台账原始（实况），按日均值计算；"
                "上年同月：新标准剔沙审核报表"
            ),
            "rows": month_rows,
        },
        "daily": {
            "date": target_date.isoformat(),
            "source": "所有地市日数据更新台账／原始（实况）／十五五国控站",
            "rows": build_daily_rows(daily, target_date=target_date),
        },
        "station_hourly_quality_control": station_hourly_quality_control,
        "city_daily_quality_control": daily_quality_control,
        "city_daily_corrections": applied_daily_corrections,
        "city_daily_excel_overrides": applied_excel_overrides,
        "city_daily_excel_import": {
            "status": excel_manual_import.get("status"),
            "override_count": len(excel_manual_import.get("overrides", [])),
        },
        "local_data_reuse": local_data_reuse,
        "hourly": hourly,
        "jingdezhen_ganzhou_pm25_difference": pm25_difference,
    }


# 在线数据入口：准备正式每日五图的数据；在取数完成后把数据字典交回 run()。
# [BEGINNER-GUIDE] 函数 build_live_payload()
# 位置：主路线核心。run() 在"非 --sample、非 --ledger-only"的默认分支（日常菜单）调用本函数，
#       它是整个"下载数据 → 整理出图数据"的真正主体。
# 谁调用：run()（默认在线分支）；本函数末尾把成果委托给 build_payload_from_prepared_daily_data()。
# 参数（由 run() 传入）：
#   target_date  统计日（=汇报日前一天），决定各报表查询区间与累计范围；
#   run_dir      本次归档目录，下载件、台账记录、质控结果都写在这里；
#   state_path   平台登录会话文件路径，在线下载时恢复登录态；
#   show_browser 是否显示自动化浏览器窗口；
#   allow_daily_qc_alerts 人工复核后是否放行质控报警（默认不放行）；
#   policy_date  判断"原始值/审核值"切换口径的日期（默认=统计日次日）。
# 六个阶段（函数体内以 print("x/6 ...") 标注，按执行顺序）：
#   1/6 取得上年同期剔沙审核报表（本地优先）；2/6 取得上年同月剔沙审核报表；
#   3/6 下载统计日城市日均原始值并写入长期台账（不足时拒绝入账）；
#   4/6 次月10日审核切换：必要时下载上月审核值替换来源层并登记审核完成；
#   5/6 获取全省国控站小时值，独立复算 PM2.5 日值，用于当日验核；
#   6/6 获取景德镇四国控站连续 31 小时数据，供热力图使用。
# 返回结果：最终出图数据字典（由 build_payload_from_prepared_daily_data 组装），交回 run() 写盘。
# 外部副作用：下载平台报表到 raw_dir、读写城市日值台账/小时台账、写审计 json、可能驱动浏览器。
def build_live_payload(
    *,  # 后续参数必须写名字传入，避免把日期、路径等位置传反。
    target_date: date,  # run() 算出的统计日，决定各份报表查询的日期范围。
    run_dir: Path,  # 本次归档目录，用来保存下载件、台账记录和质控结果。
    state_path: Path,  # 登录状态文件位置，需要访问平台时由下载函数使用。
    show_browser: bool,  # True 显示平台浏览器，False 在后台操作。
    allow_daily_qc_alerts: bool = False,  # 人工复核报警后是否允许继续，默认不放行。
    policy_date: date | None = None,  # 用于选择原始值或审核值口径的日期，可由 run() 传入。
) -> dict[str, object]:  # 返回整理好的图表数据，供 run() 写入出图数据 JSON。
    # 每日归档按材料用途分类：平台下载件统一进入“下载数据”，
    # 工作簿、图片、计算台账和日志仍保留在本次归档外层。
    raw_dir = daily_download_directory(run_dir)  # 建立或定位“下载数据”子目录，平台报表统一存放这里。

    try:
        excel_manual_import = import_excel_manual_overrides(
            project_dir=PROJECT,
            ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH,
            year=target_date.year,  # 只导入统计日所在年份的人工修正。
        )
    except CityDailyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc

    year_start = date(target_date.year, 1, 1)  # 年累计数据的起始日期。
    month_start = date(target_date.year, target_date.month, 1)  # 统计日所在月份的第一天。
    decision_date = policy_date or (target_date + timedelta(days=1))  # 优先使用汇报日期；未提供时按统计日次日判断口径。
    # 按项目的跨月规则计算年内审核值区间和原始值区间，后面用它们检查台账是否完整。
    reviewed_end, raw_start = current_year_daily_periods(
        target_date, policy_date=decision_date
    )
    prior_year_start = date(target_date.year - 1, 1, 1)  # 去年1月1日，作为同比报表查询起点。
    prior_target_date = previous_year_date(target_date)  # 把统计日映射成去年对应日期，日期规则由辅助函数处理。
    prior_month_start = previous_year_date(month_start)  # 去年同月的起始日期。

    local_data_reuse: dict[str, object] = {}  # 记录每份报表来自缓存、手工文件还是平台，之后写入清单。
    dust_report_path = "/Page/CityPollutantAnChangeNSD_Copy_2"  # 平台内上年同期剔沙审核报表的页面路径。
    try:
        # 阶段1：取得上年同期报表，优先复用本地有效文件。
        print("  1/6 获取上年同期剔沙审核报表（本地优先，新标准）……")
        prior_year_dust_path, local_data_reuse["prior_year_dust"] = (
            acquire_official_report(
                index_path=DAILY_OFFICIAL_CACHE_INDEX_PATH,
                cache_root=DAILY_LOCAL_CACHE_ROOT,
                category="dust_reference",
                query=dust_reference_query(
                    report_type="prior_year_dust",
                    start_date=prior_year_start,
                    end_date=prior_target_date,
                ),
                destination=raw_dir
                / f"剔沙审核_新标准_年同期_{prior_year_start}_{prior_target_date}.xls",
                validator=lambda path: validate_dust_reference_export(
                    path,
                    start_date=prior_year_start,
                    end_date=prior_target_date,
                    structure_parser=parse_dust_accumulation,
                ),
                downloader=lambda destination: download_text_report(
                    state_path=state_path,
                    output_path=destination,
                    parent_labels=DUST_PARENT_LABELS,
                    intermediate_labels=DUST_CHILD_LABELS,
                    report_labels=DUST_REPORT_LABELS,
                    start_date=prior_year_start,
                    end_date=prior_target_date,
                    verity_state="1",
                    show_browser=show_browser,
                    ns_type=PRIOR_DUST_NS_TYPE,
                    direct_report_path=dust_report_path,
                ),
                manual_directory=DAILY_MANUAL_IMPORT_ROOT / "同比参考报表",
                historical_roots=[OUTPUT_ROOT],
            )
        )
        # 阶段2：取得上年同月报表，供同月累计比较使用。
        print("  2/6 获取上年同月剔沙审核报表（本地优先，新标准）……")
        prior_month_dust_path, local_data_reuse["prior_month_dust"] = (
            acquire_official_report(
                index_path=DAILY_OFFICIAL_CACHE_INDEX_PATH,
                cache_root=DAILY_LOCAL_CACHE_ROOT,
                category="dust_reference",
                query=dust_reference_query(
                    report_type="prior_month_dust",
                    start_date=prior_month_start,
                    end_date=prior_target_date,
                ),
                destination=raw_dir
                / f"剔沙审核_新标准_月同期_{prior_month_start}_{prior_target_date}.xls",
                validator=lambda path: validate_dust_reference_export(
                    path,
                    start_date=prior_month_start,
                    end_date=prior_target_date,
                    structure_parser=parse_dust_accumulation,
                ),
                downloader=lambda destination: download_text_report(
                    state_path=state_path,
                    output_path=destination,
                    parent_labels=DUST_PARENT_LABELS,
                    intermediate_labels=DUST_CHILD_LABELS,
                    report_labels=DUST_REPORT_LABELS,
                    start_date=prior_month_start,
                    end_date=prior_target_date,
                    verity_state="1",
                    show_browser=show_browser,
                    ns_type=PRIOR_DUST_NS_TYPE,
                    direct_report_path=dust_report_path,
                ),
                manual_directory=DAILY_MANUAL_IMPORT_ROOT / "同比参考报表",
                historical_roots=[OUTPUT_ROOT],
            )
        )
    except (OfficialReportCacheError, DailyOfficialValidationError) as exc:
        raise DailyChartError(str(exc)) from exc

    # “所有地市日数据更新”改为持久台账：日常只下载统计日一天的原始值。
    # 每月10日起，如上月审核值尚未入账，再仅下载上月整月审核值替换来源层；
    # 人工修正仍在物化后应用，不会被平台后续修订覆盖。
    # 下列阶段按顺序取得报表和站点数据；先读入可跨运行保存的城市日值台账。
    # ledger 是"城市日均值长期台账"：跨运行持久保存，是计算累计指标的唯一数据来源。
    # 本函数随后对它做三类操作：merge_city_daily_source 合入新下载数据、
    # record_completed_monthly_review 登记月度审核、save_ledger 写回磁盘。
    ledger = load_ledger(CITY_DAILY_LEDGER_PATH)  # 读入跨运行保存的城市日数据总台账。
    ledger_updates: list[dict[str, object]] = []  # 暂存本次台账新增或替换的来源，供审计文件记录。
    # 阶段3：下载统计日城市日均原始值；下载完整并解析后才会合入长期台账。
    print(f"  3/6 下载{target_date}城市日均原始数据并写入台账……")
    raw_path, national_stations = download_city_daily_data(
        state_path=state_path,
        output_dir=raw_dir,
        start_date=target_date,
        end_date=target_date,
        expected_stations=EXPECTED_NATIONAL_STATION_COUNT,
        show_browser=show_browser,
        verity_state="0",
        file_tag="raw_daily_update",
        ns_type="2",
    )
    target_raw_daily = parse_city_daily([raw_path])  # 将平台表格转换成按城市和日期可查询的记录。
    if not target_daily_is_complete(target_raw_daily, target_date=target_date):  # 缺少任一所需数据时，拒绝把不完整结果写入台账。
        raise DailyChartError(f"{target_date}城市日均原始数据不完整，未写入台账。")
    ledger_updates.append(
        merge_city_daily_source(
            ledger,
            target_raw_daily,
            source_kind="raw",
            source_file=raw_path,
        )
    )

    reviewed_path: Path | None = None  # 只有本次触发上月审核更新时才会改成实际文件路径。
    previous_month_end = month_start - timedelta(days=1)
    previous_month_start = previous_month_end.replace(day=1)
    monthly_review_record = ledger.get("monthly_review_records", {}).get(
        previous_month_start.strftime("%Y-%m")
    )
    # 只有明确登记“审核完成”才切换到审核来源；数据齐全本身不能证明审核已完成。
    if (
        previous_month_start.year == target_date.year
        and monthly_review_refresh_required(
            ledger,
            month_start=previous_month_start,
            as_of_date=decision_date,
        )
    ):
        print(
            f"  4/6 次月10日审核切换：下载{previous_month_start}至"
            f"{previous_month_end}审核数据并更新台账……"
        )
        reviewed_path, reviewed_stations = download_city_daily_data(
            state_path=state_path,
            output_dir=raw_dir,
            start_date=previous_month_start,
            end_date=previous_month_end,
            expected_stations=EXPECTED_NATIONAL_STATION_COUNT,
            show_browser=show_browser,
            verity_state="1",
            file_tag="reviewed_monthly_update",
            ns_type="2",
        )
        if reviewed_stations != national_stations:
            raise DailyChartError("月度审核更新与当日原始数据的国控站清单不一致。")
        ledger_updates.append(
            merge_city_daily_source(
                ledger,
                parse_city_daily([reviewed_path]),
                source_kind="reviewed",
                source_file=reviewed_path,
            )
        )
        incomplete_month = missing_city_daily_dates(
            ledger,
            cities=CITY_SET,
            start_date=previous_month_start,
            end_date=previous_month_end,
            source_kind="reviewed",
        )
        if incomplete_month:
            raise DailyChartError(
                f"{previous_month_start:%Y年%m月}审核文件未完整覆盖全部城市和日期，"
                "本次未登记为审核完成。"
            )
        monthly_review_record = record_completed_monthly_review(
            ledger,
            month_start=previous_month_start,
            month_end=previous_month_end,
            source_file=reviewed_path,
            city_count=len(CITY_SET),
        )

    save_ledger(CITY_DAILY_LEDGER_PATH, ledger)  # 把当天更新和本月审核结果写回长期台账。
    try:
        city_daily_ledger_excel = export_city_daily_ledger_excel(
            project_dir=PROJECT,
            ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH,
            year=target_date.year,  # 导出统计日期所在年份的城市日值台账 Excel。
        )
    except CityDailyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc
    # 出图前检查审核段与原始段是否有日期缺口；发现缺数就停止，避免生成不完整累计值。
    missing_reviewed = (
        missing_city_daily_dates(
            ledger,
            cities=CITY_SET,
            start_date=year_start,
            end_date=reviewed_end,
            source_kind="reviewed",
        )
        if reviewed_end is not None
        else []
    )
    missing_raw = missing_city_daily_dates(
        ledger,
        cities=CITY_SET,
        start_date=raw_start,
        end_date=target_date,
        source_kind="raw",
    )
    if missing_reviewed or missing_raw:
        first_missing = (missing_reviewed or missing_raw)[0]
        source_label = "审核" if missing_reviewed else "原始"
        raise DailyChartError(
            f"“所有地市日数据更新”台账缺少{first_missing}及附近的{source_label}数据。"
            "为避免自动重复下载历史数据，程序已停止；请先用已有历史下载件补齐台账。"
        )
    try:
        # daily 是把台账"物化"成按日期口径组合好的城市日数据（审核值+原始值合并），
        # 它是后续"计算累计指标"和"出图"的直接数据来源。
        daily = materialize_city_daily_ledger(  # 按日期口径把审核值和原始值组合成城市日数据。
            ledger,
            cities=CITY_SET,
            start_date=year_start,
            end_date=target_date,
            raw_start=raw_start,
        )
    except CityDailyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc
    # 汇总本次台账更新的来源和口径，写入归档便于日后追溯。
    ledger_audit = {
        "ledger_file": str(CITY_DAILY_LEDGER_PATH.resolve()),                     # 台账文件完整路径
        "ledger_excel": str(city_daily_ledger_excel.resolve()),                   # 台账 Excel 完整路径
        "target_date": target_date.isoformat(),                                   # 本次统计日
        "policy_date": decision_date.isoformat(),                                 # 口径判断日（用审核还是原始）
        "daily_download_period": [target_date.isoformat(), target_date.isoformat()],  # 本次下载范围：仅统计日当天
        "reviewed_switch_day": 10,                                                # 规则：每月10号起上月改用审核值
        "effective_reviewed_end": reviewed_end.isoformat() if reviewed_end else None,  # 审核段截止日（无则 None）
        "effective_raw_start": raw_start.isoformat(),                             # 原始段起始日
        "updates": ledger_updates,                                                # 本次各次下载合并的摘要
        "monthly_review_record": monthly_review_record,                           # 本月审核进度记录
    }
    ledger_audit_path = run_dir / "所有地市日数据更新台账记录.json"               # 本次运行档案文件路径
    ledger_audit_path.write_text(                                                # 把 ledger_audit 写成 JSON 存档
        json.dumps(ledger_audit, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    if reviewed_path is None:
        print("  4/6 台账历史段完整，本次不下载历史城市日值。")

    all_station_codes, all_station_names = select_all_national_stations(
        national_stations
    )
    hourly_report_path = "/Page/StationSearchHourQuery"
    station_qc_end_date = target_date + timedelta(days=1)
    # 阶段5：获取全省站点小时值，用独立计算结果核对平台给出的城市日均值。
    print("  5/6 获取全省国控站01时至次日00时数据用于当日验核（本地优先）……")  # 进入第5步：拿全省小时数据
    try:  # 下面这段可能出错，出错就交给 except 处理
        # 核心动作：acquire_official_report = 去平台/本地取一份官方小时数据报表。
        # 返回两样：文件路径、以及"是否从本地缓存复用"的标记。
        station_qc_hourly_path, local_data_reuse["province_hourly_pm25_qc"] = (
            acquire_official_report(
                index_path=DAILY_OFFICIAL_CACHE_INDEX_PATH,  # 本地缓存的"索引"文件，用来查有没有现成的
                cache_root=DAILY_LOCAL_CACHE_ROOT,            # 本地缓存放哪
                category="province_hourly_pm25_qc",           # 这份数据的类别名
                query={                                       # 要查什么数据，一项一项写清楚
                    "date": target_date.isoformat(),          # 统计日
                    "start_date": target_date.isoformat(),    # 查询开始日期
                    "end_date": station_qc_end_date.isoformat(),  # 查询结束日期（统计日+1天）
                    "start_hour": 1,                          # 从01时开始
                    "end_hour": 0,                            # 到次日00时结束
                    "station_codes": sorted(all_station_codes),   # 要查的站点编号（排序后）
                    "station_names": sorted(all_station_names),   # 要查的站点名称（排序后）
                    "verity_state": "0",                      # 要原始值
                    "ns_type": "1",                           # 评价标准
                    "report_path": hourly_report_path,        # 平台里小时数据页面的路径
                },
                destination=raw_dir                            # 下载好的文件存到 raw_dir 目录下
                / (
                    f"全省国控站小时质控_{target_date}_01至"      # 文件名带上统计日，方便辨认
                    f"{station_qc_end_date}_00.xls"
                ),
                validator=lambda path: validate_province_hourly_qc_export(  # 下载后检查这份数据对不对
                    path,
                    target_date=target_date,
                    expected_station_names=all_station_names,
                ),
                downloader=lambda destination: download_text_report(  # 真正执行下载的动作
                    state_path=state_path,
                    output_path=destination,
                    parent_labels=HOURLY_PARENT_LABELS,
                    intermediate_labels=HOURLY_CHILD_LABELS,
                    report_labels=HOURLY_REPORT_LABELS,
                    start_date=target_date,
                    end_date=station_qc_end_date,
                    verity_state="0",
                    show_browser=show_browser,
                    station_codes=all_station_codes,
                    station_names=all_station_names,
                    ns_type="1",
                    select_hourly=True,                        # 选"小时"数据
                    hourly_window=True,                        # 按小时窗口取
                    hourly_start_hour=1,                       # 从01时
                    hourly_end_hour=0,                         # 到次日00时
                    direct_report_path=hourly_report_path,
                ),
                manual_directory=DAILY_MANUAL_IMPORT_ROOT / "全省小时质控",  # 人工放文件时找这个目录
                historical_roots=[OUTPUT_ROOT],                # 还可以去历史输出目录里找
            )
        )
    except (OfficialReportCacheError, DailyOfficialValidationError) as exc:  # 获取/校验失败，统一转成图表错误抛出去
        raise DailyChartError(str(exc)) from exc

    station_codes, station_names = select_target_stations(national_stations)  # 从站点名单里挑出目标站点
    # 阶段6：准备景德镇四个国控站连续31小时数据，供热力图使用。
    print("  6/6 获取景德镇四国控站31小时数据（连续小时台账优先）……")
    hourly_end = target_date + timedelta(days=1)
    try:
        hourly_path, hourly, local_data_reuse["four_station_hourly"] = (
            acquire_four_station_hourly_window(
                ledger_path=FOUR_STATION_HOURLY_LEDGER_PATH,
                cache_root=DAILY_LOCAL_CACHE_ROOT,
                archive_roots=[OUTPUT_ROOT],
                manual_directory=DAILY_MANUAL_IMPORT_ROOT / "四国控站小时",
                destination=raw_dir
                / f"四国控站小时值_{target_date}_01至{hourly_end}_07.xls",
                stations=station_names,
                start_date=target_date,
                end_date=hourly_end,
                downloader=lambda destination: download_text_report(
                    state_path=state_path,
                    output_path=destination,
                    parent_labels=HOURLY_PARENT_LABELS,
                    intermediate_labels=HOURLY_CHILD_LABELS,
                    report_labels=HOURLY_REPORT_LABELS,
                    start_date=target_date,
                    end_date=hourly_end,
                    verity_state="0",
                    show_browser=show_browser,
                    station_codes=station_codes,
                    station_names=station_names,
                    ns_type="1",
                    select_hourly=True,
                    hourly_window=True,
                    direct_report_path=hourly_report_path,
                ),
            )
        )
    except StationHourlyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc

    try:
        hourly_manual_import = import_excel_manual_quality_actions(
            project_dir=PROJECT,
            ledger_path=FOUR_STATION_HOURLY_LEDGER_PATH,
            year=target_date.year,  # 导入统计日期所在年份的小时质控人工处理。
        )
        hourly_manual_workbook = export_station_hourly_manual_workbook(
            project_dir=PROJECT,
            ledger_path=FOUR_STATION_HOURLY_LEDGER_PATH,
            year=target_date.year,  # 导出统计日期所在年份的小时质控工作簿。
        )
        hourly = build_hourly_payload_from_ledger(
            load_hourly_ledger(FOUR_STATION_HOURLY_LEDGER_PATH),
            stations=station_names,
            start_date=target_date,
            end_date=hourly_end,
        )
        local_data_reuse["four_station_hourly"]["manual_excel"] = {
            **hourly_manual_import,
            "workbook": str(hourly_manual_workbook.resolve()),
        }
    except StationHourlyLedgerError as exc:
        raise DailyChartError(str(exc)) from exc

    # 将全省站点小时数据独立复算的日均值与城市日值比较，生成质控结果。
    station_hourly_quality_control = assess_city_daily_with_station_hours(
        daily,
        station_qc_hourly_path,
        target_date=target_date,
        expected_station_names=all_station_names,
    )
    station_hourly_quality_control["reviewed_target_available"] = False          # 明确记录本次未使用统计日审核值。
    station_hourly_quality_control["reviewed_target_probe_error"] = None         # 这里没有进行审核值探测，因此没有探测错误。
    station_hourly_quality_control["reviewed_target_file"] = None                # 质控结果中注明没有审核值文件路径。
    station_hourly_quality_control["output_daily_source"] = "台账／原始（实况）"  # 标记本次出图日值的来源。

    # 六阶段材料准备完毕；委托公共组装函数应用修正与质控，再返回最终出图数据。
    # 【教学】这是 build_live_payload 的收尾：把前面准备的所有材料打包交给组装函数，
    # 由它应用修正与质控、生成最终出图数据，然后把结果 return 回给上层 run()。
    return build_payload_from_prepared_daily_data(
        target_date=target_date,                                    # 统计日
        run_dir=run_dir,                                            # 本次运行目录
        decision_date=decision_date,                                # 口径判断日
        reviewed_end=reviewed_end,                                  # 审核段截止日
        raw_start=raw_start,                                        # 原始段起始日
        daily=daily,                                                # 城市日均值（台账物化出的）
        hourly=hourly,                                              # 四站小时数据（含人工修正）
        prior_year_dust_path=prior_year_dust_path,                  # 去年同期扬尘数据路径
        prior_month_dust_path=prior_month_dust_path,                # 上月同期扬尘数据路径
        station_hourly_quality_control=station_hourly_quality_control,  # 小时质控结果
        excel_manual_import=excel_manual_import,                    # 人工导入的修正
        source_files={                                              # 本次用到的所有文件路径，供追溯
            "reviewed": str(reviewed_path.resolve())                # 审核文件（没下载就是 None）
            if reviewed_path is not None
            else None,
            "raw": str(raw_path.resolve()),                         # 当天原始数据文件
            "hourly": str(hourly_path.resolve()),                   # 四站小时文件
            "station_hourly_manual_workbook": str(                  # 小时质控人工工作簿
                hourly_manual_workbook.resolve()
            ),
            "station_hourly_quality_control": str(                  # 全省小时质控文件
                station_qc_hourly_path.resolve()
            ),
            "city_daily_ledger": str(CITY_DAILY_LEDGER_PATH.resolve()),          # 城市日值台账
            "city_daily_ledger_excel": str(city_daily_ledger_excel.resolve()),   # 台账 Excel
            "city_daily_ledger_audit": str(ledger_audit_path.resolve()),         # 台账运行档案
        },
        local_data_reuse=local_data_reuse,                          # 哪些数据是本地复用的
        data_mode="online_local_first",                             # 数据模式：在线优先、本地兜底
        reviewed_start=year_start if reviewed_path is not None else None,  # 审核段起点（有审核才非空）
        allow_daily_qc_alerts=allow_daily_qc_alerts,                # 是否允许日报质控告警
    )


# [BEGINNER-GUIDE] 函数 build_ledger_only_payload()
# 作用：--ledger-only 模式：不从平台下载，只从本地长期台账+缓存离线重建出图数据，
#       缺失材料时直接报错。与 build_live_payload 并列，是 run() 的第二个数据来源分支。
# 谁调用：run()（--ledger-only 分支）。
# 返回结果：最终出图数据字典（同样交给 build_payload_from_prepared_daily_data 组装）。
def build_ledger_only_payload(
    *,
    target_date: date,
    run_dir: Path,
    policy_date: date | None = None,
    allow_daily_qc_alerts: bool = False,
) -> dict[str, object]:
    """Build the daily payload strictly from long-term local data and caches."""
    # 步骤1：建下载目录（离线模式仍沿用该目录结构），并算出与在线模式相同的一批日期/口径变量。
    daily_download_directory(run_dir)
    year_start = date(target_date.year, 1, 1)
    month_start = date(target_date.year, target_date.month, 1)
    decision_date = policy_date or (target_date + timedelta(days=1))
    reviewed_end, raw_start = current_year_daily_periods(
        target_date, policy_date=decision_date
    )
    prior_year_start = date(target_date.year - 1, 1, 1)
    prior_target_date = previous_year_date(target_date)
    prior_month_start = previous_year_date(month_start)
    # 步骤2：从本地台账+缓存一次性加载全部离线材料（城市日值、小时、同比等）；
    #        缺失材料会抛 DailyLedgerOnlyError，这里转成 DailyChartError。
    try:
        materials = load_ledger_only_materials(
            target_date=target_date,
            year_start=year_start,
            raw_start=raw_start,
            prior_year_start=prior_year_start,
            prior_month_start=prior_month_start,
            prior_target_date=prior_target_date,
            project_dir=PROJECT,
            city_ledger_path=CITY_DAILY_LEDGER_PATH,
            corrections_path=DAILY_QC_CORRECTIONS_PATH,
            overrides_path=CITY_DAILY_MANUAL_OVERRIDES_PATH,
            report_cache_index_path=DAILY_OFFICIAL_CACHE_INDEX_PATH,
            hourly_ledger_path=FOUR_STATION_HOURLY_LEDGER_PATH,
            cities=CITY_SET,
            stations=TARGET_STATIONS,
            dust_structure_parser=parse_dust_accumulation,
        )
    except DailyLedgerOnlyError as exc:
        raise DailyChartError(str(exc)) from exc

    # 步骤3：写一份"离线材料检查"审计 JSON，记录本次用了哪些本地文件。
    offline_audit_path = run_dir / "本地台账离线材料检查.json"
    offline_audit = {
        "data_mode": "ledger_only_offline",
        "target_date": target_date.isoformat(),
        "network_allowed": False,
        "city_daily_ledger": str(CITY_DAILY_LEDGER_PATH.resolve()),
        "city_daily_ledger_excel": str(materials["city_ledger_workbook"]),
        "four_station_hourly_ledger": str(
            FOUR_STATION_HOURLY_LEDGER_PATH.resolve()
        ),
        "four_station_hourly_manual_workbook": str(
            materials["station_hourly_manual_workbook"]
        ),
        "exact_cache_reads": materials["offline_audit"],
    }
    offline_audit_path.write_text(
        json.dumps(offline_audit, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    station_hourly_quality_control = {
        "target_date": target_date.isoformat(),
        "status": "not_run_in_ledger_only_offline_mode",
        "blocks_output": False,
        "manual_override": False,
        "suspicious_numeric_hour_count": 0,
        "rejected_flagged_count": 0,
        "alerts": [],
        "city_checks": [],
        "policy": {
            "automatic_exclusion": False,
            "method": "离线重生成不重复执行全省小时交叉质控；沿用长期台账有效值。",
        },
        "output_daily_source": "城市日值长期台账effective data＋Excel人工有效值",
    }
    return build_payload_from_prepared_daily_data(
        target_date=target_date,
        run_dir=run_dir,
        decision_date=decision_date,
        reviewed_end=reviewed_end,
        raw_start=raw_start,
        daily=materials["daily"],
        hourly=materials["hourly"],
        prior_year_dust_path=materials["prior_year_dust_path"],
        prior_month_dust_path=materials["prior_month_dust_path"],
        station_hourly_quality_control=station_hourly_quality_control,
        excel_manual_import=materials["excel_manual_import"],
        source_files={
            "reviewed": None,
            "raw": None,
            "hourly": str(FOUR_STATION_HOURLY_LEDGER_PATH.resolve()),
            "station_hourly_manual_workbook": str(
                materials["station_hourly_manual_workbook"]
            ),
            "station_hourly_quality_control": None,
            "city_daily_ledger": str(CITY_DAILY_LEDGER_PATH.resolve()),
            "city_daily_ledger_excel": str(materials["city_ledger_workbook"]),
            "city_daily_ledger_audit": str(offline_audit_path.resolve()),
        },
        local_data_reuse=materials["offline_audit"],
        data_mode="ledger_only_offline",
        reviewed_start=year_start if reviewed_end is not None else None,
        allow_daily_qc_alerts=allow_daily_qc_alerts,
    )


# [BEGINNER-GUIDE] 函数 write_manifest()
# 作用：写本次归档的"数据口径与文件清单"说明文件（含数据模式、统计口径、来源文件等），
#       便于日后追溯本次出图用了什么数据、什么口径。
# 谁调用：run()（写差值记录后）。
# 返回结果：无；副作用是写入清单 JSON。
def write_manifest(run_dir: Path, payload: dict[str, object], sample: bool) -> None:
    data_mode = str(payload.get("data_mode") or ("sample" if sample else "online_local_first"))
    manifest = {
        "mode": (
            "sample"
            if sample
            else "ledger_only_offline"
            if data_mode == "ledger_only_offline"
            else "formal"
        ),
        "data_mode": data_mode,
        "network_access": (
            "forbidden" if data_mode == "ledger_only_offline" else "normal"
        ),
        "created_at": datetime.now(SHANGHAI).isoformat(),
        "rules": {
            "year_and_month_accumulation": (
                "本年/本月当前值：所有地市日数据更新台账；本月使用原始，每月1—9日"
                "上月整月也使用原始，10日起上月及更早使用审核；计算PM2.5、优良率"
                "和污染天数；上年同期值：新标准剔沙审核报表"
            ),
            "daily_city": (
                "城市日值长期台账effective data＋年度Excel人工有效值；完全离线"
                if data_mode == "ledger_only_offline"
                else "所有地市日数据更新台账；每日只下载统计日一天的原始值；"
                "每日排名使用统计日原始（实况）"
            ),
            "daily_city_quality_control": (
                "出图前使用近14日中位数和MAD筛查城市PM2.5、O3、AQI异常抬升；"
                "同时超过绝对增量、倍数和稳健Z阈值时提示复核，不阻断出图且不自动删值"
            ),
            "hourly": (
                "站点监测数据查询→小时值；部陶研所、老干部活动中心、"
                "青少年活动中心、兽医站；统计日01时至次日07时"
            ),
            "pm25_difference": (
                "原模板Q4；景德镇市本年PM2.5逐日累计总量减赣州市本年逐日累计总量；"
                "另存TXT"
            ),
            "rank": "Excel RANK.EQ；污染物升序，优良率及其同比增幅降序",
        },
        "payload_file": "出图数据.json",
        "download_directory": DOWNLOAD_DIRECTORY_NAME,
        "data_date": payload["daily"]["date"],
        "actual_periods": payload.get("current_year_daily_periods", {}),
        "source_files": payload.get("source_files", {}),
        "renderer": "尚未执行Excel/WPS更新",
    }
    (run_dir / "数据口径与文件清单.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )


# [BEGINNER-GUIDE] 函数 run()
# 位置：主流程枢纽（总控）。main() 解析完参数后调用它，它是"从数据到结果"的核心调度器。
# 谁调用：main()；本函数不再向上调用其它"门面"，而是把任务分派给下面的阶段函数。
# 参数 args：parse_args() 返回的选项对象，字段如 args.date、args.sample、args.manual_screenshot 等。
# 主要阶段（对应文件头部"执行路线"图，按顺序）：
#   阶段1 定日期  ：publication_date(汇报日) 与 target_date(统计日，默认=汇报日前一天)
#   阶段2 建目录  ：new_run_directory() 在"每日图表归档"下建本次 run_dir
#   阶段3 备数据  ：三选一 payload_from_sample / build_ledger_only_payload / build_live_payload
#   阶段4 写盘    ：把 payload 序列化为 run_dir/出图数据.json；再写差值记录、写清单 manifest
#   阶段5 出图    ：--download-only 提前返回；否则二选一 run_native_excel_update(桌面Excel)
#                   / run_builder(自带Node脚本)，各自随后 crop 出排名图
# 返回结果：本次结果目录 run_dir（Path），交回 main() 用于打印和打开。
# 外部副作用：创建归档目录、写入多个文件（json/txt/excel/png）。
def run(args: argparse.Namespace) -> Path:
    # 接收 parse_args() 整理好的选项；先定日期和本次归档目录，再准备数据并选择出图方式。
    publication_date = args.report_date or datetime.now(SHANGHAI).date()  # 指定了汇报日期就用它，否则取当前北京时间日期。
    target_date = args.date or (publication_date - timedelta(days=1))  # 指定了统计日期就用它，否则统计汇报日期的前一天。
    output_date = target_date if args.sample else publication_date  # 样例按样例数据日期归档，正式任务按汇报日期归档。
    run_dir = new_run_directory(args.output_root, output_date)  # 创建本次独立结果文件夹，返回路径供后续保存文件。
    # 以下三个分支互斥：样例数据、仅本地台账、或常规在线数据。
    if args.sample:
        payload, sample_date = payload_from_sample(run_dir)  # 从项目样例生成出图数据，不访问在线平台。
        if args.date is None and sample_date != target_date:
            # 样例归档到样例数据自身日期，避免把样例误认成今天的正式数据。
            shutil.rmtree(run_dir)  # 删除刚为错误日期创建的空样例运行目录，再按样例实际日期建目录。
            target_date = sample_date  # 把统计日期改成样例文件记录的日期。
            output_date = sample_date  # 归档日期也改为样例日期，避免误认成正式结果。
            run_dir = new_run_directory(args.output_root, output_date)  # 为正确日期创建样例结果目录。
            payload, _ = payload_from_sample(run_dir)  # 在新目录重新读取样例；日期已不需要再接收。
    elif args.ledger_only:
        # 离线分支只从本地台账和缓存准备数据，不下载平台报表。
        payload = build_ledger_only_payload(
            target_date=target_date,  # 让被调用函数知道要计算哪一天。
            run_dir=run_dir,  # 让它把本次过程文件写入刚创建的目录。
            allow_daily_qc_alerts=args.allow_daily_qc_alerts,  # 传递是否允许人工确认质控报警后继续。
            policy_date=publication_date,  # 传递汇报日期，用于选择适用的数据口径。
        )
    else:
        # 普通菜单运行会走这里：准备在线数据所需的出图内容；此调用返回后才会继续导出文件。
        payload = build_live_payload(
            target_date=target_date,  # 传入统计日期，供下载和日期区间计算使用。
            run_dir=run_dir,  # 传入本次结果目录，供下载文件及过程记录保存。
            state_path=args.state.expanduser().resolve(),  # 传入登录状态文件的完整路径，供平台下载程序使用。
            show_browser=args.show_browser,  # 决定连接平台时是否显示浏览器窗口。
            allow_daily_qc_alerts=args.allow_daily_qc_alerts,  # 传递质控报警的人工放行选项。
            policy_date=publication_date,  # 传入汇报日期，供函数选择原始值或审核值口径。
        )
    payload_path = run_dir / "出图数据.json"  # 确定整理后数据的 JSON 文件位置。
    payload_path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"  # 转成可读 JSON 并保留中文，然后写入磁盘。
    )
    write_jingdezhen_ganzhou_pm25_difference(run_dir, payload)  # 根据出图数据另写景德镇与赣州 PM2.5 差值记录。
    write_manifest(run_dir, payload, args.sample)               # 写本次归档的文件清单和数据口径说明。
    if args.download_only:
        # 下载模式只留数据和说明文件，在这里提前返回，不会更新 Excel 或导出图片。
        (run_dir / "仅下载完成.txt").write_text(
            "每日五图所需数据已下载并完成口径整理；未更新Excel，也未导出图片。\n",  # 写明本次只完成数据准备。
            encoding="utf-8",
        )
        return run_dir  # 把结果目录路径交回 main()，让它显示成功信息。
    if args.manual_screenshot:
        # --manual-screenshot 为 True 时，用桌面版 Excel 更新工作簿，再裁出排名图片。
        _workbook, renderer = run_native_excel_update(
            payload_path, run_dir, output_date=output_date  # 提供数据文件、结果目录和图表日期。
        )
        crop_ranking_pngs(run_dir, output_date)  # 从渲染结果中裁出 PM2.5、O3 排名图。
        manifest_path = run_dir / "数据口径与文件清单.json"  # 定位已写出的归档说明文件。
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))  # 读回 JSON，便于补充实际渲染器名称。
        manifest["renderer"] = renderer  # 把本次用到的 Excel 渲染器记入清单。
        manifest_path.write_text(
            json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"  # 写回更新后的清单，并保留中文。
        )
    else:
        # 没有指定 --manual-screenshot 时，改用项目自带的图表生成器。
        run_builder(payload_path, run_dir, output_date=output_date)  # 按数据文件生成 Excel 和图片。
        crop_rendered_pngs(run_dir, output_date)  # 从生成结果中裁出排名图。
    return run_dir  # 两种出图方式都完成后，把结果目录交回 main()。

# [BEGINNER-GUIDE] 函数 main()
# 位置：整个文件的对外入口。文件末尾 `if __name__ == "__main__":` 直接运行时触发它；
#       菜单程序 briefing_launcher.py 的 daily_charts() 也是调用这里的 main()（或 run()）。
# 谁调用：命令行直接运行，或 briefing_launcher.py 的菜单。
# 参数 argv：命令行参数列表（如 ["--date","2026-10-29"]）；为 None 时 argparse 自动读 sys.argv。
# 主要步骤（按执行顺序）：
#   1) 把标准输出流重设为 UTF-8，避免 Windows 下中文提示乱码；
#   2) parse_args(argv) 解析出选项对象 args（如 args.date、args.manual_screenshot）；
#   3) try/except 包裹 run(args)：成功拿到结果目录 output_dir；
#      失败则把完整堆栈写入 ERROR_LOG、打印简要原因、返回退出码 1；
#   4) 成功后删除上次错误日志、打印结果目录；非 --download-only 时用
#      open_output_directory() 在资源管理器打开结果目录；
#   5) 返回退出码 0（成功）或 1（失败）。
# 返回结果：int 退出码（0 成功 / 1 失败），最终由 `raise SystemExit(...)` 交给操作系统，
#           菜单程序据此判断本次出图成功与否。
def main(argv: Sequence[str] | None = None) -> int:
    if hasattr(sys.stdout, "reconfigure"):  # 先确认输出对象支持重设编码。
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # 尽量让中文提示按 UTF-8 输出。
    args = parse_args(argv)  # 取得选项对象，例如 args.manual_screenshot。
    # run() 执行主要取数和出图流程；异常在这里转成用户可见提示和退出码。
    try:
        output_dir = run(args)  # 把解析结果传给调度函数，成功时接收结果目录。
    except (
        BriefingError,
        DailyChartError,
        PlaywrightTimeoutError,
        OSError,
        xlrd.XLRDError,
    ) as exc:
        ERROR_LOG.parent.mkdir(parents=True, exist_ok=True)  # 确保错误日志目录存在。
        ERROR_LOG.write_text(traceback.format_exc(), encoding="utf-8")  # 保存完整错误堆栈供排查。
        print(f"\n每日出图失败：{exc}", file=sys.stderr)  # 将简要原因写到错误输出。
        return 1  # 把失败退出码交给启动此脚本的菜单程序或命令行。
    except Exception as exc:
        ERROR_LOG.parent.mkdir(parents=True, exist_ok=True)  # 确保错误日志目录存在。
        ERROR_LOG.write_text(traceback.format_exc(), encoding="utf-8")  # 保存完整错误堆栈供排查。
        print(f"\n每日出图失败：{type(exc).__name__}: {exc}", file=sys.stderr)  # 显示错误类型和内容。
        return 1  # 把失败退出码交给启动此脚本的菜单程序或命令行。
    ERROR_LOG.unlink(missing_ok=True)  # 成功时清掉上次留下的错误日志。
    print(f"\nExcel 出图模板更新完成：{output_dir}")  # 显示结果文件夹位置。
    if not args.download_only:  # 只下载模式无需打开结果目录；完整出图时才打开。
        open_output_directory(output_dir)  # 在资源管理器显示生成的文件。
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
