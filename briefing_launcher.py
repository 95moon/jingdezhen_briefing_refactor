# 导读：交互式总菜单与调度入口，负责串联简报、每日五图、每周七图、预测及平台登录流程。
"""交互式主菜单与启动入口，按选择调度简报、五图、周图、预测及平台登录流程。"""
from __future__ import annotations

import argparse
import calendar
import json
import os
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Callable

from output_directory import SUPPRESS_AUTO_OPEN_ENV, open_output_directory


PROJECT = Path(__file__).resolve().parent
# 普通项目运行时仍优先使用项目虚拟环境；便携版启动器通过
# JDZ_PYTHON 指定包内解释器，避免把运行路径写死到原电脑。
PYTHON = Path(os.environ.get("JDZ_PYTHON", ""))
if not PYTHON.is_file():
    PYTHON = PROJECT / ".venv" / "Scripts" / "python.exe"
PROVINCIAL_GUIDANCE = PROJECT / "省厅意见_可选.txt"
DAILY_BRIEFING_ROOT = PROJECT / "每日简报归档"
DAILY_CHART_ROOT = PROJECT / "每日图表归档"
NOISE_DAILY_ROOT = PROJECT / "噪声每日图表归档"
WEEKLY_CHART_ROOT = PROJECT / "每周图表归档"


@dataclass(frozen=True)
class SuiteTaskResult:
    label: str
    returncode: int | None           # None 表示未执行（跳过）。
    output_dir: Path | None = None
    creates_graphs: bool = False
    reason: str = ""

    @property
    def succeeded(self) -> bool:
        return self.returncode == 0

    @property
    def skipped(self) -> bool:
        return self.returncode is None


# ── 通用交互、子进程和空气会话。结果类留在前部 ──
def pause() -> None:
    input("\n请按回车键继续……")


def run_python(*arguments: str, suppress_auto_open: bool = False) -> int:
    environment = os.environ.copy()
    environment["PYTHONUTF8"] = "1"
    if suppress_auto_open:
        environment[SUPPRESS_AUTO_OPEN_ENV] = "1"
    return subprocess.run(
        [str(PYTHON), *arguments], cwd=PROJECT, env=environment, check=False
    ).returncode


def run_air_login() -> int:
    return subprocess.run(
        [
            "powershell.exe", "-NoProfile", "-ExecutionPolicy",
            "Bypass", "-File", str(PROJECT / "run_login.ps1"),
            "-ForceLogin",
        ],
        cwd=PROJECT,
        check=False,
    ).returncode


def check_air_session() -> int:
    """Check the reusable air-platform session without opening a login prompt."""
    return run_python("login_portal.py", "--verify")


def ensure_air_session() -> int:
    """Verify and, only when needed, refresh the air-platform session in place."""
    if check_air_session() == 0:
        return 0
    print("空气质量平台会话无效，正在当前窗口按需登录……")
    return run_air_login()


def require(path: Path, message: str) -> bool:
    if path.exists():
        return True
    print(message)
    pause()
    return False


# ── 登录中心和预测接口配置 ──
def login_center() -> int:
    while True:
        os.system("cls")
        print("=" * 58)
        print("环境监测平台统一登录中心")
        print("=" * 58)
        print("[1] 登录可跨运行复用的平台（空气质量 + 省噪声）")
        print("[2] 登录空气质量（污染物）平台")
        print("[3] 登录省噪声监测平台")
        print("[0] 返回主菜单")
        choice = input("\n请选择功能：").strip()

        tasks = {
            "2": ("空气质量平台", run_air_login),
            "3": (
                "省噪声监测平台",
                lambda: run_python("noise_briefing/noise_menu.py", "--login-audit"),
            ),
        }
        if choice == "0" or choice == "":
            return 0
        if choice == "1":
            results: list[tuple[str, int]] = []
            for key in ("2", "3"):
                label, runner = tasks[key]
                print(f"\n正在登录：{label}")
                results.append((label, runner()))
            print("\n统一登录结果：")
            for label, code in results:
                print(f"  {label}：{'成功' if code == 0 else f'失败（代码{code}）'}")
        elif choice in tasks:
            label, runner = tasks[choice]
            code = runner()
            print(f"\n{label}：{'登录成功' if code == 0 else f'登录失败（代码{code}）'}")
        else:
            print("输入无效，请输入0—3。")
            pause()
            continue  # 当前分支已调用 pause()，跳过循环末尾的重复等待
        pause()


def configure_forecast_api() -> int:
    """Configure only the machine-local API key while preserving the bundled model."""
    required = (
        PROJECT / "forecast_models" / "city_forecast_model.json",
        PROJECT / "forecast_data" / "jingdezhen_city_daily.csv",
        PROJECT / "forecast_data" / "era5_daily.csv",
        PROJECT / "templates" / "briefing_template.docx",
    )
    missing = [path for path in required if not path.is_file()]
    if missing:
        print("预测基础文件不完整：")
        for path in missing:
            print(f"  {path}")
        print("请重新安装完整安装包，不要重新训练或手工补文件。")
        pause()
        return 3

    print("=" * 58)
    print("预测功能首次配置")
    print("=" * 58)
    print("随安装包提供的模型和训练数据将直接保留，不会重新训练。")
    print("请把本机的百炼 API Key CSV 文件拖入窗口，或输入完整路径。")
    raw_path = input("API Key CSV：").strip().strip('"').strip("'")
    api_key_csv = Path(raw_path).expanduser()
    if not api_key_csv.is_file():
        print(f"没有找到文件：{api_key_csv}")
        pause()
        return 2

    settings = {
        "api_key_csv": str(api_key_csv.resolve()),
        "vision_model": "qwen3.5-flash",
        "advice_model": "qwen3.5-flash",
        "llm_advice_enabled": True,
        "template": str((PROJECT / "templates" / "briefing_template.docx").resolve()),
        "weather_url": (
            "https://weather.com/zh-CN/cn/jiangxi/jingdezhen/locality/"
            "changjiang-district/tenday"
        ),
        "pollution_xlsx": "",
    }
    private_dir = PROJECT / "private"
    private_dir.mkdir(parents=True, exist_ok=True)
    settings_path = private_dir / "forecast_settings.json"
    settings_path.write_text(
        json.dumps(settings, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(f"预测配置完成：{settings_path}")
    print("下一步请从主菜单进入“空气简报与预测”。")
    pause()
    return 0


# ── 预报、预览、逐小时天气和省级指导 ──
def previous_month_same_day(value: date) -> date:
    year = value.year - (value.month == 1)
    month = 12 if value.month == 1 else value.month - 1
    return date(year, month, min(value.day, calendar.monthrange(year, month)[1]))


def evening_forecast() -> int:
    if not require(PROJECT / "private" / "forecast_settings.json", "预测功能尚未配置，请先在主菜单进入“空气简报与预测 → 初始化或配置预测设置”。"):
        return 3
    if not require(PROJECT / "private" / "storage_state.json", "未找到登录会话，请先在主菜单进入“登录数据平台”。"):
        return 3
    default_target = date.today() + timedelta(days=1)
    print("=" * 58)
    print("景德镇市环境空气质量预测——前一日17时未来三日基准预测")
    print("=" * 58)
    print("程序将刷新最近30天原始日均，并下载前一日01—17时四国控站小时值。")
    print("本次保存不可覆盖的evening_base；次日上午将加入最新实况重新预测。")
    target_text = input(f"拟发布日期［默认 {default_target.isoformat()}］：").strip()
    try:
        target = date.fromisoformat(target_text) if target_text else default_target
    except ValueError:
        print("日期格式不正确，请按 YYYY-MM-DD 输入，例如 2026-08-06。")
        pause()
        return 2
    command = ["forecast_system.py", "evening", "--reference-date", target.isoformat()]
    print(f"\n正在生成 {target.isoformat()} 的evening_base基准预测……")
    evening_exit_code = run_python(*command)
    if evening_exit_code == 0:
        print(f"\n生成完成，请打开：{PROJECT / '每日简报归档' / target.isoformat() / '前一日17时预测'}")
    else:
        print("\n生成失败，请把窗口最后一段错误截图发给 Codex。")
    pause()
    return evening_exit_code


def preview_air_quality_forecast() -> int:
    if not require(PROJECT / "private" / "forecast_settings.json", "预测功能尚未配置，请先在主菜单进入“空气简报与预测 → 初始化或配置预测设置”。"):
        return 3

    default_target = date.today() + timedelta(days=1)
    print("=" * 58)
    print("景德镇市环境空气质量简报——调试预览")
    print("=" * 58)
    print("本功能只用于提前校核，不会写入正式每日归档。")
    target_text = input(f"拟发布日期［默认 {default_target.isoformat()}］：").strip()
    try:
        target = date.fromisoformat(target_text) if target_text else default_target
    except ValueError:
        print("日期格式不正确，请按 YYYY-MM-DD 输入，例如 2026-07-21。")
        pause()
        return 2

    source = input(
        "天气来源［直接回车=重新截取最新Weather.com；输入YYYY-MM-DD=固定复用该日归档］："
    ).strip()
    disable_llm = input("本次是否关闭大语言模型建议以节省费用？［y/N］：").strip().lower() == "y"
    command = ["forecast_system.py", "preview", "--reference-date", target.isoformat()]
    if source:
        command.extend(["--source-date", source])
    if disable_llm:
        command.append("--disable-llm-advice")

    print(f"\n正在生成 {target.isoformat()} 调试预览……")
    preview_exit_code = run_python(*command)
    if preview_exit_code == 0 and input("\n是否同时生成上月同期回测？［y/N］：").strip().lower() == "y":
        comparison = previous_month_same_day(target)
        print(f"正在生成 {comparison.isoformat()} 上月同期回测……")
        backtest = ["forecast_system.py", "preview", "--reference-date", comparison.isoformat()]
        if disable_llm:
            backtest.append("--disable-llm-advice")
        preview_exit_code = run_python(*backtest)

    if preview_exit_code == 0:
        print(f"\n生成完成，请打开：{PROJECT / '调试预览'}")
    else:
        print("\n生成失败，请把窗口最后一段错误截图发给 Codex。")
    pause()
    return preview_exit_code


# ── 启动次日上午预测复核：核验昨日预测并结合今晨最新实况生成 daily_release ──
def run_morning_forecast_review() -> int:
    if not require(PROJECT / "private" / "forecast_settings.json", "预测功能尚未配置，请先在主菜单进入“空气简报与预测 → 初始化或配置预测设置”。"):
        return 3
    if not require(PROJECT / "private" / "storage_state.json", "未找到登录会话，请先在主菜单进入“登录数据平台”。"):
        return 3
    print("\n正在核验昨日预测，并用今晨最新实况与天气生成daily_release……")
    result = run_python("forecast_system.py", "daily")
    print(
        "\n预测复核与发布数据已生成；正式Word仍由人工编辑。"
        if result == 0 else "\n预测复核或daily_release生成失败，请查看窗口最后一段错误。"
    )
    pause()
    return result


def generate_hourly_weather_workbook() -> int:
    """Generate the standalone three-day hourly weather workbook for PPT use."""
    now = datetime.now()
    default_target = (
        now.date()
        if now.hour < 10
        else now.date() + timedelta(days=1)
    )
    print("=" * 58)
    print("未来三天气象详细小时表")
    print("=" * 58)
    print("将自动获取未来三天的气温、风速和逐小时风向；网页截图留证前两天。")
    target_text = input(
        f"第一天日期［默认 {default_target.isoformat()}；10时前为当天，10时后为次日］："
    ).strip()
    try:
        target = date.fromisoformat(target_text) if target_text else default_target
    except ValueError:
        print("日期格式不正确，请按 YYYY-MM-DD 输入，例如 2026-08-23。")
        pause()
        return 2

    print(f"\n正在生成 {target.isoformat()} 至 {(target + timedelta(days=2)).isoformat()} 的逐小时气象表……")
    result = run_python(
        "forecast_system.py",
        "hourly-weather",
        "--reference-date",
        target.isoformat(),
    )
    if result == 0:
        print(f"\n生成完成，请打开：{DAILY_CHART_ROOT / target.isoformat()}")
    else:
        print("\n生成失败，请把窗口最后一段错误截图发给 Codex。")
    pause()
    return result


def generate_recap_and_sms(
    report_date: date | None = None,
    *,
    suppress_auto_open: bool = False,
) -> int:
    """获取昨日数据，生成回顾、区县排名和可独立发布的文字短报。"""
    print("\n正在获取昨日数据并生成回顾与区县排名……")
    recap_arguments = ["generate_briefing.py"]
    sms_arguments = ["forecast_system.py", "sms"]
    if report_date is not None:
        recap_arguments.extend(["--date", (report_date - timedelta(days=1)).isoformat()])
        sms_arguments.extend(["--reference-date", report_date.isoformat()])
    result = run_python(
        *recap_arguments,
        suppress_auto_open=suppress_auto_open,
    )
    if result != 0:
        return result
    print("\n正在生成或更新文字短报……")
    return run_python(
        *sms_arguments,
        suppress_auto_open=suppress_auto_open,
    )


def edit_provincial_guidance() -> int:
    if not PROVINCIAL_GUIDANCE.is_file():
        PROVINCIAL_GUIDANCE.write_text(
            "发布日期：YYYY-MM-DD\n"
            "请把当天省厅意见粘贴到这里。日期与拟发布日期不一致时，程序会自动忽略，防止误用旧意见。\n",
            encoding="utf-8",
        )
    subprocess.Popen(["notepad.exe", str(PROVINCIAL_GUIDANCE)], cwd=PROJECT)
    print("\n已打开“省厅意见_可选.txt”。")
    print("请填写正确发布日期并粘贴当天意见，保存后再运行正式简报或调试预览。")
    print("这是可选功能；不填写或日期不匹配时，程序仍会按本地规则生成建议。")
    pause()
    return 0


# ── 回顾、简报初稿与每日五图 ──
# ── 生成昨日回顾与文字短报：同时更新昨日回顾、区县排名与短报文本 ──
def run_recap_and_sms() -> int:
    if not require(PROJECT / "private" / "storage_state.json", "未找到登录会话，请先在主菜单进入“登录数据平台”。"):
        return 3
    result = generate_recap_and_sms()
    if result != 0:
        print("\n文字短报生成失败，请把窗口最后一段错误截图发给 Codex。")
    else:
        print(f"\n文字短报已生成，请打开：{PROJECT / '每日简报归档'}")
    pause()
    return result


def generate_briefing_draft() -> int:
    """Generate a Word draft from the existing recap TXT and forecast materials."""
    default_publication = date.today() + timedelta(days=1)
    reference_text = input(
        f"请输入草稿发布日期［YYYY-MM-DD，直接回车表示明天 {default_publication.isoformat()}］："
    ).strip()
    command = ["forecast_system.py", "draft"]
    if reference_text:
        try:
            reference = date.fromisoformat(reference_text)
        except ValueError:
            print("日期格式不正确，例如：2026-08-18。")
            pause()
            return 2
        command.extend(["--reference-date", reference.isoformat()])
    else:
        command.extend(["--reference-date", default_publication.isoformat()])
    result = run_python(*command)
    if result == 0:
        print("\n每日简报草稿已生成，请人工核对后再发布。")
    else:
        print("\n每日简报草稿生成失败，请检查对应日期的简报预览和前一日17时预测材料。")
    pause()
    return result


def generate_daily_charts() -> int:
    if not require(PROJECT / "private" / "storage_state.json", "未找到登录会话，请先在主菜单进入“登录数据平台”。"):
        return 3
    print("\n正在按北京时间昨天更新 Excel 出图模板……")
    print("数据包括：年累计、月累计、31小时四国控站热力图、PM2.5和O3全省排名。")
    print("程序只替换原模板数据，保留原表格式、条件色阶和原生图表。")
    # --manual-screenshot 在本项目中选择桌面 Excel 自动更新和导图，不表示要求用户手工截图。
    result = run_python("generate_daily_charts.py", "--manual-screenshot")
    if result == 0:
        print("\n生成完成，已自动打开本次每日图表结果目录。")
    else:
        print("\n生成失败，请把窗口最后一段错误截图发给 Codex。")
        print("如提示登录会话失效，请先在主菜单进入“登录数据平台”重新登录，再重试每日图表。")
    pause()
    return result


# ── 每周七图两个入口。先准备可选择暂存，已有归档直接生成 ──
def find_latest_prepared_weekly_run(report_date: date) -> Path | None:
    """Return the latest successful data-preparation archive for the day."""
    day_dir = PROJECT / "每周图表归档" / report_date.isoformat()
    candidates = sorted(
        (item for item in day_dir.glob("*") if item.is_dir()), reverse=True
    )
    return next(
        (
            item
            for item in candidates
            if (item / "数据准备完成.txt").is_file()
            and (item / "原始数据").is_dir()
        ),
        None,
    )


def prepare_weekly_data_and_offer_generation() -> int:
    report_date = date.today()
    print("\n阶段1：准备每周七图数据")
    print("已有有效文件将直接复用，只下载缺失项。")
    print("例如汇报日为2026-07-31时，统计区间为2026-07-20至2026-07-26。")
    prepared = run_python(
        "generate_weekly_charts.py",
        "--report-date",
        report_date.isoformat(),
        "--show-browser",
        "--download-only",
        "--quiet",
    )
    if prepared != 0:
        print("\n每周七图数据准备未完成，不会进入图表生成阶段。")
        print("本次成功文件已保留；再次运行“每周七图 → 准备每周七图数据”时只补缺失项。")
        print("如明确提示登录会话失效，请先在主菜单进入“登录数据平台”重新登录。")
        pause()
        return prepared

    prepared_weekly_run_dir = find_latest_prepared_weekly_run(report_date)
    if prepared_weekly_run_dir is None:
        print("\n数据准备进程已结束，但没有找到“数据准备完成”归档标记。")
        pause()
        return 3

    print("\n每周七图所需数据已经准备完成。")
    print(f"当前数据归档：{prepared_weekly_run_dir}")
    print("\n[1] 使用当前数据生成每周七图")
    print("[2] 仅保存数据，稍后生成")
    print("[0] 返回")
    while True:
        choice = input("\n请选择：").strip()
        if choice in {"", "1"}:
            print("\n阶段2：使用已经准备好的本地数据生成每周七图")
            print("本阶段不会访问任何数据平台。")
            result = run_python(
                "generate_weekly_charts.py",
                "--report-date",
                report_date.isoformat(),
                "--existing-run-dir",
                str(prepared_weekly_run_dir),
                "--quiet",
            )
            if result == 0:
                print(f"\n每周七图生成完成，已自动打开本次结果目录：{prepared_weekly_run_dir}")
            else:
                print(
                    "\n本地生成失败；不会重新下载数据。请查看归档中的“生成失败.txt”。"
                )
            pause()
            return result
        if choice == "2":
            print(f"\n数据已经保存在：{prepared_weekly_run_dir}")
            print("稍后可通过主菜单“每周七图 → 使用已有数据离线生成每周七图”完全离线生成。")
            pause()
            return 0
        if choice == "0":
            return 0
        print("输入无效，请输入0、1或2。")


def generate_weekly_charts_from_existing_files() -> int:
    print("\n只使用已下载或手动补充的数据生成每周七图；本功能不会访问网站。")
    raw_date = input("请输入汇报日［YYYY-MM-DD，直接回车表示今天］：").strip()
    try:
        report_date = date.fromisoformat(raw_date) if raw_date else date.today()
    except ValueError:
        print("日期格式不正确，例如：2026-08-03。")
        pause()
        return 2
    day_dir = PROJECT / "每周图表归档" / report_date.isoformat()
    candidates = sorted(
        (item for item in day_dir.glob("*") if item.is_dir()), reverse=True
    )
    default_dir = candidates[0] if candidates else None
    if default_dir is not None:
        print(f"直接回车将使用最近一次归档：{default_dir}")
    raw_folder = input("请输入本次归档文件夹或其“原始数据”文件夹路径：").strip()
    selected = Path(raw_folder.strip('"')) if raw_folder else default_dir
    if selected is None:
        print("当天还没有归档目录。请先运行“每周七图 → 准备每周七图数据”建立目录，或输入已有目录路径。")
        pause()
        return 2
    result = run_python(
        "generate_weekly_charts.py",
        "--report-date",
        report_date.isoformat(),
        "--existing-run-dir",
        str(selected),
        "--quiet",
    )
    if result == 0:
        print("\n每周七图生成完成，已自动打开本次实际结果目录。")
    else:
        print("\n已有文件生成失败。请查看该目录中“生成失败.txt”和“原始数据\\手动补数说明.txt”。")
    pause()
    return result


# ── 转交下载中心和噪声子菜单 ──
def download_center() -> int:
    return run_python("-X", "utf8", "download_center.py")


def noise_briefing() -> int:
    return run_python("-X", "utf8", "noise_briefing/noise_menu.py")


# ── 全套任务共用日期、运行目录及各单项执行 ──
def ask_suite_report_date() -> date:
    """Ask once for the business reference date shared by the whole suite."""
    while True:
        today = date.today()
        raw = input(
            f"请输入汇报日期［YYYY-MM-DD，直接回车表示今天 {today.isoformat()}］："
        ).strip()
        if not raw:
            return today
        try:
            return date.fromisoformat(raw)
        except ValueError:
            print("日期格式不正确，例如：2026-08-10。")


def _run_directories(root: Path, report_date: date) -> set[Path]:
    day_dir = root / report_date.isoformat()
    if not day_dir.is_dir():
        return set()
    return {item.resolve() for item in day_dir.iterdir() if item.is_dir()}


def _newest_new_run(
    root: Path,
    report_date: date,
    before: set[Path],
) -> Path | None:
    after = _run_directories(root, report_date)
    created = sorted(after - before, reverse=True)
    return created[0] if created else None


def generate_short_report_for_date(
    report_date: date,
    *,
    suppress_auto_open: bool = False,
) -> tuple[int, Path | None]:
    """Fetch the recap data and generate only the standalone text report."""
    if not (PROJECT / "private" / "storage_state.json").is_file():
        print("未找到空气质量平台登录会话，请先使用登录中心。")
        return 3, None
    result = generate_recap_and_sms(
        report_date,
        suppress_auto_open=suppress_auto_open,
    )
    output_dir = DAILY_BRIEFING_ROOT / report_date.isoformat()
    return result, output_dir if output_dir.is_dir() else None


def generate_daily_charts_for_date(
    report_date: date,
    *,
    suppress_auto_open: bool = False,
) -> tuple[int, Path | None]:
    """Run the existing five-chart CLI with an explicit publication date."""
    if not (PROJECT / "private" / "storage_state.json").is_file():
        print("未找到空气质量平台登录会话，请先使用登录中心。")
        return 3, None
    before = _run_directories(DAILY_CHART_ROOT, report_date)
    result = run_python(
        "generate_daily_charts.py",
        "--date",
        (report_date - timedelta(days=1)).isoformat(),
        "--report-date",
        report_date.isoformat(),
        "--manual-screenshot",
        suppress_auto_open=suppress_auto_open,
    )
    output_dir = _newest_new_run(DAILY_CHART_ROOT, report_date, before)
    return result, output_dir


# ── 准备指定日期的噪声达标状态台账：只下载并生成状态，正式出图需人工确认声源后触发 ──
def prepare_noise_status_for_date(
    report_date: date,
    *,
    suppress_auto_open: bool = False,
) -> tuple[int, Path | None]:
    """Prepare noise compliance status; formal images wait for manual source review."""
    before = _run_directories(NOISE_DAILY_ROOT, report_date)
    result = run_python(
        "noise_briefing/noise_menu.py",
        "--download-only",
        "--report-date",
        report_date.isoformat(),
        suppress_auto_open=suppress_auto_open,
    )
    output_dir = _newest_new_run(NOISE_DAILY_ROOT, report_date, before)
    return result, output_dir


def generate_weekly_charts_for_date(
    report_date: date,
    *,
    suppress_auto_open: bool = False,
) -> tuple[int, Path | None]:
    """Run the existing weekly preparation and local generation stages without prompts."""
    before = _run_directories(WEEKLY_CHART_ROOT, report_date)
    prepared = run_python(
        "generate_weekly_charts.py",
        "--report-date",
        report_date.isoformat(),
        "--show-browser",
        "--download-only",
        suppress_auto_open=suppress_auto_open,
    )
    run_dir = _newest_new_run(WEEKLY_CHART_ROOT, report_date, before)
    if prepared != 0:
        return prepared, run_dir
    if run_dir is None or not (run_dir / "数据准备完成.txt").is_file():
        print("数据准备进程已结束，但没有找到本次“数据准备完成”归档标记。")
        return 3, run_dir
    result = run_python(
        "generate_weekly_charts.py",
        "--report-date",
        report_date.isoformat(),
        "--existing-run-dir",
        str(run_dir),
        suppress_auto_open=suppress_auto_open,
    )
    return result, run_dir


# ── 调度、收集结果与整套汇总 ──
def _execute_suite_task(
    index: int,
    total: int,
    label: str,
    runner: Callable[[], tuple[int, Path | None]],
    *,
    creates_graphs: bool,
) -> SuiteTaskResult:
    print(f"\n[{index}/{total}] {label}")
    try:
        code, output_dir = runner()
    except Exception as exc:
        result = SuiteTaskResult(
            label,
            1,
            creates_graphs=creates_graphs,
            reason=f"{type(exc).__name__}: {exc}",
        )
    else:
        result = SuiteTaskResult(
            label,
            code,
            output_dir,
            creates_graphs,
            "" if code == 0 else f"返回代码 {code}",
        )
    if result.succeeded:
        print("      √ 完成")
        if result.output_dir is not None:
            print(f"      结果目录：{result.output_dir}")
    else:
        print(f"      × 失败（{result.reason}）")
        if result.output_dir is not None:
            print(f"      已保留本次目录：{result.output_dir}")
    return result


def _collect_suite_task(
    label: str,
    runner: Callable[[], tuple[int, Path | None]],
    *,
    creates_graphs: bool,
) -> SuiteTaskResult:
    """Execute one suite task without adding another numbered console section."""
    try:
        code, output_dir = runner()
    except Exception as exc:
        return SuiteTaskResult(
            label,
            1,
            creates_graphs=creates_graphs,
            reason=f"{type(exc).__name__}: {exc}",
        )
    return SuiteTaskResult(
        label,
        code,
        output_dir,
        creates_graphs,
        "" if code == 0 else f"返回代码 {code}",
    )


def _print_suite_task_status(result: SuiteTaskResult, *, indent: str = "  ") -> None:
    if result.succeeded:
        print(f"{indent}{result.label}：完成")
    else:
        print(f"{indent}{result.label}：失败（{result.reason}）")
    if result.output_dir is not None:
        print(f"{indent}  目录：{result.output_dir}")


def run_full_suite(report_date: date, *, include_weekly: bool) -> int:
    """Run the daily or weekly top-level suite using only existing formal CLIs."""
    title = "周报全套" if include_weekly else "每日全套"
    total = 4 if include_weekly else 3
    print("\n" + "=" * 58)
    print(f"正在生成{title}")
    print(f"汇报日期：{report_date.isoformat()}")
    print("=" * 58)
    
    print("\n正在检查空气质量平台会话……")
    if ensure_air_session() != 0:
        print("空气质量平台按需登录未完成；空气相关任务可能无法继续。")
    else:
        print("空气质量平台会话可用，继续生成。")

    daily_tasks: list[
        tuple[str, Callable[[], tuple[int, Path | None]], bool]
        ] = [
        (
            "文字短报",
            lambda: generate_short_report_for_date(
                report_date, suppress_auto_open=True
            ),
            False,
        ),
        (
            "每日五图",
            lambda: generate_daily_charts_for_date(
                report_date, suppress_auto_open=True
            ),
            True,
        ),
        (
            "噪声达标状态台账（确认声源后在噪声菜单生成日报图片）",
            lambda: prepare_noise_status_for_date(
                report_date, suppress_auto_open=True
            ),
            False,
        ),
    ]
    print("\n第一阶段：文字短报、每日五图和噪声任务并行执行。")
    print("任一任务失败后，将在第一阶段结束后进入排队补做。")
    result_by_label: dict[str, SuiteTaskResult] = {}
    with ThreadPoolExecutor(
        max_workers=len(daily_tasks), thread_name_prefix="daily-suite"
    ) as executor:
        future_to_task = {
            executor.submit(
                _collect_suite_task,
                label,
                runner,
                creates_graphs=creates_graphs,
            ): (label, creates_graphs)
            for label, runner, creates_graphs in daily_tasks
        }
        for future in as_completed(future_to_task):
            label, creates_graphs = future_to_task[future]
            try:
                result = future.result()
            except Exception as exc:
                result = SuiteTaskResult(
                    label,
                    1,
                    creates_graphs=creates_graphs,
                    reason=f"{type(exc).__name__}: {exc}",
                )
            result_by_label[label] = result
            _print_suite_task_status(result)

    failed_tasks = [
        (label, runner, creates_graphs)
        for label, runner, creates_graphs in daily_tasks
        if not result_by_label[label].succeeded
    ]
    if failed_tasks:
        print("\n第二阶段：失败任务进入排队补做，按顺序逐项重试。")
        for queue_index, (label, runner, creates_graphs) in enumerate(
            failed_tasks, start=1
        ):
            print(f"\n[排队补做 {queue_index}/{len(failed_tasks)}] {label}")
            result_by_label[label] = _collect_suite_task(
                label,
                runner,
                creates_graphs=creates_graphs,
            )
            _print_suite_task_status(result_by_label[label])
    else:
        print("\n第一阶段全部成功，无需进入排队补做。")

    results = [result_by_label[label] for label, _, _ in daily_tasks]

    if include_weekly:
        if all(item.succeeded for item in results):
            results.append(
                _execute_suite_task(
                    4,
                    4,
                    "每周七图",
                    lambda: generate_weekly_charts_for_date(
                        report_date, suppress_auto_open=True
                    ),
                    creates_graphs=True,
                )
            )
        else:
            print("\n[4/4] 每周七图")
            print("      - 未执行（每日全套未全部完成）")
            results.append(
                SuiteTaskResult(
                    "每周七图",
                    None,
                    reason="每日全套未全部完成",
                    creates_graphs=True,
                )
            )

    print("\n" + "=" * 58)
    print(f"{title}结果汇总")
    print("=" * 58)
    for item in results:
        if item.succeeded:
            status = "成功"
        elif item.skipped:
            status = f"未执行（{item.reason}）"
        else:
            status = f"失败（{item.reason}）"
        print(f"{item.label}：{status}")
        if item.output_dir is not None:
            print(f"  {item.output_dir}")

    all_succeeded = all(item.succeeded for item in results)
    print(f"\n{title}生成完成。" if all_succeeded else f"\n{title}部分完成；已成功成果均已保留。")

    directory_to_open = next(
        (
            item.output_dir
            for item in reversed(results)
            if item.succeeded and item.creates_graphs and item.output_dir is not None
        ),
        None,
    )
    if directory_to_open is not None:
        print(f"统一打开最后一个成功图表结果目录：{directory_to_open}")
        open_output_directory(directory_to_open)

    if all_succeeded:
        return 0
    return next(
        (
            int(item.returncode)
            for item in results
            if item.returncode not in (None, 0)
        ),
        1,
    )


def daily_full_suite() -> int:
    report_date = ask_suite_report_date()
    result = run_full_suite(report_date, include_weekly=False)
    pause()
    return result


def weekly_full_suite() -> int:
    report_date = ask_suite_report_date()
    result = run_full_suite(report_date, include_weekly=True)
    pause()
    return result


# ── 各级菜单与启动入口 ──
def air_briefing_menu() -> int:
    while True:
        os.system("cls")
        print("=" * 58)
        print("空气简报与预测")
        print("=" * 58)
        print("[1] 前一日17时生成未来三日基准预测（自动生成小时表和Word草稿）")
        print("[2] 次日上午预测复核与发布数据生成（不生成Word）")
        print("[3] 更多功能（补生成 / 单独更新）")
        print("[0] 返回主菜单")
        choice = input("\n请选择功能：").strip()
        if choice == "1":
            evening_forecast()
        elif choice == "2":
            run_morning_forecast_review()
        elif choice == "3":
            air_briefing_more_menu()
        elif choice in {"", "0"}:
            return 0
        else:
            print("输入无效，请输入0、1、2或3。")
            pause()


def air_briefing_more_menu() -> int:
    """放置日常预测以外的补生成和单独更新入口。"""
    while True:
        os.system("cls")
        print("=" * 58)
        print("空气简报与预测——更多功能")
        print("=" * 58)
        print("[1] 单独重新生成每日简报Word草稿")
        print("[2] 单独重新生成未来三天气象详细小时表（Excel）")
        print("[3] 单独生成或更新文字短报")
        print("[0] 返回空气简报与预测")
        choice = input("\n请选择功能：").strip()
        if choice == "1":
            generate_briefing_draft()
        elif choice == "2":
            generate_hourly_weather_workbook()
        elif choice in {"3", "4"}:
            run_recap_and_sms()
        elif choice in {"", "0"}:
            return 0
        else:
            print("输入无效，请输入0、1、2或3。")
            pause()


def advanced_menu() -> int:
    while True:
        os.system("cls")
        print("=" * 58)
        print("高级 / 维护功能")
        print("=" * 58)
        print("[1] 配置本机预测API（保留随包模型，不重新训练）")
        print("[2] 填写今日省厅意见（可选）")
        print("[3] 单独更新每日空气质量Excel和五张图")
        print("[4] 环境数据统一下载中心")
        print("[5] 使用已下载或手动补充数据生成每周七图")
        print("[6] 生成历史或指定日期调试预览")
        print("[0] 返回主菜单")
        choice = input("\n请选择功能：").strip()
        if choice == "1":
            configure_forecast_api()
        elif choice == "2":
            edit_provincial_guidance()
        elif choice == "3":
            generate_daily_charts()
        elif choice == "4":
            download_center()
        elif choice == "5":
            generate_weekly_charts_from_existing_files()
        elif choice == "6":
            preview_air_quality_forecast()
        elif choice in {"", "0"}:
            return 0
        else:
            print("输入无效，请输入菜单中显示的编号。")
            pause()


def main_menu() -> int:
    if not require(PYTHON, "Python项目环境尚未准备好，请先双击 START_HERE.bat。"):
        return 2
    while True:
        os.system("cls")
        print("=" * 58)
        print("景德镇市环境监测材料自动化")
        print("=" * 58)
        print("[1] 空气简报与预测")
        print("[2] 噪声日报自动化")
        print("[3] 单独生成每周七图")
        print("[4] 一键生成每日材料（噪声先刷新状态，人工确认后出图）")
        print("[5] 一键生成周报材料（包含每日材料和每周七图）")
        print("[6] 登录数据平台（通常无需手动登录）")
        print("[7] 高级 / 维护功能")
        print("[0] 退出")
        choice = input("\n请选择功能：").strip().lower()
        if choice == "1":
            air_briefing_menu()
        elif choice in {"2"}:
            noise_briefing()
        elif choice in {"3"}:
            prepare_weekly_data_and_offer_generation()
        elif choice in {"4"}:
            daily_full_suite()
        elif choice in {"5"}:
            weekly_full_suite()
        elif choice == "6":
            login_center()
        elif choice in {"7", "a", "advanced"}:
            advanced_menu()
        elif choice in {"", "0"}:
            return 0
        else:
            print("输入无效，请输入菜单中显示的编号。")
            pause()


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("mode", nargs="?", choices=("menu", "preview"), default="menu")
    args = parser.parse_args()
    return preview_air_quality_forecast() if args.mode == "preview" else main_menu()


if __name__ == "__main__":
    raise SystemExit(main())
