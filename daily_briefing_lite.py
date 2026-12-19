# 导读：日常高频精简版启动菜单，只保留文字短报、每日五图与平台登录，并复用主系统同一套归档。
"""每日简报与图表精简版启动器。

只保留文字短报、每日五图和空气质量平台登录；所有成果及登录会话
继续使用同目录完整系统的既有归档，避免产生两套数据。
"""

from __future__ import annotations

import os
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, timedelta
from pathlib import Path

from jingdezhen_air.common.output_directory import SUPPRESS_AUTO_OPEN_ENV, open_output_directory


PROJECT = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
PYTHON = Path(os.environ.get("JDZ_PYTHON", ""))
if not PYTHON.is_file():
    PYTHON = PROJECT / ".venv" / "Scripts" / "python.exe"


# ── 工程完整性、会话检查与脚本调用 ──
def pause() -> None:
    """等待确认后返回菜单。"""
    input("\n请按回车键继续……")


def check_project_files_and_runtime() -> bool:
    """检查项目脚本和解释器。"""
    required = (
        "jingdezhen_air/workflows/briefing.py",
        "jingdezhen_air/workflows/daily_charts.py",
        "jingdezhen_forecast/system.py",
    )
    missing = [name for name in required if not (PROJECT / name).is_file()]
    if missing:
        print("未找到精简版依赖的完整系统文件：" + "、".join(missing))
        print("请把本 EXE 放回完整项目根目录后再运行。")
        return False
    if not PYTHON.is_file():
        print("未找到项目运行环境 .venv\\Scripts\\python.exe。")
        print("请先在完整项目根目录运行 START_HERE.bat。")
        return False
    return True


def check_saved_air_session_file() -> bool:
    """只检查会话文件是否存在，不核验登录状态。"""
    if (PROJECT / "private" / "storage_state.json").is_file():
        return True
    print("未找到空气质量平台登录会话，请先选择菜单功能 4 登录。")
    return False


def run_python(*arguments: str, suppress_auto_open: bool = False) -> int:
    """执行 Python 脚本并返回退出码。"""
    environment = os.environ.copy()
    environment["PYTHONUTF8"] = "1"
    if suppress_auto_open:
        environment[SUPPRESS_AUTO_OPEN_ENV] = "1"
    return subprocess.run(
        [str(PYTHON), *arguments], cwd=PROJECT, env=environment, check=False
    ).returncode


def run_air_login() -> int:
    """启动空气登录程序并等待退出。"""
    return subprocess.run(
        [
            "powershell.exe",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(PROJECT / "run_login.ps1"),
            "-ForceLogin",
        ],
        cwd=PROJECT,
        check=False,
    ).returncode


# ── 选定日期，生成文字和图表并汇总结果 ──
def ask_report_date() -> date | None:
    """读取汇报日，输入无效时返回 None。"""
    default = date.today()
    raw = input(f"发布日期［直接回车为今天 {default.isoformat()}］：").strip()
    if not raw:
        return default
    try:
        return date.fromisoformat(raw)
    except ValueError:
        print("日期格式不正确，请按 YYYY-MM-DD 输入，例如 2026-08-25。")
        return None


def generate_text_brief(report_date: date, *, suppress_auto_open: bool = False) -> int:
    """先取前一天回顾数据，成功后再生成短报。"""
    print("\n正在获取昨日数据并生成空气质量回顾与区县排名……")
    brief_exit_code = run_python(
        "-m",
        "jingdezhen_air.workflows.briefing",
        "--date",
        (report_date - timedelta(days=1)).isoformat(),
        suppress_auto_open=suppress_auto_open,
    )
    if brief_exit_code != 0:
        return brief_exit_code
    print("\n正在生成或更新文字短报……")
    return run_python(
        "-m",
        "jingdezhen_forecast.system",
        "sms",
        "--reference-date",
        report_date.isoformat(),
        suppress_auto_open=suppress_auto_open,
    )


def generate_daily_charts(report_date: date, *, suppress_auto_open: bool = False) -> int:
    """按汇报日启动每日五图。"""
    print("\n正在更新每日五图 Excel 模板……")
    return run_python(
        "-m",
        "jingdezhen_air.workflows.daily_charts",
        "--report-date",
        report_date.isoformat(),
        "--manual-screenshot",
        suppress_auto_open=suppress_auto_open,
    )


def print_result(label: str, result: int, output_dir: Path) -> None:
    """按退出码显示任务结果和输出位置。"""
    if result == 0:
        print(f"{label}：成功\n{output_dir}")
    else:
        print(f"{label}：失败（代码 {result}），请查看窗口最后一段错误信息。")


def run_daily_suite(report_date: date) -> int:
    """并行运行文字和日图任务并汇总退出码。"""
    tasks = [
        (
            "文字短报",
            lambda: generate_text_brief(report_date, suppress_auto_open=True),
        ),
        (
            "每日五图",
            lambda: generate_daily_charts(report_date, suppress_auto_open=True),
        ),
    ]
    print("\n第一阶段：文字短报和每日五图并行执行。")
    results: dict[str, int] = {}
    with ThreadPoolExecutor(max_workers=2, thread_name_prefix="daily-lite") as executor:
        future_to_label = {
            executor.submit(runner): label for label, runner in tasks
        }
        for future in as_completed(future_to_label):
            label = future_to_label[future]
            try:
                results[label] = int(future.result())
            except Exception as exc:
                print(f"{label}发生异常：{type(exc).__name__}: {exc}")
                results[label] = 1

    failed_tasks = [(label, runner) for label, runner in tasks if results[label] != 0]
    if failed_tasks:
        print("\n第二阶段：失败任务进入排队补做，按顺序逐项重试。")
        for index, (label, runner) in enumerate(failed_tasks, start=1):
            print(f"[排队补做 {index}/{len(failed_tasks)}] {label}")
            try:
                results[label] = int(runner())
            except Exception as exc:
                print(f"{label}再次失败：{type(exc).__name__}: {exc}")
                results[label] = 1
    else:
        print("\n第一阶段全部成功，无需进入排队补做。")

    text_result = results["文字短报"]
    chart_result = results["每日五图"]
    print("\n" + "=" * 58)
    print("每日简报与图表结果汇总")
    print("=" * 58)
    print_result("文字短报", text_result, PROJECT / "每日简报归档" / report_date.isoformat())
    print_result("每日五图", chart_result, PROJECT / "每日图表归档" / report_date.isoformat())
    if chart_result == 0:
        open_output_directory(PROJECT / "每日图表归档" / report_date.isoformat())
    return 0 if text_result == 0 and chart_result == 0 else next(
        result for result in (text_result, chart_result) if result != 0
    )


# ── 用户菜单 ──
def main_menu() -> int:
    """检查环境后循环分派简版菜单任务。"""
    if not check_project_files_and_runtime():
        pause()
        return 2
    while True:
        os.system("cls")
        print("=" * 58)
        print("景德镇市每日简报与图表（精简版）")
        print("=" * 58)
        print("[1] 一键生成文字短报和每日五图")
        print("[2] 单独生成或更新文字短报")
        print("[3] 单独生成每日五图")
        print("[4] 登录空气质量平台")
        print("[0] 退出")
        choice = input("\n请选择功能：").strip()
        if choice in {"", "0"}:
            return 0
        if choice == "4":
            result = run_air_login()
            print("\n登录成功。" if result == 0 else f"\n登录失败（代码 {result}）。")
            pause()
            continue
        if choice not in {"1", "2", "3"}:
            print("输入无效，请输入 0、1、2、3 或 4。")
            pause()
            continue
        if not check_saved_air_session_file():
            pause()
            continue
        report_date = ask_report_date()
        if report_date is None:
            pause()
            continue
        if choice == "1":
            run_daily_suite(report_date)
        elif choice == "2":
            result = generate_text_brief(report_date)
            print_result("文字短报", result, PROJECT / "每日简报归档" / report_date.isoformat())
        else:
            result = generate_daily_charts(report_date)
            print_result("每日五图", result, PROJECT / "每日图表归档" / report_date.isoformat())
        pause()


if __name__ == "__main__":
    raise SystemExit(main_menu())
