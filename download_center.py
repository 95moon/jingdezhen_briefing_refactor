"""统一下载空气质量简报、每日图表、每周图表和噪声数据。"""

from __future__ import annotations

import os
import subprocess
import sys
import threading
from datetime import date, datetime, timedelta
from pathlib import Path


PROJECT = Path(__file__).resolve().parent
PYTHON = Path(os.environ.get("JDZ_PYTHON", ""))
if not PYTHON.is_file():
    PYTHON = PROJECT / ".venv" / "Scripts" / "python.exe"
BRIEFING_DATA_ROOT = PROJECT / "briefing_outputs"
DAILY_CHART_ROOT = PROJECT / "每日图表归档"
WEEKLY_CHART_ROOT = PROJECT / "每周图表归档"
NOISE_CHART_ROOT = PROJECT / "噪声每日图表归档"
LOG_ROOT = PROJECT / "运行日志" / "数据下载中心"


# [BEGINNER-GUIDE] 函数 ask_report_date()
def ask_report_date() -> date:
    while True:
        raw = input("请输入汇报日期［YYYY-MM-DD，直接回车表示今天］：").strip()
        if not raw:
            return date.today()
        try:
            return date.fromisoformat(raw)
        except ValueError:
            print("日期格式不正确，例如：2026-07-30。")


# [BEGINNER-GUIDE] 函数 environment()
def environment() -> dict[str, str]:
    result = os.environ.copy()
    result["PYTHONUTF8"] = "1"
    return result


# [BEGINNER-GUIDE] 函数 commands()
def commands(report_date: date) -> dict[str, list[str]]:
    cutoff = report_date - timedelta(days=1)
    return {
        "简报": [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "generate_briefing.py"),
            "--date",
            cutoff.isoformat(),
            "--output-root",
            str(BRIEFING_DATA_ROOT),
            "--download-only",
        ],
        "每日图表": [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "generate_daily_charts.py"),
            "--date",
            cutoff.isoformat(),
            "--output-root",
            str(DAILY_CHART_ROOT),
            "--download-only",
        ],
        "每周图表": [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "generate_weekly_charts.py"),
            "--report-date",
            report_date.isoformat(),
            "--output-root",
            str(WEEKLY_CHART_ROOT),
            "--download-only",
        ],
        "噪声": [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "noise_briefing" / "noise_menu.py"),
            "--download-only",
            "--report-date",
            report_date.isoformat(),
        ],
    }


# [BEGINNER-GUIDE] 函数 run_visible()
def run_visible(label: str, command: list[str]) -> int:
    print(f"\n{'=' * 18} {label} {'=' * 18}")
    return subprocess.run(
        command,
        cwd=PROJECT,
        env=environment(),
        check=False,
    ).returncode


# [BEGINNER-GUIDE] 函数 run_parallel()
def run_parallel(report_date: date) -> int:
    """Run every business downloader in parallel, then retry failures serially."""
    command_map = commands(report_date)
    run_log = (
        LOG_ROOT
        / report_date.isoformat()
        / datetime.now().strftime("%Y%m%d_%H%M%S")
    )
    run_log.mkdir(parents=True, exist_ok=False)

    labels = ("简报", "每日图表", "每周图表", "噪声")
    first_results: dict[str, int] = {}

    # [BEGINNER-GUIDE] 函数 run_logged()
    def run_logged(label: str) -> None:
        log_path = run_log / f"第一轮_{label}.log"
        try:
            with log_path.open("w", encoding="utf-8") as handle:
                first_results[label] = subprocess.run(
                    command_map[label],
                    cwd=PROJECT,
                    env=environment(),
                    stdout=handle,
                    stderr=subprocess.STDOUT,
                    text=True,
                    encoding="utf-8",
                    check=False,
                ).returncode
        except Exception as error:
            first_results[label] = 3
            log_path.write_text(
                f"{label}下载器启动失败：{error}\n",
                encoding="utf-8",
            )

    air_workers = [
        threading.Thread(
            target=run_logged,
            args=(label,),
            name=f"download-{label}",
        )
        for label in labels[:3]
    ]
    for worker in air_workers:
        worker.start()

    print(
        "第一轮并行下载已经启动：简报、每日图表、每周图表和噪声同时执行。\n"
        "空气任务的过程写入日志；噪声验证码提示保留在当前窗口。"
    )
    noise_code = run_visible("噪声数据", command_map["噪声"])
    first_results["噪声"] = noise_code
    for worker in air_workers:
        worker.join()

    print("\n第一轮并行下载结果：")
    for label in labels:
        code = first_results.get(label, 3)
        status = "完成" if code == 0 else f"失败（代码{code}）"
        print(f"  {label}：{status}")

    final_results = dict(first_results)
    failed = [label for label in labels if first_results.get(label, 3) != 0]
    if failed:
        print(
            "\n进入串行兜底：只重试第一轮失败项；"
            "已成功下载的同日文件将由各模块自动复用。"
        )
        for index, label in enumerate(failed, start=1):
            print(f"\n[串行重试 {index}/{len(failed)}] {label}")
            final_results[label] = run_visible(
                f"{label}串行重试",
                command_map[label],
            )
    else:
        print("\n第一轮全部完成，无需串行重试。")

    print("\n最终下载结果：")
    for label in labels:
        code = final_results.get(label, 3)
        if first_results.get(label, 3) == 0:
            status = "完成（第一轮并行）"
        elif code == 0:
            status = "完成（串行重试）"
        else:
            status = f"失败（串行重试代码{code}）"
        print(f"  {label}：{status}")
    print(f"第一轮并行下载日志：{run_log}")
    return 0 if all(final_results.get(label, 3) == 0 for label in labels) else 3


# [BEGINNER-GUIDE] 函数 show_menu()
def show_menu() -> None:
    print()
    print("=" * 58)
    print("景德镇环境数据统一下载中心")
    print("=" * 58)
    print("[1] 只下载空气质量简报数据")
    print("[2] 只下载每日五图数据")
    print("[3] 只下载每周七图数据")
    print("[4] 只下载噪声日报数据")
    print("[5] 并行下载全部数据（失败项自动串行重试）")
    print("[0] 退出")
    print()
    print("数据会直接放入对应业务归档，不再另建“数据下载归档”：")
    print(f"  简报中间数据：{BRIEFING_DATA_ROOT.name}")
    print(f"  每日五图：{DAILY_CHART_ROOT.name}")
    print(f"  每周七图：{WEEKLY_CHART_ROOT.name}")
    print(f"  噪声日报：{NOISE_CHART_ROOT.name}")


# [BEGINNER-GUIDE] 函数 main()
def main() -> int:
    if not PYTHON.is_file():
        print("项目Python环境尚未准备好，请先运行 START_HERE.bat。")
        return 2
    while True:
        show_menu()
        choice = input("\n请选择功能：").strip()
        if choice == "0":
            return 0
        if choice not in {"1", "2", "3", "4", "5"}:
            print("输入无效，请输入0—5。")
            continue
        report_date = ask_report_date()
        command_map = commands(report_date)
        if choice == "5":
            code = run_parallel(report_date)
        else:
            label = {"1": "简报", "2": "每日图表", "3": "每周图表", "4": "噪声"}[
                choice
            ]
            code = run_visible(label, command_map[label])
        print("\n下载完成。" if code == 0 else "\n下载未全部完成，请查看上面的错误。")
        input("按 Enter 返回下载中心……")


if __name__ == "__main__":
    raise SystemExit(main())
