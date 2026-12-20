# 导读：统一下载中心 CLI，支持并行下载简报、每日图表、每周图表和噪声数据并对失败项自动重试。
"""统一下载空气质量简报、每日图表、每周图表和噪声数据，失败项自动串行重试。

从菜单选项追到 run_parallel()，先看每项下载是否成功，再看哪些任务需要重试。各任务的结果要分别核对。

功能区目录（1/4 到 4/4 对应下方同名分段注释）：
- 1/4 选择日期并构建各子任务命令：ask_report_date()、build_subprocess_env()、build_commands()
- 2/4 前台执行与记录日志：run_visible()、_run_logged()
- 3/4 首轮并发、失败补做、汇总及总调度：_run_first_round_parallel()、_retry_failed_tasks()、_print_final_summary()、run_parallel()
- 4/4 显示菜单与分派：show_menu()、_dispatch_menu_choice()、main()
"""

from __future__ import annotations

# 标准库
import os
import subprocess
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from pathlib import Path

# config/paths.py 让多个任务找到同一份台账和缓存。
from jingdezhen_air.config.paths import PROJECT_ROOT


PROJECT = PROJECT_ROOT
PYTHON = Path(os.environ.get("JDZ_PYTHON", ""))
if not PYTHON.is_file():
    PYTHON = PROJECT / ".venv" / "Scripts" / "python.exe"
BRIEFING_DATA_ROOT = PROJECT / "briefing_outputs"
DAILY_CHART_ROOT = PROJECT / "每日图表归档"
WEEKLY_CHART_ROOT = PROJECT / "每周图表归档"
NOISE_CHART_ROOT = PROJECT / "噪声每日图表归档"
LOG_ROOT = PROJECT / "运行日志" / "数据下载中心"

EXIT_OK = 0
EXIT_ENV_NOT_READY = 2
EXIT_TASK_FAILED = 3

BRIEFING_TASK_LABEL = "简报"
DAILY_CHART_TASK_LABEL = "每日图表"
WEEKLY_CHART_TASK_LABEL = "每周图表"
NOISE_TASK_LABEL = "噪声"

AIR_TASK_LABELS = (
    BRIEFING_TASK_LABEL,
    DAILY_CHART_TASK_LABEL,
    WEEKLY_CHART_TASK_LABEL,
)
ALL_TASK_LABELS = (*AIR_TASK_LABELS, NOISE_TASK_LABEL)
MENU_TASK_LABELS = {
    "1": BRIEFING_TASK_LABEL,
    "2": DAILY_CHART_TASK_LABEL,
    "3": WEEKLY_CHART_TASK_LABEL,
    "4": NOISE_TASK_LABEL,
}
MENU_EXIT_CHOICE = "0"
MENU_PARALLEL_CHOICE = "5"


# ── 1/4 选择日期并构建各子任务命令 ──
def ask_report_date() -> date:
    """读取并核验任务汇报日。"""
    while True:
        raw = input("请输入汇报日期［YYYY-MM-DD，直接回车表示今天］：").strip()
        if not raw:
            return date.today()
        try:
            return date.fromisoformat(raw)
        except ValueError:
            print("日期格式不正确，例如：2026-07-30。")


def build_subprocess_env() -> dict[str, str]:
    """复制环境并设置下载子进程选项。"""
    subprocess_env = os.environ.copy()
    subprocess_env["PYTHONUTF8"] = "1"
    return subprocess_env


def build_commands(report_date: date) -> dict[str, list[str]]:
    """按汇报日组装各业务下载命令。"""

    cutoff = report_date - timedelta(days=1)
    return {
        BRIEFING_TASK_LABEL: [
            str(PYTHON),
            "-X",
            "utf8",
            "-m",
            "jingdezhen_air.workflows.briefing",
            "--date",
            cutoff.isoformat(),
            "--output-root",
            str(BRIEFING_DATA_ROOT),
            "--download-only",
        ],
        DAILY_CHART_TASK_LABEL: [
            str(PYTHON),
            "-X",
            "utf8",
            "-m",
            "jingdezhen_air.workflows.daily_charts",
            "--date",
            cutoff.isoformat(),
            "--report-date",
            report_date.isoformat(),
            "--output-root",
            str(DAILY_CHART_ROOT),
            "--download-only",
        ],
        WEEKLY_CHART_TASK_LABEL: [
            str(PYTHON),
            "-X",
            "utf8",
            "-m",
            "jingdezhen_air.workflows.weekly_charts",
            "--report-date",
            report_date.isoformat(),
            "--output-root",
            str(WEEKLY_CHART_ROOT),
            "--download-only",
        ],
        NOISE_TASK_LABEL: [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "noise_briefing" / "noise_menu.py"),
            "--download-only",
            "--report-date",
            report_date.isoformat(),
        ],
    }


# ── 2/4 前台执行与记录日志 ──
def run_visible(label: str, command: list[str]) -> int:
    """让进程输出到终端并返回退出码。"""
    print(f"\n{'=' * 18} {label} {'=' * 18}")
    try:
        return subprocess.run(
            command,
            cwd=PROJECT,
            env=build_subprocess_env(),
            check=False,
        ).returncode
    except OSError as error:
        print(f"{label}下载器启动失败：{error}")
        return EXIT_TASK_FAILED


def _run_logged(label: str, command: list[str], *, log_dir: Path) -> int:
    """将任务输出写入日志，启动或写入失败时返回失败码。"""

    log_path = log_dir / f"第一轮_{label}.log"
    try:
        with log_path.open("w", encoding="utf-8") as handle:
            try:
                return subprocess.run(
                    command,
                    cwd=PROJECT,
                    env=build_subprocess_env(),
                    stdout=handle,
                    stderr=subprocess.STDOUT,
                    text=True,
                    encoding="utf-8",
                    check=False,
                ).returncode
            except OSError as error:
                handle.write(f"{label}下载器启动失败：{error}\n")
                return EXIT_TASK_FAILED
    except OSError as error:
        print(f"{label}日志文件打开失败：{error}")
        return EXIT_TASK_FAILED


# ── 3/4 首轮并发、失败补做、汇总及总调度 ──
def _run_first_round_parallel(command_map: dict[str, list[str]], *, log_dir: Path) -> dict[str, int]:
    """调度首轮下载并按任务名收集前台及后台退出码。"""

    first_results: dict[str, int] = {}
    with ThreadPoolExecutor(
        max_workers=len(AIR_TASK_LABELS),
        thread_name_prefix="download",
    ) as executor:
        future_to_label = {
            executor.submit(
                _run_logged,
                label,
                command_map[label],
                log_dir=log_dir,
            ): label
            for label in AIR_TASK_LABELS
        }
        print(
            "第一轮并行下载已经启动：简报、每日图表、每周图表和噪声同时执行。\n"
            "空气任务的过程写入日志；噪声验证码提示保留在当前窗口。"
        )
        first_results[NOISE_TASK_LABEL] = run_visible("噪声数据", command_map[NOISE_TASK_LABEL])
        for future, label in future_to_label.items():
            first_results[label] = future.result()

    print("\n第一轮并行下载结果：")
    for label in ALL_TASK_LABELS:
        code = first_results[label]
        status = "完成" if code == EXIT_OK else f"失败（代码{code}）"
        print(f"  {label}：{status}")
    return first_results


def _retry_failed_tasks(command_map: dict[str, list[str]], first_results: dict[str, int]) -> dict[str, int]:
    """保留首轮成功项，只对失败任务逐个重试。"""

    final_results = dict(first_results)
    failed_task_labels = [
        label
        for label in ALL_TASK_LABELS
        if first_results[label] != EXIT_OK
    ]
    if not failed_task_labels:
        print("\n第一轮全部完成，无需串行重试。")
        return final_results

    print(
        "\n进入串行兜底：只重试第一轮失败项；"
        "已成功下载的同日文件将由各模块自动复用。"
    )
    for index, label in enumerate(failed_task_labels, start=1):
        print(f"\n[串行重试 {index}/{len(failed_task_labels)}] {label}")
        final_results[label] = run_visible(f"{label}串行重试", command_map[label])
    return final_results


def _print_final_summary(
    *, first_results: dict[str, int],
    final_results: dict[str, int], log_dir: Path) -> None:
    """对照两轮结果区分首次成功、重试成功和仍失败。"""
    print("\n最终下载结果：")
    for label in ALL_TASK_LABELS:
        code = final_results[label]
        if first_results[label] == EXIT_OK:
            status = "完成（第一轮并行）"
        elif code == EXIT_OK:
            status = "完成（串行重试）"
        else:
            status = f"失败（串行重试代码{code}）"
        print(f"  {label}：{status}")
    print(f"第一轮并行下载日志：{log_dir}")


def run_parallel(report_date: date) -> int:
    """创建日志目录并调度并行下载和重试，以最终结果决定退出码。

    第一轮结束后只重试失败的任务。判断最终是否成功时，已经重试的任务以重试结果为准。
    """

    command_map = build_commands(report_date)
    run_log = (
        LOG_ROOT
        / report_date.isoformat()
        / datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    )
    run_log.mkdir(parents=True, exist_ok=False)

    first_results = _run_first_round_parallel(command_map, log_dir=run_log)
    final_results = _retry_failed_tasks(command_map, first_results)
    _print_final_summary(first_results=first_results, final_results=final_results, log_dir=run_log)
    return (
        EXIT_OK
        if all(
            final_results[label] == EXIT_OK
            for label in ALL_TASK_LABELS
        )
        else EXIT_TASK_FAILED
    )


# ── 4/4 显示菜单与分派（保留已经学过的调度顺序） ──
def show_menu() -> None:
    """显示可选任务及归档位置。"""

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


def _dispatch_menu_choice(choice: str, report_date: date) -> int:
    """按菜单项选择整批或单项执行。"""
    if choice == MENU_PARALLEL_CHOICE:
        return run_parallel(report_date)
    label = MENU_TASK_LABELS[choice]
    command_map = build_commands(report_date)
    return run_visible(label, command_map[label])


def main() -> int:
    """检查解释器后循环读取菜单，无效选择不启动下载。"""

    if not PYTHON.is_file():
        print("项目Python环境尚未准备好，请先运行 START_HERE.bat。")
        return EXIT_ENV_NOT_READY
    while True:
        show_menu()
        choice = input("\n请选择功能：").strip()
        if choice == MENU_EXIT_CHOICE:
            return EXIT_OK
        if choice != MENU_PARALLEL_CHOICE and choice not in MENU_TASK_LABELS:
            print(f"输入无效，请输入{MENU_EXIT_CHOICE}—{MENU_PARALLEL_CHOICE}。")
            continue
        report_date = ask_report_date()
        code = _dispatch_menu_choice(choice, report_date)
        print("\n下载完成。" if code == EXIT_OK else "\n下载未全部完成，请查看上面的错误。")
        input("按 Enter 返回下载中心……")


if __name__ == "__main__":
    raise SystemExit(main())
