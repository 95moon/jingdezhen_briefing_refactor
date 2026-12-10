# 本文件负责显示菜单，并根据选择启动简报、五图、周图、预测等程序。
# 学习“单独生成每日五图”时，可以从文件末尾的 main() 开始往下追：
# main() → main_menu() → advanced_menu() → daily_charts() → run_python()。
# def 是给一段代码起名字；定义函数时不会马上执行函数里面的语句。
# 看到 daily_charts() 这样的名字加括号，才表示在这里执行这个函数。
from __future__ import annotations

import argparse # import 表示引入现成的代码工具。argparse 用来读取启动命令中的 menu、preview。
import calendar
import json
import os # os 在这里用于读取环境设置、清空菜单窗口等操作。
import subprocess # subprocess 用于启动另一个程序，并取得它结束时返回的数字。
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path # Path 用来表示文件位置；它的 / 运算符用于拼接路径，而不是做除法。
from typing import Callable

# 从同项目的 output_directory.py 中取出两个名字供本文件使用：
# 一个是“不要自动打开结果目录”的设置名称，一个是打开目录的函数。
from output_directory import SUPPRESS_AUTO_OPEN_ENV, open_output_directory


# __file__ 是本文件的位置；resolve() 得到绝对路径；parent 取所在文件夹。
# 因而 PROJECT 指向项目根目录，后面查找脚本和数据时以这里为起点。
PROJECT = Path(__file__).resolve().parent
# 普通项目运行时仍优先使用项目虚拟环境；便携版启动器通过
# JDZ_PYTHON 指定包内解释器，避免把运行路径写死到原电脑。
# 环境变量是传给程序的设置。先看启动者有没有用 JDZ_PYTHON 指定 Python。
PYTHON = Path(os.environ.get("JDZ_PYTHON", ""))
# is_file() 检查这是不是一个存在的文件；not 表示将判断结果取反。
# 没有找到指定的 Python 文件时，改用项目内 .venv 里的 Python。
if not PYTHON.is_file():
    PYTHON = PROJECT / ".venv" / "Scripts" / "python.exe"
PROVINCIAL_GUIDANCE = PROJECT / "省厅意见_可选.txt"
DAILY_BRIEFING_ROOT = PROJECT / "每日简报归档"
DAILY_CHART_ROOT = PROJECT / "每日图表归档"
NOISE_DAILY_ROOT = PROJECT / "噪声每日图表归档"
WEEKLY_CHART_ROOT = PROJECT / "每周图表归档"


# [BEGINNER-GUIDE] 类 SuiteTaskResult
# 作用：记录套件中"单个任务"的执行结果——任务名、返回码、结果目录、是否出图、失败原因。
#       @dataclass(frozen=True) 自动生成初始化方法，且实例不可变（适合作为结果快照）。
# 谁调用：run_full_suite（每个任务执行后包装成此对象）。
@dataclass(frozen=True)
class SuiteTaskResult:
    label: str                       # 任务名（如"每日五图"）。
    returncode: int | None           # 返回码；None 表示未执行（跳过）。
    output_dir: Path | None = None   # 结果目录。
    creates_graphs: bool = False     # 该任务是否产出图表。
    reason: str = ""                 # 失败/跳过原因。

    # 内部工具 succeeded()：返回码为 0 视为成功。
    @property
    def succeeded(self) -> bool:
        return self.returncode == 0

    # 内部工具 skipped()：返回码为 None 视为"未执行/跳过"。
    @property
    def skipped(self) -> bool:
        return self.returncode is None


# 显示提示并等待按回车，让用户有时间看清上一条消息。
# -> None 是返回值的类型提示：这个函数不交回供后续使用的结果。
# [BEGINNER-GUIDE] 函数 pause()
# 作用：打印提示并等待用户按回车（用于让用户看清上一条消息）。
# 返回结果：无。
def pause() -> None:
    input("\n请按回车键继续……")


# 用前面选好的 Python 启动指定脚本，并等待它执行结束。
# 例如 run_python("generate_daily_charts.py", "--manual-screenshot")：
# arguments 会收下脚本名和后面的选项；开头的 * 允许传入多个这样的文字。
# suppress_auto_open 默认是 False；调用者可以指定 True，让子程序不自动开目录。
# -> int 提示返回一个整数，通常0表示成功；类型提示本身不会检查运行结果。
# [BEGINNER-GUIDE] 函数 run_python()
# 作用：用项目选定的 Python 启动另一个脚本（可带多个参数），等待结束返回退出码。
# 谁调用：各菜单函数（如 daily_charts 用它启动 generate_daily_charts.py）。
# 返回结果：子程序的退出码（0=成功）。
def run_python(*arguments: str, suppress_auto_open: bool = False) -> int:
    # 复制当前环境设置，供新启动的程序使用，不直接改本进程的环境设置。
    environment = os.environ.copy()
    # 要求新启动的 Python 使用 UTF-8，减少中文输出的编码问题。
    environment["PYTHONUTF8"] = "1"
    if suppress_auto_open:
        # 将“不自动开目录”的要求交给子程序；结果文件仍然照常保存。
        environment[SUPPRESS_AUTO_OPEN_ENV] = "1"
    # 列表第一项是 Python，后面是脚本及选项；*arguments 将收下的项目逐个放入。
    # cwd 指定子程序从项目目录开始运行；env 是刚准备的环境设置。
    # check=False 表示非0返回码不在这里自动抛异常；程序无法启动等错误仍可能抛出。
    # run() 等待子程序结束，returncode 取出它的返回码，return 再交给调用者。
    return subprocess.run(
        [str(PYTHON), *arguments], cwd=PROJECT, env=environment, check=False
    ).returncode


# [BEGINNER-GUIDE] 函数 run_air_login()
# 作用：用 PowerShell 脚本强制登录空气质量平台。
# 谁调用：ensure_air_session / login_center。
# 返回结果：退出码。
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


# [BEGINNER-GUIDE] 函数 check_air_session()
# 作用：校验空气平台会话是否仍可用（不弹登录框）。
# 谁调用：ensure_air_session。
# 返回结果：退出码（0=会话可用）。
def check_air_session() -> int:
    """Check the reusable air-platform session without opening a login prompt."""
    return run_python("login_portal.py", "--verify")


# [BEGINNER-GUIDE] 函数 ensure_air_session()
# 作用：校验空气质量平台会话是否仍有效，无效时才触发重新登录。
# 谁调用：需要确保空气平台会话可用的流程。
# 返回结果：退出码（0=会话有效或登录成功）。
def ensure_air_session() -> int:
    """Verify and, only when needed, refresh the air-platform session in place."""
    if check_air_session() == 0:
        return 0
    print("空气质量平台会话无效，正在当前窗口按需登录……")
    return run_air_login()


# 检查指定位置是否存在。path 是要检查的位置，message 是不存在时显示的文字。
# -> bool 提示结果为 True 或 False；这个函数只检查存在，不读取或验证文件内容。
# [BEGINNER-GUIDE] 函数 require()
# 作用：检查指定文件是否存在；不存在则显示提示并等待回车，返回 False。
# 谁调用：各菜单函数（启动子脚本前检查必需文件，如登录会话、预测配置）。
# 输入：path 要检查的文件路径；message 不存在时显示的提示。
# 返回结果：bool（存在返回 True，否则 False）。
def require(path: Path, message: str) -> bool:
    if path.exists():
        # 找到了：立即结束本函数，把 True 交回给调用它的地方。
        return True
    # 没找到：显示原因，等用户回车，再交回 False。
    print(message)
    pause()
    return False


# [BEGINNER-GUIDE] 函数 login_center()
# 作用：显示"统一登录中心"菜单，支持一次性登录多个平台（空气平台、省噪声平台）。
# 谁调用：主菜单的登录入口。
# 返回结果：退出码。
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
            continue # 过渡设计！！！！
        pause()


# [BEGINNER-GUIDE] 函数 previous_month_same_day()
# 作用：把某日期映射到"上月同日"（处理月末天数不一致，如 5/31→4/30）。
# 谁调用：preview（生成上月同期回测）。
# 返回结果：上月同日（date）。
def previous_month_same_day(value: date) -> date:
    year = value.year - (value.month == 1)
    month = 12 if value.month == 1 else value.month - 1
    return date(year, month, min(value.day, calendar.monthrange(year, month)[1]))


# [BEGINNER-GUIDE] 函数 evening_forecast()
# 作用：生成"前一日17时未来三日基准预测"（evening_base），供次日上午叠加实况重新预测。
# 谁调用：空气简报菜单。
# 返回结果：退出码。
def evening_forecast() -> int:
    if not require(PROJECT / "private" / "forecast_settings.json", "预测功能尚未配置，请进入主菜单功能7→功能1配置本机预测API。"):
        return 3
    if not require(PROJECT / "private" / "storage_state.json", "未找到登录会话，请先在主菜单选择功能6。"):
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
    result = run_python(*command)
    if result == 0:
        print(f"\n生成完成，请打开：{PROJECT / '每日简报归档' / target.isoformat() / '前一日17时预测'}")
    else:
        print("\n生成失败，请把窗口最后一段错误截图发给 Codex。")
    pause()
    return result


# [BEGINNER-GUIDE] 函数 preview()
# 作用：生成空气简报的"调试预览"（不写正式归档），可选生成上月同期回测。
# 谁调用：空气简报菜单。
# 返回结果：退出码。
def preview() -> int:
    if not require(PROJECT / "private" / "forecast_settings.json", "预测功能尚未配置，请进入主菜单功能7→功能1配置本机预测API。"):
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
    result = run_python(*command)
    if result == 0 and input("\n是否同时生成上月同期回测？［y/N］：").strip().lower() == "y":
        comparison = previous_month_same_day(target)
        print(f"正在生成 {comparison.isoformat()} 上月同期回测……")
        backtest = ["forecast_system.py", "preview", "--reference-date", comparison.isoformat()]
        if disable_llm:
            backtest.append("--disable-llm-advice")
        result = run_python(*backtest)

    if result == 0:
        print(f"\n生成完成，请打开：{PROJECT / '调试预览'}")
    else:
        print("\n生成失败，请把窗口最后一段错误截图发给 Codex。")
    pause()
    return result


# [BEGINNER-GUIDE] 函数 daily()
# 作用：核验昨日预测并用今晨实况与天气生成 daily_release（正式 Word 仍由人工编辑）。
# 谁调用：空气简报菜单。
# 返回结果：退出码。
def daily() -> int:
    if not require(PROJECT / "private" / "forecast_settings.json", "预测功能尚未配置，请进入主菜单功能7→功能1配置本机预测API。"):
        return 3
    if not require(PROJECT / "private" / "storage_state.json", "未找到登录会话，请先在主菜单选择功能6。"):
        return 3
    print("\n正在核验昨日预测，并用今晨最新实况与天气生成daily_release……")
    result = run_python("forecast_system.py", "daily")
    print(
        "\n预测复核与发布数据已生成；正式Word仍由人工编辑。"
        if result == 0 else "\n预测复核或daily_release生成失败，请查看窗口最后一段错误。"
    )
    pause()
    return result


# [BEGINNER-GUIDE] 函数 hourly_weather_table()
# 作用：生成独立的三天逐小时气象表（供 PPT 使用）。
# 谁调用：空气简报菜单。
# 返回结果：退出码。
def hourly_weather_table() -> int:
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


# [BEGINNER-GUIDE] 函数 generate_recap_and_sms()
# 作用：获取昨日数据，生成回顾与区县排名，再生成可独立发布的文字短报。
# 谁调用：sms_only / run_full_suite（完整流程里的一环）。
# 输入：report_date 汇报日期（可选）；suppress_auto_open 是否禁止自动打开目录。
# 返回结果：退出码。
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


# [BEGINNER-GUIDE] 函数 edit_provincial_guidance()
# 作用：用记事本打开"省厅意见_可选.txt"供填写（可选功能）。
# 谁调用：空气简报菜单。
# 返回结果：退出码。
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


# [BEGINNER-GUIDE] 函数 configure_forecast_api()
# 作用：首次配置预测功能——读取本机百炼 API Key CSV，写 forecast_settings.json。
# 谁调用：高级菜单功能1。
# 返回结果：退出码。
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


# [BEGINNER-GUIDE] 函数 sms_only()
# 作用：只生成文字短报（不含回顾排名）。
# 谁调用：空气简报菜单。
# 返回结果：退出码。
def sms_only() -> int:
    if not require(PROJECT / "private" / "storage_state.json", "未找到登录会话，请先在主菜单选择功能6。"):
        return 3
    result = generate_recap_and_sms()
    if result != 0:
        print("\n文字短报生成失败，请把窗口最后一段错误截图发给 Codex。")
    else:
        print(f"\n文字短报已生成，请打开：{PROJECT / '每日简报归档'}")
    pause()
    return result


# [BEGINNER-GUIDE] 函数 briefing_draft()
# 作用：从已有回顾 TXT 和预测材料生成 Word 草稿。
# 谁调用：空气简报菜单。
# 返回结果：退出码。
def briefing_draft() -> int:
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


# 高级菜单选3后，从这里开始处理“单独生成每日五图”。
# 这里检查登录记录、启动真正的五图脚本、显示完成情况；不在这里计算图表。
# [BEGINNER-GUIDE] 函数 daily_charts()
# 作用：响应高级菜单功能3——检查登录会话后启动 generate_daily_charts.py 生成每日五图。
# 谁调用：advanced_menu（选3）。
# 返回结果：退出码（0=成功，3=缺少登录会话）。
def daily_charts() -> int:
    # PROJECT / ... 拼出登录记录的位置。这里只问文件是否存在，不访问平台。
    # require() 不通过时返回 False；if not ... 就会执行下一行 return 3。
    if not require(PROJECT / "private" / "storage_state.json", "未找到登录会话，请先在主菜单选择功能6。"):
        # 提前结束这次五图操作，交回3；不会继续执行下面的启动语句。
        return 3
    # print 只显示提示，不会完成下载或计算；字符串里的 \n 表示换行。
    print("\n正在按北京时间昨天更新 Excel 出图模板……")
    print("数据包括：年累计、月累计、31小时四国控站热力图、PM2.5和O3全省排名。")
    print("程序只替换原模板数据，保留原表格式、条件色阶和原生图表。")
    # 执行 generate_daily_charts.py，并等待完成；result 记下它返回的数字。
    # --manual-screenshot 在本项目中选择桌面 Excel 自动更新和导图，
    # 不表示要求用户手工截图。下载、计算、更新和导图在五图脚本中继续执行。
    result = run_python("generate_daily_charts.py", "--manual-screenshot")
    # == 是比较是否相等；单个 =（如上面的 result = ...）才是保存值。
    if result == 0:
        print("\n生成完成，已自动打开本次每日图表结果目录。")
    else:
        # 子程序返回非0时进入这里。下面是原有提示，编号不一定对应当前菜单；
        # 当前主菜单的登录入口是6。此处只补说明，不修改原提示或执行行为。
        print("\n生成失败，请把窗口最后一段错误截图发给 Codex。")
        print("如提示登录会话失效，请先运行功能3，再重新运行功能7。")
    # 等用户看完消息，再把子程序返回码交回高级菜单的调用位置。
    # 高级菜单随后继续显示菜单；此处 return 并不直接退出整个项目。
    pause()
    return result


# [BEGINNER-GUIDE] 函数 latest_prepared_weekly_run()
# 作用：返回当天"最近一次成功完成数据准备"的周图归档目录（含"数据准备完成.txt"标记）。
# 谁调用：weekly_charts（数据准备后定位结果目录）。
# 返回结果：目录路径或 None。
def latest_prepared_weekly_run(report_date: date) -> Path | None:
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


# [BEGINNER-GUIDE] 函数 weekly_charts()
# 作用：生成每周七图——分两阶段：先准备数据（下载缺失项），再用本地数据离线生成。
# 谁调用：主菜单功能10。
# 返回结果：退出码。
def weekly_charts() -> int:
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
        print("本次成功文件已保留；再次运行功能10时只补缺失项。")
        print("如明确提示登录会话失效，请先运行功能3。")
        pause()
        return prepared

    run_dir = latest_prepared_weekly_run(report_date)
    if run_dir is None:
        print("\n数据准备进程已结束，但没有找到“数据准备完成”归档标记。")
        pause()
        return 3

    print("\n每周七图所需数据已经准备完成。")
    print(f"当前数据归档：{run_dir}")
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
                str(run_dir),
                "--quiet",
            )
            if result == 0:
                print(f"\n每周七图生成完成，已自动打开本次结果目录：{run_dir}")
            else:
                print(
                    "\n本地生成失败；不会重新下载数据。请查看归档中的“生成失败.txt”。"
                )
            pause()
            return result
        if choice == "2":
            print(f"\n数据已经保存在：{run_dir}")
            print("稍后可通过功能11完全离线生成。")
            pause()
            return 0
        if choice == "0":
            return 0
        print("输入无效，请输入0、1或2。")


# [BEGINNER-GUIDE] 函数 weekly_charts_from_existing()
# 作用：只用已下载/手动补充的数据完全离线生成每周七图（不访问网站）。
# 谁调用：主菜单功能11。
# 返回结果：退出码。
def weekly_charts_from_existing() -> int:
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
        print("当天还没有归档目录。请先运行功能10建立目录，或输入已有目录路径。")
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


# [BEGINNER-GUIDE] 函数 download_center()
# 作用：启动下载中心脚本（从平台下载报表/监测数据）。
# 谁调用：高级菜单。
# 返回结果：退出码。
def download_center() -> int:
    return run_python("-X", "utf8", "download_center.py")


# [BEGINNER-GUIDE] 函数 noise_briefing()
# 作用：启动噪声简报菜单脚本。
# 谁调用：主菜单。
# 返回结果：退出码。
def noise_briefing() -> int:
    return run_python("-X", "utf8", "noise_briefing/noise_menu.py")


# [BEGINNER-GUIDE] 函数 ask_suite_report_date()
# 作用：询问一次"套件共用的汇报日期"（直接回车=今天），非法输入循环重问。
# 谁调用：daily_full_suite / weekly_full_suite（完整套件入口）。
# 返回结果：汇报日期（date）。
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


# [BEGINNER-GUIDE] 函数 _run_directories()
# 作用：列出某归档根目录下"某日期"的所有运行子目录（返回绝对路径集合）。
# 谁调用：_newest_new_run（对比运行前后，找出新建的目录）。
# 返回结果：set[Path]。
def _run_directories(root: Path, report_date: date) -> set[Path]:
    day_dir = root / report_date.isoformat()
    if not day_dir.is_dir():
        return set()
    return {item.resolve() for item in day_dir.iterdir() if item.is_dir()}


# [BEGINNER-GUIDE] 函数 _newest_new_run()
# 作用：对比运行前后目录集合，返回本次运行"新建"的最新目录（用于定位结果目录）。
# 谁调用：generate_*_for_date 系列（套件任务执行后定位新产出的目录）。
# 返回结果：新目录路径或 None。
def _newest_new_run(
    root: Path,
    report_date: date,
    before: set[Path],
) -> Path | None:
    after = _run_directories(root, report_date)
    created = sorted(after - before, reverse=True)
    return created[0] if created else None


# [BEGINNER-GUIDE] 函数 generate_short_report_for_date()
# 作用：获取回顾数据并只生成文字短报（供套件调用）。
# 谁调用：run_full_suite。
# 返回结果：元组 (退出码, 结果目录或 None)。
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


# [BEGINNER-GUIDE] 函数 generate_daily_charts_for_date()
# 作用：带明确汇报日期运行每日五图脚本（供套件调用）。
# 谁调用：run_full_suite。
# 返回结果：元组 (退出码, 结果目录或 None)。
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


# [BEGINNER-GUIDE] 函数 generate_noise_briefing_for_date()
# 作用：准备噪声达标状态台账（正式出图需人工确认声源后另跑）。
# 谁调用：run_full_suite（套件里的一个任务）。
# 返回结果：元组 (退出码, 结果目录或 None)。
def generate_noise_briefing_for_date(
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


# [BEGINNER-GUIDE] 函数 generate_weekly_charts_for_date()
# 作用：无需交互地跑"每周七图"的准备和本地生成两个阶段（供套件调用）。
# 谁调用：run_full_suite（include_weekly=True 时）。
# 返回结果：元组 (退出码, 结果目录或 None)。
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


# [BEGINNER-GUIDE] 函数 _execute_suite_task()
# 作用：执行套件里的一个任务（带编号标题），捕获异常并包装成 SuiteTaskResult。
# 谁调用：run_full_suite。
# 返回结果：SuiteTaskResult。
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


# [BEGINNER-GUIDE] 函数 _collect_suite_task()
# 作用：执行一个套件任务（不额外打印编号标题），捕获异常包装成 SuiteTaskResult。
# 谁调用：run_full_suite（排队补做阶段）。
# 返回结果：SuiteTaskResult。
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


# [BEGINNER-GUIDE] 函数 _print_suite_task_status()
# 作用：打印一个套件任务的完成/失败状态和结果目录。
# 谁调用：run_full_suite。
# 返回结果：无。
def _print_suite_task_status(result: SuiteTaskResult, *, indent: str = "  ") -> None:
    if result.succeeded:
        print(f"{indent}{result.label}：完成")
    else:
        print(f"{indent}{result.label}：失败（{result.reason}）")
    if result.output_dir is not None:
        print(f"{indent}  目录：{result.output_dir}")


# [BEGINNER-GUIDE] 函数 run_full_suite()
# 作用：运行"每日全套/周报全套"顶层套件——检查会话后，用线程池并行执行各任务，
#       失败任务排队补做，最后统一打印状态并打开结果目录。
# 谁调用：daily_full_suite / weekly_full_suite。
# 返回结果：退出码（0=全部成功，非0=有失败）。
def run_full_suite(report_date: date, *, include_weekly: bool) -> int:
    """Run the daily or weekly top-level suite using only existing formal CLIs. 开场 + 检查登录"""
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
            "噪声达标状态台账（确认声源后运行噪声功能2出图）",
            lambda: generate_noise_briefing_for_date(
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


# [BEGINNER-GUIDE] 函数 daily_full_suite()
# 作用：询问汇报日期后运行"每日全套"套件。
# 谁调用：主菜单。
# 返回结果：退出码。
def daily_full_suite() -> int:
    report_date = ask_suite_report_date()
    result = run_full_suite(report_date, include_weekly=False)
    pause()
    return result


# [BEGINNER-GUIDE] 函数 weekly_full_suite()
# 作用：询问汇报日期后运行"周报全套"套件。
# 谁调用：主菜单。
# 返回结果：退出码。
def weekly_full_suite() -> int:
    report_date = ask_suite_report_date()
    result = run_full_suite(report_date, include_weekly=True)
    pause()
    return result


# [BEGINNER-GUIDE] 函数 air_briefing_menu()
# 作用：显示"空气简报与预测"菜单，按选择分发到各预测/简报功能。
# 谁调用：主菜单。
# 返回结果：退出码。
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
            daily()
        elif choice == "3":
            air_briefing_more_menu()
        elif choice in {"", "0"}:
            return 0
        else:
            print("输入无效，请输入0、1、2或3。")
            pause()


# [BEGINNER-GUIDE] 函数 air_briefing_more_menu()
# 作用：显示"空气简报与预测——更多功能"菜单（补生成、单独更新入口）。
# 谁调用：air_briefing_menu（选3）。
# 返回结果：退出码。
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
            briefing_draft()
        elif choice == "2":
            hourly_weather_table()
        elif choice in {"3", "4"}:
            sms_only()
        elif choice in {"", "0"}:
            return 0
        else:
            print("输入无效，请输入0、1、2或3。")
            pause()


# 主菜单选7后进入这里。它显示高级功能，并等待用户输入编号。
# [BEGINNER-GUIDE] 函数 advanced_menu()
def advanced_menu() -> int:
    # while True 让菜单反复出现；下面执行到 return 才会离开本函数。
    while True:
        # cls 是 Windows 清屏命令。接下来的 print 只是显示文字，还没有启动功能。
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
        # input() 停下来等输入和回车，返回文字；strip() 去掉前后空白。
        # 输入3时，choice 保存的是字符串 "3"，不是整数3。
        choice = input("\n请选择功能：").strip()
        # if / elif / else 是按输入选择一条路；只执行第一个匹配的分支。
        if choice == "1":
            configure_forecast_api()
        elif choice == "2":
            edit_provincial_guidance()
        elif choice == "3":
            # 这一行才真正调用上面定义的 daily_charts()。
            # 它结束后回到这里，while 循环会再次显示高级菜单。
            daily_charts()
        elif choice == "4":
            download_center()
        elif choice == "5":
            weekly_charts_from_existing()
        elif choice == "6":
            preview()
        elif choice in {"", "0"}:
            # in 表示是否属于这组值；空白输入或0都结束高级菜单，回到主菜单。
            return 0
        else:
            # 没有匹配任何编号时，只提示输入无效，不启动其他功能。
            print("输入无效，请输入菜单中显示的编号。")
            pause()


# 项目的主菜单。main() 选择菜单模式后会调用这里。
# [BEGINNER-GUIDE] 函数 main_menu()
# 作用：显示主菜单，按输入分发到各功能（空气简报/噪声/周图/一键套件/登录/高级/退出）。
# 谁调用：main()。
# 返回结果：退出码（0=正常退出）。
def main_menu() -> int:
    # 先确认约定的 Python 位置存在；没有则显示提示并返回2。
    if not require(PYTHON, "Python项目环境尚未准备好，请先双击 START_HERE.bat。"):
        return 2
    # 每次选中的功能执行结束后，回到循环开头重新显示主菜单。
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
        # 等待输入：strip() 去掉两侧空白，lower() 把英文字母改成小写。
        # 因此下面既可以接收数字编号，也可以接收 a、advanced 这样的文字。
        choice = input("\n请选择功能：").strip().lower()
        if choice == "1":
            air_briefing_menu()
        elif choice in {"2"}:
            noise_briefing()
        elif choice in {"3"}:
            weekly_charts()
        elif choice in {"4"}:
            daily_full_suite()
        elif choice in {"5"}:
            weekly_full_suite()
        elif choice == "6":
            login_center()
        elif choice in {"7", "a", "advanced"}:
            # 选择7（或这两个文字别名）进入高级菜单；单独五图入口在里面。
            advanced_menu()
        elif choice in {"", "0"}:
            # 退出主菜单，返回0给 main()；main() 再把结果交给文件末尾的退出语句。
            return 0
        else:
            print("输入无效，请输入菜单中显示的编号。")
            pause()


# 根据启动命令选择程序走向：menu 打开主菜单，preview 打开预览功能。
# def 定义这段代码；没有调用 main() 时，下面这些语句不会自行执行。
# -> int 表示预期交回一个整数返回码，不是说定义函数时就会退出程序。
# [BEGINNER-GUIDE] 函数 main()
# 作用：本文件的启动入口——解析命令行 mode（menu/preview），
#       preview 走 preview()，否则进入主菜单 main_menu()。
# 谁调用：文件末尾 `if __name__ == "__main__"` 直接运行；或被外部以参数调用。
# 返回结果：退出码。
def main() -> int:
    # 新建读取命令行选项的工具，接下来告诉它允许用户传入什么。
    parser = argparse.ArgumentParser()
    # mode 是本程序给这项输入起的名字，使用时直接写 menu 或 preview。
    # nargs="?" 表示可以不填；choices 限定允许值；default 是不填时的选择。
    # 例如 python briefing_launcher.py menu；省略 menu 也会打开主菜单。
    parser.add_argument("mode", nargs="?", choices=("menu", "preview"), default="menu")
    # 真正读取本次启动输入的内容；结果的 mode 可以通过 args.mode 取得。
    # 无效选项会由 argparse 提示并退出，不会进入下面的菜单分支。
    args = parser.parse_args()
    # 这是简写的条件选择：mode 为 preview 时执行 preview()，否则执行 main_menu()。
    # 只执行其中一个函数；等它结束后，把它的返回值交回调用 main() 的地方。
    return preview() if args.mode == "preview" else main_menu()


# 直接运行本文件时，Python 把 __name__ 设为 "__main__"，下面的代码才执行。
# 被其他文件 import 时，这个条件不成立，不会在这里自动打开菜单。
# 但 import 仍会执行文件顶层的导入、路径设置等语句，并建立函数定义。
if __name__ == "__main__":
    # 先执行括号里的 main()；它返回后，SystemExit 用返回值作为退出码。
    # raise 触发退出：通常0表示正常结束，非0表示出错或未完成。
    # 如果当前只是从高级菜单返回主菜单，main() 还没结束，不会执行这次退出。
    raise SystemExit(main())
