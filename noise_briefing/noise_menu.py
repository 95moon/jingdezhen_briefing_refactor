"""景德镇噪声日报自动化的中文启动菜单。"""

from __future__ import annotations

import argparse
import base64
import ctypes
import json
import os
import shutil
import subprocess
import sys
from ctypes import wintypes
from datetime import date, timedelta
from pathlib import Path


PROJECT = Path(__file__).resolve().parent
PYTHON = Path(sys.executable)
PRIVATE = PROJECT / "private"
AUDIT_CREDENTIAL_FILE = PRIVATE / "noise_credentials.json"
LEGACY_SOURCE_CREDENTIAL_FILE = PRIVATE / "source_noise_credentials.json"
AUDIT_STATE_FILE = PRIVATE / "noise_storage_state.json"
OUTPUT_ROOT = PROJECT.parent / "噪声每日图表归档"
LEGACY_SOURCE_STATS_ROOT = PROJECT.parent / "噪声声源专项统计归档"
CHART_RUNTIME = PROJECT.parent / "chart_runtime"
NOISE_CALENDAR_BUILDER = (
    CHART_RUNTIME
    / "noise_calendar_builder"
    / "build_july_august_cross_table.mjs"
)
LOCKED_WORKBOOK_CODE = 4


# [BEGINNER-GUIDE] 类 DataBlob
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class DataBlob(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_ubyte)),
    ]


# [BEGINNER-GUIDE] 函数 _blob()
# 内部流程：主要使用 create_string_buffer()、DataBlob()、cast()、POINTER()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：多个值组成的元组。
def _blob(data: bytes) -> tuple[DataBlob, ctypes.Array]:
    buffer = ctypes.create_string_buffer(data)
    blob = DataBlob(len(data), ctypes.cast(buffer, ctypes.POINTER(ctypes.c_ubyte)))
    return blob, buffer


# [BEGINNER-GUIDE] 函数 protect_text()
# 用途：使用 Windows DPAPI，仅允许当前 Windows 用户解密。
# 内部流程：主要使用 _blob()、DataBlob()、encode()、CryptProtectData()、WinError()、string_at()、decode()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：decode() 的结果。
def protect_text(text: str) -> str:
    """使用 Windows DPAPI，仅允许当前 Windows 用户解密。"""
    source, source_buffer = _blob(text.encode("utf-8"))
    output = DataBlob()
    if not ctypes.windll.crypt32.CryptProtectData(
        ctypes.byref(source),
        "Jingdezhen noise portal",
        None,
        None,
        None,
        0,
        ctypes.byref(output),
    ):
        raise ctypes.WinError()
    try:
        encrypted = ctypes.string_at(output.pbData, output.cbData)
        return base64.b64encode(encrypted).decode("ascii")
    finally:
        ctypes.windll.kernel32.LocalFree(output.pbData)
        del source_buffer


# [BEGINNER-GUIDE] 函数 unprotect_text()
# 内部流程：主要使用 b64decode()、_blob()、DataBlob()、CryptUnprotectData()、WinError()、decode()、LocalFree()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：decode() 的结果。
def unprotect_text(encoded: str) -> str:
    encrypted = base64.b64decode(encoded)
    source, source_buffer = _blob(encrypted)
    output = DataBlob()
    if not ctypes.windll.crypt32.CryptUnprotectData(
        ctypes.byref(source), None, None, None, None, 0, ctypes.byref(output)
    ):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(output.pbData, output.cbData).decode("utf-8")
    finally:
        ctypes.windll.kernel32.LocalFree(output.pbData)
        del source_buffer


# [BEGINNER-GUIDE] 函数 load_credentials()
# 用途：从文件或台账读取已有数据。
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 is_file()、loads()、read_text()、unprotect_text()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果、多个值组成的元组。
def load_credentials(path: Path, label: str) -> tuple[str, str] | None:
    if not path.is_file():
        return None
    try:
        saved = json.loads(path.read_text(encoding="utf-8"))
        return str(saved["username"]), unprotect_text(str(saved["password_dpapi"]))
    except Exception:
        print(f"本机保存的{label}账号密码无法读取，将重新输入。")
        return None


# [BEGINNER-GUIDE] 函数 save_credentials()
# 用途：把当前数据持久保存，供后续运行继续使用。
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 mkdir()、write_text()、protect_text()、dumps()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def save_credentials(path: Path, username: str, password: str) -> None:
    PRIVATE.mkdir(parents=True, exist_ok=True)
    payload = {
        "username": username,
        "password_dpapi": protect_text(password),
        "protection": "Windows DPAPI（仅限当前 Windows 用户）",
    }
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


# [BEGINNER-GUIDE] 函数 credentials_or_prompt()
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 load_credentials()、strip()、input()、lower()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：多个值组成的元组。
def credentials_or_prompt(
    path: Path,
    label: str,
) -> tuple[str, str, bool]:
    credentials = load_credentials(path, label)
    if credentials:
        print(f"已读取本机加密保存的{label}账号：{credentials[0]}")
        return credentials[0], credentials[1], True
    username = input(f"请输入{label}账号：").strip()
    print("提示：本次密码输入会直接显示在终端中，便于核对。")
    password = input(f"请输入{label}密码：")
    answer = input("是否加密保存在本机，供以后自动登录？[Y/n]：").strip().lower()
    return username, password, answer in {"", "y", "yes", "是"}


# [BEGINNER-GUIDE] 函数 run_stream()
# 用途：实时显示子程序中文输出，同时保留关键路径供菜单继续使用。
# 关键输入：arguments：要交给子 Python 进程的脚本名和命令行选项。
# 内部流程：主要使用 copy()、Popen()、rstrip()、append()、wait()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：多个值组成的元组。
def run_stream(
    arguments: list[str],
    *,
    environment: dict[str, str] | None = None,
) -> tuple[int, list[str]]:
    """实时显示子程序中文输出，同时保留关键路径供菜单继续使用。"""
    child_environment = (environment or os.environ.copy()).copy()
    child_environment["PYTHONUNBUFFERED"] = "1"
    child_environment["PYTHONUTF8"] = "1"
    process = subprocess.Popen(
        arguments,
        env=child_environment,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
    )
    lines: list[str] = []
    assert process.stdout is not None
    for raw in process.stdout:
        line = raw.rstrip()
        lines.append(line)
        print(line)
    return process.wait(), lines


# [BEGINNER-GUIDE] 函数 node_executable()
# 内部流程：主要使用 is_file()、which()、RuntimeError()、home()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：str() 的结果、变量 found。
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
    raise RuntimeError("没有找到 Node.js 运行环境，无法更新噪声全年台账、确认周表和月日历。")


# [BEGINNER-GUIDE] 函数 make_run_folder()
# 用途：为一次下载和后续出图创建共用目录。
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 mkdir()、strftime()、isoformat()、now()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 folder。
def make_run_folder(report_date: date) -> Path:
    """为一次下载和后续出图创建共用目录。"""
    from datetime import datetime

    folder = (
        OUTPUT_ROOT
        / report_date.isoformat()
        / datetime.now().strftime("%Y%m%d_%H%M%S")
    )
    folder.mkdir(parents=True, exist_ok=False)
    return folder


# [BEGINNER-GUIDE] 函数 ask_report_date()
# 内部流程：主要使用 today()、strip()、fromisoformat()、input()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：today() 的结果、fromisoformat() 的结果。
def ask_report_date() -> date:
    while True:
        today = date.today()
        value = input(
            f"请输入汇报日期（YYYY-MM-DD，直接回车表示今天 {today.isoformat()}；"
            "日报数据截止前一天）："
        ).strip()
        if not value:
            return date.today()
        try:
            return date.fromisoformat(value)
        except ValueError:
            print("日期格式不正确，例如：2026-07-26。")


# [BEGINNER-GUIDE] 函数 run_audit_login()
# 内部流程：主要使用 credentials_or_prompt()、copy()、run_stream()、pop()、append()、save_credentials()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 code。
def run_audit_login(*, force: bool) -> int:
    username, password, should_save = credentials_or_prompt(
        AUDIT_CREDENTIAL_FILE, "省噪声监测平台"
    )
    environment = os.environ.copy()
    environment["NOISE_PORTAL_USERNAME"] = username
    environment["NOISE_PORTAL_PASSWORD"] = password
    arguments = [str(PYTHON), "-X", "utf8", str(PROJECT / "noise_login.py")]
    if force:
        arguments.append("--force-login")
    code, _ = run_stream(arguments, environment=environment)
    environment.pop("NOISE_PORTAL_PASSWORD", None)
    if code == 0 and should_save:
        save_credentials(AUDIT_CREDENTIAL_FILE, username, password)
        print("省噪声监测平台账号密码已使用 Windows 加密保存在本机。")
    return code


# [BEGINNER-GUIDE] 函数 check_audit_session()
# 内部流程：主要使用 run_stream()、is_file()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 code、计算结果。
def check_audit_session() -> int:
    if not AUDIT_STATE_FILE.is_file():
        return 3
    code, _ = run_stream(
        [str(PYTHON), "-X", "utf8", str(PROJECT / "noise_login.py"), "--verify"]
    )
    return code


# [BEGINNER-GUIDE] 函数 ensure_audit_session()
# 内部流程：主要使用 run_audit_login()、check_audit_session()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：run_audit_login() 的结果、计算结果。
def ensure_audit_session() -> int:
    if check_audit_session() == 0:
        return 0
    print("省噪声监测平台会话无效，现重新登录。")
    return run_audit_login(force=True)


# [BEGINNER-GUIDE] 函数 run_legacy_source_login()
# 用途：旧声源平台仅供专项统计，不参与正式日报图表。
# 内部流程：主要使用 credentials_or_prompt()、copy()、run_stream()、pop()、save_credentials()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 code。
def run_legacy_source_login() -> int:
    """旧声源平台仅供专项统计，不参与正式日报图表。"""
    username, password, should_save = credentials_or_prompt(
        LEGACY_SOURCE_CREDENTIAL_FILE, "声源识别平台"
    )
    environment = os.environ.copy()
    environment["SOURCE_NOISE_USERNAME"] = username
    environment["SOURCE_NOISE_PASSWORD"] = password
    code, _ = run_stream(
        [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "source_noise_login.py"),
            "--headed",
        ],
        environment=environment,
    )
    environment.pop("SOURCE_NOISE_PASSWORD", None)
    if code == 0 and should_save:
        save_credentials(LEGACY_SOURCE_CREDENTIAL_FILE, username, password)
        print("声源识别平台账号密码已使用 Windows 加密保存在本机。")
    return code


# [BEGINNER-GUIDE] 函数 run_legacy_source_statistics()
# 用途：单独下载声源识别数据并生成旧版声源类型统计。
# 内部流程：主要使用 ask_report_date()、mkdir()、credentials_or_prompt()、copy()、run_stream()、pop()、strftime()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 code。
def run_legacy_source_statistics() -> int:
    """单独下载声源识别数据并生成旧版声源类型统计。"""
    from datetime import datetime

    report_date = ask_report_date()
    archive = (
        LEGACY_SOURCE_STATS_ROOT
        / report_date.isoformat()
        / datetime.now().strftime("%Y%m%d_%H%M%S")
    )
    archive.mkdir(parents=True, exist_ok=False)
    username, password, should_save = credentials_or_prompt(
        LEGACY_SOURCE_CREDENTIAL_FILE, "声源识别平台"
    )
    environment = os.environ.copy()
    environment["SOURCE_NOISE_USERNAME"] = username
    environment["SOURCE_NOISE_PASSWORD"] = password
    print("\n正在执行专项声源类型统计；本次结果不会写入正式噪声日报或人工确认台账……")
    code, _ = run_stream(
        [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "source_noise_download.py"),
            "--report-date",
            report_date.isoformat(),
            "--output-dir",
            str(archive),
            "--headed",
        ],
        environment=environment,
    )
    environment.pop("SOURCE_NOISE_PASSWORD", None)
    if code == 0:
        if should_save:
            save_credentials(LEGACY_SOURCE_CREDENTIAL_FILE, username, password)
        print(f"专项声源统计完成：{archive}")
    else:
        print(f"专项声源统计未完成，诊断材料已保留：{archive}")
    return code


# [BEGINNER-GUIDE] 函数 download_audit_data()
# 用途：从业务平台下载需要的报表或监测数据。
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 run_stream()、ensure_audit_session()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 code、计算结果。
def download_audit_data(report_date: date, archive: Path) -> int:
    if ensure_audit_session() != 0:
        return 3
    print(
        "\n正在下载省噪声平台数据（最近两日原始、更早审核、"
        "全省审核年报、上年后续审核）……"
    )
    code, _ = run_stream(
        [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "noise_download.py"),
            "--report-date",
            report_date.isoformat(),
            "--only",
            "all",
            "--output-dir",
            str(archive),
        ]
    )
    return code


# [BEGINNER-GUIDE] 函数 generate_three_images()
# 用途：读取固定台账中的人工声源，生成正式Excel和三张图。
# 关键输入：report_date：report_date 对应的业务日期；input_dir：input_dir 对应的目录位置。
# 内部流程：主要使用 run_stream()、next()、update_persistent_noise_records()、isoformat()、removeprefix()、startswith()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 refresh_code、变量 code、计算结果。
def generate_three_images(report_date: date, input_dir: Path) -> int:
    """读取固定台账中的人工声源，生成正式Excel和三张图。"""
    print("\n正在读取人工确认台账，更新 Excel 模板并导出三张正式图片……")
    code, lines = run_stream(
        [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "noise_generate.py"),
            "--report-date",
            report_date.isoformat(),
            "--input-dir",
            str(input_dir),
            "--output-dir",
            str(input_dir),
        ]
    )
    output_text = next(
        (
            line.removeprefix("OUTPUT_DIR=")
            for line in lines
            if line.startswith("OUTPUT_DIR=")
        ),
        "",
    )
    if code == 0 and output_text:
        print(f"\n成品文件夹：{output_text}")
    if code != 0:
        return code
    refresh_code = update_persistent_noise_records(report_date, input_dir)
    if refresh_code == LOCKED_WORKBOOK_CODE:
        print(
            "\n三张噪声日报图已经生成成功。"
            "全年台账、固定周表或月日历因正在被WPS/Excel占用，本次暂缓刷新；"
            "保存并关闭相关工作簿后运行功能3即可补更新，无需重新下载或重做三张图。"
        )
        return 0
    return refresh_code


# [BEGINNER-GUIDE] 函数 prepare_status_records()
# 用途：生成混合口径数据并刷新客观达标状态；不提前生成正式三图。
# 关键输入：report_date：report_date 对应的业务日期；input_dir：input_dir 对应的目录位置。
# 内部流程：主要使用 run_stream()、update_persistent_noise_records()、isoformat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 refresh_code、变量 code。
def prepare_status_records(report_date: date, input_dir: Path) -> int:
    """生成混合口径数据并刷新客观达标状态；不提前生成正式三图。"""
    print("\n正在整理审核/原始混合口径，并刷新台账中的是否达标状态……")
    code, _ = run_stream(
        [
            str(PYTHON),
            "-X",
            "utf8",
            str(PROJECT / "noise_generate.py"),
            "--report-date",
            report_date.isoformat(),
            "--input-dir",
            str(input_dir),
            "--output-dir",
            str(input_dir),
            "--status-only",
        ]
    )
    if code != 0:
        return code
    refresh_code = update_persistent_noise_records(report_date, input_dir)
    if refresh_code == 0:
        print("\n第一步完成：台账中的客观达标状态已经更新，正式三图尚未生成。")
        print("请在周确认表黄色栏核查并填写不达标站点声源，保存并关闭工作簿后运行功能2。")
    return refresh_code


# [BEGINNER-GUIDE] 函数 latest_generated_archive()
# 用途：查找已经生成混合口径年表和噪声图表载荷的最近归档。
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 isoformat()、is_dir()、iterdir()、any()、glob()、is_file()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果、变量 candidate。
def latest_generated_archive(report_date: date) -> Path | None:
    """查找已经生成混合口径年表和噪声图表载荷的最近归档。"""
    folder = OUTPUT_ROOT / report_date.isoformat()
    if not folder.is_dir():
        return None
    for candidate in sorted(folder.iterdir(), reverse=True):
        if not candidate.is_dir():
            continue
        has_mixed = any(candidate.glob("站点日报_混合口径_本年截至昨日_*.xlsx"))
        if has_mixed and (candidate / "噪声每日图表数据.json").is_file():
            return candidate
    return None


# [BEGINNER-GUIDE] 函数 update_persistent_noise_records()
# 用途：刷新全年主台账、固定7日确认周表及全年月日历，并保留人工声源。
# 关键输入：report_date：report_date 对应的业务日期；input_dir：input_dir 对应的目录位置。
# 内部流程：主要使用 copy()、run_stream()、latest_generated_archive()、is_file()、resolve()、next()、node_executable()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 code、计算结果。
def update_persistent_noise_records(
    report_date: date,
    input_dir: Path | None = None,
) -> int:
    """刷新全年主台账、固定7日确认周表及全年月日历，并保留人工声源。"""
    archive = input_dir or latest_generated_archive(report_date)
    if archive is None:
        print("没有找到已生成混合口径年表的噪声归档，请先运行功能1。")
        return 3
    if not NOISE_CALENDAR_BUILDER.is_file():
        print(f"缺少噪声持续台账生成器：{NOISE_CALENDAR_BUILDER}")
        return 3
    print("\n正在同步噪声全年历史台账、固定确认周表和全年噪声月日历……")
    environment = os.environ.copy()
    environment["NODE_PATH"] = str((CHART_RUNTIME / "node_modules").resolve())
    code, lines = run_stream(
        [
            node_executable(),
            str(NOISE_CALENDAR_BUILDER),
            "--report-date",
            report_date.isoformat(),
            "--input-dir",
            str(archive),
        ],
        environment=environment,
    )
    if code == 0:
        ledger = next(
            (
                line.removeprefix("SOURCE_LEDGER=")
                for line in lines
                if line.startswith("SOURCE_LEDGER=")
            ),
            "",
        )
        calendar_file = next(
            (
                line.removeprefix("WORKBOOK=")
                for line in lines
                if line.startswith("WORKBOOK=")
            ),
            "",
        )
        full_year_ledger = next(
            (
                line.removeprefix("FULL_YEAR_LEDGER=")
                for line in lines
                if line.startswith("FULL_YEAR_LEDGER=")
            ),
            "",
        )
        print("噪声持续记录更新完成。")
        if full_year_ledger:
            print(f"  全年长期主台账：{full_year_ledger}")
        if ledger:
            print(f"  当周临时确认表：{ledger}")
        if calendar_file:
            print(f"  持续更新月日历：{calendar_file}")
    elif code == LOCKED_WORKBOOK_CODE:
        locked = next(
            (
                line.removeprefix("WORKBOOK_LOCKED=")
                for line in lines
                if line.startswith("WORKBOOK_LOCKED=")
            ),
            "全年台账、固定周表或月日历",
        )
        print(f"暂未刷新：{locked}")
        print("请保存并关闭该工作簿，然后运行功能3补更新。")
    return code


# [BEGINNER-GUIDE] 函数 run_update_persistent_noise_records()
# 内部流程：主要使用 ask_report_date()、update_persistent_noise_records()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：update_persistent_noise_records() 的结果。
def run_update_persistent_noise_records() -> int:
    report_date = ask_report_date()
    return update_persistent_noise_records(report_date)


# [BEGINNER-GUIDE] 函数 run_download_and_prepare()
# 用途：下载或复用省平台数据，只刷新客观状态，不提前生成正式三图。
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 make_run_folder()、download_audit_data()、prepare_status_records()、ask_report_date()、latest_complete_archive()、glob()、resolve()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：prepare_status_records() 的结果、计算结果。
def run_download_and_prepare(report_date: date | None = None) -> int:
    """下载或复用省平台数据，只刷新客观状态，不提前生成正式三图。"""
    report_date = report_date or ask_report_date()
    archive = make_run_folder(report_date)
    print(f"本次数据和后续图表统一保存到：{archive}")
    code = download_audit_data(report_date, archive)
    if code != 0:
        cached = latest_complete_archive(report_date)
        if cached is None or cached.resolve() == archive.resolve():
            print(f"已保留本次运行文件夹，便于排查或稍后重试：{archive}")
            return code or 3
        reusable_patterns = (
            "功能区年报_审核_*.xlsx",
            "站点日报_原始_最近两日_*.xlsx",
            "站点日报_原始_本月截至昨日_*.xlsx",
            "站点日报_审核_本年截至末两日前_*.xlsx",
            "站点日报_审核_本年截至昨日以前_*.xlsx",
            "站点日报_审核_上年后续_*.xlsx",
        )
        copied: list[Path] = []
        for pattern in reusable_patterns:
            for source in cached.glob(pattern):
                if not source.is_file():
                    continue
                target = archive / source.name
                try:
                    shutil.copy2(source, target)
                except OSError:
                    continue
                else:
                    copied.append(target)
        if not copied:
            print(f"已保留本次运行文件夹，便于排查或稍后重试：{archive}")
            return code or 3
        print("\n省噪声平台本次查询暂时失败，已复用同一汇报日的完整原始数据：")
        print(f"  {cached}")
        print("将使用复用数据刷新是否达标台账，暂不生成正式三张图。")

    return prepare_status_records(report_date, archive)


# [BEGINNER-GUIDE] 函数 run_download_only()
# 内部流程：主要使用 run_download_and_prepare()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：run_download_and_prepare() 的结果。
def run_download_only() -> int:
    return run_download_and_prepare()


# [BEGINNER-GUIDE] 函数 latest_complete_archive()
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 isoformat()、is_dir()、timedelta()、date()、iterdir()、all()、any()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果、变量 candidate。
def latest_complete_archive(report_date: date) -> Path | None:
    folder = OUTPUT_ROOT / report_date.isoformat()
    if not folder.is_dir():
        return None
    cutoff = report_date - timedelta(days=1)
    reviewed_required = cutoff - timedelta(days=2) >= date(cutoff.year, 1, 1)
    for candidate in sorted(folder.iterdir(), reverse=True):
        if not candidate.is_dir():
            continue
        has_raw = any(candidate.glob("站点日报_原始_最近两日_*.xlsx")) or any(
            candidate.glob("站点日报_原始_本月截至昨日_*.xlsx")
        )
        has_reviewed = not reviewed_required or any(
            candidate.glob("站点日报_审核_本年截至末两日前_*.xlsx")
        ) or any(candidate.glob("站点日报_审核_本年截至昨日以前_*.xlsx"))
        has_fixed = all(
            any(candidate.glob(pattern))
            for pattern in (
                "功能区年报_审核_*.xlsx",
                "站点日报_审核_上年后续_*.xlsx",
            )
        )
        if has_raw and has_reviewed and has_fixed:
            return candidate
    return None


# [BEGINNER-GUIDE] 函数 regenerate_latest()
# 内部流程：主要使用 ask_report_date()、latest_complete_archive()、generate_three_images()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：generate_three_images() 的结果、计算结果。
def regenerate_latest() -> int:
    report_date = ask_report_date()
    archive = latest_complete_archive(report_date)
    if archive is None:
        print("没有找到该汇报日期的完整下载数据，请先运行功能1。")
        return 3
    print(f"使用最近一次已准备数据：{archive}")
    print("将按日期和站点读取周确认表/全年台账中的人工声源，生成正式三图。")
    return generate_three_images(report_date, archive)


# [BEGINNER-GUIDE] 函数 forget_credentials()
# 内部流程：主要使用 unlink()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def forget_credentials() -> int:
    AUDIT_CREDENTIAL_FILE.unlink(missing_ok=True)
    LEGACY_SOURCE_CREDENTIAL_FILE.unlink(missing_ok=True)
    print("已删除本机保存的省噪声平台登录信息及遗留声源平台凭据。")
    return 0


# [BEGINNER-GUIDE] 函数 legacy_tools_menu()
# 用途：收纳不参与正式日报数据流的旧声源平台能力。
# 内部流程：主要使用 system()、lower()、input()、run_legacy_source_login()、strip()、run_legacy_source_statistics()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def legacy_tools_menu() -> int:
    """收纳不参与正式日报数据流的旧声源平台能力。"""
    while True:
        os.system("cls")
        print("=" * 58)
        print("专项统计 / 旧版工具（不影响正式噪声日报）")
        print("=" * 58)
        print("[1] 测试声源识别平台登录")
        print("[2] 下载声源识别数据并生成声源类型统计")
        print("[0] 返回噪声日报主菜单")
        choice = input("\n请选择功能：").strip().lower()
        if choice == "1":
            code = run_legacy_source_login()
        elif choice == "2":
            code = run_legacy_source_statistics()
        elif choice in {"", "0"}:
            return 0
        else:
            print("输入无效，请输入0—2。")
            input("按 Enter 继续……")
            continue
        if code != 0:
            print(f"\n操作未完成，返回代码：{code}")
        input("按 Enter 返回专项工具菜单……")


# [BEGINNER-GUIDE] 函数 show_menu()
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def show_menu() -> None:
    print()
    print("=" * 58)
    print("景德镇市功能区声环境日报自动化")
    print("=" * 58)
    print("[1] 第一步：下载数据并刷新是否达标台账（暂不出图）")
    print("[2] 第二步：填完声源后读取台账，生成正式Excel和三张图")
    print("[3] 补同步全年台账、周确认表和月日历（通常无需运行）")
    print("[4] 登录或刷新省噪声监测平台会话")
    print("[5] 检查省噪声监测平台登录会话")
    print("[6] 删除本机保存的平台登录信息")
    print("[A] 专项统计 / 旧版工具")
    print("[0] 退出")
    print()


# [BEGINNER-GUIDE] 函数 parse_args()
# 用途：登记并解析当前脚本支持的命令行选项。
# 关键输入：argv：启动参数列表；None 表示读取程序实际命令行。
# 内部流程：主要使用 ArgumentParser()、add_argument()、parse_args()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：parse_args() 的结果。
def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="景德镇市功能区声环境日报自动化")
    parser.add_argument(
        "--download-only",
        action="store_true",
        help="兼容旧参数：下载省噪声数据并刷新是否达标台账，暂不生成正式三图。",
    )
    parser.add_argument(
        "--report-date",
        type=date.fromisoformat,
        help="汇报日期，格式 YYYY-MM-DD；默认今天。",
    )
    parser.add_argument("--login-audit", action="store_true", help="登录省噪声监测平台。")
    parser.add_argument(
        "--check-audit-session",
        action="store_true",
        help="检查省噪声监测平台会话，不进入交互菜单。",
    )
    parser.add_argument(
        "--ensure-audit-session",
        action="store_true",
        help="按需检查并登录省噪声监测平台。",
    )
    parser.add_argument(
        "--update-calendar",
        action="store_true",
        help="使用已有噪声归档同步全年历史台账、固定确认周表和全年月日历。",
    )
    return parser.parse_args(argv)


# [BEGINNER-GUIDE] 函数 main()
# 用途：当前文件的启动入口，负责组织参数、主流程和退出状态。
# 关键输入：argv：启动参数列表；None 表示读取程序实际命令行。
# 内部流程：主要使用 parse_args()、run_audit_login()、check_audit_session()、ensure_audit_session()、update_persistent_noise_records()、run_download_and_prepare()、system()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：run_audit_login() 的结果、check_audit_session() 的结果、ensure_audit_session() 的结果、update_persistent_noise_records() 的结果、run_download_and_prepare() 的结果。
def main(argv: list[str] | None = None) -> int:
    options = parse_args(argv)
    if options.login_audit:
        return run_audit_login(force=True)
    if options.check_audit_session:
        return check_audit_session()
    if options.ensure_audit_session:
        return ensure_audit_session()
    if options.update_calendar:
        return update_persistent_noise_records(options.report_date or date.today())
    if options.download_only:
        return run_download_and_prepare(options.report_date or date.today())

    while True:
        os.system("cls")
        show_menu()
        choice = input("请选择功能：").strip()
        if choice == "1":
            code = run_download_only()
        elif choice == "2":
            code = regenerate_latest()
        elif choice == "3":
            code = run_update_persistent_noise_records()
        elif choice == "4":
            code = run_audit_login(force=True)
        elif choice == "5":
            code = check_audit_session()
        elif choice == "6":
            code = forget_credentials()
        elif choice.lower() in {"a", "advanced"}:
            code = legacy_tools_menu()
        elif choice == "0":
            return 0
        else:
            print("输入无效，请输入0—6或A。")
            continue

        if code == 0:
            print("\n操作完成。")
        elif code == LOCKED_WORKBOOK_CODE:
            print("\n工作簿正在使用中，本次更新已安全暂缓。")
        else:
            print(f"\n操作未完成，返回代码：{code}")
        input("按 Enter 返回主菜单……")


if __name__ == "__main__":
    raise SystemExit(main())
