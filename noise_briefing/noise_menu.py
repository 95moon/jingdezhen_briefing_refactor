# 导读：噪声日报自动化中文菜单与流程编排入口，串联下载、离线复用、Excel 更新及日历表生成。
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
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException


PROJECT = Path(__file__).resolve().parent
if str(PROJECT.parent) not in sys.path:
    sys.path.insert(0, str(PROJECT.parent))

from jingdezhen_air.common.runtime_tools import find_node_executable
from noise_briefing.noise_download import DownloadError, validate_station_range_coverage
from noise_briefing.noise_generate import (
    GenerateError, build_annual_noise_ranking_payload, find_noise_assessment_files, read_xlsx_matrix,
)
from noise_briefing.report_rules import previous_noise_assessment_range

PYTHON = Path(sys.executable)
PRIVATE = PROJECT / "private"
AUDIT_CREDENTIAL_FILE = PRIVATE / "noise_credentials.json"
LEGACY_SOURCE_CREDENTIAL_FILE = PRIVATE / "source_noise_credentials.json"
AUDIT_STATE_FILE = PRIVATE / "noise_storage_state.json"
OUTPUT_ROOT = PROJECT.parent / "噪声每日图表归档"
LEGACY_SOURCE_STATS_ROOT = PROJECT.parent / "噪声声源专项统计归档"
CHART_RUNTIME = PROJECT.parent / "chart_runtime"
# 历史脚本名虽叫 build_july_august_cross_table.mjs，但实际是按 --report-date 生成全年噪声日历的正式入口（保留原名维持兼容）
NOISE_CALENDAR_BUILDER = (
    CHART_RUNTIME
    / "noise_calendar_builder"
    / "build_july_august_cross_table.mjs"
)
LOCKED_WORKBOOK_CODE = 4


class DataBlob(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_ubyte)),
    ]


# ── 本机凭据管理，清除操作放回同区 ──
def _blob(data: bytes) -> tuple[DataBlob, ctypes.Array]:
    """将字节包装成系统数据保护接口所需的对象。"""
    buffer = ctypes.create_string_buffer(data)
    blob = DataBlob(len(data), ctypes.cast(buffer, ctypes.POINTER(ctypes.c_ubyte)))
    return blob, buffer


def protect_text(text: str) -> str:
    """使用 Windows DPAPI，仅允许当前 Windows 用户解密。"""
    source, source_buffer = _blob(text.encode("utf-8"))
    encrypted_blob = DataBlob()
    if not ctypes.windll.crypt32.CryptProtectData(
        ctypes.byref(source),
        "Jingdezhen noise portal",
        None,
        None,
        None,
        0,
        ctypes.byref(encrypted_blob),
    ):
        raise ctypes.WinError()
    try:
        encrypted = ctypes.string_at(encrypted_blob.pbData, encrypted_blob.cbData)
        return base64.b64encode(encrypted).decode("ascii")
    finally:
        ctypes.windll.kernel32.LocalFree(encrypted_blob.pbData)
        del source_buffer


def unprotect_text(encoded: str) -> str:
    """解码并使用本机数据保护接口还原文本。"""
    encrypted = base64.b64decode(encoded)
    source, source_buffer = _blob(encrypted)
    decrypted_blob = DataBlob()
    if not ctypes.windll.crypt32.CryptUnprotectData(
        ctypes.byref(source), None, None, None, None, 0, ctypes.byref(decrypted_blob)
    ):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(decrypted_blob.pbData, decrypted_blob.cbData).decode("utf-8")
    finally:
        ctypes.windll.kernel32.LocalFree(decrypted_blob.pbData)
        del source_buffer


def load_credentials(path: Path, label: str) -> tuple[str, str] | None:
    """从指定文件读取并解密登录信息。"""
    if not path.is_file():
        return None
    try:
        saved = json.loads(path.read_text(encoding="utf-8"))
        return str(saved["username"]), unprotect_text(str(saved["password_dpapi"]))
    except Exception:
        print(f"本机保存的{label}账号密码无法读取，将重新输入。")
        return None


def save_credentials(path: Path, username: str, password: str) -> None:
    """加密后写入本机私有目录。"""
    PRIVATE.mkdir(parents=True, exist_ok=True)
    payload = {
        "username": username,
        "password_dpapi": protect_text(password),
        "protection": "Windows DPAPI（仅限当前 Windows 用户）",
    }
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def load_credentials_or_prompt(
    path: Path,
    label: str,
) -> tuple[str, str, bool]:
    """优先读取已有信息，缺失时询问输入和保存意愿。"""
    credentials = load_credentials(path, label)
    if credentials:
        print(f"已读取本机加密保存的{label}账号：{credentials[0]}")
        return credentials[0], credentials[1], True
    username = input(f"请输入{label}账号：").strip()
    print("提示：本次密码输入会直接显示在终端中，便于核对。")
    password = input(f"请输入{label}密码：")
    answer = input("是否加密保存在本机，供以后自动登录？[Y/n]：").strip().lower()
    return username, password, answer in {"", "y", "yes", "是"}


def forget_credentials() -> int:
    """清除保存的噪声登录信息。"""
    AUDIT_CREDENTIAL_FILE.unlink(missing_ok=True)
    LEGACY_SOURCE_CREDENTIAL_FILE.unlink(missing_ok=True)
    print("已删除本机保存的省噪声平台登录信息及遗留声源平台凭据。")
    return 0


# ── 执行脚本、运行目录与日期 ──
def run_stream(
    arguments: list[str],
    *,
    environment: dict[str, str] | None = None,
) -> tuple[int, list[str]]:
    """实时显示子程序中文输出，同时保留关键路径供菜单继续使用。"""
    child_environment = (environment or os.environ.copy()).copy()
    child_environment["PYTHONUNBUFFERED"] = "1"
    child_environment["PYTHONUTF8"] = "1"
    child_process = subprocess.Popen(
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
    assert child_process.stdout is not None
    for raw in child_process.stdout:
        line = raw.rstrip()
        lines.append(line)
        print(line)
    return child_process.wait(), lines


def node_executable() -> str:
    """定位更新台账所需的 Node。"""
    node = find_node_executable()
    if node:
        return node
    raise RuntimeError("没有找到 Node.js 运行环境，无法更新噪声全年台账、确认周表和月日历。")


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


def ask_report_date() -> date:
    """读取噪声统计汇报日。"""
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


# ── 省平台会话检查与登录 ──
def run_audit_login(*, force: bool) -> int:
    """启动审核登录，成功且获准时保存登录信息。"""
    username, password, should_save = load_credentials_or_prompt(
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


def check_audit_session() -> int:
    """验证现有审核会话并返回状态码。"""
    if not AUDIT_STATE_FILE.is_file():
        return 3
    code, _ = run_stream(
        [str(PYTHON), "-X", "utf8", str(PROJECT / "noise_login.py"), "--verify"]
    )
    return code


# [周图导航·噪声会话] 周图通过 --ensure-audit-session 进入这里。
# ├─ check_audit_session() 返回 0 → 直接复用。
# └─ 否则 → run_audit_login(force=True) 重新登录并返回结果。
def ensure_audit_session() -> int:
    """会话有效时直接返回，否则重新登录。"""
    if check_audit_session() == 0:
        return 0
    print("省噪声监测平台会话无效，现重新登录。")
    return run_audit_login(force=True)


# ── 下载与客观状态准备。标明仅下载命令也会刷新状态 ──
def download_audit_data(report_date: date, archive: Path) -> int:
    """确认会话可用后启动下载。"""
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


def run_download_and_prepare(report_date: date | None = None) -> int:
    """下载或复用省平台数据，只刷新客观状态，不提前生成正式三图。"""
    report_date = report_date or ask_report_date()
    archive = make_run_folder(report_date)
    print(f"本次数据和后续图表统一保存到：{archive}")
    code = download_audit_data(report_date, archive)
    # 下载失败后只考虑同日且通过材料检查的归档，不能直接把本次残缺目录交给制图。
    if code != 0:
        cached = find_latest_complete_archive(report_date, exclude=archive, verify_contents=True)
        if cached is None:
            print(f"已保留本次运行文件夹，便于排查或稍后重试：{archive}")
            return code
        cutoff = report_date - timedelta(days=1)
        recovered = archive.with_name(f"{archive.name}_复用")
        try:
            # 分离失败下载证据；整套材料复制、复验完成后才公布新目录。
            with TemporaryDirectory(dir=archive.parent, prefix=".noise-reuse-") as temporary:
                staged = Path(temporary) / "材料"
                staged.mkdir()
                for source in find_noise_assessment_files(cached, cutoff):
                    if source is not None:
                        shutil.copy2(source, staged / source.name)
                validate_reusable_noise_archive(staged, cutoff)
                staged.rename(recovered)
        except (OSError, BadZipFile, InvalidFileException, DownloadError, GenerateError, ValueError) as exc:
            print(f"历史材料复用失败，原归档及本次下载证据已保留：{exc}")
            return code
        print(f"省噪声平台本次查询失败，已从 {cached} 复用完整材料到 {recovered}。")
        archive = recovered

    return prepare_status_records(report_date, archive)


def run_download_and_prepare_status() -> int:
    """从菜单启动下载和状态登记。"""
    return run_download_and_prepare()


# ── 从已有归档刷新全年和固定周表 ──
def find_latest_generated_archive(report_date: date) -> Path | None:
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


def update_persistent_noise_records(
    report_date: date,
    input_dir: Path | None = None,
) -> int:
    """刷新全年主台账、固定7日确认周表及全年月日历，并保留人工声源。"""
    archive = input_dir or find_latest_generated_archive(report_date)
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
    # 更新器成功后才展示台账路径，占用错误由单独分支提示。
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


def run_update_persistent_noise_records() -> int:
    """读取日期后手动启动长期台账更新。"""
    report_date = ask_report_date()
    return update_persistent_noise_records(report_date)


# ── 选择可以重新生成三图的归档 ──
# ── 检查可供故障回退复用的报表内容，保留平台允许的单站断网缺测 ──
def validate_reusable_noise_archive(archive: Path, cutoff: date) -> None:
    """试读候选材料检查能否用于指定日期的统计。"""
    functional, raw, reviewed, previous = find_noise_assessment_files(archive, cutoff)
    build_annual_noise_ranking_payload(read_xlsx_matrix(functional))
    year_start = date(cutoff.year, 1, 1)
    raw_start = max(year_start, cutoff - timedelta(days=1))
    validate_station_range_coverage(raw, start=raw_start, end=cutoff, allow_single_missing_per_day=True)
    if reviewed is not None and raw_start > year_start:
        validate_station_range_coverage(
            reviewed, start=year_start, end=raw_start - timedelta(days=1), allow_single_missing_per_day=True,
        )
    if previous is not None:
        prior_period = previous_noise_assessment_range(cutoff)
        assert prior_period is not None
        validate_station_range_coverage(
            previous, start=prior_period[0], end=prior_period[1], allow_single_missing_per_day=True,
        )


# ── 选择最近的同日完整归档，故障回退时额外验明报表内容 ──
def find_latest_complete_archive(
    report_date: date, *, exclude: Path | None = None, verify_contents: bool = False,
) -> Path | None:
    """从新到旧返回首个通过校验的同日归档。"""
    folder = OUTPUT_ROOT / report_date.isoformat()
    if not folder.is_dir():
        return None
    cutoff = report_date - timedelta(days=1)
    for candidate in sorted(folder.iterdir(), reverse=True):
        if not candidate.is_dir() or candidate.name.startswith(".") or candidate == exclude:
            continue
        try:
            if verify_contents:
                validate_reusable_noise_archive(candidate, cutoff)
            else:
                find_noise_assessment_files(candidate, cutoff)
        except (OSError, BadZipFile, InvalidFileException, DownloadError, GenerateError, ValueError) as exc:
            if verify_contents:
                print(f"跳过不可复用的噪声归档 {candidate.name}：{exc}")
            continue
        return candidate
    return None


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
    # 制图进程已成功，台账被占用时需区分图片结果与台账刷新状态。
    if refresh_code == LOCKED_WORKBOOK_CODE:
        print(
            "\n三张噪声日报图已经生成成功。"
            "全年台账、固定周表或月日历因正在被WPS/Excel占用，本次暂缓刷新；"
            "保存并关闭相关工作簿后运行功能3即可补更新，无需重新下载或重做三张图。"
        )
        return 0
    return refresh_code


def regenerate_images_from_latest_archive() -> int:
    """找到可用归档后重新制图。"""
    report_date = ask_report_date()
    archive = find_latest_complete_archive(report_date)
    if archive is None:
        print("没有找到该汇报日期的完整下载数据，请先运行功能1。")
        return 3
    print(f"使用最近一次已准备数据：{archive}")
    print("将按日期和站点读取周确认表/全年台账中的人工声源，生成正式三图。")
    return generate_three_images(report_date, archive)


# ── 旧声源平台独立工具 ──
def run_legacy_source_login() -> int:
    """旧声源平台仅供专项统计，不参与正式日报图表。"""
    username, password, should_save = load_credentials_or_prompt(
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
    username, password, should_save = load_credentials_or_prompt(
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


# ── 菜单、参数和入口 ──
def show_menu() -> None:
    """展示噪声主菜单。"""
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


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """解析登录、台账与下载命令。"""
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


def main(argv: list[str] | None = None) -> int:
    """优先运行指定命令，未指定时进入交互菜单。"""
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
            code = run_download_and_prepare_status()
        elif choice == "2":
            code = regenerate_images_from_latest_archive()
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
