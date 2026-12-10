"""把噪声平台审核数据写入 XLSX 模板并导出三张日报图片。

模板版式、图表和截图由桌面版 Microsoft Excel 原生完成；Python 只负责
读取平台导出文件、执行可审计的统计逻辑，并生成供 Excel 使用的数据载荷。
"""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import shutil
import subprocess
import sys
import time
import uuid
from collections import Counter
from ctypes import wintypes
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from openpyxl import Workbook, load_workbook
from output_directory import open_output_directory
from PIL import Image, UnidentifiedImageError


PROJECT = Path(__file__).resolve().parent
DEFAULT_TEMPLATE = PROJECT.parent / "templates" / "噪声模板-hbk.xlsx"
OUTPUT_ROOT = PROJECT.parent / "噪声每日图表归档"
PERSISTENT_LEDGER_ROOT = PROJECT.parent / "噪声源人工确认"
EXCEL_SCRIPT = PROJECT / "update_noise_template.ps1"
SOURCE_LEDGER = PROJECT / "private" / "source_noise_ledger.json"
EXCEL_PROCESS_TIMEOUT_SECONDS = 300
EXCEL_SHUTDOWN_GRACE_SECONDS = 30
EXCEL_PROCESS_POLL_SECONDS = 0.5

SITE_ORDER = (
    "昌江区高新区",
    "珠山区新厂街道",
    "珠山区新村街道",
    "景兴大道",
    "昌江区新枫街道",
    "珠山区里村街道",
    "昌江区西郊街道",
)
WEEK_TABLE_ORDER = (
    "昌江区高新区",
    "珠山区新厂街道",
    "景兴大道",
    "珠山区新村街道",
    "珠山区里村街道",
    "昌江区新枫街道",
    "昌江区西郊街道",
)


# [BEGINNER-GUIDE] 类 GenerateError
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class GenerateError(RuntimeError):
    pass


# [BEGINNER-GUIDE] 类 ExcelUpdateResult
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
@dataclass(frozen=True)
class ExcelUpdateResult:
    returncode: int
    output: str
    timed_out: bool
    timeout_reason: str
    cleanup_messages: tuple[str, ...]


# [BEGINNER-GUIDE] 类 _ProcessEntry32W
# 用途：把同一类数据状态和相关操作组织在一起；先看构造函数保存什么，再看各方法如何使用。
class _ProcessEntry32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("cntUsage", wintypes.DWORD),
        ("th32ProcessID", wintypes.DWORD),
        ("th32DefaultHeapID", ctypes.c_size_t),
        ("th32ModuleID", wintypes.DWORD),
        ("cntThreads", wintypes.DWORD),
        ("th32ParentProcessID", wintypes.DWORD),
        ("pcPriClassBase", wintypes.LONG),
        ("dwFlags", wintypes.DWORD),
        ("szExeFile", wintypes.WCHAR * 260),
    ]


# [BEGINNER-GUIDE] 函数 _windows_process_ids_by_name()
# 内部流程：主要使用 WinDLL()、create_snapshot()、frozenset()、POINTER()、c_void_p()、_ProcessEntry32W()、sizeof()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：frozenset() 的结果。
def _windows_process_ids_by_name(image_name: str) -> frozenset[int]:
    if os.name != "nt":
        return frozenset()
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    create_snapshot = kernel32.CreateToolhelp32Snapshot
    create_snapshot.argtypes = (wintypes.DWORD, wintypes.DWORD)
    create_snapshot.restype = wintypes.HANDLE
    process_first = kernel32.Process32FirstW
    process_first.argtypes = (wintypes.HANDLE, ctypes.POINTER(_ProcessEntry32W))
    process_first.restype = wintypes.BOOL
    process_next = kernel32.Process32NextW
    process_next.argtypes = (wintypes.HANDLE, ctypes.POINTER(_ProcessEntry32W))
    process_next.restype = wintypes.BOOL
    close_handle = kernel32.CloseHandle
    close_handle.argtypes = (wintypes.HANDLE,)
    close_handle.restype = wintypes.BOOL

    th32cs_snappprocess = 0x00000002
    snapshot = create_snapshot(th32cs_snappprocess, 0)
    invalid_handle = ctypes.c_void_p(-1).value
    if not snapshot or snapshot == invalid_handle:
        return frozenset()
    matches: set[int] = set()
    try:
        entry = _ProcessEntry32W()
        entry.dwSize = ctypes.sizeof(_ProcessEntry32W)
        if not process_first(snapshot, ctypes.byref(entry)):
            return frozenset()
        while True:
            if entry.szExeFile.casefold() == image_name.casefold():
                matches.add(int(entry.th32ProcessID))
            if not process_next(snapshot, ctypes.byref(entry)):
                break
        return frozenset(matches)
    finally:
        close_handle(snapshot)


# [BEGINNER-GUIDE] 函数 _runtime_state()
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 loads()、read_text()、sleep()、get()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果、变量 state。
def _runtime_state(
    path: Path, token: str, powershell_pid: int
) -> dict[str, Any] | None:
    for _ in range(5):
        try:
            state = json.loads(path.read_text(encoding="utf-8-sig"))
        except (FileNotFoundError, OSError, UnicodeDecodeError, json.JSONDecodeError):
            time.sleep(0.1)
            continue
        if (
            str(state.get("token", "")) == token
            and int(state.get("powershell_pid", 0)) == powershell_pid
        ):
            return state
        return None
    return None


# [BEGINNER-GUIDE] 函数 _windows_process_image_name()
# 内部流程：主要使用 WinDLL()、open_process()、POINTER()、create_unicode_buffer()、DWORD()、close_handle()、query_image()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def _windows_process_image_name(pid: int) -> str:
    if os.name != "nt" or pid <= 0:
        return ""
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    open_process = kernel32.OpenProcess
    open_process.argtypes = (wintypes.DWORD, wintypes.BOOL, wintypes.DWORD)
    open_process.restype = wintypes.HANDLE
    query_image = kernel32.QueryFullProcessImageNameW
    query_image.argtypes = (
        wintypes.HANDLE,
        wintypes.DWORD,
        wintypes.LPWSTR,
        ctypes.POINTER(wintypes.DWORD),
    )
    query_image.restype = wintypes.BOOL
    close_handle = kernel32.CloseHandle
    close_handle.argtypes = (wintypes.HANDLE,)
    close_handle.restype = wintypes.BOOL

    process_query_limited_information = 0x1000
    handle = open_process(process_query_limited_information, False, pid)
    if not handle:
        return ""
    try:
        buffer = ctypes.create_unicode_buffer(32768)
        size = wintypes.DWORD(len(buffer))
        if not query_image(handle, 0, buffer, ctypes.byref(size)):
            return ""
        return Path(buffer.value).name
    finally:
        close_handle(handle)


# [BEGINNER-GUIDE] 函数 _terminate_exact_excel_process()
# 用途：只终止 PowerShell 状态文件明确登记的单个 EXCEL.EXE。
# 内部流程：主要使用 frozenset()、_windows_process_image_name()、WinDLL()、open_process()、casefold()、wait_for_single_object()、close_handle()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：多个值组成的元组。
def _terminate_exact_excel_process(
    pid: int, protected_excel_pids: frozenset[int] = frozenset()
) -> tuple[bool, str]:
    """只终止 PowerShell 状态文件明确登记的单个 EXCEL.EXE。"""
    if os.name != "nt" or pid <= 0:
        return False, "未取得本次 Excel 进程 PID，无需清理。"
    if pid in protected_excel_pids:
        return False, f"拒绝清理 PID {pid}：该 Excel 进程在本次任务启动前已经存在。"

    image_name = _windows_process_image_name(pid)
    if not image_name:
        return False, f"本次 Excel 进程 PID {pid} 已经退出。"
    if image_name.casefold() != "excel.exe":
        return False, f"拒绝清理 PID {pid}：实际进程是 {image_name}，不是 EXCEL.EXE。"

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    open_process = kernel32.OpenProcess
    open_process.argtypes = (wintypes.DWORD, wintypes.BOOL, wintypes.DWORD)
    open_process.restype = wintypes.HANDLE
    terminate_process = kernel32.TerminateProcess
    terminate_process.argtypes = (wintypes.HANDLE, wintypes.UINT)
    terminate_process.restype = wintypes.BOOL
    wait_for_single_object = kernel32.WaitForSingleObject
    wait_for_single_object.argtypes = (wintypes.HANDLE, wintypes.DWORD)
    wait_for_single_object.restype = wintypes.DWORD
    close_handle = kernel32.CloseHandle
    close_handle.argtypes = (wintypes.HANDLE,)
    close_handle.restype = wintypes.BOOL

    process_terminate = 0x0001
    synchronize = 0x00100000
    process_query_limited_information = 0x1000
    handle = open_process(
        process_terminate | synchronize | process_query_limited_information,
        False,
        pid,
    )
    if not handle:
        return False, f"无法打开本次 Excel 进程 PID {pid} 进行清理。"
    try:
        if not terminate_process(handle, 1):
            return False, f"终止本次 Excel 进程 PID {pid} 失败。"
        wait_for_single_object(handle, 5_000)
        return True, f"已安全清理本次任务创建的 Excel 进程 PID {pid}。"
    finally:
        close_handle(handle)


# [BEGINNER-GUIDE] 函数 _wait_for_process_exit()
# 内部流程：主要使用 monotonic()、sleep()、_windows_process_image_name()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def _wait_for_process_exit(pid: int, timeout_seconds: float) -> bool:
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        if not _windows_process_image_name(pid):
            return True
        time.sleep(0.1)
    return not _windows_process_image_name(pid)


# [BEGINNER-GUIDE] 函数 _stop_owned_excel_and_powershell()
# 关键输入：runtime_state_path：runtime_state_path 对应的文件或目录路径。
# 内部流程：主要使用 _runtime_state()、_terminate_exact_excel_process()、append()、wait()、get()、kill()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：tuple() 的结果。
def _stop_owned_excel_and_powershell(
    process: subprocess.Popen[str],
    runtime_state_path: Path,
    runtime_token: str,
    protected_excel_pids: frozenset[int],
) -> tuple[str, ...]:
    messages: list[str] = []
    state = _runtime_state(runtime_state_path, runtime_token, process.pid)
    excel_pid = int(state.get("excel_pid", 0)) if state else 0
    if state:
        messages.append(f"超时时 PowerShell 阶段：{state.get('phase', '未知')}。")
    else:
        messages.append("未读取到与本次 PowerShell PID/令牌匹配的 Excel 运行状态。")

    _, excel_message = _terminate_exact_excel_process(excel_pid, protected_excel_pids)
    messages.append(excel_message)
    try:
        process.wait(timeout=5)
    except subprocess.TimeoutExpired:
        process.kill()
        try:
            process.wait(timeout=5)
        except subprocess.TimeoutExpired:
            messages.append(f"本次 PowerShell 进程 PID {process.pid} 未能在清理后退出。")
        else:
            messages.append(f"已终止本次 PowerShell 进程 PID {process.pid}。")
    else:
        messages.append(f"本次 PowerShell 进程 PID {process.pid} 已在 Excel 清理后退出。")
    return tuple(messages)


# [BEGINNER-GUIDE] 函数 _png_is_complete()
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 open()、verify()、is_file()、stat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def _png_is_complete(path: Path) -> bool:
    try:
        if not path.is_file() or path.stat().st_size <= 0:
            return False
        with Image.open(path) as image:
            if image.format != "PNG" or image.width <= 0 or image.height <= 0:
                return False
            image.verify()
    except (OSError, SyntaxError, UnidentifiedImageError):
        # Excel 重导出同名图片时会短暂留下尚未写完的 PNG，继续等待即可。
        return False
    return True


# [BEGINNER-GUIDE] 函数 _artifacts_ready_for_shutdown()
# 关键输入：workbook_path：workbook_path 对应的文件或目录路径。
# 内部流程：主要使用 is_file()、all()、stat()、_png_is_complete()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def _artifacts_ready_for_shutdown(workbook_path: Path, image_paths: tuple[Path, ...]) -> bool:
    return (
        workbook_path.is_file()
        and workbook_path.stat().st_size > 0
        and all(_png_is_complete(path) for path in image_paths)
    )


# [BEGINNER-GUIDE] 函数 validate_final_artifacts()
# 用途：检查输入材料是否满足项目规定。
# 关键输入：workbook_path：workbook_path 对应的文件或目录路径。
# 内部流程：主要使用 append()、is_file()、load_workbook()、_png_is_complete()、stat()、close()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 errors。
def validate_final_artifacts(
    workbook_path: Path, image_paths: tuple[Path, ...]
) -> list[str]:
    errors: list[str] = []
    if not workbook_path.is_file() or workbook_path.stat().st_size <= 0:
        errors.append(f"最终 Excel 不存在或为空：{workbook_path}")
    else:
        try:
            workbook = load_workbook(workbook_path, read_only=True, data_only=False)
            try:
                if not workbook.sheetnames:
                    errors.append(f"最终 Excel 不含工作表：{workbook_path}")
            finally:
                workbook.close()
        except Exception as error:
            errors.append(f"最终 Excel 无法打开：{workbook_path}（{error}）")

    for path in image_paths:
        if not _png_is_complete(path):
            errors.append(f"PNG 不存在、为空或无法正常解析：{path}")
    return errors


# [BEGINNER-GUIDE] 函数 run_excel_updater()
# 关键输入：workbook_path：workbook_path 对应的文件或目录路径；runtime_state_path：runtime_state_path 对应的文件或目录路径。
# 内部流程：主要使用 unlink()、with_name()、_windows_process_ids_by_name()、ExcelUpdateResult()、open()、Popen()、monotonic()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：ExcelUpdateResult() 的结果。
def run_excel_updater(
    command: list[str],
    *,
    workbook_path: Path,
    image_paths: tuple[Path, ...],
    runtime_state_path: Path,
    runtime_token: str,
    timeout_seconds: float = EXCEL_PROCESS_TIMEOUT_SECONDS,
    shutdown_grace_seconds: float = EXCEL_SHUTDOWN_GRACE_SECONDS,
    poll_seconds: float = EXCEL_PROCESS_POLL_SECONDS,
) -> ExcelUpdateResult:
    runtime_state_path.unlink(missing_ok=True)
    runtime_stdout_path = runtime_state_path.with_name(
        runtime_state_path.name + ".stdout.log"
    )
    runtime_stdout_path.unlink(missing_ok=True)
    protected_excel_pids = _windows_process_ids_by_name("EXCEL.EXE")
    with runtime_stdout_path.open("w", encoding="utf-8") as runtime_stdout:
        process = subprocess.Popen(
            command,
            text=True,
            encoding="utf-8",
            stdout=runtime_stdout,
            stderr=subprocess.STDOUT,
        )
        started = time.monotonic()
        artifacts_ready_at: float | None = None
        timeout_reason = ""

        while process.poll() is None:
            now = time.monotonic()
            if _artifacts_ready_for_shutdown(workbook_path, image_paths):
                if artifacts_ready_at is None:
                    artifacts_ready_at = now
                elif now - artifacts_ready_at >= shutdown_grace_seconds:
                    timeout_reason = (
                        f"正式产物已完整生成，但 PowerShell 在 {shutdown_grace_seconds:.0f} 秒"
                        "收尾宽限内没有退出"
                    )
                    break
            else:
                artifacts_ready_at = None

            if now - started >= timeout_seconds:
                timeout_reason = f"PowerShell 总运行时间超过 {timeout_seconds:.0f} 秒"
                break
            time.sleep(poll_seconds)

        cleanup_messages: tuple[str, ...] = ()
        timed_out = bool(timeout_reason)
        if timed_out:
            cleanup_messages = _stop_owned_excel_and_powershell(
                process, runtime_state_path, runtime_token, protected_excel_pids
            )
        else:
            process.wait()
        runtime_stdout.flush()

    try:
        output = runtime_stdout_path.read_text(encoding="utf-8", errors="replace")
    except OSError as error:
        output = f"[Python收尾] 无法读取 PowerShell 阶段日志：{error}\n"
    finally:
        try:
            runtime_stdout_path.unlink(missing_ok=True)
        except OSError:
            # 若异常子进程仍短暂持有日志句柄，保留该诊断文件，不影响正式产物判定。
            pass

    if not timed_out:
        state = _runtime_state(runtime_state_path, runtime_token, process.pid)
        excel_pid = int(state.get("excel_pid", 0)) if state else 0
        if excel_pid and not _wait_for_process_exit(excel_pid, 3):
            _, message = _terminate_exact_excel_process(excel_pid, protected_excel_pids)
            cleanup_messages = (message,)

    return ExcelUpdateResult(
        returncode=int(process.returncode or 0),
        output=output or "",
        timed_out=timed_out,
        timeout_reason=timeout_reason,
        cleanup_messages=cleanup_messages,
    )


# [BEGINNER-GUIDE] 函数 parse_args()
# 用途：登记并解析当前脚本支持的命令行选项。
# 内部流程：主要使用 ArgumentParser()、add_argument()、parse_args()、today()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：parse_args() 的结果。
def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="生成景德镇噪声三张日报图")
    parser.add_argument("--report-date", type=date.fromisoformat, default=date.today())
    parser.add_argument("--input-dir", type=Path, required=True)
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)
    parser.add_argument("--output-dir", type=Path)
    parser.add_argument(
        "--status-only",
        action="store_true",
        help="只生成混合口径数据和载荷，供刷新达标状态台账；暂不生成Excel和三张图。",
    )
    parser.add_argument(
        "--ledger-dir",
        type=Path,
        help="人工确认台账目录；默认使用项目内对应年份的固定目录。",
    )
    return parser.parse_args()


# [BEGINNER-GUIDE] 函数 find_one()
# 内部流程：主要使用 glob()、GenerateError()、stat()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def find_one(folder: Path, pattern: str) -> Path:
    matches = sorted(folder.glob(pattern), key=lambda item: item.stat().st_mtime, reverse=True)
    if not matches:
        raise GenerateError(f"缺少数据文件：{pattern}")
    return matches[0]


# [BEGINNER-GUIDE] 函数 read_xlsx_rows()
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 load_workbook()、close()、append()、iter_rows()、strip()、any()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 rows、列表数据。
def read_xlsx_rows(path: Path) -> list[dict[str, Any]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook.worksheets[0]
        values = list(sheet.iter_rows(values_only=True))
    finally:
        workbook.close()
    if not values:
        return []

    header_rows = 2 if "功能区年报" in path.name else 1
    if header_rows == 1:
        headers = [str(value or "").strip() for value in values[0]]
    else:
        first = list(values[0])
        second = list(values[1])
        carry = ""
        headers = []
        for index, value in enumerate(first):
            if value not in (None, ""):
                carry = str(value).strip()
            child = str(second[index] or "").strip()
            headers.append(f"{carry}_{child}" if child else carry)

    rows: list[dict[str, Any]] = []
    for raw in values[header_rows:]:
        if not any(value not in (None, "") for value in raw):
            continue
        row = {headers[index]: raw[index] for index in range(min(len(headers), len(raw)))}
        rows.append(row)
    return rows


# [BEGINNER-GUIDE] 函数 read_xlsx_matrix()
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 load_workbook()、close()、iter_rows()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：list() 的结果。
def read_xlsx_matrix(path: Path) -> list[tuple[Any, ...]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        return list(workbook.worksheets[0].iter_rows(values_only=True))
    finally:
        workbook.close()


# [BEGINNER-GUIDE] 函数 write_rows_workbook()
# 用途：保存程序实际采用的混合口径明细，便于在 Excel 中人工复核。
# 关键输入：path：当前函数要读取、检查或写入的文件/目录位置。
# 内部流程：主要使用 Workbook()、GenerateError()、append()、save()、close()、get()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：没有显式返回值；结果体现为更新文件、修改对象状态或抛出异常。
def write_rows_workbook(rows: list[dict[str, Any]], path: Path) -> None:
    """保存程序实际采用的混合口径明细，便于在 Excel 中人工复核。"""
    if not rows:
        raise GenerateError("考核余量混合口径数据为空。")
    headers = list(rows[0])
    workbook = Workbook()
    try:
        sheet = workbook.active
        sheet.title = "本年混合口径"
        sheet.append(headers)
        for row in rows:
            sheet.append([row.get(header) for header in headers])
        workbook.save(path)
    finally:
        workbook.close()


# [BEGINNER-GUIDE] 函数 parse_day()
# 用途：把原始文件或文本转换成程序可计算的数据结构。
# 内部流程：主要使用 strip()、GenerateError()、date()、strptime()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：date() 的结果、变量 value。
def parse_day(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value or "").strip()
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, pattern).date()
        except ValueError:
            continue
    raise GenerateError(f"无法识别数据日期：{text}")


# [BEGINNER-GUIDE] 函数 normalize_status()
# 用途：把不同写法整理成统一格式。
# 内部流程：主要使用 strip()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def normalize_status(value: Any) -> str:
    text = str(value or "").strip()
    if text == "达标":
        return "达标"
    if text == "不达标":
        return "不达标"
    return "—"


# [BEGINNER-GUIDE] 函数 _confirmed_source()
# 内部流程：主要使用 strip()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 source、计算结果。
def _confirmed_source(value: Any) -> str:
    source = str(value or "").strip()
    if source in {"", "—", "——", "-", "--", "待人工确认"}:
        return ""
    return source


# [BEGINNER-GUIDE] 函数 _read_persistent_source_sheet()
# 关键输入：workbook_path：workbook_path 对应的文件或目录路径。
# 内部流程：主要使用 load_workbook()、is_file()、iter_rows()、close()、join()、next()、GenerateError()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：字典数据、变量 result。
def _read_persistent_source_sheet(
    workbook_path: Path,
    sheet_name: str,
    *,
    header_row: int,
    first_data_row: int,
) -> dict[str, str]:
    if not workbook_path.is_file():
        return {}
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            return {}
        sheet = workbook[sheet_name]
        headers = [cell.value for cell in sheet[header_row]]
        source_columns: dict[str, int] = {}
        for index, value in enumerate(headers, start=1):
            compact = "".join(str(value or "").split())
            site = next((name for name in WEEK_TABLE_ORDER if name in compact), "")
            if site:
                source_columns[site] = index + 1
        if len(source_columns) != len(WEEK_TABLE_ORDER):
            raise GenerateError(
                f"人工确认台账站点列不完整：{workbook_path.name}仅识别到"
                f"{len(source_columns)}个站点。"
            )

        result: dict[str, str] = {}
        for row in sheet.iter_rows(min_row=first_data_row, values_only=True):
            try:
                day = parse_day(row[0])
            except GenerateError:
                continue
            for site, source_column in source_columns.items():
                source = _confirmed_source(
                    row[source_column - 1] if source_column <= len(row) else None
                )
                if source:
                    result[f"{day.isoformat()}|{site}"] = source
        return result
    finally:
        workbook.close()


# [BEGINNER-GUIDE] 函数 load_persistent_source_map()
# 用途：读取全年主台账，再用当前周表的显式填写覆盖同日同站记录。
# 关键输入：report_date：report_date 对应的业务日期；ledger_dir：ledger_dir 对应的目录位置。
# 内部流程：主要使用 resolve()、_read_persistent_source_sheet()、update()、timedelta()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 annual。
def load_persistent_source_map(
    report_date: date,
    ledger_dir: Path | None = None,
) -> dict[str, str]:
    """读取全年主台账，再用当前周表的显式填写覆盖同日同站记录。"""
    year = (report_date - timedelta(days=1)).year
    folder = (ledger_dir or (PERSISTENT_LEDGER_ROOT / str(year))).resolve()
    annual = _read_persistent_source_sheet(
        folder / f"景德镇市噪声全年历史台账_{year}.xlsx",
        "全年历史台账",
        header_row=1,
        first_data_row=3,
    )
    weekly = _read_persistent_source_sheet(
        folder / "景德镇市噪声源人工确认周表.xlsx",
        "每日确认周表",
        header_row=2,
        first_data_row=4,
    )
    annual.update(weekly)
    return annual


# [BEGINNER-GUIDE] 函数 merge_current_station_rows()
# 用途：合并本年站点日报：最近两日原始，更早日期审核。
# 内部流程：主要使用 date()、items()、parse_day()、strip()、timedelta()、get()、add()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def merge_current_station_rows(
    reviewed_rows: list[dict[str, Any]],
    raw_recent_rows: list[dict[str, Any]],
    cutoff: date,
) -> list[dict[str, Any]]:
    """合并本年站点日报：最近两日原始，更早日期审核。"""
    current_start = date(cutoff.year, 1, 1)
    raw_start = max(current_start, cutoff - timedelta(days=1))
    merged: dict[tuple[date, str], dict[str, Any]] = {}
    for row in reviewed_rows:
        day = parse_day(row.get("数据时间"))
        site = str(row.get("站点") or "").strip()
        if current_start <= day < raw_start and site in SITE_ORDER:
            merged[(day, site)] = row

    raw_sites_by_day: dict[date, set[str]] = {
        raw_start + timedelta(days=offset): set()
        for offset in range((cutoff - raw_start).days + 1)
    }
    for row in raw_recent_rows:
        day = parse_day(row.get("数据时间"))
        site = str(row.get("站点") or "").strip()
        if raw_start <= day <= cutoff and site in SITE_ORDER:
            merged[(day, site)] = row
            raw_sites_by_day[day].add(site)

    for day, raw_sites in raw_sites_by_day.items():
        missing = [site for site in SITE_ORDER if site not in raw_sites]
        if len(missing) >= 2:
            raise GenerateError(
                f"{day.isoformat()}原始日报缺少站点：" + "、".join(missing)
            )
        if missing:
            print(
                f"提示：{day.isoformat()}原始日报缺少{missing[0]}，"
                "按断网缺测保留空白，不使用其他日期补值。",
                flush=True,
            )
    return [
        merged[key]
        for key in sorted(merged, key=lambda item: (item[0], SITE_ORDER.index(item[1])))
    ]


# [BEGINNER-GUIDE] 函数 merge_assessment_station_rows()
# 用途：图1与图3共用最近两日原始、更早审核的统一结果。
# 内部流程：主要使用 merge_current_station_rows()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：merge_current_station_rows() 的结果。
def merge_assessment_station_rows(
    reviewed_rows: list[dict[str, Any]],
    raw_recent_rows: list[dict[str, Any]],
    cutoff: date,
) -> list[dict[str, Any]]:
    """图1与图3共用最近两日原始、更早审核的统一结果。"""
    return merge_current_station_rows(reviewed_rows, raw_recent_rows, cutoff)


# [BEGINNER-GUIDE] 函数 load_source_map()
# 用途：合并历史台账与当夜结果；本次未取得的当日归因不使用台账顶替。
# 内部流程：主要使用 is_file()、loads()、read_text()、strip()、isoformat()、items()、startswith()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：变量 result。
def load_source_map(folder: Path, current_day: date | None = None) -> dict[str, str]:
    """合并历史台账与当夜结果；本次未取得的当日归因不使用台账顶替。"""
    result: dict[str, str] = {}
    for path in (SOURCE_LEDGER,):
        if not path.is_file():
            continue
        raw = json.loads(path.read_text(encoding="utf-8"))
        for item in raw:
            day = str(item.get("date", "")).strip()
            site = str(item.get("site", "")).strip()
            source = str(item.get("source", "")).strip()
            if day and site and source:
                result[f"{day}|{site}"] = source

    # 当天归因必须来自本次归档。即使本机台账存在同日旧记录，本次下载失败时
    # 也不能用它冒充本次结果。
    if current_day is not None:
        prefix = f"{current_day.isoformat()}|"
        result = {key: value for key, value in result.items() if not key.startswith(prefix)}

    current_result = folder / "声源识别结果.json"
    if current_result.is_file():
        raw = json.loads(current_result.read_text(encoding="utf-8"))
        for item in raw:
            day = str(item.get("date", "")).strip()
            site = str(item.get("site", "")).strip()
            source = str(item.get("source", "")).strip()
            if day and site and source:
                result[f"{day}|{site}"] = source
    return result


# [BEGINNER-GUIDE] 函数 week_payload()
# 关键输入：report_date：report_date 对应的业务日期。
# 内部流程：主要使用 timedelta()、parse_day()、strip()、append()、isoformat()、get()、normalize_status()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：字典数据。
def week_payload(
    station_rows: list[dict[str, Any]],
    report_date: date,
    source_map: dict[str, str],
) -> dict[str, Any]:
    cutoff = report_date - timedelta(days=1)
    week_start = cutoff - timedelta(days=cutoff.weekday())
    by_key: dict[tuple[date, str], str] = {}
    for row in station_rows:
        day = parse_day(row.get("数据时间"))
        site = str(row.get("站点") or "").strip()
        if week_start <= day <= cutoff and site in WEEK_TABLE_ORDER:
            by_key[(day, site)] = normalize_status(row.get("夜间等效声级是否达标"))

    days: list[dict[str, Any]] = []
    weekdays = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
    for offset in range(7):
        day = week_start + timedelta(days=offset)
        cells = []
        for site in WEEK_TABLE_ORDER:
            status = by_key.get((day, site), "") if day <= cutoff else ""
            if status == "达标":
                source = "——"
            elif status == "不达标":
                source = source_map.get(f"{day.isoformat()}|{site}", "")
            else:
                source = ""
            cells.append({"site": site, "status": status, "source": source})
        days.append({"date": day.isoformat(), "weekday": weekdays[offset], "cells": cells})

    rates = []
    for site in WEEK_TABLE_ORDER:
        statuses = [
            by_key[(day, site)]
            for day in (week_start + timedelta(days=index) for index in range(7))
            if (day, site) in by_key
        ]
        valid = [value for value in statuses if value in {"达标", "不达标"}]
        rates.append(valid.count("达标") / len(valid) if valid else None)
    return {
        "week_start": week_start.isoformat(),
        "cutoff": cutoff.isoformat(),
        "days": days,
        "rates": rates,
    }


# [BEGINNER-GUIDE] 函数 annual_payload()
# 内部流程：主要使用 sort()、strip()、append()、startswith()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：字典数据。
def annual_payload(matrix: list[tuple[Any, ...]]) -> dict[str, Any]:
    normalized: list[dict[str, Any]] = []
    for values in matrix[2:]:
        region = str(values[0] or "").strip()
        if not region or region.startswith("注"):
            continue
        if len(values) < 22:
            continue
        normalized.append(
            {
                "region": region,
                "values": ["" if value is None else value for value in values[:22]],
                "night_rate": float(values[20]),
            }
        )
    normalized.sort(
        key=lambda item: (
            -item["night_rate"],
            0 if item["region"] == "景德镇市" else 1,
            item["region"],
        )
    )
    return {"rows": normalized}


# [BEGINNER-GUIDE] 函数 assessment_payload()
# 内部流程：主要使用 Counter()、strip()、append()、replace()、isoformat()、date()、normalize_status()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：字典数据。
def assessment_payload(
    current_rows: list[dict[str, Any]],
    previous_rows: list[dict[str, Any]],
    cutoff: date,
) -> dict[str, Any]:
    current: dict[str, Counter[str]] = {site: Counter() for site in SITE_ORDER}
    previous_fail: Counter[str] = Counter()
    for row in current_rows:
        site = str(row.get("站点") or "").strip()
        if site in current:
            current[site][normalize_status(row.get("夜间等效声级是否达标"))] += 1
    for row in previous_rows:
        site = str(row.get("站点") or "").strip()
        if site in current and normalize_status(row.get("夜间等效声级是否达标")) == "不达标":
            previous_fail[site] += 1

    rows = []
    for site in SITE_ORDER:
        counts = current[site]
        invalid = counts["—"]
        failed = counts["不达标"]
        passed = counts["达标"]
        valid = passed + failed
        remaining = 50 - failed
        historical = previous_fail[site]
        rows.append(
            {
                "site": site,
                "invalid": invalid,
                "failed": failed,
                "passed": passed,
                "rate": passed / valid if valid else None,
                "target": "86.3%(超标50天)",
                "remaining": remaining,
                "historical_fail": historical,
                "completion": "完成" if historical <= remaining else "不完成",
            }
        )

    total_invalid = sum(item["invalid"] for item in rows)
    total_failed = sum(item["failed"] for item in rows)
    total_passed = sum(item["passed"] for item in rows)
    total_valid = total_passed + total_failed
    total_remaining = 350 - total_failed
    total_historical = sum(item["historical_fail"] for item in rows)
    city = {
        "site": "景德镇市",
        "invalid": total_invalid,
        "failed": total_failed,
        "passed": total_passed,
        "rate": total_passed / total_valid if total_valid else None,
        "target": "86.3%(超标50天)",
        "remaining": total_remaining,
        "historical_fail": total_historical,
        "completion": "完成" if total_historical <= total_remaining else "不完成",
    }
    try:
        previous_cutoff = cutoff.replace(year=cutoff.year - 1)
    except ValueError:
        previous_cutoff = date(cutoff.year - 1, 2, 28)
    return {
        "cutoff": cutoff.isoformat(),
        "previous_cutoff": previous_cutoff.isoformat(),
        "rows": rows,
        "city": city,
    }


# [BEGINNER-GUIDE] 函数 main()
# 用途：当前文件的启动入口，负责组织参数、主流程和退出状态。
# 内部流程：主要使用 parse_args()、resolve()、find_one()、load_persistent_source_map()、mkdir()、read_xlsx_rows()、merge_current_station_rows()；真实执行顺序由下面的条件分支和提前返回决定。
# 返回结果：可能返回：计算结果。
def main() -> int:
    options = parse_args()
    input_dir = options.input_dir.resolve()
    template = options.template.resolve()
    if not template.is_file():
        raise GenerateError(f"找不到原始模板：{template}")

    raw_candidates = sorted(
        input_dir.glob("站点日报_原始_最近两日_*.xlsx"),
        key=lambda item: item.stat().st_mtime,
        reverse=True,
    )
    if not raw_candidates:
        # 兼容旧归档；合并时只截取截止日前最近两个数据日。
        raw_candidates = sorted(
            input_dir.glob("站点日报_原始_本月截至昨日_*.xlsx"),
            key=lambda item: item.stat().st_mtime,
            reverse=True,
        )
    if not raw_candidates:
        raise GenerateError("缺少数据文件：站点日报_原始_最近两日_*.xlsx")
    raw_recent = raw_candidates[0]
    functional = find_one(input_dir, "功能区年报_审核_*.xlsx")
    current_candidates = sorted(
        input_dir.glob("站点日报_审核_本年截至末两日前_*.xlsx")
    )
    if not current_candidates:
        current_candidates = sorted(
            input_dir.glob("站点日报_审核_本年截至昨日以前_*.xlsx")
        )
    if not current_candidates:
        current_candidates = sorted(input_dir.glob("站点日报_审核_本年截至上月末_*.xlsx"))
    if not current_candidates:
        # 兼容旧归档；合并函数会主动排除当月审核行。
        current_candidates = sorted(input_dir.glob("站点日报_审核_本年累计_*.xlsx"))
    current = current_candidates[-1] if current_candidates else None
    previous = find_one(input_dir, "站点日报_审核_上年后续_*.xlsx")
    source_workbooks = sorted(input_dir.glob("声源识别_夜间_*.xls*"))
    source_json = input_dir / "声源识别结果.json"
    source_statistics = input_dir / "声源类型统计.txt"
    confirmed_source_map = load_persistent_source_map(
        options.report_date,
        options.ledger_dir,
    )

    cutoff = options.report_date - timedelta(days=1)
    output_dir = (
        options.output_dir.resolve()
        if options.output_dir
        else (
            OUTPUT_ROOT
            / options.report_date.isoformat()
            / datetime.now().strftime("%Y%m%d_%H%M%S")
        ).resolve()
    )
    output_dir.mkdir(parents=True, exist_ok=options.output_dir is not None)
    workbook_path = output_dir / f"噪声每日图表_{options.report_date.isoformat()}.xlsx"

    reviewed_rows = read_xlsx_rows(current) if current is not None else []
    raw_recent_rows = read_xlsx_rows(raw_recent)
    unified_rows = merge_current_station_rows(
        reviewed_rows, raw_recent_rows, cutoff
    )
    current_rows = unified_rows
    assessment_rows = unified_rows
    mixed_assessment = (
        output_dir
        / (
            "站点日报_混合口径_本年截至昨日_"
            f"{date(cutoff.year, 1, 1).isoformat()}至{cutoff.isoformat()}.xlsx"
        )
    )
    write_rows_workbook(assessment_rows, mixed_assessment)

    confirmation_by_site = {
        str(row.get("站点") or "").strip(): row
        for row in assessment_rows
        if parse_day(row.get("数据时间")) == cutoff
    }
    source_confirmation = []
    for site in SITE_ORDER:
        row = confirmation_by_site.get(site, {})
        source_confirmation.append(
            {
                "date": cutoff.isoformat(),
                "site": site,
                "station_type": row.get("站点类型", ""),
                "ln": row.get("Ln(dB)", row.get("Ln", "")),
                "night_status": normalize_status(
                    row.get("夜间等效声级是否达标")
                ),
            }
        )

    station_missing_records = []
    raw_start = max(date(cutoff.year, 1, 1), cutoff - timedelta(days=1))
    raw_keys = {
        (parse_day(row.get("数据时间")), str(row.get("站点") or "").strip())
        for row in raw_recent_rows
        if str(row.get("站点") or "").strip() in SITE_ORDER
    }
    for offset in range((cutoff - raw_start).days + 1):
        day = raw_start + timedelta(days=offset)
        for site in SITE_ORDER:
            if (day, site) not in raw_keys:
                station_missing_records.append(
                    {"date": day.isoformat(), "site": site, "handling": "空白"}
                )

    payload = {
        "report_date": options.report_date.isoformat(),
        "cutoff": cutoff.isoformat(),
        "template": str(template),
        "output_workbook": str(workbook_path),
        "output_dir": str(output_dir),
        "source_files": {
            "station_recent_two_days_raw": str(raw_recent),
            "station_before_recent_two_days_reviewed": str(current) if current else "",
            "functional_year": str(functional),
            "assessment_current": str(mixed_assessment),
            "assessment_previous": str(previous),
            "source_recognition": (
                str(source_workbooks[-1]) if source_workbooks else ""
            ),
            "source_statistics": (
                str(source_statistics) if source_statistics.is_file() else ""
            ),
        },
        "week": week_payload(
            current_rows,
            options.report_date,
            confirmed_source_map,
        ),
        "annual": annual_payload(read_xlsx_matrix(functional)),
        "assessment": assessment_payload(
            assessment_rows,
            read_xlsx_rows(previous),
            cutoff,
        ),
        "source_confirmation": source_confirmation,
        "station_missing_records": station_missing_records,
        "assessment_rule": "截止日前最近两日采用原始数据，更早日期采用审核数据",
        "source_attribution_rule": (
            "站点达标状态由平台数据生成；主要噪声源不自动判断，"
            "由用户在固定周表或全年台账中人工确认，正式出图时按日期和站点读取"
        ),
        "source_authority": "persistent_ledger",
        "confirmed_source_count": len(confirmed_source_map),
    }
    payload_path = output_dir / "噪声每日图表数据.json"
    payload_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    if options.status_only:
        print("达标状态数据准备完成，暂未生成Excel和三张图。")
        print(f"本次载荷已读取人工声源记录：{len(confirmed_source_map)}条。")
        print(f"OUTPUT_DIR={output_dir}")
        print("STATUS_ONLY=1")
        return 0

    command = [
        "powershell.exe",
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(EXCEL_SCRIPT),
        "-PayloadPath",
        str(payload_path),
    ]
    log_path = output_dir / "生成日志.txt"
    expected_images = (
        output_dir / "图1_一周站点夜间达标及声源.png",
        output_dir / "图2_全省功能区夜间累计达标率.png",
        output_dir / "图3_噪声考核余量.png",
    )
    runtime_state_path = output_dir / ".noise_excel_runtime.json"
    runtime_token = uuid.uuid4().hex
    command.extend(
        [
            "-RuntimeStatePath",
            str(runtime_state_path),
            "-RuntimeToken",
            runtime_token,
        ]
    )
    result = run_excel_updater(
        command,
        workbook_path=workbook_path,
        image_paths=expected_images,
        runtime_state_path=runtime_state_path,
        runtime_token=runtime_token,
    )
    log_sections = [result.output.rstrip()]
    if result.timed_out:
        log_sections.append(f"[Python收尾] {result.timeout_reason}。")
    log_sections.extend(f"[Python收尾] {message}" for message in result.cleanup_messages)
    excel_output = "\n".join(section for section in log_sections if section).rstrip()
    if excel_output:
        excel_output += "\n"
    log_path.write_text(excel_output, encoding="utf-8")
    if excel_output.strip():
        print(excel_output, end="" if excel_output.endswith("\n") else "\n")
    if result.returncode and not result.timed_out:
        raise GenerateError(
            f"Excel 模板更新失败，返回代码 {result.returncode}。"
            f"详细日志：{log_path}"
        )

    artifact_errors = validate_final_artifacts(workbook_path, expected_images)
    if artifact_errors:
        timeout_prefix = (
            f"PowerShell 收尾超时（{result.timeout_reason}），且"
            if result.timed_out
            else "Excel 返回后"
        )
        raise GenerateError(
            timeout_prefix
            + "正式产物复核未通过："
            + "；".join(artifact_errors)
            + f"。详细日志：{log_path}"
        )
    if result.timed_out:
        print("图表已生成，Excel 后台进程收尾超时，已完成安全清理。")
    runtime_state_path.unlink(missing_ok=True)

    # 将本次使用的原始下载文件与统计结果放在同一归档目录，便于以后复核。
    archive_sources = [raw_recent, functional, previous]
    if current is not None:
        archive_sources.append(current)
    if source_workbooks:
        archive_sources.append(source_workbooks[-1])
    if source_json.is_file():
        archive_sources.append(source_json)
    if source_statistics.is_file():
        archive_sources.append(source_statistics)
    if SOURCE_LEDGER.is_file():
        archive_sources.append(SOURCE_LEDGER)
    for source in archive_sources:
        destination = output_dir / source.name
        if source.resolve() != destination.resolve():
            shutil.copy2(source, destination)

    print("三张噪声日报图生成完成：")
    print(output_dir)
    print(f"OUTPUT_DIR={output_dir}")
    open_output_directory(output_dir)
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except GenerateError as error:
        print(f"生成失败：{error}", file=sys.stderr)
        raise SystemExit(3)
