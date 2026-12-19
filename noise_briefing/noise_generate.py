# 导读：噪声日报生成模块，统计达标率与声源信息，生成载荷并驱动本地 Excel 导出三张噪声日报图片。
"""把噪声平台审核数据写入 XLSX 模板并导出三张日报图片。

从 main() 看本次读了哪些报表。按站点统计达标情况后，再把结果交给 Excel 生成图片。查数值问题先看统计，查图片问题再看导出。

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
from noise_briefing.noise_download import DownloadError, read_export_matrix
from noise_briefing.report_rules import (
    find_station_daily_header, parse_noise_level, previous_noise_assessment_range, previous_noise_cutoff,
)
from jingdezhen_air.common.output_directory import open_output_directory
from PIL import Image, UnidentifiedImageError


PROJECT = Path(__file__).resolve().parent
DEFAULT_TEMPLATE = PROJECT.parent / "templates" / "图表模板" / "噪声模板-hbk.xlsx"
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


class GenerateError(RuntimeError):
    """噪声报表无法按要求生成时，向调用方说明失败原因。"""

    pass


@dataclass(frozen=True)
class ExcelUpdateResult:
    """记录更新 Excel 时的退出码和程序输出。timed_out 为 True 表示等待超时。"""

    returncode: int
    output: str
    timed_out: bool
    timeout_reason: str
    cleanup_messages: tuple[str, ...]


class _ProcessEntry32W(ctypes.Structure):
    """按 Windows 要求的字段顺序接收进程信息，供程序辨认运行中的进程。"""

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


# ── 参数、指定材料定位和工作簿读写 ──
def parse_args() -> argparse.Namespace:
    """读取输入归档、模板和运行模式。"""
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


def find_one(folder: Path, pattern: str) -> Path:
    """按规则定位所需文件，无法确定时报错。"""
    matches = sorted((item for item in folder.glob(pattern) if item.is_file()), key=lambda item: item.stat().st_mtime, reverse=True)
    if not matches:
        raise GenerateError(f"缺少数据文件：{pattern}")
    return matches[0]


def read_xlsx_rows(path: Path) -> list[dict[str, Any]]:
    """从矩阵中识别日报表头和记录行。"""
    values = read_xlsx_matrix(path)
    if not values:
        raise GenerateError(f"站点日报没有内容：{path.name}")

    if "功能区年报" not in path.name:
        header = find_station_daily_header(values)
        if header is None:
            raise GenerateError(f"站点日报表头不完整：{path.name}")
        header_index, headers = header
        header_rows = header_index + 1
    else:
        header_rows = 2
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


def read_xlsx_matrix(path: Path) -> list[tuple[Any, ...]]:
    """读表并将读取错误转成制图异常。"""
    try:
        return read_export_matrix(path)
    except DownloadError as exc:
        raise GenerateError(str(exc)) from exc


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


def parse_day(value: Any) -> date:
    """把日期单元格或文本转换为统计日期。"""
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


def normalize_status(value: Any) -> str:
    """统一达标状态的文本表示。"""
    text = str(value or "").strip()
    if text == "达标":
        return "达标"
    if text == "不达标":
        return "不达标"
    return "—"


# ── 本年与考核数据合并，说明最近两日原始口径 ──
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


def merge_assessment_station_rows(
    reviewed_rows: list[dict[str, Any]],
    raw_recent_rows: list[dict[str, Any]],
    cutoff: date,
) -> list[dict[str, Any]]:
    """图1与图3共用最近两日原始、更早审核的统一结果。"""
    return merge_current_station_rows(reviewed_rows, raw_recent_rows, cutoff)


# ── 人工声源、全年台账与本期确认优先级 ──
def _confirmed_source(value: Any) -> str:
    """识别已确认的声源字段。"""
    source = str(value or "").strip()
    if source in {"", "—", "——", "-", "--", "待人工确认"}:
        return ""
    return source


def _read_persistent_source_sheet(
    workbook_path: Path,
    sheet_name: str,
    *,
    header_row: int,
    first_data_row: int,
) -> dict[str, str]:
    """按站点和日期读取长期声源登记表。"""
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


# ── 周状态、功能区年排名和考核余量 ──
def build_weekly_noise_status_payload(
    station_rows: list[dict[str, Any]],
    report_date: date,
    source_map: dict[str, str],
) -> dict[str, Any]:
    """按目标周组装站点逐日状态。"""
    cutoff = report_date - timedelta(days=1)
    week_start = cutoff - timedelta(days=cutoff.weekday())
    noise_status_by_date_site: dict[tuple[date, str], str] = {}
    for row in station_rows:
        day = parse_day(row.get("数据时间"))
        site = str(row.get("站点") or "").strip()
        if week_start <= day <= cutoff and site in WEEK_TABLE_ORDER:
            noise_status_by_date_site[(day, site)] = normalize_status(row.get("夜间等效声级是否达标"))

    days: list[dict[str, Any]] = []
    weekdays = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
    for offset in range(7):
        day = week_start + timedelta(days=offset)
        cells = []
        for site in WEEK_TABLE_ORDER:
            status = noise_status_by_date_site.get((day, site), "") if day <= cutoff else ""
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
            noise_status_by_date_site[(day, site)]
            for day in (week_start + timedelta(days=index) for index in range(7))
            if (day, site) in noise_status_by_date_site
        ]
        valid_site_statuses = [value for value in statuses if value in {"达标", "不达标"}]
        rates.append(valid_site_statuses.count("达标") / len(valid_site_statuses) if valid_site_statuses else None)
    return {
        "week_start": week_start.isoformat(),
        "cutoff": cutoff.isoformat(),
        "days": days,
        "rates": rates,
    }


def build_annual_noise_ranking_payload(matrix: list[tuple[Any, ...]]) -> dict[str, Any]:
    """解析功能区年报并按年度指标排列城市。"""
    normalized: list[dict[str, Any]] = []
    for values in matrix[2:]:
        region = str(values[0] or "").strip()
        if not region or region.startswith("注"):
            continue
        if len(values) < 22:
            continue
        night_rate = parse_noise_level(values[20])
        if night_rate is None or not 0 <= night_rate <= 100:
            raise GenerateError(f"功能区年报中“{region}”的夜间达标率无效：{values[20]!r}。")
        normalized.append(
            {
                "region": region,
                "values": ["" if value is None else value for value in values[:22]],
                "night_rate": night_rate,
            }
        )
    if not normalized:
        raise GenerateError("功能区年报没有可用于排序的地区记录。")
    normalized.sort(
        key=lambda item: (
            -item["night_rate"],
            0 if item["region"] == "景德镇市" else 1,
            item["region"],
        )
    )
    return {"rows": normalized}


def build_noise_assessment_payload(
    current_rows: list[dict[str, Any]],
    previous_rows: list[dict[str, Any]],
    cutoff: date,
) -> dict[str, Any]:
    """汇总本期与上年同期考核指标。"""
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
    # 对照固定站点顺序计算本期和上年同期指标，避免两个时段的行顺序影响配对。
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
    previous_cutoff = previous_noise_cutoff(cutoff)
    return {
        "cutoff": cutoff.isoformat(),
        "previous_cutoff": previous_cutoff.isoformat(),
        "rows": rows,
        "city": city,
    }


# ── Excel 进程归属、退出及成品完整性。安全相关调用整体保留 ──
def _windows_process_ids_by_name(image_name: str) -> frozenset[int]:
    """查询 Windows 上指定名称的进程编号。"""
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
        process_entry = _ProcessEntry32W()
        process_entry.dwSize = ctypes.sizeof(_ProcessEntry32W)
        if not process_first(snapshot, ctypes.byref(process_entry)):
            return frozenset()
        while True:
            if process_entry.szExeFile.casefold() == image_name.casefold():
                matches.add(int(process_entry.th32ProcessID))
            if not process_next(snapshot, ctypes.byref(process_entry)):
                break
        return frozenset(matches)
    finally:
        close_handle(snapshot)


def _runtime_state(
    path: Path, token: str, powershell_pid: int
) -> dict[str, Any] | None:
    """读取更新器写出的运行状态，兼容写入尚未完成的情况。"""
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


def _windows_process_image_name(pid: int) -> str:
    """按编号查询进程实际名称。"""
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


def _wait_for_process_exit(pid: int, timeout_seconds: float) -> bool:
    """限时轮询进程是否退出。"""
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        if not _windows_process_image_name(pid):
            return True
        time.sleep(0.1)
    return not _windows_process_image_name(pid)


def _stop_owned_excel_and_powershell(
    process: subprocess.Popen[str],
    runtime_state_path: Path,
    runtime_token: str,
    protected_excel_pids: frozenset[int],
) -> tuple[str, ...]:
    """根据运行记录清理本次启动的 Excel 和 PowerShell。"""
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


def _png_is_complete(path: Path) -> bool:
    """检查 PNG 存在且能够通过图像完整性校验。"""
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


def _artifacts_ready_for_shutdown(workbook_path: Path, image_paths: tuple[Path, ...]) -> bool:
    """检查工作簿和图片是否达到结束等待的条件。"""
    return (
        workbook_path.is_file()
        and workbook_path.stat().st_size > 0
        and all(_png_is_complete(path) for path in image_paths)
    )


def validate_final_artifacts(
    workbook_path: Path, image_paths: tuple[Path, ...]
) -> list[str]:
    """逐项检查工作簿和图片，返回问题清单。"""
    errors: list[str] = []
    if not workbook_path.is_file() or workbook_path.stat().st_size <= 0:
        errors.append(f"最终 Excel 不存在或为空：{workbook_path}")
    else:
        try:
            output_workbook = load_workbook(workbook_path, read_only=True, data_only=False)
            try:
                if not output_workbook.sheetnames:
                    errors.append(f"最终 Excel 不含工作表：{workbook_path}")
            finally:
                output_workbook.close()
        except Exception as error:
            errors.append(f"最终 Excel 无法打开：{workbook_path}（{error}）")

    for path in image_paths:
        if not _png_is_complete(path):
            errors.append(f"PNG 不存在、为空或无法正常解析：{path}")
    return errors


# ── 模板更新和主流程 ──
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
    """启动更新器并监视输出，超时后清理本次进程并返回状态。

    调用方可从 ExcelUpdateResult 读取 returncode、output 和 timed_out。发生超时时还要查看预期图片是否已经生成。
    """
    runtime_state_path.unlink(missing_ok=True)
    runtime_stdout_path = runtime_state_path.with_name(
        runtime_state_path.name + ".stdout.log"
    )
    runtime_stdout_path.unlink(missing_ok=True)
    protected_excel_pids = _windows_process_ids_by_name("EXCEL.EXE")
    with runtime_stdout_path.open("w", encoding="utf-8") as runtime_stdout:
        excel_updater_process = subprocess.Popen(
            command,
            text=True,
            encoding="utf-8",
            stdout=runtime_stdout,
            stderr=subprocess.STDOUT,
        )
        started = time.monotonic()
        artifacts_ready_at: float | None = None
        timeout_reason = ""

        while excel_updater_process.poll() is None:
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
                excel_updater_process, runtime_state_path, runtime_token, protected_excel_pids
            )
        else:
            excel_updater_process.wait()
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
        state = _runtime_state(runtime_state_path, runtime_token, excel_updater_process.pid)
        excel_pid = int(state.get("excel_pid", 0)) if state else 0
        if excel_pid and not _wait_for_process_exit(excel_pid, 3):
            _, message = _terminate_exact_excel_process(excel_pid, protected_excel_pids)
            cleanup_messages = (message,)

    return ExcelUpdateResult(
        returncode=int(excel_updater_process.returncode or 0),
        output=output or "",
        timed_out=timed_out,
        timeout_reason=timeout_reason,
        cleanup_messages=cleanup_messages,
    )


# ── 从归档挑选正式工作簿，保留历史命名兼容并跳过接口诊断副本 ──
def _matching_noise_workbooks(folder: Path, pattern: str) -> list[Path]:
    """按名称筛选归档内的噪声工作簿。"""
    return sorted(
        item for item in folder.glob(pattern)
        if item.is_file() and not item.stem.endswith("_站点日报接口不完整")
    )


# ── 生成和历史复用使用同一份材料清单 ──
def find_noise_assessment_files(
    input_dir: Path, cutoff: date
) -> tuple[Path, Path, Path | None, Path | None]:
    """定位年报及各日期段的原始和审核日报。"""
    raw_candidates = _matching_noise_workbooks(input_dir, "站点日报_原始_最近两日_*.xlsx")
    if not raw_candidates:
        # 兼容旧归档；合并时只截取截止日前最近两个数据日。
        raw_candidates = _matching_noise_workbooks(input_dir, "站点日报_原始_本月截至昨日_*.xlsx")
    if not raw_candidates:
        raise GenerateError("缺少数据文件：站点日报_原始_最近两日_*.xlsx")
    raw_recent = max(raw_candidates, key=lambda item: item.stat().st_mtime)
    functional = find_one(input_dir, f"功能区年报_审核_{cutoff.year}.xlsx")
    current_candidates = _matching_noise_workbooks(input_dir, "站点日报_审核_本年截至末两日前_*.xlsx")
    if not current_candidates:
        current_candidates = _matching_noise_workbooks(input_dir, "站点日报_审核_本年截至昨日以前_*.xlsx")
    if not current_candidates:
        current_candidates = _matching_noise_workbooks(input_dir, "站点日报_审核_本年截至上月末_*.xlsx")
    if not current_candidates:
        # 兼容旧归档；合并函数会主动排除当月审核行。
        current_candidates = _matching_noise_workbooks(input_dir, "站点日报_审核_本年累计_*.xlsx")
    current = current_candidates[-1] if current_candidates else None
    # 年末没有上年后续段；其他日期仍要求该材料存在。
    previous_range = previous_noise_assessment_range(cutoff)
    previous = (
        find_one(input_dir, f"站点日报_审核_上年后续_{previous_range[0]}至{previous_range[1]}.xlsx")
        if previous_range else None
    )
    year_start = date(cutoff.year, 1, 1)
    if cutoff - timedelta(days=2) >= year_start and current is None:
        raise GenerateError("缺少本年截至最近两日前的站点审核日报。")
    return functional, raw_recent, current, previous


def main() -> int:
    """组装状态与考核数据，仅状态模式提前返回，正式出图后核验并归档。"""
    options = parse_args()
    input_dir = options.input_dir.resolve()
    template = options.template.resolve()
    if not template.is_file():
        raise GenerateError(f"找不到原始模板：{template}")

    cutoff = options.report_date - timedelta(days=1)
    functional, raw_recent, current, previous = find_noise_assessment_files(input_dir, cutoff)
    source_workbooks = sorted(input_dir.glob("声源识别_夜间_*.xls*"))
    source_json = input_dir / "声源识别结果.json"
    source_statistics = input_dir / "声源类型统计.txt"
    confirmed_source_map = load_persistent_source_map(
        options.report_date,
        options.ledger_dir,
    )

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
    annual = build_annual_noise_ranking_payload(read_xlsx_matrix(functional))
    previous_rows = read_xlsx_rows(previous) if previous is not None else []
    assessment = build_noise_assessment_payload(unified_rows, previous_rows, cutoff)
    mixed_assessment = (
        output_dir
        / (
            "站点日报_混合口径_本年截至昨日_"
            f"{date(cutoff.year, 1, 1).isoformat()}至{cutoff.isoformat()}.xlsx"
        )
    )
    write_rows_workbook(unified_rows, mixed_assessment)

    confirmation_by_site = {
        str(row.get("站点") or "").strip(): row
        for row in unified_rows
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
            "assessment_previous": str(previous) if previous is not None else "",
            "source_recognition": (
                str(source_workbooks[-1]) if source_workbooks else ""
            ),
            "source_statistics": (
                str(source_statistics) if source_statistics.is_file() else ""
            ),
        },
        "week": build_weekly_noise_status_payload(
            unified_rows,
            options.report_date,
            confirmed_source_map,
        ),
        "annual": annual,
        "assessment": assessment,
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

    # 仅登记状态时在启动 Excel 前返回，避免生成尚未完成声源复核的正式图片。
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
    # 正常退出时检查退出码。超时时还要核对已经生成的文件，避免把已完成的导出误判为丢失。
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
