# 导读：景德镇四个国控站 PM2.5 原始日均长期台账，按连续缺段补齐站点日值且不做月审切换。
"""景德镇四国控站 PM2.5 原始日均长期台账：按站点与日期保存平台原始日均值，只接受 raw 来源、不做月度审核切换。

先按站点检查哪些日期缺少 PM2.5 日均值。相邻的缺失日期合成一段查询，减少重复下载。这里使用站点原始日均值。

功能区目录（与下方 # ── 1/3 ～ 3/3 ── 一一对应）：
- 1/3 台账文件读写区：新建、读取与原子保存四站日均台账 JSON
- 2/3 合并补缺与取值区：站日记录合并、找缺日、合并连续区间与提取日值
- 3/3 查看表导出区：查看表路径定位与导出 Excel 查看表
"""

from __future__ import annotations

# 标准库
import json
import os
import subprocess
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

# 项目内部模块
from jingdezhen_air.common.runtime_tools import find_node_executable

# common/file_io.py 防止多个任务同时改写同一文件。
from jingdezhen_air.common.file_io import write_json_atomically
from typing import Iterable, Sequence


class StationDailyLedgerError(RuntimeError):
    """四站日均台账读取、格式校验、缺日检查或 Excel 导出失败时抛出。"""


# ── 1/3 台账文件读写区（新建、读取与原子保存） ──
def new_station_daily_ledger() -> dict[str, object]:
    """创建空站点日值台账骨架（文件不存在或首次建立台账时使用）。

    返回示例：
        {"version": 1, "updated_at": None, "records": {}, "change_history": []}
    """
    return {
        "version": 1,  # 台账格式版本，当前固定为 1，防止误读不兼容旧文件
        "updated_at": None,  # 最近一次保存时间（ISO 字符串），空台账时为 None
        "records": {},  # 按站点名→日期字符串存放日均记录，如 {"部陶研所": {"2026-08-24": {"pm25_raw": 21.0}}}
        "change_history": [],  # 已入账站日浓度变化时的旧值/新值留痕列表
    }


def load_station_daily_ledger(path: Path) -> dict[str, object]:
    """读取四站日均台账；文件不存在返回空台账，存在则校验版本与 records 类型并兼容补 change_history。

    参数说明：
    - path：四站官方日均台账 JSON 路径（long-term ledger 下的 景德镇四国控站PM2.5日均台账.json）。

    返回示例：
        {"version": 1, "updated_at": "2026-12-19T09:30:48+08:00",
         "records": {"部陶研所": {"2026-08-24": {"station": "部陶研所", "observation_date": "2026-08-24",
         "pm25_raw": 21.0, "source_kind": "raw", "source_file": "四国控站小时值_2026-08-24.xls"}}},
         "change_history": []}
    """

    if not path.is_file():
        return new_station_daily_ledger()
    payload = json.loads(path.read_text(encoding="utf-8"))
    # 只接受 version=1 且 records 为字典的台账，其余一律视为损坏
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise StationDailyLedgerError(f"四站官方日均台账格式不正确：{path}")
    # 早期台账没有 change_history 字段，读取时补空列表保持兼容
    payload.setdefault("change_history", [])
    return payload


def save_station_daily_ledger(path: Path, ledger: dict[str, object]) -> None:
    """把内存中的站点日值台账写入磁盘：先刷新 updated_at（本地时区带偏移 ISO 时间），再原子替换 JSON。

    参数说明：
    - path：目标台账 JSON 路径。
    - ledger：已合并完毕的台账字典（本函数会原地更新其 updated_at 字段）。

    副作用示例：写入后 ledger["updated_at"] 形如 "2026-12-19T09:30:48+08:00"。
    """
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()  # 本地时区 ISO 时间，便于排查更新时间
    write_json_atomically(path, ledger)


# ── 2/3 合并补缺与取值区（站日合并、找缺日与提取原始日均） ──
# 公共入口：把报表解析出的逐站逐日 PM2.5 记录合并到台账对象；由调用方决定何时保存。
def merge_station_daily_source(
    ledger: dict[str, object], rows: dict[str, dict[date, float | None]],
    *, source_file: Path, query_start: date,
    query_end: date, source_kind: str = "raw", downloaded_at: str | None = None) -> dict[str, object]:
    """把一份四站官方日均报表解析出的逐站逐日 PM2.5 合入内存台账，登记变更历史并返回计数摘要。

    参数说明：
    - ledger：目标台账字典（原地修改 records 与 change_history）。
    - rows：解析结果 {"部陶研所": {date(2026, 8, 24): 21.0, date(2026, 8, 25): 22.0}, "老干部活动中心": {date(2026, 8, 24): None}}，值为 None 表示平台当日无有效日均。
    - source_file：本份原始报表路径，写入来源字段。
    - query_start / query_end：本次查询起止日期，范围外的行忽略。
    - source_kind：目前只允许 "raw"。
    - downloaded_at：可选的下载时间字符串，不传则取当前本地时间。

    返回示例：
        {"inserted": 4, "changed": 0, "unchanged": 0, "source_file": "四国控站小时值_2026-08-24.xls",
         "query_start": "2026-08-24", "query_end": "2026-08-30"}
    """

    # ── 1/4 校验来源类型与日期顺序，准备变更时间、来源路径和三项计数 ──
    if source_kind != "raw":
        raise StationDailyLedgerError("四站官方日均台账当前只接受raw来源。")
    if query_end < query_start:
        raise StationDailyLedgerError("四站官方日均查询截止日不能早于起始日。")
    changed_at = downloaded_at or datetime.now(timezone.utc).astimezone().isoformat()
    source = str(source_file.resolve())
    station_records_by_name = ledger.setdefault("records", {})
    history = ledger.setdefault("change_history", [])
    inserted = changed = unchanged = 0  # 新增/改值/未变条数

    # ── 2/4 逐站点、逐日期过滤查询区间，区分新增、改值与未变 ──
    for station, station_rows in rows.items():
        station_records = station_records_by_name.setdefault(station, {})
        for observation_date, value in station_rows.items():
            if not query_start <= observation_date <= query_end:
                continue
            observation_date_iso = observation_date.isoformat()
            previous = station_records.get(observation_date_iso)
            pm25_daily_mean = None if value is None else float(value)
            # 先区分新增与已有站日。已有记录的浓度发生变化时保存原值供追溯。
            if previous is None:
                inserted += 1
            elif previous.get("pm25_raw") != pm25_daily_mean:
                changed += 1
                history.append(
                    {
                        "station": station,
                        "observation_date": observation_date_iso,
                        "changed_at": changed_at,
                        "previous_pm25_raw": previous["pm25_raw"],
                        "new_pm25_raw": pm25_daily_mean,
                        "previous_source_file": previous.get("source_file"),
                        "new_source_file": source,
                    }
                )
            else:
                unchanged += 1

            # ── 3/4 用本次报表内容覆盖该站日记录并带上来源追溯字段 ──
            station_records[observation_date_iso] = {
                "station": station,
                "observation_date": observation_date_iso,
                "pm25_raw": pm25_daily_mean,
                "source_kind": source_kind,
                "source_file": source,
                "source_download_time": changed_at,
                "source_query_start": query_start.isoformat(),
                "source_query_end": query_end.isoformat(),
                "last_updated_at": changed_at,
            }

    # ── 4/4 返回本次合并结果，由调用方决定何时保存台账 ──
    return {
        "inserted": inserted,
        "changed": changed,
        "unchanged": unchanged,
        "source_file": source,
        "query_start": query_start.isoformat(),
        "query_end": query_end.isoformat(),
    }


def find_missing_station_daily_dates(
    ledger: dict[str, object], *,
    stations: Sequence[str], start_date: date, end_date: date) -> list[date]:
    """找出区间内至少有一个目标站点尚未登记记录的日期；已登记但 pm25_raw 为 None 的空值不算缺日。

    参数说明：
    - ledger：站点日值台账字典。
    - stations：需要覆盖的站点名序列（如 ("部陶研所", "老干部活动中心", "青少年活动中心", "兽医站")）。
    - start_date / end_date：闭区间起止日期。

    返回示例：
        [date(2026, 8, 24), date(2026, 8, 25)] 表示这两天至少有一个站点无记录
    """

    if end_date < start_date:
        raise StationDailyLedgerError("四站官方日均查询截止日不能早于起始日。")
    records = ledger.get("records", {})
    missing_dates: list[date] = []
    day = start_date
    while day <= end_date:
        key = day.isoformat()
        # 只要有一个站点缺当天的记录键，就把该日算作缺日（需整窗口四个站都齐全）
        if any(key not in records.get(station, {}) for station in stations):
            missing_dates.append(day)
        day += timedelta(days=1)
    return missing_dates


def contiguous_date_ranges(days: Iterable[date]) -> list[tuple[date, date]]:
    """把离散缺日去重排序后合并成若干连续闭区间，用于按区间去平台补下载。

    参数说明：
    - days：可能乱序、重复的缺日集合（如 {date(2026, 8, 28), date(2026, 8, 24), date(2026, 8, 25)}）。

    返回示例：
        [date(2026, 8, 24), date(2026, 8, 25), date(2026, 8, 28)] 返回
        [(date(2026, 8, 24), date(2026, 8, 25)), (date(2026, 8, 28), date(2026, 8, 28))]
    """

    ordered = sorted(set(days))
    if not ordered:
        return []
    ranges: list[tuple[date, date]] = []
    start = previous = ordered[0]  # 当前连续区间的起点和上一日
    for day in ordered[1:]:
        # 与上一日不连续时结束当前区间，并从今日另起新区间
        if day != previous + timedelta(days=1):
            ranges.append((start, previous))
            start = day
        previous = day
    ranges.append((start, previous))  # 收尾最后一个区间
    return ranges


# 公共入口：从长账提取指定站点和日期范围的原始日均，返回给周图或日图流程。
def materialize_station_daily(
    ledger: dict[str, object], *,
    stations: Sequence[str], start_date: date, end_date: date) -> dict[str, dict[date, float | None]]:
    """先核对全部站点在区间内无缺日，再按“站点→日期”提取复制后的 PM2.5 原始日均值。

    参数说明：
    - ledger：站点日值台账字典。
    - stations / start_date / end_date：需要提取的站点清单与闭区间日期。

    返回示例：
        {"部陶研所": {date(2026, 8, 24): 21.0, date(2026, 8, 25): None}} 表示 25 日已登记但无有效值。
    """

    # ── 1/3 检查整段窗口是否四个站都齐全，缺日直接列出最多 5 个样本报错 ──
    missing = find_missing_station_daily_dates(
        ledger, stations=stations, start_date=start_date, end_date=end_date)
    if missing:
        sample = "、".join(item.isoformat() for item in missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise StationDailyLedgerError(f"四站官方日均台账缺少{sample}{suffix}，共{len(missing)}个日期。")

    # ── 2/3 覆盖齐全后逐站点逐日拷贝数值，None 表示平台当日无有效日均 ──
    records = ledger["records"]
    result: dict[str, dict[date, float | None]] = {}
    for station in stations:
        result[station] = {}
        day = start_date
        while day <= end_date:
            value = records[station][day.isoformat()].get("pm25_raw")
            result[station][day] = None if value is None else float(value)
            day += timedelta(days=1)

    # ── 3/3 返回供周图直接使用的站点日值字典 ──
    return result


# ── 3/3 查看表导出区（查看表路径、运行环境与导出） ──
def station_daily_workbook_path(project_dir: Path, year: int) -> Path:
    """拼出指定年份四站日均工作簿的默认路径。

    返回示例：
        station_daily_workbook_path(Path("D:/项目"), 2026)
        -> Path("D:/项目/空气质量数据台账/2026/景德镇四国控站PM2.5日均台账_2026.xlsx")
    """
    return (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"景德镇四国控站PM2.5日均台账_{year}.xlsx"
    )


def _find_node_executable() -> str:
    """供 export_station_daily_workbook() 调用：查找运行导出脚本所需的 Node.js，找不到时抛出本模块异常。"""
    node = find_node_executable()
    if node:
        return node
    raise StationDailyLedgerError("没有找到Node.js，无法更新四站官方日均Excel台账。")


def export_station_daily_workbook(
    *, project_dir: Path, ledger_path: Path,
    year: int, workbook_path: Path | None = None) -> Path:
    """调用 chart_runtime 下的 Node 导出脚本，把四站日均台账 JSON 生成为年度工作簿并返回输出路径。

    参数说明：
    - project_dir：项目根目录，用于定位 chart_runtime 脚本和默认输出路径。
    - ledger_path：四站官方日均长期台账 JSON 路径，不存在直接报错。
    - year：工作簿年份（写入环境变量 STATION_DAILY_LEDGER_YEAR 与表名）。
    - workbook_path：可选的自定义输出路径，不传则用 station_daily_workbook_path()。

    返回示例：
        Path("D:/项目/空气质量数据台账/2026/景德镇四国控站PM2.5日均台账_2026.xlsx")
    """

    # ── 1/4 检查台账 JSON 是否存在，并确定导出脚本与输出工作簿路径 ──
    if not ledger_path.is_file():
        raise StationDailyLedgerError(f"缺少四站官方日均长期台账：{ledger_path}")
    output = workbook_path or station_daily_workbook_path(project_dir, year)
    exporter = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "export_station_daily_ledger.mjs"
    )
    if not exporter.is_file():
        raise StationDailyLedgerError(f"缺少四站官方日均Excel导出器：{exporter}")

    # ── 2/4 准备输出目录与子进程环境变量（绝对路径传给 Node 脚本） ──
    output.parent.mkdir(parents=True, exist_ok=True)
    environment = os.environ.copy()
    environment.update(
        {
            "STATION_DAILY_LEDGER_JSON": str(ledger_path.resolve()),
            "STATION_DAILY_LEDGER_XLSX": str(output.resolve()),
            "STATION_DAILY_LEDGER_YEAR": str(year),
        }
    )

    # ── 3/4 运行 Node 导出脚本，捕获标准输出和标准错误（check=False 由下方自行判断退出码） ──
    completed = subprocess.run(
        [_find_node_executable(), str(exporter)],
        cwd=project_dir,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",  # 输出含非 UTF-8 字节时替换为占位符，避免解码异常掩盖真实错误
        check=False,
    )

    # ── 4/4 退出码非 0 或输出文件未生成即视为失败，只截取末尾 700 字方便反馈 ──
    if completed.returncode != 0 or not output.is_file():
        detail = (completed.stderr or completed.stdout).strip()
        raise StationDailyLedgerError(f"四站官方日均Excel台账更新失败：{detail[-700:]}")
    return output
