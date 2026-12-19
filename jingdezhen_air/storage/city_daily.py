# 导读：城市日均污染物长期台账，分别保存原始值与审核值、按每月10日规则切换并支持人工覆盖。
"""城市日均污染物长期台账：同一天分 raw（原始）与 reviewed（审核）两层保存 pm25/o3/aqi 数值，记录来源文件与变更历史，并登记月度审核进度。

功能区目录（与下方 # ── 1/6 ～ 6/6 ── 一一对应）：
- 1/6 台账文件读写区：新建、读取与原子保存城市台账 JSON
- 2/6 合并与缺日检查区：来源值归一化、合并入账与按审核/原始层找缺日
- 3/6 月度审核调度区：计算月度审核待办、每月 10 日到期判断与完成登记
- 4/6 日图与简报同步区：sync_city_daily_ledger()（一次补齐当日原始与到期月审）
- 5/6 有效值取值区：按日期分界选用审核或原始值，并叠加人工修正
- 6/6 人工确认表导入导出区：Excel 人工确认表的导入、覆盖与查看表导出
"""

from __future__ import annotations

import json
import math
import os
import subprocess
from copy import deepcopy
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

from jingdezhen_air.common.runtime_tools import find_node_executable
from typing import Callable, Iterable

from jingdezhen_air.config.paths import system_ledger_root
from jingdezhen_air.common.file_io import ledger_write_lock, write_json_atomically
from jingdezhen_air.config.policy import PREVIOUS_MONTH_RAW_THROUGH_DAY

POLLUTANT_KEYS = ("pm25", "o3", "aqi")  # 城市日值台账统一保存的三项指标：PM2.5、O3、AQI


class CityDailyLedgerError(RuntimeError):
    """城市日值台账格式不正确、缺少记录、人工修正原值对不上或同步/导出失败时抛出。"""


@dataclass
class CityDailySyncResult:
    """一次城市日值台账同步的完整结果：最新台账、国控站清单、合并摘要与本次原始/审核报表路径。

    示例（2026-08-27 同步）：ledger 为写回后的完整台账字典；stations=[{"code": "1157A", "name": "老干部活动中心"}]
    这类平台站点清单；updates[0] 形如 {"source_kind": "raw", "inserted": 11, "changed": 0, "unchanged": 0}；
    未触发月度审核刷新时 reviewed_path 为 None。
    """
    ledger: dict[str, object]  # 同步后的完整台账字典（已保存到 JSON）
    stations: list[dict[str, str]]  # 本次下载接口返回的国控站清单（code/name）
    updates: list[dict[str, object]]  # 本次实际执行的合并摘要（原始与审核各自一条）
    monthly_review_record: dict[str, object] | None  # 上月审核记录，若此前未登记则为 None
    raw_path: Path  # 本次原始数据报表文件路径
    reviewed_path: Path | None  # 本次审核数据报表路径，未触发月审刷新时为 None


# ── 1/6 台账文件读写区（创建、读取与原子保存城市台账） ──
def new_ledger() -> dict[str, object]:
    """创建空城市日值台账骨架（台账文件不存在或首次建档时使用）。

    返回示例：
        {"version": 1, "updated_at": None, "records": {}, "monthly_review_records": {}, "change_history": []}
    """
    return {
        "version": 1,  # 台账格式版本，当前固定为 1
        "updated_at": None,  # 最近一次保存时间（ISO 字符串），空台账为 None
        "records": {},  # 城市→日期字符串→{"raw"/"reviewed": {"values": 三项指标, "downloaded_at": 时间, "source_file": 来源}}
        "monthly_review_records": {},  # 月份 "YYYY-MM" → 月度审核 pending/completed 记录
        "change_history": [],  # 已入账数值变化时的旧值/新值留痕
    }


def load_ledger(path: Path) -> dict[str, object]:
    """读取城市日值台账；文件不存在返回空台账，存在则校验版本与 records 类型并补齐早期缺失字段。

    参数说明：
    - path：城市日值长期台账 JSON 路径（如 空气质量数据台账/系统台账/所有地市日数据更新台账.json）。

    返回示例：
        {"version": 1, "updated_at": "2026-12-19T09:30:48+08:00",
         "records": {"景德镇市": {"2026-08-27": {"raw": {"values": {"pm25": 28.0, "o3": 90.0, "aqi": 64.0}}}}},
         "monthly_review_records": {"2026-07": {"status": "completed"}}, "change_history": []}
    """
    if not path.is_file():
        return new_ledger()
    payload = json.loads(path.read_text(encoding="utf-8"))
    # 只接受 version=1 且 records 为字典的台账，其他情况视为损坏，避免把错文件写回去
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise CityDailyLedgerError(f"城市日值台账格式不正确：{path}")
    # 早期台账可能没有这两个字段，读取时补空结构保持兼容
    payload.setdefault("change_history", [])
    payload.setdefault("monthly_review_records", {})
    return payload


def save_ledger(path: Path, ledger: dict[str, object]) -> None:
    """刷新台账的 updated_at 为当前本地时间，再原子写入 JSON 文件。

    参数说明：
    - path：目标台账 JSON 路径。
    - ledger：完整台账字典（本函数原地更新其 updated_at 字段）。

    副作用示例：写入后 ledger["updated_at"] 形如 "2026-12-19T09:30:48+08:00"。
    """
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    write_json_atomically(path, ledger)


# ── 2/6 合并与缺日检查区（来源值归一化、合并与按来源找缺日） ──
def _normalized_values(record: dict[str, float | None]) -> dict[str, float | None]:
    """把一条日值记录按 POLLUTANT_KEYS 顺序整理为只含 pm25/o3/aqi 的字典，缺项或 None 保留 None。

    参数说明：
    - record：原始日值字典（可能字段不全或数值为 int，如 {"pm25": 28, "o3": 90}）。

    返回示例：
        _normalized_values({"pm25": 28, "o3": 90}) == {"pm25": 28.0, "o3": 90.0, "aqi": None}
    """
    return {
        key: None if record.get(key) is None else float(record[key])
        for key in POLLUTANT_KEYS
    }


def merge_city_daily_source(
    ledger: dict[str, object],
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    source_kind: str,
    source_file: Path,
    missing_only: bool = False,
) -> dict[str, object]:
    """把一批城市日值按 source_kind（raw/reviewed）合并进内存台账，记录变化历史并登记原始数据月份的待审核状态。

    参数说明：
    - ledger：城市日值台账字典（原地更新 records、change_history、monthly_review_records）。
    - daily：{城市: {date: {"pm25": 28.0, "o3": 90.0, "aqi": 64.0}}}，允许只给部分指标。
    - source_kind：写入哪一层，只能是 "raw" 或 "reviewed"。
    - source_file：本次报表文件路径，写入每条记录与变更历史。
    - missing_only：为 True 时只补该来源层尚未写入磁盘的日期，已有值不覆盖。

    返回示例：
        {"source_kind": "raw", "source_file": "raw_daily_update.xls",
         "inserted": 11, "changed": 0, "unchanged": 0}
    """
    # ── 1/4 校验来源类型，准备本次合并时间、计数器和每月最新原始日期 ──
    if source_kind not in {"raw", "reviewed"}:
        raise ValueError("source_kind must be raw or reviewed")
    merged_at = datetime.now(timezone.utc).astimezone().isoformat()
    records = ledger.setdefault("records", {})
    history = ledger.setdefault("change_history", [])
    inserted = changed = unchanged = 0  # 新增/改值/未变条数
    raw_month_latest: dict[date, date] = {}  # 月份 1 日 → 当月已入账的最新原始日期

    # ── 2/4 逐城市逐日取来源层旧值，合并本次指标并区分新增、改值与未变 ──
    for city, observations in daily.items():
        city_records = records.setdefault(city, {})
        for observation_date, observation in observations.items():
            day_record = city_records.setdefault(observation_date.isoformat(), {})
            previous = day_record.get(source_kind)
            if missing_only and previous is not None:
                continue  # 只补缺失模式：该来源层已有记录时跳过，不覆盖
            # 简报来源未读取 O₃ 时，保留同一来源层最后入账的值。
            previous_values = previous["values"] if previous else {}
            daily_pollutant_values = _normalized_values({**previous_values, **observation})
            snapshot = {
                "values": daily_pollutant_values,
                "downloaded_at": merged_at,
                "source_file": str(source_file.resolve()),
            }
            if previous is None:
                inserted += 1
            elif previous.get("values") != daily_pollutant_values:
                changed += 1
                history.append(
                    {
                        "city": city,
                        "date": observation_date.isoformat(),
                        "source_kind": source_kind,
                        "changed_at": merged_at,
                        "previous_values": deepcopy(previous.get("values")),
                        "new_values": deepcopy(daily_pollutant_values),
                        "source_file": str(source_file.resolve()),
                    }
                )
            else:
                unchanged += 1

            # ── 3/4 写回该城市该日该来源层的当前快照 ──
            day_record[source_kind] = snapshot
            if source_kind == "raw":
                month_start = observation_date.replace(day=1)
                # 同一月份保留最晚的原始日期，供待审核记录标明“原始值已到哪天”
                raw_month_latest[month_start] = max(
                    observation_date,
                    raw_month_latest.get(month_start, observation_date),
                )

    # ── 4/4 本次写入过原始值的月份，登记或刷新为待审核（pending） ──
    for month_start, latest_raw_date in raw_month_latest.items():
        record_pending_monthly_review(
            ledger,
            month_start=month_start,
            latest_raw_date=latest_raw_date,
            source_file=source_file,
        )
    return {
        "source_kind": source_kind,
        "source_file": str(source_file.resolve()),
        "inserted": inserted,
        "changed": changed,
        "unchanged": unchanged,
    }


def find_missing_city_daily_dates(
    ledger: dict[str, object],
    *,
    cities: Iterable[str],
    start_date: date,
    end_date: date,
    source_kind: str,
) -> list[date]:
    """找出在指定来源层（raw 或 reviewed）下，至少有一个目标城市尚未登记的日期。

    参数说明：
    - ledger：城市日值台账字典。
    - cities：需要全部覆盖的城市名（如 ("景德镇市", "南昌市")）。
    - start_date / end_date：闭区间起止日期。
    - source_kind："raw" 或 "reviewed"。

    返回示例：
        find_missing_city_daily_dates(ledger, cities=("景德镇市",), start_date=date(2026, 8, 1),
            end_date=date(2026, 8, 3), source_kind="raw") -> [date(2026, 8, 2)]
    """
    records = ledger.get("records", {})
    city_list = tuple(cities)
    missing: list[date] = []
    day = start_date
    while day <= end_date:
        day_key = day.isoformat()
        # 只要任一目标城市缺该来源层的键，就记该日为缺日
        if any(
            source_kind not in records.get(city, {}).get(day_key, {})
            for city in city_list
        ):
            missing.append(day)
        day += timedelta(days=1)
    return missing


# ── 3/6 月度审核调度区（月度审核待办、到期判断与完成登记） ──
# 每月审核切换到期日为次月 10 日。
def _next_month_review_due(month_start: date) -> date:
    """供月度审核登记函数调用：推算某月记录的下次检查日（次月 10 日，12 月跨年到次年 1 月 10 日）。

    返回示例：
        _next_month_review_due(date(2026, 7, 1)) == date(2026, 8, 10)
        _next_month_review_due(date(2026, 12, 1)) == date(2027, 1, 10)
    """
    if month_start.month == 12:
        return date(month_start.year + 1, 1, PREVIOUS_MONTH_RAW_THROUGH_DAY + 1)  # 12 月进位到次年 1 月
    return date(month_start.year, month_start.month + 1, PREVIOUS_MONTH_RAW_THROUGH_DAY + 1)


def record_pending_monthly_review(
    ledger: dict[str, object],
    *,
    month_start: date,
    latest_raw_date: date,
    source_file: Path,
) -> dict[str, object]:
    """把某月登记为待刷新审核值（pending）：记录当月最晚原始日期、到期检查日与来源文件。

    参数说明：
    - ledger：城市日值台账字典（原地更新 monthly_review_records）。
    - month_start：该月 1 日（如 date(2026, 8, 1)）。
    - latest_raw_date：当月已入账的最新原始数据日期。
    - source_file：本次写入原始数据的报表路径。

    说明：已完成（status=completed）的月份保持原记录不退回 pending；其余情况合并已有字段并标为 pending。

    返回示例：
        {"month": "2026-08", "status": "pending", "refresh_required": True,
         "review_due_date": "2026-09-10", "latest_raw_date": "2026-08-27",
         "last_raw_update_at": "2026-12-19T09:30:48+08:00", "raw_source_file": "raw_daily_update.xls", "completed_at": None}
    """
    key = month_start.strftime("%Y-%m")
    records = ledger.setdefault("monthly_review_records", {})
    existing = records.get(key)

    # ── 1/3 已完成审核的月份保持 completed，不退回 pending ──
    # 已完成审核的月份保持 completed，不退回 pending。
    if isinstance(existing, dict) and existing.get("status") == "completed":
        return existing
    updated_at = datetime.now(timezone.utc).astimezone().isoformat()

    # ── 2/3 合并已有字段生成待审核记录：latest_raw_date 只取更晚日期，completed_at 清空 ──
    pending_review_record = {
        **(existing if isinstance(existing, dict) else {}),
        "month": key,
        "status": "pending",
        "refresh_required": True,
        "review_due_date": _next_month_review_due(month_start).isoformat(),
        "latest_raw_date": max(
            latest_raw_date.isoformat(),
            existing.get("latest_raw_date", "") if isinstance(existing, dict) else "",
        ),
        "last_raw_update_at": updated_at,
        "raw_source_file": str(source_file.resolve()),
        "completed_at": None,
    }

    # ── 3/3 写回该月记录并返回本次 pending 结构 ──
    records[key] = pending_review_record
    return pending_review_record


def has_completed_monthly_review(
    ledger: dict[str, object], *, month_start: date
) -> bool:
    """查询某月是否已明确登记审核完成（只有 status == "completed" 才算，缺记录或 pending 均返回 False）。

    参数说明：
    - ledger：城市日值台账字典。
    - month_start：要查询月份的 1 日。

    返回示例：
        has_completed_monthly_review(ledger, month_start=date(2026, 7, 1)) 在 7 月已审核时为 True。
    """
    record = ledger.get("monthly_review_records", {}).get(
        month_start.strftime("%Y-%m")
    )
    return isinstance(record, dict) and record.get("status") == "completed"


def monthly_review_refresh_required(
    ledger: dict[str, object], *, month_start: date, as_of_date: date
) -> bool:
    """判断某月是否既处于 pending 且到达到期检查日（review_due_date），需要下载上月审核值刷新。

    参数说明：
    - ledger：城市日值台账字典。
    - month_start：待判断月份的 1 日。
    - as_of_date：业务日期（通常为政策发布日），达到或超过到期日才允许刷新。

    返回示例：
        record 中 status="pending"、review_due_date="2026-08-10" 时，
        as_of_date=date(2026, 8, 10) 返回 True，as_of_date=date(2026, 8, 9) 返回 False。
    """
    record = ledger.get("monthly_review_records", {}).get(
        month_start.strftime("%Y-%m")
    )
    if not isinstance(record, dict):
        return False  # 该月尚未生成任何月度记录，无审核待办
    due = date.fromisoformat(str(record["review_due_date"]))
    # 三个条件缺一不可：仍待审核、标记需要刷新、业务日期已到检查日
    return (
        record.get("status") == "pending"
        and record.get("refresh_required") is True
        and as_of_date >= due
    )


def record_completed_monthly_review(
    ledger: dict[str, object],
    *,
    month_start: date,
    month_end: date,
    source_file: Path,
    city_count: int,
    record_origin: str = "monthly_refresh",
) -> dict[str, object]:
    """把某月登记为审核完成（completed）：记录覆盖区间、天数、城市数、来源报表与下次检查日。

    参数说明：
    - ledger：城市日值台账字典（原地更新 monthly_review_records）。
    - month_start / month_end：该审核月的首日与末日（含末日）。
    - source_file：本次审核数据来源报表路径。
    - city_count：本次核对覆盖的城市数量（通常为 11）。
    - record_origin：登记来源标记，默认 "monthly_refresh"（自动月审），人工补登可传其他值。

    返回示例：
        {"month": "2026-07", "status": "completed", "refresh_required": False,
         "review_due_date": "2026-08-10", "completed_at": "2026-12-19T09:30:48+08:00",
         "period_start": "2026-07-01", "period_end": "2026-07-31", "covered_days": 31,
         "city_count": 11, "source_kind": "reviewed", "record_origin": "monthly_refresh",
         "source_file": "reviewed_monthly_update.xls"}
    """
    key = month_start.strftime("%Y-%m")
    existing = ledger.setdefault("monthly_review_records", {}).get(key)
    record = {
        **(existing if isinstance(existing, dict) else {}),
        "month": month_start.strftime("%Y-%m"),
        "status": "completed",
        "refresh_required": False,
        "review_due_date": _next_month_review_due(month_start).isoformat(),
        "completed_at": datetime.now(timezone.utc).astimezone().isoformat(),
        "period_start": month_start.isoformat(),
        "period_end": month_end.isoformat(),
        "covered_days": (month_end - month_start).days + 1,  # 含首尾两天的自然日数，如 7 月为 31
        "city_count": city_count,
        "source_kind": "reviewed",
        "record_origin": record_origin,
        "source_file": str(source_file.resolve()),
    }
    ledger["monthly_review_records"][key] = record
    return record


# ── 4/6 日图与简报同步区（准备当日原始与到期月审，合并后一次提交） ──
def sync_city_daily_ledger(
    path: Path,
    *,
    target_date: date,
    policy_date: date,
    cities: Iterable[str],
    raw_pollutants: tuple[str, ...],
    download: Callable[..., tuple[Path, list[dict[str, str]]]],
    read_daily: Callable[..., dict[str, dict[date, dict[str, float | None]]]],
) -> CityDailySyncResult:
    """同步指定统计日的城市日值台账：下载并合并当日原始数据，到期时补取上月审核数据并登记审核完成。

    参数说明：
    - path：城市日值长期台账 JSON 路径。
    - target_date：统计日（下载 start_date=end_date=target_date 的当日原始日均）。
    - policy_date：发布/政策日期，用于判断上月审核是否到达 10 日刷新点。
    - cities：需要覆盖的城市名集合（通常 11 个地市）。
    - raw_pollutants：本次要求原始数据必须齐全的指标（如 ("pm25", "aqi")）。
    - download：下载回调，关键字参数 start_date/end_date/verity_state/file_tag，返回 (路径, 站点清单)。
    - read_daily：读表回调，输入 (path, start_date, end_date) 返回 {城市: {date: {指标: 值}}}。

    返回 CityDailySyncResult：ledger 为同步后的完整台账字典；stations 形如 [{"code": "1157A", "name": "老干部活动中心"}]；
    updates 形如 [{"source_kind": "raw", "inserted": 11, "changed": 0, "unchanged": 0}]；
    未触发月审时 monthly_review_record=None、reviewed_path=None，raw_path=Path("raw_daily_update.xls")。
    """
    # ── 1/5 下载当日原始日均并读表，确认所有目标城市的必需指标都有值 ──
    city_list = tuple(cities)
    raw_path, stations = download(
        start_date=target_date, end_date=target_date,
        verity_state="0", file_tag="raw_daily_update",
    )
    raw_daily = read_daily(raw_path, start_date=target_date, end_date=target_date)
    if any(
        raw_daily.get(city, {}).get(target_date, {}).get(pollutant) is None
        for city in city_list for pollutant in raw_pollutants
    ):
        raise CityDailyLedgerError(f"{target_date}城市日均原始数据不完整，未写入台账。")

    # ── 2/5 计算上一个自然月区间（跨年时不触发月审刷新，避免把去年审核逻辑带进本年） ──
    previous_end = target_date.replace(day=1) - timedelta(days=1)
    previous_start = previous_end.replace(day=1)
    reviewed_path = None  # 未触发月审下载时保持 None

    # ── 3/5 同一年且到达月审到期日时，下载上月审核表并核对站点清单与逐日覆盖 ──
    if previous_start.year == target_date.year and monthly_review_refresh_required(
        load_ledger(path), month_start=previous_start, as_of_date=policy_date,
    ):
        reviewed_path, reviewed_stations = download(
            start_date=previous_start, end_date=previous_end,
            verity_state="1", file_tag="reviewed_monthly_update",
        )
        if reviewed_stations != stations:
            raise CityDailyLedgerError("月度审核更新与当日原始数据的国控站清单不一致。")
        reviewed_daily = read_daily(reviewed_path, start_date=previous_start, end_date=previous_end)
        reviewed_days = {
            previous_start + timedelta(days=offset)
            for offset in range((previous_end - previous_start).days + 1)
        }  # 上月整月应覆盖的日期集合
        if any(reviewed_days.difference(reviewed_daily.get(city, {})) for city in city_list):
            raise CityDailyLedgerError(f"{previous_start:%Y年%m月}审核文件不完整，本次未登记为审核完成。")

    # ── 4/5 下载和读表都在锁外完成；进入台账写锁后重读最新台账，先合并当日原始数据 ──
    # 下载不占台账锁。提交时重读，保留其他进程刚写入的数据和月审状态。
    # 下载和读表在锁外完成。进入锁后重新读取台账，避免用旧副本覆盖其他任务的更新。
    with ledger_write_lock(path):
        ledger = load_ledger(path)
        updates = [merge_city_daily_source(ledger, raw_daily, source_kind="raw", source_file=raw_path)]

        # ── 5/5 若重读后该月仍处于待审核且已到期，再合并审核数据并登记完成，最后保存台账 ──
        if reviewed_path is not None and monthly_review_refresh_required(
            ledger, month_start=previous_start, as_of_date=policy_date,
        ):
            updates.append(merge_city_daily_source(
                ledger, reviewed_daily, source_kind="reviewed", source_file=reviewed_path,
            ))
            record_completed_monthly_review(
                ledger, month_start=previous_start, month_end=previous_end,
                source_file=reviewed_path, city_count=len(city_list),
            )
        monthly_review_record = ledger["monthly_review_records"].get(previous_start.strftime("%Y-%m"))
        save_ledger(path, ledger)
    return CityDailySyncResult(ledger, stations, updates, monthly_review_record, raw_path, reviewed_path)


# ── 5/6 有效值取值区（按日期分界选用审核/原始层，再叠加人工记录） ──
# 公共入口：供周图、日图、简报等流程按日期分界取有效日值。
def materialize_city_daily(
    ledger: dict[str, object],
    *,
    cities: Iterable[str],
    start_date: date,
    end_date: date,
    raw_start: date,
) -> dict[str, dict[date, dict[str, float | None]]]:
    """按日期分界选择来源层并复制城市日值：raw_start 当天及以后取 raw，此前取 reviewed；缺任一条均报错。

    参数说明：
    - ledger：城市日值台账字典。
    - cities / start_date / end_date：需要提取的城市清单与闭区间日期。
    - raw_start：原始段起始日（通常为本月 1 日或上月 1 日），也是审核段与原始段的分界。

    返回示例：
        {"景德镇市": {date(2026, 8, 27): {"pm25": 28.0, "o3": 90.0, "aqi": 64.0}}}
    """
    # ── 1/3 准备结果字典与缺项清单，开始逐城市逐日取材 ──
    records = ledger.get("records", {})
    city_daily_pollutants: dict[str, dict[date, dict[str, float | None]]] = {}
    missing: list[str] = []

    # ── 2/3 每天按 raw_start 选来源层，记录存在则深拷贝数值，缺失则收集“城市/日期/来源”样本 ──
    for city in cities:
        city_result: dict[date, dict[str, float | None]] = {}
        day = start_date
        while day <= end_date:
            # 关键口径：raw_start 及之后用原始值，此前用审核值。
            source_kind = "raw" if day >= raw_start else "reviewed"
            selected_source_record = records.get(city, {}).get(day.isoformat(), {}).get(source_kind)
            if selected_source_record is None:
                missing.append(f"{city}/{day}/{source_kind}")
            else:
                city_result[day] = deepcopy(selected_source_record["values"])
            day += timedelta(days=1)
        city_daily_pollutants[city] = city_result

    # ── 3/3 有缺项就一次性列出最多 5 个样本并报错，否则返回选好来源层的日值 ──
    if missing:
        sample = "、".join(missing[:5])
        suffix = "等" if len(missing) > 5 else ""
        raise CityDailyLedgerError(f"城市日值台账缺少{sample}{suffix}，共{len(missing)}项。")
    return city_daily_pollutants


def apply_manual_corrections(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    target_date: date,
    corrections_path: Path,
    start_date: date | None = None,
) -> list[dict[str, object]]:
    """应用已经由小时原始值核实的人工质控修正，逐条核对当前日值原值后才允许改写，并返回应用记录。

    参数说明：
    - daily：{城市: {date: {指标: 数值}}} 的可变日值字典，命中的条目会原地改写。
    - target_date：统计截止日，只应用当年且不晚于该日的修正。
    - corrections_path：人工质控修正 JSON（含 corrections 列表，每项有 city/date/pollutant/
      original_value/accepted_original_values/corrected_value）。
    - start_date：可选窗口起点；周图传窗口首日以跳过更早历史，日图不传则从年初全部应用。

    返回示例（每条追加 status、source_value 与 corrections_file）：
        [{"city": "景德镇市", "date": "2026-08-26", "pollutant": "pm25", "original_value": 28.0,
          "corrected_value": 21.0, "status": "applied", "source_value": 28.0,
          "corrections_file": "每日图表人工质控修正.json"}]
    """
    # ── 1/4 没有修正文件直接返回空列表；否则读取 corrections 列表并准备结果列表 ──
    if not corrections_path.is_file():
        return []
    payload = json.loads(corrections_path.read_text(encoding="utf-8"))
    applied: list[dict[str, object]] = []

    # ── 2/4 逐条按日期过滤：非统计年份、未来日期以及起点之前的修正都不属于本次载荷 ──
    for item in payload.get("corrections", []):
        correction_date = date.fromisoformat(str(item["date"]))
        # 当前年份已确认的历史修正必须持续进入后续累计计算；未来日期和
        # 其他年份不属于本次载荷，直接跳过。
        if correction_date.year != target_date.year or correction_date > target_date:
            continue
        # 周图只准备当前日历窗口；窗口之前的历史修正与本次七图无关。
        # 每日图不传 start_date，仍保持从年初累计应用的原行为。
        if start_date is not None and correction_date < start_date:
            continue

        # ── 3/4 定位对应城市/日期/指标原值；允许配置多个可接受原值，任一匹配即生效 ──
        city = str(item["city"])
        pollutant = str(item["pollutant"])
        expected_original = float(item["original_value"])
        accepted_originals = {
            float(value)
            for value in item.get("accepted_original_values", [expected_original])
        }  # 平台审核值历史上可能微调，配置可接受的多个原值避免误报不一致
        corrected = float(item["corrected_value"])
        record = daily.get(city, {}).get(correction_date)
        if record is None or pollutant not in record:
            raise CityDailyLedgerError(
                f"人工质控修正找不到对应数据：{city}/{correction_date}/{pollutant}。"
            )
        actual = record[pollutant]
        if actual is None:
            raise CityDailyLedgerError(
                f"人工质控修正对应原值为空：{city}/{correction_date}/{pollutant}。"
            )
        # 浮点比较用 1e-9 容差；当前值已在 accepted_originals 中才改写，
        # 若早已等于修正目标值则标记 source_already_corrected，其他情况拒绝并报差异。
        if not any(
            math.isclose(float(actual), candidate, abs_tol=1e-9)
            for candidate in accepted_originals
        ):
            if math.isclose(float(actual), corrected, abs_tol=1e-9):
                status = "source_already_corrected"  # 平台数据已是修正值，无需再改，仅留审计记录
            else:
                raise CityDailyLedgerError(
                    f"人工质控修正原值不一致：{city}/{correction_date}/{pollutant}，"
                    f"配置期望{expected_original}，平台实际{actual}。"
                )
        else:
            record[pollutant] = corrected
            # 与主原值一致记 applied；命中备选原值说明平台曾做过审核修订，单独标记以便追溯
            status = (
                "applied"
                if math.isclose(float(actual), expected_original, abs_tol=1e-9)
                else "applied_over_reviewed_revision"
            )

        # ── 4/4 记录本条的改前值、状态和修正配置文件路径，交回调用方用于审计输出 ──
        applied.append(
            {
                **item,
                "status": status,
                "source_value": actual,
                "corrections_file": str(corrections_path.resolve()),
            }
        )
    return applied


# ── 6/6 人工确认表导入导出区（Excel 确认值导入、应用与查看表导出） ──
# 公共入口：供各业务流程导入人工确认值，用于覆盖同城市、同日期的匹配记录。
def import_excel_manual_overrides(
    *,
    project_dir: Path,
    ledger_path: Path,
    corrections_path: Path,
    overrides_path: Path,
    year: int,
    workbook_path: Path | None = None,
) -> dict[str, object]:
    """调用 Node 从年度 Excel 工作簿读取人工确认值，写入共享的人工确认 JSON 并返回导入结果。

    参数说明：
    - project_dir：项目根目录，用于拼接默认工作簿路径与 chart_runtime 导入脚本。
    - ledger_path / corrections_path：长期台账与人工质控修正 JSON，仅作为 Node 脚本上下文传入。
    - overrides_path：人工确认值共享 JSON 的输出路径（各年度共用，加写锁保护）。
    - year：工作簿年份（默认文件 所有地市日数据更新台账_{year}.xlsx）。
    - workbook_path：可选自定义工作簿路径；工作簿尚未创建时返回 workbook_not_created 而不报错。

    返回示例：
        {"overrides": [{"city": "景德镇市", "date": "2026-08-26", "pollutant": "pm25",
         "confirmed_value": 21.0}], "change_history": [], "status": "imported"}
    """
    # ── 1/4 确定年度工作簿路径；文件尚未生成时直接返回空结果，不视为错误 ──
    workbook_path = workbook_path or (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )
    if not workbook_path.is_file():
        return {"overrides": [], "change_history": [], "status": "workbook_not_created"}

    # ── 2/4 定位 Node 导入脚本与 Node 可执行文件（缺任何一个都抛台账异常） ──
    importer = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "import_city_daily_manual_overrides.mjs"
    )
    if not importer.is_file():
        raise CityDailyLedgerError(f"缺少城市日值台账人工值导入器：{importer}")
    node = find_node_executable()
    if not node:
        raise CityDailyLedgerError("没有找到Node.js，无法读取城市日值台账Excel。")

    # ── 3/4 组装四个输入/输出路径环境变量，并在共享人工确认文件写锁内运行导入脚本 ──
    environment = os.environ.copy()
    environment.update(
        {
            "CITY_LEDGER_XLSX": str(workbook_path.resolve()),
            "CITY_LEDGER_JSON": str(ledger_path.resolve()),
            "CITY_CORRECTIONS_JSON": str(corrections_path.resolve()),
            "CITY_MANUAL_OVERRIDES_JSON": str(overrides_path.resolve()),
        }
    )
    # 各年度工作簿共用一份人工确认 JSON，因此跨年度也使用同一把锁。
    with ledger_write_lock(overrides_path):
        completed = subprocess.run(
            [node, str(importer)],
            cwd=project_dir,
            env=environment,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",  # Node 报错含非 UTF-8 字符时替换，避免解码失败盖住原始报错
            check=False,  # 手动检查退出码与输出文件，统一换成中文异常
        )
        # 退出码非 0 或人工确认 JSON 未生成均视为失败，只反馈末尾 500 字
        if completed.returncode != 0 or not overrides_path.is_file():
            detail = (completed.stderr or completed.stdout).strip()
            raise CityDailyLedgerError(
                "读取城市日值台账人工修改失败。请先保存并关闭Excel后重试："
                f"{detail[-500:]}"
            )

        # ── 4/4 读取导入结果，标记 status=imported 后返回 ──
        imported_overrides = json.loads(overrides_path.read_text(encoding="utf-8"))
        imported_overrides["status"] = "imported"
        return imported_overrides


# 内部步骤：在质控修正之后覆盖相同城市、日期和指标的匹配记录。
def apply_excel_manual_overrides(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    overrides_path: Path,
    target_date: date,
    start_date: date | None = None,
) -> list[dict[str, object]]:
    """按导入的人工确认文件覆盖对应城市/日期/指标的日值，并返回每条应用记录。

    参数说明：
    - daily：{城市: {date: {指标: 数值}}} 的可变日值字典，命中的条目原地覆盖。
    - overrides_path：import_excel_manual_overrides() 生成的人工确认 JSON（overrides 列表）。
    - target_date：统计截止日，只应用当年且不晚于该日的记录。
    - start_date：可选窗口起点；周图传窗口首日，日图不传表示从年初全部应用。

    返回示例：
        [{"city": "景德镇市", "date": "2026-08-26", "pollutant": "pm25", "confirmed_value": 21.0,
          "value_before_excel_override": 28.0, "status": "applied_from_excel_ledger"}]
    """
    # ── 1/3 人工确认文件不存在则无覆盖可做；否则读取 overrides 列表 ──
    if not overrides_path.is_file():
        return []
    payload = json.loads(overrides_path.read_text(encoding="utf-8"))
    applied: list[dict[str, object]] = []

    # ── 2/3 逐条按年份、未来日期和窗口起点过滤，不相关记录直接跳过 ──
    for item in payload.get("overrides", []):
        override_date = date.fromisoformat(str(item["date"]))
        if override_date.year != target_date.year or override_date > target_date:
            continue
        if start_date is not None and override_date < start_date:
            continue

        # ── 3/3 找到对应原值记录后覆盖为确认值，并留存覆盖前数值用于审计 ──
        city = str(item["city"])
        pollutant = str(item["pollutant"])
        record = daily.get(city, {}).get(override_date)
        if record is None or pollutant not in record:
            raise CityDailyLedgerError(
                f"Excel台账人工值找不到对应数据：{city}/{override_date}/{pollutant}。"
            )
        previous_value = record[pollutant]
        record[pollutant] = float(item["confirmed_value"])
        applied.append(
            {
                **item,
                "value_before_excel_override": previous_value,
                "status": "applied_from_excel_ledger",
            }
        )
    return applied


def export_excel_view(
    *,
    project_dir: Path,
    ledger_path: Path,
    corrections_path: Path,
    year: int,
) -> Path:
    """调用 Node 导出脚本，把城市日值台账、质控修正及可选的区县台账写回年度人工确认工作簿，返回输出路径。

    参数说明：
    - project_dir：项目根目录，用于定位 chart_runtime 脚本、系统台账目录与输出工作簿。
    - ledger_path / corrections_path：长期城市日值台账 JSON 与人工质控修正 JSON。
    - year：工作簿年份（输出 所有地市日数据更新台账_{year}.xlsx）。

    返回示例：
        Path("D:/项目/空气质量数据台账/2026/所有地市日数据更新台账_2026.xlsx")
    """
    # ── 1/4 检查 Node 导出脚本与 Node 可执行文件是否可用 ──
    exporter = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "export_city_daily_ledger.mjs"
    )
    if not exporter.is_file():
        raise CityDailyLedgerError(f"缺少城市日值台账Excel导出器：{exporter}")
    node = find_node_executable()
    if not node:
        raise CityDailyLedgerError("没有找到Node.js，无法更新城市日值台账Excel。")

    # ── 2/4 确定输出工作簿路径，创建父目录并写入基础环境变量 ──
    output = (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )
    output.parent.mkdir(parents=True, exist_ok=True)
    environment = os.environ.copy()
    environment.update(
        {
            "CITY_LEDGER_JSON": str(ledger_path.resolve()),
            "CITY_CORRECTIONS_JSON": str(corrections_path.resolve()),
            "CITY_LEDGER_XLSX": str(output.resolve()),
            "CITY_LEDGER_YEAR": str(year),
        }
    )

    # ── 3/4 补充台账根目录下的区县台账与人工确认文件路径，并在人工确认文件锁内运行导出 ──
    ledger_root = system_ledger_root(project_dir)
    county_ledger = ledger_root / "景德镇县区日值更新台账.json"
    if county_ledger.is_file():  # 区县台账存在才传给导出器，没有则只导出城市部分
        environment["COUNTY_LEDGER_JSON"] = str(county_ledger.resolve())
    manual_overrides = ledger_root / "所有地市日数据人工确认.json"
    environment["CITY_MANUAL_OVERRIDES_JSON"] = str(manual_overrides.resolve())
    # 导出时也涉及人工值文件，与导入共用锁，防止读写交错。
    with ledger_write_lock(manual_overrides):
        completed = subprocess.run(
            [node, str(exporter)],
            cwd=project_dir,
            env=environment,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",  # 输出含非 UTF-8 字符时替换，避免日志解码失败
            check=False,  # 手动检查退出码与目标文件，统一抛中文异常
        )

        # ── 4/4 无论成败都写一份合并日志到台账目录，失败时取末尾 500 字抛错，成功返回路径 ──
        (output.parent / "台账Excel更新日志.txt").write_text(
            completed.stdout + completed.stderr, encoding="utf-8"
        )
        if completed.returncode != 0 or not output.is_file():
            detail = (completed.stderr or completed.stdout).strip()
            raise CityDailyLedgerError(f"城市日值台账Excel更新失败：{detail[-500:]}")
        return output
