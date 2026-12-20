# 导读：景德镇区县 PM2.5 原始日值长期台账，记录区县排名数据的历史更新留痕。
"""保存景德镇区县 PM2.5 排名所用的原始日值。

每次把截止日当天各区县的 PM2.5 和来源报表一起登记。复查某天结果时，可以沿日期找到当时使用的文件。
"""

from __future__ import annotations

# 标准库
import json
from datetime import date, datetime, timezone
from pathlib import Path

# common/file_io.py 防止多个任务同时改写同一文件。
from jingdezhen_air.common.file_io import ledger_write_lock, write_json_atomically


# ── 1. 读取已有台账（供 update_county_ledger() 及外部查询调用） ──
def load_county_ledger(path: Path) -> dict[str, object]:
    """读取景德镇区县 PM2.5 原始日值台账；文件不存在时返回空台账字典。

    参数说明：
    - path：台账 JSON 文件路径（如 长期台账/county_daily_ledger.json）。

    台账字段说明：
    - version：台账格式版本号（当前固定为 1，防止误读不兼容的老文件）。
    - updated_at：最近一次写入台账的时间（带时区字符串；空台账时为 None）。
    - records：按区县→日期存放的 PM2.5 原始日值字典，例如 {"昌江区": {"2026-08-27": {"pm25": 18.0, ...}}}。
    - change_history：改动记录列表；当平台后续修改某天已入库的 PM2.5 数值时，追加一条旧值→新值留痕。

    返回示例（缺文件时的空台账结构）：
        {"version": 1, "updated_at": None, "records": {}, "change_history": []}
    """

    # ── 1/3 文件不存在时直接返回空台账结构 ──
    if not path.is_file():
        return {"version": 1, "updated_at": None, "records": {}, "change_history": []}

    # ── 2/3 读取 JSON 并校验顶层格式（版本号须为 1 且 records 须为字典） ──
    county_ledger = json.loads(path.read_text(encoding="utf-8"))
    if county_ledger.get("version") != 1 or not isinstance(county_ledger.get("records"), dict):
        raise ValueError(f"县区日值台账格式不正确：{path}")

    # ── 3/3 兼容旧台账文件：缺少 change_history 字段时补上空列表 ──
    county_ledger.setdefault("change_history", [])
    return county_ledger


# ── 2. 加锁更新台账并记录改动明细 ──
def update_county_ledger(
    path: Path, *, observation_date: date,
    values: dict[str, float], source_file: Path) -> dict[str, object]:
    """在文件锁内按观测日期写入各区县 PM2.5 原始日值，并统计新增、改动与未变条数。

    参数说明：
    - path：台账 JSON 文件路径。
    - observation_date：本次数据的观测日期（如 date(2026, 8, 27)）。
    - values：各区县 PM2.5 数值字典（如 {"昌江区": 18.0, "珠山区": 20.0}）。
    - source_file：本次数据来源的原始 .xls 文件路径，写入台账用于留痕。

    返回示例：
        {"ledger_file": "D:\\...\\county_daily_ledger.json", "date": "2026-08-27",
         "source_file": "D:\\...\\county_daily_2026-08-27.xls",
         "inserted": 4, "changed": 0, "unchanged": 0}
    """

    with ledger_write_lock(path):

        # ── 1/3 读取现有台账，并准备本次写入的时间与计数器 ──
        ledger = load_county_ledger(path)
        records = ledger["records"]
        day_key = observation_date.isoformat()  # 如 "2026-08-27"
        changed_at = datetime.now(timezone.utc).astimezone().isoformat()  # 如 "2026-12-19T09:30:48+08:00"
        inserted_count = changed_count = unchanged_count = 0

        # ── 2/3 逐区县比对旧值：区分新增、改值（记入 change_history）与未变 ──
        for county, pm25 in values.items():
            county_records = records.setdefault(county, {})
            previous = county_records.get(day_key)
            current = {
                "pm25": float(pm25),
                "source_kind": "raw",
                "downloaded_at": changed_at,
                "source_file": str(source_file.resolve()),
            }
            if previous is None:
                inserted_count += 1
            elif float(previous["pm25"]) != float(pm25):
                changed_count += 1
                ledger["change_history"].append(
                    {
                        "county": county,
                        "date": day_key,
                        "changed_at": changed_at,
                        "previous_pm25": previous["pm25"],
                        "new_pm25": float(pm25),
                        "source_file": str(source_file.resolve()),
                    }
                )
            else:
                unchanged_count += 1
            county_records[day_key] = current

        # ── 3/3 刷新更新时间并原子写回磁盘（先写临时文件再替换，防中断损坏） ──
        ledger["updated_at"] = changed_at
        write_json_atomically(path, ledger)
    return {
        "ledger_file": str(path.resolve()),
        "date": day_key,
        "source_file": str(source_file.resolve()),
        "inserted": inserted_count,
        "changed": changed_count,
        "unchanged": unchanged_count,
    }
