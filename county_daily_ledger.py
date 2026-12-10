"""Persistent raw daily ledger for Jingdezhen county PM2.5 rankings.

============================================================================
模块定位与职责（教学导读）
============================================================================

本模块维护"景德镇县区 PM2.5 日值台账"——按县区、按日期保存原始 PM2.5 日值，
供县区排名使用。结构与城市日值台账(city_daily_ledger.py)类似，但更简单：
只存原始值(raw)，不区分审核值，也无需月度审核切换。

【两个函数】
  load_county_ledger     读台账（文件不存在返回空结构）
  update_county_ledger   把某天的县区 PM2.5 值合并进台账并原子写回
============================================================================
"""

from __future__ import annotations

import json
import os
from datetime import date, datetime, timezone
from pathlib import Path


# [BEGINNER-GUIDE] 函数 load_county_ledger()
# 作用：读取县区台账 JSON；文件不存在返回空结构；读取后校验 version 与 records。
# 谁调用：update_county_ledger。
# 输入：path 台账文件路径。
# 返回结果：台账 dict（可能为新建空台账）。
# 外部行为：读取 JSON 文件。
def load_county_ledger(path: Path) -> dict[str, object]:
    # 文件不存在（首次运行）→ 返回空台账结构。
    if not path.is_file():
        return {"version": 1, "updated_at": None, "records": {}, "change_history": []}
    payload = json.loads(path.read_text(encoding="utf-8"))
    # 校验格式：version==1 且 records 是字典。
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise ValueError(f"县区日值台账格式不正确：{path}")
    # 补齐可选键 change_history。
    payload.setdefault("change_history", [])
    return payload


# [BEGINNER-GUIDE] 函数 update_county_ledger()
# 作用：把"某一天各县区的 PM2.5 原始值"合并进台账，值变化时记历史，最后原子写回磁盘。
# 谁调用：下载县区日值后的写入流程。
# 输入：path 台账路径；observation_date 观测日；values {县区名: pm25值}；source_file 来源文件。
# 返回结果：本次更新统计 dict（inserted/changed/unchanged 等）。
# 外部行为：读+写台账 JSON（原子替换）。
def update_county_ledger(
    path: Path,                 # 县区台账 JSON 文件路径。
    *,
    observation_date: date,     # 本次数据的观测日。
    values: dict[str, float],   # {县区名: PM2.5 日值}。
    source_file: Path,          # 数据来源文件（用于追溯）。
) -> dict[str, object]:
    # 步骤1：读台账，确定日期键与本次更新时间。
    ledger = load_county_ledger(path)
    day_key = observation_date.isoformat()
    changed_at = datetime.now(timezone.utc).astimezone().isoformat()
    records = ledger["records"]
    inserted = changed = unchanged = 0
    # 步骤2：逐县区合并该日 PM2.5 原始值。
    for county, pm25 in values.items():
        county_records = records.setdefault(county, {})
        previous = county_records.get(day_key)
        current = {
            "pm25": float(pm25),
            "source_kind": "raw",
            "downloaded_at": changed_at,
            "source_file": str(source_file.resolve()),
        }
        # 步骤3：三分类统计——首次出现→inserted；值变了→changed(记历史)；没变→unchanged。
        if previous is None:
            inserted += 1
        elif float(previous["pm25"]) != float(pm25):
            changed += 1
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
            unchanged += 1
        # 步骤4：写回该县区该日的记录。
        county_records[day_key] = current
    # 步骤5：更新 updated_at，原子写回磁盘（先临时文件再 replace）。
    ledger["updated_at"] = changed_at
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)
    # 步骤6：返回本次更新统计。
    return {
        "ledger_file": str(path.resolve()),
        "date": day_key,
        "source_file": str(source_file.resolve()),
        "inserted": inserted,
        "changed": changed,
        "unchanged": unchanged,
    }
