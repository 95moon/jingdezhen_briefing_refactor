# 导读：景德镇区县 PM2.5 原始日值长期台账，记录区县排名数据的历史更新留痕。
"""Persistent raw daily ledger for Jingdezhen county PM2.5 rankings."""

from __future__ import annotations

import json
from datetime import date, datetime, timezone
from pathlib import Path

from local_file_io import ledger_write_lock, write_json_atomically


# ── 读取已有记录，再按本次取得的区县数据更新。注明写盘位置 ──
def load_county_ledger(path: Path) -> dict[str, object]:
    if not path.is_file():
        return {"version": 1, "updated_at": None, "records": {}, "change_history": []}
    county_ledger = json.loads(path.read_text(encoding="utf-8"))
    if county_ledger.get("version") != 1 or not isinstance(county_ledger.get("records"), dict):
        raise ValueError(f"县区日值台账格式不正确：{path}")
    county_ledger.setdefault("change_history", [])
    return county_ledger


def update_county_ledger(
    path: Path,
    *,
    observation_date: date,
    values: dict[str, float],
    source_file: Path,
) -> dict[str, object]:
    """Merge raw county PM2.5 values for one day into the ledger atomically."""
    with ledger_write_lock(path):
        ledger = load_county_ledger(path)
        day_key = observation_date.isoformat()
        changed_at = datetime.now(timezone.utc).astimezone().isoformat()
        records = ledger["records"]
        inserted_count = changed_count = unchanged_count = 0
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
