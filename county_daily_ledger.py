# 导读：景德镇区县 PM2.5 原始日值长期台账，记录区县排名数据的历史更新留痕。
"""Persistent raw daily ledger for Jingdezhen county PM2.5 rankings."""

from __future__ import annotations

import json
import os
from datetime import date, datetime, timezone
from pathlib import Path


def load_county_ledger(path: Path) -> dict[str, object]:
    if not path.is_file():
        return {"version": 1, "updated_at": None, "records": {}, "change_history": []}
    payload = json.loads(path.read_text(encoding="utf-8"))
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise ValueError(f"县区日值台账格式不正确：{path}")
    payload.setdefault("change_history", [])
    return payload


def update_county_ledger(
    path: Path,
    *,
    observation_date: date,
    values: dict[str, float],
    source_file: Path,
) -> dict[str, object]:
    """Merge raw county PM2.5 values for one day into the ledger atomically."""
    ledger = load_county_ledger(path)
    day_key = observation_date.isoformat()
    changed_at = datetime.now(timezone.utc).astimezone().isoformat()
    records = ledger["records"]
    inserted = changed = unchanged = 0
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
        county_records[day_key] = current
    ledger["updated_at"] = changed_at
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)
    return {
        "ledger_file": str(path.resolve()),
        "date": day_key,
        "source_file": str(source_file.resolve()),
        "inserted": inserted,
        "changed": changed,
        "unchanged": unchanged,
    }
