# 导读：四站 6 项污染物小时长期台账，隔离保留平台原始标记与人工质控动作并维护可追溯审计记录。
"""Continuous, de-duplicated hourly ledger for Jingdezhen's four stations.

Maintains 6-pollutant hourly observations with platform quality markers and manual QC overrides.
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import re
import shutil
import subprocess
from copy import deepcopy
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from typing import Callable, Iterable, Sequence

import xlrd

from official_report_cache import is_official_xls


POLLUTANTS = ("PM2.5", "PM10", "SO2", "NO2", "CO", "O3")
MANUAL_ACTIONS = ("normal", "exclude", "replace")


class StationHourlyLedgerError(RuntimeError):
    """Raised when an official station-hour export cannot safely enter the ledger."""


# ── 读写小时台账 ──
def _new_ledger() -> dict[str, object]:
    return {
        "version": 1,
        "updated_at": None,
        "records": {},
        "official_exports": {},
        "source_registry": {},
        "change_history": [],
    }


def load_hourly_ledger(path: Path) -> dict[str, object]:
    if not path.is_file():
        return _new_ledger()
    payload = json.loads(path.read_text(encoding="utf-8"))
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise StationHourlyLedgerError(f"四站小时台账格式不正确：{path}")
    payload.setdefault("official_exports", {})
    payload.setdefault("source_registry", {})
    payload.setdefault("change_history", [])
    for station_records in payload["records"].values():
        for record in station_records.values():
            for cell in record.get("pollutants", {}).values():
                _normalize_ledger_cell(cell)
    return payload


def save_hourly_ledger(path: Path, ledger: dict[str, object]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)


# ── 表头、小时、原始字段及数值解析 ──
def _normalize(value: object) -> str:
    return (
        str(value or "")
        .strip()
        .replace("₂", "2")
        .replace("₃", "3")
        .replace("₅", "5")
        .replace("（", "(")
        .replace("）", ")")
        .replace(" ", "")
        .replace("\n", "")
        .replace("\r", "")
        .upper()
    )


def _read_xls_matrix(path: Path) -> list[list[object]]:
    workbook = xlrd.open_workbook(path, on_demand=True)
    try:
        sheet = workbook.sheet_by_index(0)
        return [sheet.row_values(index) for index in range(sheet.nrows)]
    finally:
        workbook.release_resources()


def _find_header(matrix: Sequence[Sequence[object]]) -> tuple[int, list[str]]:
    required = ("站点", "时间", *POLLUTANTS)
    for index, row in enumerate(matrix[:20]):
        normalized = [_normalize(value) for value in row]
        if all(any(key in value for value in normalized) for key in required):
            return index, normalized
    raise StationHourlyLedgerError("官方小时Excel缺少站点、时间或六污染物字段。")


def _column(headers: Sequence[str], *keys: str) -> int:
    matches = [
        index
        for index, header in enumerate(headers)
        if any(key == header or key in header for key in keys)
    ]
    if not matches:
        raise StationHourlyLedgerError(f"官方小时Excel找不到字段：{'/'.join(keys)}")
    return matches[0]


def _parse_hour(value: object) -> datetime | None:
    parts = [int(item) for item in re.findall(r"\d+", str(value or ""))]
    if len(parts) < 4:
        return None
    try:
        return datetime(parts[0], parts[1], parts[2], parts[3])
    except ValueError:
        return None


def _plain_number(value: object) -> float | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
        return number if math.isfinite(number) else None
    text = str(value or "").strip()
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return number if math.isfinite(number) else None


def _reported_number(value: object) -> float | None:
    direct = _plain_number(value)
    if direct is not None:
        return direct
    match = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", str(value or ""))
    if match is None:
        return None
    number = float(match.group(0))
    return number if math.isfinite(number) else None


def _pollutant_cell(value: object) -> dict[str, object]:
    raw_text = str(value if value is not None else "").strip()
    plain = _plain_number(value)  # 热力图仅使用纯数字；带标记值（如 526(H)）保留在 value 与 quality_marker 中。
    reported = _reported_number(value)
    marker: str | None = None
    # 若无法作为纯数字，则把"数字之外的部分"识别为质控标记（如 526(H) 里的 "(H)"）。
    if plain is None and raw_text:
        match = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", raw_text)
        if match is None:
            marker = raw_text
        else:
            marker = (raw_text[: match.start()] + raw_text[match.end() :]).strip() or None
    cell = {
        "value": reported,
        "heatmap_value": plain,
        "raw_numeric": plain,
        "raw_text": raw_text,
        "quality_flag": marker,
        "quality_marker": marker,
        "is_plain_numeric": plain is not None,
        "manual_action": "normal",
        "manual_value": None,
        "manual_note": "",
    }
    cell["effective_value"] = effective_hourly_value(cell)
    return cell


# ── 官方表导入与来源合并 ──
def parse_four_station_official_export(
    path: Path,
    *,
    expected_stations: Sequence[str],
) -> list[dict[str, object]]:
    """Parse an untouched official XLS and preserve raw text/quality markers."""
    if not is_official_xls(path):
        raise StationHourlyLedgerError(f"不是平台官方导出的BIFF8 Excel：{path}")
    matrix = _read_xls_matrix(path)
    header_index, headers = _find_header(matrix)
    station_index = _column(headers, "站点", "站点名称")
    time_index = _column(headers, "时间", "数据时间")
    pollutant_indexes = {
        pollutant: _column(headers, pollutant) for pollutant in POLLUTANTS
    }
    expected_set = set(expected_stations)
    observed_stations: set[str] = set()
    seen: set[tuple[str, datetime]] = set()
    records: list[dict[str, object]] = []
    for row in matrix[header_index + 1 :]:
        if max(station_index, time_index, *pollutant_indexes.values()) >= len(row):
            continue
        station = str(row[station_index]).strip()
        observation_time = _parse_hour(row[time_index])
        if not station or observation_time is None:
            continue
        observed_stations.add(station)
        if station not in expected_set:
            continue
        key = (station, observation_time)
        if key in seen:
            raise StationHourlyLedgerError(
                f"官方小时Excel存在重复记录：{station}/{observation_time.isoformat()}"
            )
        seen.add(key)
        records.append(
            {
                "station": station,
                "time": observation_time.isoformat(),
                "pollutants": {
                    pollutant: _pollutant_cell(row[column])
                    for pollutant, column in pollutant_indexes.items()
                },
            }
        )
    if observed_stations != expected_set:
        missing = sorted(expected_set - observed_stations)
        unexpected = sorted(observed_stations - expected_set)
        details = []
        if missing:
            details.append("缺少" + "、".join(missing))
        if unexpected:
            details.append("包含非目标站" + "、".join(unexpected[:5]))
        raise StationHourlyLedgerError(
            "官方小时Excel站点范围不是景德镇四国控站：" + "；".join(details)
        )
    if not records:
        raise StationHourlyLedgerError("官方小时Excel没有可入账的四站小时记录。")
    return records


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def merge_hourly_records(
    ledger: dict[str, object],
    records: Sequence[dict[str, object]],
    *,
    export_id: str,
    imported_at: str,
) -> dict[str, int]:
    """Merge by station+actual hour; newer imports win and changes are audited."""
    inserted = changed = unchanged = 0
    ledger_records = ledger.setdefault("records", {})
    history = ledger.setdefault("change_history", [])
    for item in records:
        station = str(item["station"])
        observation_time = str(item["time"])
        station_records = ledger_records.setdefault(station, {})
        previous = station_records.get(observation_time)
        pollutants = deepcopy(item["pollutants"])
        for cell in pollutants.values():
            _normalize_ledger_cell(cell)
        if previous is None:
            inserted += 1
            source_exports = [export_id]
        else:
            source_exports = list(previous.get("source_exports", []))
            if export_id not in source_exports:
                source_exports.append(export_id)
            previous_pollutants = previous.get("pollutants", {})
            previous_raw = {
                key: _raw_cell_snapshot(cell)
                for key, cell in previous_pollutants.items()
            }
            new_raw = {
                key: _raw_cell_snapshot(cell) for key, cell in pollutants.items()
            }
            for pollutant, cell in pollutants.items():
                previous_cell = previous_pollutants.get(pollutant, {})
                cell["manual_action"] = _normalize_manual_action(
                    previous_cell.get("manual_action")
                )
                cell["manual_value"] = previous_cell.get("manual_value")
                cell["manual_note"] = str(
                    previous_cell.get("manual_note", "") or ""
                )
                cell["effective_value"] = effective_hourly_value(cell)
            if previous_raw == new_raw:
                unchanged += 1
            else:
                changed += 1
                history.append(
                    {
                        "change_type": "official_raw_update",
                        "station": station,
                        "time": observation_time,
                        "changed_at": imported_at,
                        "previous_pollutants": previous_raw,
                        "new_pollutants": new_raw,
                        "previous_source_export": previous.get("latest_source_export"),
                        "new_source_export": export_id,
                    }
                )
        station_records[observation_time] = {
            "pollutants": pollutants,
            "latest_source_export": export_id,
            "source_exports": source_exports,
            "updated_at": imported_at,
        }
    return {"inserted": inserted, "changed": changed, "unchanged": unchanged}


def import_four_station_official_export(
    *,
    ledger_path: Path,
    cache_root: Path,
    source_path: Path,
    expected_stations: Sequence[str],
    origin: str,
) -> dict[str, object]:
    """Parse, cache and merge one official export without altering the source."""
    source_path = source_path.resolve()
    stat = source_path.stat()
    source_key = str(source_path)
    fingerprint = {"size": stat.st_size, "mtime_ns": stat.st_mtime_ns}
    ledger = load_hourly_ledger(ledger_path)
    previous_source = ledger["source_registry"].get(source_key)
    if isinstance(previous_source, dict) and all(
        previous_source.get(key) == value for key, value in fingerprint.items()
    ):
        cached = Path(str(previous_source.get("cached_file", "")))
        if cached.is_file():
            return {
                "status": "already_imported",
                "source_file": source_key,
                "cached_file": str(cached),
                "inserted": 0,
                "changed": 0,
                "unchanged": 0,
            }

    records = parse_four_station_official_export(
        source_path, expected_stations=expected_stations
    )
    digest = _sha256(source_path)
    cache_dir = cache_root.resolve() / "四国控站小时" / "official"
    cache_dir.mkdir(parents=True, exist_ok=True)
    cached_path = cache_dir / f"{digest[:16]}_{source_path.name}"
    if not cached_path.is_file():
        shutil.copy2(source_path, cached_path)
    imported_at = datetime.now(timezone.utc).astimezone().isoformat()
    summary = merge_hourly_records(
        ledger, records, export_id=digest, imported_at=imported_at
    )
    times = sorted(str(item["time"]) for item in records)
    ledger["official_exports"][digest] = {
        "sha256": digest,
        "cached_file": str(cached_path.resolve()),
        "original_source_file": source_key,
        "original_name": source_path.name,
        "origin": origin,
        "registered_at": imported_at,
        "start_time": times[0],
        "end_time": times[-1],
        "stations": list(expected_stations),
        "record_count": len(records),
    }
    ledger["source_registry"][source_key] = {
        **fingerprint,
        "sha256": digest,
        "cached_file": str(cached_path.resolve()),
        "imported_at": imported_at,
    }
    save_hourly_ledger(ledger_path, ledger)
    return {
        "status": "imported",
        "source_file": source_key,
        "cached_file": str(cached_path.resolve()),
        "export_id": digest,
        **summary,
    }


# ── 人工操作、有效值与原始证据 ──
def _normalize_manual_action(value: object) -> str:
    action = str(value or "normal").strip().lower()
    if not action:
        action = "normal"
    if action not in MANUAL_ACTIONS:
        raise StationHourlyLedgerError(
            f"小时人工动作只允许normal/exclude/replace，收到：{value}"
        )
    return action


def _finite_manual_number(value: object) -> float | None:
    if value is None or value == "":
        return None
    number = _plain_number(value)
    if number is None:
        raise StationHourlyLedgerError(f"小时人工替换值不是有效数字：{value}")
    return number


def effective_hourly_value(cell: dict[str, object]) -> float | None:
    """Compute the sole effective value; renderers never re-apply audit actions."""
    action = _normalize_manual_action(cell.get("manual_action"))
    if action == "exclude":
        return None
    if action == "replace":
        value = _finite_manual_number(cell.get("manual_value"))
        if value is None:
            raise StationHourlyLedgerError("小时人工动作replace缺少manual_value。")
        return value
    raw_numeric = cell.get("raw_numeric", cell.get("heatmap_value"))
    return _plain_number(raw_numeric)


def _normalize_ledger_cell(cell: dict[str, object]) -> None:
    """Backfill Stage-3 fields without altering the preserved platform raw fields."""
    cell.setdefault("raw_numeric", cell.get("heatmap_value"))
    cell.setdefault("quality_marker", cell.get("quality_flag"))
    cell["manual_action"] = _normalize_manual_action(cell.get("manual_action"))
    cell.setdefault("manual_value", None)
    cell.setdefault("manual_note", "")
    cell["effective_value"] = effective_hourly_value(cell)


def _raw_cell_snapshot(cell: dict[str, object]) -> dict[str, object]:
    return {
        key: deepcopy(cell.get(key))
        for key in (
            "value",
            "heatmap_value",
            "raw_numeric",
            "raw_text",
            "quality_flag",
            "quality_marker",
            "is_plain_numeric",
        )
    }


def apply_manual_quality_actions(
    ledger: dict[str, object],
    actions: Sequence[dict[str, object]],
    *,
    source_workbook: Path,
    imported_at: str | None = None,
) -> dict[str, object]:
    """Apply only manual columns to existing raw cells and preserve an audit trail."""
    applied_at = imported_at or datetime.now(timezone.utc).astimezone().isoformat()
    history = ledger.setdefault("change_history", [])
    changed = unchanged = 0
    current_actions: list[dict[str, object]] = []
    for item in actions:
        station = str(item.get("station", "")).strip()
        observation_time = str(item.get("observation_datetime", "")).strip()
        pollutant = str(item.get("pollutant", "")).strip().upper()
        try:
            cell = ledger["records"][station][observation_time]["pollutants"][pollutant]
        except KeyError as exc:
            raise StationHourlyLedgerError(
                "小时人工记录找不到对应raw："
                f"{station}/{observation_time}/{pollutant}"
            ) from exc
        action = _normalize_manual_action(item.get("manual_action"))
        manual_value = _finite_manual_number(item.get("manual_value"))
        if action == "replace" and manual_value is None:
            raise StationHourlyLedgerError(
                f"小时人工动作replace缺少替换值：{station}/{observation_time}/{pollutant}"
            )
        if action != "replace":
            manual_value = None
        note = str(item.get("manual_note", "") or "").strip()
        previous = {
            "manual_action": _normalize_manual_action(cell.get("manual_action")),
            "manual_value": cell.get("manual_value"),
            "manual_note": str(cell.get("manual_note", "") or ""),
            "effective_value": effective_hourly_value(cell),
        }
        cell["manual_action"] = action
        cell["manual_value"] = manual_value
        cell["manual_note"] = note
        cell["effective_value"] = effective_hourly_value(cell)
        current = {
            "manual_action": action,
            "manual_value": manual_value,
            "manual_note": note,
            "effective_value": cell["effective_value"],
        }
        if previous == current:
            unchanged += 1
        else:
            changed += 1
            history.append(
                {
                    "change_type": "manual_hourly_quality_control",
                    "station": station,
                    "time": observation_time,
                    "pollutant": pollutant,
                    "changed_at": applied_at,
                    "raw_text": cell.get("raw_text"),
                    "raw_numeric": cell.get("raw_numeric"),
                    "quality_marker": cell.get("quality_marker"),
                    "previous_manual": previous,
                    "new_manual": current,
                    "source_workbook": str(source_workbook.resolve()),
                }
            )
        if action != "normal" or manual_value is not None or note:
            current_actions.append(
                {
                    "station": station,
                    "observation_datetime": observation_time,
                    "pollutant": pollutant,
                    **current,
                }
            )
    return {
        "status": "imported",
        "source_workbook": str(source_workbook.resolve()),
        "changed": changed,
        "unchanged": unchanged,
        "active_actions": current_actions,
    }


# ── 年度人工确认工作簿导入导出 ──
def station_hourly_workbook_path(project_dir: Path, year: int) -> Path:
    return (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"景德镇四国控站小时值台账_{year}.xlsx"
    )


def _find_node_executable() -> str:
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
    node = str(bundled) if bundled.is_file() else shutil.which("node")
    if not node:
        raise StationHourlyLedgerError("没有找到Node.js，无法读写四站小时人工Excel台账。")
    return node


def import_excel_manual_quality_actions(
    *,
    project_dir: Path,
    ledger_path: Path,
    year: int,
    workbook_path: Path | None = None,
) -> dict[str, object]:
    """Read only the three manual columns, then let Python form effective values."""
    workbook_path = workbook_path or station_hourly_workbook_path(project_dir, year)
    if not workbook_path.is_file():
        return {
            "status": "workbook_not_created",
            "source_workbook": str(workbook_path.resolve()),
            "changed": 0,
            "unchanged": 0,
            "active_actions": [],
        }
    if not ledger_path.is_file():
        raise StationHourlyLedgerError(f"缺少景德镇四国控站小时长期台账：{ledger_path}")
    importer = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "import_station_hourly_manual_ledger.mjs"
    )
    if not importer.is_file():
        raise StationHourlyLedgerError(f"缺少四站小时人工Excel导入器：{importer}")
    import_json = ledger_path.with_suffix(f".manual-import-{os.getpid()}.json")
    environment = os.environ.copy()
    environment.update(
        {
            "STATION_HOURLY_LEDGER_XLSX": str(workbook_path.resolve()),
            "STATION_HOURLY_LEDGER_JSON": str(ledger_path.resolve()),
            "STATION_HOURLY_MANUAL_IMPORT_JSON": str(import_json.resolve()),
        }
    )
    try:
        import_process_result = subprocess.run(
            [_find_node_executable(), str(importer)],
            cwd=project_dir,
            env=environment,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )
        if import_process_result.returncode != 0 or not import_json.is_file():
            detail = (import_process_result.stderr or import_process_result.stdout).strip()
            raise StationHourlyLedgerError(
                "读取四站小时人工Excel台账失败。请先保存并关闭Excel后重试："
                f"{detail[-700:]}"
            )
        manual_import_payload = json.loads(import_json.read_text(encoding="utf-8"))
        ledger = load_hourly_ledger(ledger_path)
        manual_update_summary = apply_manual_quality_actions(
            ledger,
            manual_import_payload.get("changes", []),
            source_workbook=workbook_path,
        )
        manual_update_summary["inspected_row_count"] = int(manual_import_payload.get("inspected_row_count", 0))
        if manual_update_summary["changed"]:
            save_hourly_ledger(ledger_path, ledger)
        return manual_update_summary
    finally:
        import_json.unlink(missing_ok=True)


def export_station_hourly_manual_workbook(
    *,
    project_dir: Path,
    ledger_path: Path,
    year: int,
    workbook_path: Path | None = None,
    preview_path: Path | None = None,
) -> Path:
    """Export raw/manual/effective columns; the workbook contains no business formulas."""
    if not ledger_path.is_file():
        raise StationHourlyLedgerError(f"缺少景德镇四国控站小时长期台账：{ledger_path}")
    manual_workbook_path = workbook_path or station_hourly_workbook_path(project_dir, year)
    exporter = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "export_station_hourly_manual_ledger.mjs"
    )
    if not exporter.is_file():
        raise StationHourlyLedgerError(f"缺少四站小时人工Excel导出器：{exporter}")
    manual_workbook_path.parent.mkdir(parents=True, exist_ok=True)
    environment = os.environ.copy()
    environment.update(
        {
            "STATION_HOURLY_LEDGER_JSON": str(ledger_path.resolve()),
            "STATION_HOURLY_LEDGER_XLSX": str(manual_workbook_path.resolve()),
            "STATION_HOURLY_LEDGER_YEAR": str(year),
        }
    )
    if preview_path is not None:
        environment["STATION_HOURLY_LEDGER_PREVIEW"] = str(preview_path.resolve())
    completed = subprocess.run(
        [_find_node_executable(), str(exporter)],
        cwd=project_dir,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    if completed.returncode != 0 or not manual_workbook_path.is_file():
        detail = (completed.stderr or completed.stdout).strip()
        raise StationHourlyLedgerError(f"四站小时人工Excel台账更新失败：{detail[-700:]}")
    return manual_workbook_path


# ── 小时窗口、完整性、输出和仅本地读取 ──
def build_expected_window_hours(start_date: date, end_date: date) -> list[datetime]:
    hours = [
        datetime.combine(start_date, time(hour=1)) + timedelta(hours=index)
        for index in range(31)
    ]
    if hours[-1] != datetime.combine(end_date, time(hour=7)):
        raise StationHourlyLedgerError("四站小时窗口必须为统计日01时至次日07时。")
    return hours


def query_hourly_records(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_time: datetime,
    end_time: datetime,
) -> dict[str, dict[datetime, dict[str, object]]]:
    """Future-facing API: return full ledger records for an arbitrary range."""
    result: dict[str, dict[datetime, dict[str, object]]] = {}
    for station in stations:
        station_result: dict[datetime, dict[str, object]] = {}
        for time_key, record in ledger.get("records", {}).get(station, {}).items():
            observation_time = datetime.fromisoformat(time_key)
            if start_time <= observation_time <= end_time:
                station_result[observation_time] = deepcopy(record)
        result[station] = station_result
    return result


def check_hourly_window_coverage(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    require_source_files: bool = True,
) -> dict[str, object]:
    hours = build_expected_window_hours(start_date, end_date)
    missing: list[dict[str, str]] = []
    export_ids: set[str] = set()
    for station in stations:
        station_records = ledger.get("records", {}).get(station, {})
        for observation_time in hours:
            record = station_records.get(observation_time.isoformat())
            if record is None:
                missing.append(
                    {"station": station, "time": observation_time.isoformat()}
                )
            elif record.get("latest_source_export"):
                export_ids.add(str(record["latest_source_export"]))
    cached_sources = []
    missing_source_exports = []
    exports = ledger.get("official_exports", {})
    for export_id in sorted(export_ids):
        item = exports.get(export_id)
        cached = Path(str(item.get("cached_file", ""))) if isinstance(item, dict) else Path()
        if isinstance(item, dict) and cached.is_file():
            cached_sources.append(str(cached.resolve()))
        else:
            missing_source_exports.append(export_id)
    record_complete = not missing
    return {
        "complete": record_complete and (
            not require_source_files or not missing_source_exports
        ),
        "record_complete": record_complete,
        "requires_source_files": require_source_files,
        "expected_record_count": len(stations) * len(hours),
        "missing_record_count": len(missing),
        "missing_records": missing,
        "source_exports": sorted(export_ids),
        "cached_source_files": cached_sources,
        "missing_source_exports": missing_source_exports,
    }


def build_hourly_payload_from_ledger(
    ledger: dict[str, object],
    *,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    require_source_files: bool = True,
) -> dict[str, object]:
    status = check_hourly_window_coverage(
        ledger,
        stations=stations,
        start_date=start_date,
        end_date=end_date,
        require_source_files=require_source_files,
    )
    if not status["complete"]:
        raise StationHourlyLedgerError(
            f"四站小时台账窗口不完整，缺少{status['missing_record_count']}条记录。"
        )
    hours = build_expected_window_hours(start_date, end_date)
    pollutants: dict[str, list[dict[str, object]]] = {}
    for pollutant in POLLUTANTS:
        pollutant_rows: list[dict[str, object]] = []
        for station in stations:
            station_records = ledger["records"][station]
            pollutant_rows.append(
                {
                    "station": station,
                    "values": [
                        effective_hourly_value(
                            station_records[item.isoformat()]["pollutants"][pollutant]
                        )
                        for item in hours
                    ],
                }
            )
        pollutants[pollutant] = pollutant_rows
    return {
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "stations": list(stations),
        "hours": [
            {"time": item.isoformat(), "label": f"{item:%H}时"} for item in hours
        ],
        "pollutants": pollutants,
        "source": "站点监测数据查询／小时值／景德镇四个十五五国控站",
    }


def get_hourly_payload_offline(
    *,
    ledger_path: Path,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
) -> tuple[dict[str, object], dict[str, object]]:
    """Read a complete window from ledger records only; never imports or downloads."""
    if not ledger_path.is_file():
        raise StationHourlyLedgerError(f"缺少景德镇四国控站小时长期台账：{ledger_path}")
    ledger = load_hourly_ledger(ledger_path)
    status = check_hourly_window_coverage(
        ledger,
        stations=stations,
        start_date=start_date,
        end_date=end_date,
        require_source_files=False,
    )
    if not status["record_complete"]:
        samples = [
            f"{item['station']}/{item['time']}"
            for item in status["missing_records"][:5]
        ]
        suffix = "等" if status["missing_record_count"] > 5 else ""
        raise StationHourlyLedgerError(
            "景德镇四国控站小时长期台账窗口不完整，缺少"
            f"{'、'.join(samples)}{suffix}，共{status['missing_record_count']}条。"
        )
    payload = build_hourly_payload_from_ledger(
        ledger,
        stations=stations,
        start_date=start_date,
        end_date=end_date,
        require_source_files=False,
    )
    return payload, {
        "status": "read_continuous_hourly_ledger_offline",
        "offline": True,
        "downloaded": False,
        "ledger_file": str(ledger_path.resolve()),
        "window": status,
    }


# ── 历史归档、手动补数和正式窗口取材 ──
def bootstrap_hourly_ledger_from_archives(
    *,
    ledger_path: Path,
    cache_root: Path,
    archive_roots: Iterable[Path],
    expected_stations: Sequence[str],
) -> dict[str, object]:
    candidates: list[Path] = []
    for root in archive_roots:
        if root.is_dir():
            candidates.extend(root.rglob("四国控站小时值_*.xls"))
    candidates = sorted(
        {item.resolve() for item in candidates if item.is_file()},
        key=lambda item: (item.stat().st_mtime_ns, str(item)),
    )
    imported = skipped = 0
    for candidate in candidates:
        result = import_four_station_official_export(
            ledger_path=ledger_path,
            cache_root=cache_root,
            source_path=candidate,
            expected_stations=expected_stations,
            origin="existing_daily_archive",
        )
        if result["status"] == "already_imported":
            skipped += 1
        else:
            imported += 1
    return {"candidate_count": len(candidates), "imported": imported, "skipped": skipped}


def import_manual_hourly_exports(
    *,
    ledger_path: Path,
    cache_root: Path,
    manual_directory: Path,
    expected_stations: Sequence[str],
) -> list[dict[str, object]]:
    if not manual_directory.is_dir():
        return []
    results = []
    for path in sorted(manual_directory.glob("四国控站小时*.xls")):
        results.append(
            import_four_station_official_export(
                ledger_path=ledger_path,
                cache_root=cache_root,
                source_path=path,
                expected_stations=expected_stations,
                origin="manual_official_export",
            )
        )
    return results


def _copy_window_sources(
    ledger: dict[str, object],
    *,
    status: dict[str, object],
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    destination: Path,
) -> list[Path]:
    destination.parent.mkdir(parents=True, exist_ok=True)
    start_key = datetime.combine(start_date, time(hour=1)).isoformat()
    end_key = datetime.combine(end_date, time(hour=7)).isoformat()
    exports = ledger.get("official_exports", {})
    complete_exports = [
        item
        for item in exports.values()
        if isinstance(item, dict)
        and set(item.get("stations", [])) == set(stations)
        and str(item.get("start_time", "")) <= start_key
        and str(item.get("end_time", "")) >= end_key
        and Path(str(item.get("cached_file", ""))).is_file()
    ]
    complete_exports.sort(key=lambda item: str(item.get("registered_at", "")), reverse=True)
    source_paths = (
        [Path(str(complete_exports[0]["cached_file"]))]
        if complete_exports
        else [Path(item) for item in status["cached_source_files"]]
    )
    if not source_paths:
        raise StationHourlyLedgerError("四站小时台账有数据但找不到对应官方原始文件。")
    copied: list[Path] = []
    for index, source in enumerate(source_paths, start=1):
        target = (
            destination
            if index == 1
            else destination.with_name(
                f"{destination.stem}_缓存来源{index}{destination.suffix}"
            )
        )
        shutil.copy2(source, target)
        copied.append(target)
    return copied


def acquire_four_station_hourly_window(
    *,
    ledger_path: Path,
    cache_root: Path,
    archive_roots: Iterable[Path],
    manual_directory: Path,
    destination: Path,
    stations: Sequence[str],
    start_date: date,
    end_date: date,
    downloader: Callable[[Path], Path],
) -> tuple[Path, dict[str, object], dict[str, object]]:
    """Reuse a complete ledger window; otherwise safely download the full window."""
    bootstrap = bootstrap_hourly_ledger_from_archives(
        ledger_path=ledger_path,
        cache_root=cache_root,
        archive_roots=archive_roots,
        expected_stations=stations,
    )
    manual_imports = import_manual_hourly_exports(
        ledger_path=ledger_path,
        cache_root=cache_root,
        manual_directory=manual_directory,
        expected_stations=stations,
    )
    ledger = load_hourly_ledger(ledger_path)
    status_before = check_hourly_window_coverage(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    if status_before["complete"]:
        copied = _copy_window_sources(
            ledger,
            status=status_before,
            stations=stations,
            start_date=start_date,
            end_date=end_date,
            destination=destination,
        )
        payload = build_hourly_payload_from_ledger(
            ledger, stations=stations, start_date=start_date, end_date=end_date
        )
        return copied[0], payload, {
            "status": "reused_continuous_hourly_ledger",
            "downloaded": False,
            "bootstrap": bootstrap,
            "manual_import_count": len(manual_imports),
            "window_before": status_before,
            "archived_official_sources": [str(item.resolve()) for item in copied],
        }

    downloaded = downloader(destination)
    if downloaded.resolve() != destination.resolve():
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(downloaded, destination)
    imported = import_four_station_official_export(
        ledger_path=ledger_path,
        cache_root=cache_root,
        source_path=destination,
        expected_stations=stations,
        origin="automatic_download",
    )
    ledger = load_hourly_ledger(ledger_path)
    status_after = check_hourly_window_coverage(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    if not status_after["complete"]:
        raise StationHourlyLedgerError(
            "四站小时官方文件已下载，但导入后窗口仍不完整："
            f"缺少{status_after['missing_record_count']}条。"
        )
    payload = build_hourly_payload_from_ledger(
        ledger, stations=stations, start_date=start_date, end_date=end_date
    )
    return destination, payload, {
        "status": "downloaded_full_window_as_safe_fallback",
        "downloaded": True,
        "bootstrap": bootstrap,
        "manual_import_count": len(manual_imports),
        "window_before": status_before,
        "window_after": status_after,
        "import": imported,
        "fallback_reason": "现有下载器按完整31小时窗口稳定导出；台账按站点+实际小时去重。",
        "archived_official_sources": [str(destination.resolve())],
    }
