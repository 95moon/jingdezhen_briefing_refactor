"""Persistent file and Excel adapters for the city daily ledger."""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import time
from datetime import date, datetime, timezone
from pathlib import Path

from business.air_quality.city_daily_ledger_rules import (
    CityDailyLedgerError,
    apply_excel_manual_override_records,
    apply_manual_correction_records,
    new_ledger,
)
from data_paths import system_ledger_root


def load_ledger(path: Path) -> dict[str, object]:
    if not path.is_file():
        return new_ledger()
    payload = json.loads(path.read_text(encoding="utf-8"))
    if payload.get("version") != 1 or not isinstance(payload.get("records"), dict):
        raise CityDailyLedgerError(f"城市日值台账格式不正确：{path}")
    payload.setdefault("change_history", [])
    payload.setdefault("monthly_review_records", {})
    return payload


def save_ledger(path: Path, ledger: dict[str, object]) -> None:
    """Atomically replace the ledger after a successful source merge."""
    path.parent.mkdir(parents=True, exist_ok=True)
    ledger["updated_at"] = datetime.now(timezone.utc).astimezone().isoformat()
    temporary = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    temporary.write_text(
        json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    temporary.replace(path)


def apply_manual_corrections(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    corrections_path: Path,
    target_date: date,
) -> list[dict[str, object]]:
    """Load approved correction rows and delegate the rule to the domain module."""
    if not corrections_path.is_file():
        return []
    payload = json.loads(corrections_path.read_text(encoding="utf-8"))
    return apply_manual_correction_records(
        daily, payload.get("corrections", []), target_date=target_date
    )


def import_excel_manual_overrides(
    *,
    project_dir: Path,
    ledger_path: Path,
    corrections_path: Path,
    overrides_path: Path,
    year: int,
    workbook_path: Path | None = None,
) -> dict[str, object]:
    """Read user edits from the annual ledger workbook before source refresh."""
    workbook_path = workbook_path or (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )
    if not workbook_path.is_file():
        return {"overrides": [], "change_history": [], "status": "workbook_not_created"}
    importer = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "import_city_daily_manual_overrides.mjs"
    )
    if not importer.is_file():
        raise CityDailyLedgerError(f"缺少城市日值台账人工值导入器：{importer}")
    bundled_node = (
        Path.home()
        / ".cache"
        / "codex-runtimes"
        / "codex-primary-runtime"
        / "dependencies"
        / "node"
        / "bin"
        / "node.exe"
    )
    node = str(bundled_node) if bundled_node.is_file() else shutil.which("node")
    if not node:
        raise CityDailyLedgerError("没有找到Node.js，无法读取城市日值台账Excel。")
    environment = os.environ.copy()
    environment.update(
        {
            "CITY_LEDGER_XLSX": str(workbook_path.resolve()),
            "CITY_LEDGER_JSON": str(ledger_path.resolve()),
            "CITY_CORRECTIONS_JSON": str(corrections_path.resolve()),
            "CITY_MANUAL_OVERRIDES_JSON": str(overrides_path.resolve()),
        }
    )
    completed = subprocess.run(
        [node, str(importer)],
        cwd=project_dir,
        env=environment,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    if completed.returncode != 0 or not overrides_path.is_file():
        detail = (completed.stderr or completed.stdout).strip()
        raise CityDailyLedgerError(
            "读取城市日值台账人工修改失败。请先保存并关闭Excel后重试："
            f"{detail[-500:]}"
        )
    result = json.loads(overrides_path.read_text(encoding="utf-8"))
    result["status"] = "imported"
    return result


def apply_excel_manual_overrides(
    daily: dict[str, dict[date, dict[str, float | None]]],
    *,
    overrides_path: Path,
    target_date: date,
    start_date: date | None = None,
) -> list[dict[str, object]]:
    """Load Excel-confirmed rows and delegate the rule to the domain module."""
    if not overrides_path.is_file():
        return []
    payload = json.loads(overrides_path.read_text(encoding="utf-8"))
    return apply_excel_manual_override_records(
        daily,
        payload.get("overrides", []),
        target_date=target_date,
        start_date=start_date,
    )


def export_excel_view(
    *,
    project_dir: Path,
    ledger_path: Path,
    corrections_path: Path,
    year: int,
) -> Path:
    """Export the persistent JSON ledger as a human-readable annual workbook."""
    exporter = (
        project_dir
        / "chart_runtime"
        / "ledger_export_runtime"
        / "export_city_daily_ledger.mjs"
    )
    if not exporter.is_file():
        raise CityDailyLedgerError(f"缺少城市日值台账Excel导出器：{exporter}")
    bundled_node = (
        Path.home()
        / ".cache"
        / "codex-runtimes"
        / "codex-primary-runtime"
        / "dependencies"
        / "node"
        / "bin"
        / "node.exe"
    )
    node = str(bundled_node) if bundled_node.is_file() else shutil.which("node")
    if not node:
        raise CityDailyLedgerError("没有找到Node.js，无法更新城市日值台账Excel。")
    output = (
        project_dir
        / "空气质量数据台账"
        / str(year)
        / f"所有地市日数据更新台账_{year}.xlsx"
    )
    output.parent.mkdir(parents=True, exist_ok=True)
    lock_path = output.with_suffix(output.suffix + ".lock")
    lock_descriptor: int | None = None
    deadline = time.monotonic() + 180
    while lock_descriptor is None:
        try:
            lock_descriptor = os.open(
                lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY
            )
            os.write(lock_descriptor, f"pid={os.getpid()}".encode("ascii"))
        except FileExistsError:
            if lock_path.exists() and time.time() - lock_path.stat().st_mtime > 900:
                lock_path.unlink(missing_ok=True)
                continue
            if time.monotonic() >= deadline:
                raise CityDailyLedgerError("等待城市日值台账Excel更新锁超时。")
            time.sleep(0.25)
    environment = os.environ.copy()
    environment.update(
        {
            "CITY_LEDGER_JSON": str(ledger_path.resolve()),
            "CITY_CORRECTIONS_JSON": str(corrections_path.resolve()),
            "CITY_LEDGER_XLSX": str(output.resolve()),
            "CITY_LEDGER_YEAR": str(year),
        }
    )
    ledger_root = system_ledger_root(project_dir)
    county_ledger = ledger_root / "景德镇县区日值更新台账.json"
    if county_ledger.is_file():
        environment["COUNTY_LEDGER_JSON"] = str(county_ledger.resolve())
    manual_overrides = ledger_root / "所有地市日数据人工确认.json"
    environment["CITY_MANUAL_OVERRIDES_JSON"] = str(manual_overrides.resolve())
    try:
        completed = subprocess.run(
            [node, str(exporter)],
            cwd=project_dir,
            env=environment,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )
        (output.parent / "台账Excel更新日志.txt").write_text(
            completed.stdout + completed.stderr, encoding="utf-8"
        )
        if completed.returncode != 0 or not output.is_file():
            detail = (completed.stderr or completed.stdout).strip()
            raise CityDailyLedgerError(f"城市日值台账Excel更新失败：{detail[-500:]}")
        return output
    finally:
        if lock_descriptor is not None:
            os.close(lock_descriptor)
        lock_path.unlink(missing_ok=True)
